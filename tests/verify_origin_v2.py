"""Run desktop Origin end-to-end checks in a new result directory (Windows)."""

import argparse
import csv
import json
import re
import sys
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

import numpy as np
from win32com.client import DispatchEx

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "mo-print-point" / "scripts"))
from plot_spectra import render
from ppt_export import pptx
from pptx.oxml.ns import qn


class VerificationSession:
    """Keep a single dedicated native COM server alive across the five renders."""

    def __init__(self, app):
        object.__setattr__(self, "_app", app)

    def __getattr__(self, name):
        return getattr(self._app, name)

    def __setattr__(self, name, value):
        setattr(self._app, name, value)

    def Exit(self):
        # The renderer has already cleared its project. The verifier closes this
        # application after it has reopened every saved OPJU in turn.
        return True


def reference(values, window):
    """Independent quadratic filter; reflect each finite segment at its half-sample edges."""
    if window is None:
        return values.copy()
    h = window // 2
    grid = np.arange(-h, h + 1, dtype=float)
    coeff = np.linalg.pinv(np.column_stack([grid ** 0, grid, grid ** 2]))[0]
    edges = np.flatnonzero(np.diff(np.r_[False, np.isfinite(values), False]))
    result = np.full(len(values), np.nan)
    for start, end in edges.reshape(-1, 2):
        result[start:end] = np.convolve(np.pad(values[start:end], h, "symmetric"), coeff, "valid")
    return result


def read_column(col):
    a = np.asarray(col.GetData(9999, 0, -1), dtype=float)
    return np.where(a == -1.23456789e-300, np.nan, a)


def read_project(app, path, inputs, window):
    assert app.Load(str(path))
    sheet = app.FindWorksheet("Data1")
    layer = app.FindGraphLayer("Panel1")
    assert layer.DataPlots.Count == 2
    assert sheet.Cols == (5 if window else 3)
    np.testing.assert_array_equal(read_column(sheet.Columns.Item(0)), inputs[0])
    curves = []
    for index, raw in enumerate(inputs[1:]):
        col = sheet.Columns.Item(index + 1)
        np.testing.assert_array_equal(read_column(col), raw)
        plotted = sheet.Columns.Item(index + (3 if window else 1))
        assert layer.DataPlots.Item(index).GetDatasetName() == plotted.GetDatasetName()
        y = read_column(plotted)
        np.testing.assert_allclose(y, reference(raw, window), rtol=0, atol=2e-9, equal_nan=True)
        curves.append(y)
    return curves


def check_ppt(output, x, curves):
    """Decode the vector line coordinates independently, including missing-data gaps."""
    slide, = list(pptx.Presentation(output / "figure.pptx").slides)
    boxes = [sh for sh in slide.shapes if sh.has_text_frame]
    assert {b.text for b in boxes} == {"Sample (a.u.)", "Signal (a.u.)", "Peak", "Gap"}
    assert all(b.text_frame.paragraphs[0].runs[0].font.name == "Times New Roman" for b in boxes)
    link, = slide._element.xpath("//*[local-name()='svgBlip']")
    svg = slide.part.related_part(link.get(qn("r:embed"))).blob
    assert svg == (output / "panel-1.svg").read_bytes()
    root = ET.fromstring(svg)
    ns = {"s": "http://www.w3.org/2000/svg"}
    paths = root.findall(".//s:path[@clip-path]", ns)
    assert len(paths) == 2
    for path, y in zip(paths, curves):
        clip_id = re.fullmatch(r"url\(#([^)]+)\)", path.get("clip-path")).group(1)
        clip = root.find(f".//s:clipPath[@id='{clip_id}']/s:rect", ns)
        left, top, width, height = [float(clip.get(key)) for key in ("x", "y", "width", "height")]
        tokens = path.get("d").split()
        moves = tokens[::3]
        coords = np.column_stack([tokens[1::3], tokens[2::3]]).astype(float)
        valid = np.isfinite(y)
        starts = valid & ~np.r_[False, valid[:-1]]
        assert moves == np.where(starts[valid], "M", "L").tolist()
        # Axis bounds are fixed by this verification recipe.
        data_x = (coords[:, 0] - left) * 80 / width
        data_y = 14 - (coords[:, 1] - top) * 16 / height
        np.testing.assert_allclose(data_x, x[valid], rtol=0, atol=3e-7)
        np.testing.assert_allclose(data_y, y[valid], rtol=0, atol=3e-7)


def verify(folder):
    folder = folder.resolve()
    folder.mkdir(parents=True, exist_ok=False)
    x = np.arange(81, dtype=float)
    peak = 2 + 3 * np.exp(-((x - 33) / 6) ** 2) + 8 * np.exp(-((x - 28) / 1.6) ** 2)
    gap = 4 + np.sin(x / 3) + 0.4 * np.cos(2 * x)
    gap[37:40] = np.nan
    inputs = [x, peak, gap]
    with (folder / "input.csv").open("w", newline="", encoding="utf-8") as stream:
        writer = csv.writer(stream)
        writer.writerow(["X", "Peak", "Gap"])
        for row in zip(*inputs):
            writer.writerow([v if np.isfinite(v) else "" for v in row])
    panel = dict(file="input.csv", x="X", xlabel="Sample (a.u.)", ylabel="Signal (a.u.)",
                 xlim=[0, 80], ylim=[-2, 14], series=[dict(column="Peak"), dict(column="Gap")])
    choices = [("none", {}, None), ("5", {}, 5), ("7", {}, 7), ("custom", {"window": 15}, 15),
               ("auto", {"purpose": "peaks"}, None)]
    app = DispatchEx("Origin.Application")
    try:
        # Share only the COM server lifetime. Every script, workbook operation,
        # filter, graph, OPJU save and load still uses the native Origin API.
        def dispatch(progid):
            if progid == "Origin.Application":
                return VerificationSession(app)
            return DispatchEx(progid)

        with patch("win32com.client.DispatchEx", side_effect=dispatch):
            for mode, fields, _ in choices:
                config_path = folder / f"{mode}.json"
                config_path.write_text(json.dumps({"backend": "origin", "panels": [panel], "smoothing": {"mode": mode, **fields}}),
                                       encoding="utf-8")
                render(config_path, folder / mode)
        for mode, _, window in choices:
            output = folder / mode
            report = json.loads((output / "processing.json").read_text(encoding="utf-8"))
            choice = report["smoothing"]
            assert choice["mode"] == mode and choice["reason"].strip()
            if mode == "auto":
                window = choice["window"]
                assert isinstance(window, int) and window >= 5 and window % 2 == 1
            else:
                assert choice["window"] == window
            if window:
                assert (choice["method"], choice["order"], choice["boundary"]) == (
                    "Savitzky-Golay", 2, "reflect")
            curves = read_project(app, output / "figure.opju", inputs, window)
            check_ppt(output, x, curves)
            y = curves[0]
            if window:
                peak_report = report["panels"][0]["series"][0]
                assert peak_report["plotted_max"] == {"x": x[np.argmax(y)], "y": max(y)}
                assert peak_report["raw_max"] == {"x": x[np.argmax(peak)], "y": max(peak)}
            if mode == "custom":
                assert np.argmax(y) != np.argmax(peak) and max(y) < max(peak)
            print(f"{mode}: raw, plotted columns and embedded SVG match; "
                  f"peak at {np.argmax(y)}, height {max(y):.6f}", flush=True)
            app.IsModified = False
            assert app.NewProject()
    finally:
        app.IsModified = False
        app.Exit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("new_output_dir", type=Path)
    verify(parser.parse_args().new_output_dir)
