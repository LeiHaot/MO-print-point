"""Generate a native Origin project and full-page SVG bases for PowerPoint."""

import math
import os
import warnings
from pathlib import Path
from tempfile import TemporaryDirectory
import xml.etree.ElementTree as ET

from smoothing import finite_runs


MISSING = -1.23456789e-300  # Origin's documented numeric NANUM sentinel.


def _configure_axis(layer, letter, axis):
    low, high = map(float, axis["limits"])
    ticks = [float(value) for value in axis["ticks"]]
    if not (5 <= len(ticks) <= 7 and ticks[0] == low and ticks[-1] == high):
        raise ValueError(f"{letter} needs 5–7 ticks including both limits")
    positions = " ".join(format(value, ".16g") for value in ticks)
    layer.SetNumProp(f"{letter}.from", low)
    layer.SetNumProp(f"{letter}.to", high)
    layer.SetStrProp(f"{letter}.ticksbydata", positions)
    layer.Execute(
        f"layer.{letter}.ticks=1; layer.{letter}.minorTicks=0;"
        f"layer.{letter}.label.font=font(Times New Roman);"
        f"layer.{letter}.label.pt=18; layer.{letter}.label.bold=0;"
        f"layer.{letter}2.showaxes=3; layer.{letter}2.ticks=1;"
        f"layer.{letter}.grid.show=0;"
    )


def _set_column(sheet, number, title, values):
    import pythoncom
    from win32com.client import VARIANT

    col = sheet.Columns.Item(number)
    col.LongName = title
    col.Type = 0 if number else 3
    data = [MISSING if n is None or not math.isfinite(n) else float(n) for n in values]
    if not col.SetData(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, data), 0):
        raise RuntimeError(f"Origin could not write column {number + 1}")
    return col


def _native_sg(app, book, sheet, source, target, window, count):
    # COM column indexes are zero-based; LabTalk columns are one-based.
    command = (f"smooth iy:=[{book}]1!({source + 1}) oy:=[{book}]1!({target + 1}) "
               f"method:=sg npts:={window} polyorder:=2 boundary:=reflect;")
    if not app.Execute(command):
        raise RuntimeError(f"Origin Smooth failed for {book}, column {source + 1}.")
    output = sheet.Columns.Item(target).GetData(9999, 0, -1)
    if output is None or len(output) != count:
        raise RuntimeError("Origin Smooth returned an unexpected row count.")
    data = list(output)
    if any(n is None or n == MISSING or not math.isfinite(n) for n in data):
        raise RuntimeError("Origin Smooth returned a missing value in a valid data segment.")
    return data


def _smooth_column(app, book, sheet, panel, series, source, target):
    settings = panel["smoothing"]
    window = settings["window"]
    raw = series.get("raw_y", series["y"])
    runs = list(finite_runs(raw))
    if type(window) is not int or window < 5 or window % 2 != 1:
        raise ValueError("A centered quadratic SG filter needs an odd window of at least five points.")
    if not runs or any(stop - first < window for first, stop in runs):
        raise ValueError(f"Window {window} does not fit all valid spans in {series['name']}.")
    title = f"{series['name']} (SG {window})"
    if runs == [(0, len(raw))]:
        result = _native_sg(app, book, sheet, source, target, window, len(raw))
    else:
        # Reflect at each physical gap independently. A scratch book contains
        # only the current run, so Origin cannot include values across the gap.
        result = [None] * len(raw)
        for first, stop in runs:
            scratch = app.CreatePage(2, "SGRun", "Origin", 2)
            try:
                part = app.FindWorksheet(scratch)
                part.Cols = 3
                _set_column(part, 0, "X", panel["x"][first:stop])
                _set_column(part, 1, "Y", raw[first:stop])
                result[first:stop] = _native_sg(app, scratch, part, 1, 2, window, stop - first)
            finally:
                part = None
                if not app.DestroyPage(scratch):
                    raise RuntimeError("Origin could not close its temporary smoothing sheet.")
        _set_column(sheet, target, title, result)
    derived = sheet.Columns.Item(target)
    derived.LongName = title
    derived.Comments = (f"Origin Smooth: Savitzky-Golay, order 2, window {window} points, "
                        f"boundary reflect. Source column {source + 1}. {settings.get('reason', '')}")
    series["raw_y"] = raw
    series["y"] = result


def _prepare_sheet(app, panel, index):
    book = app.CreatePage(2, f"Data{index}", "Origin", 2)
    sheet = app.FindWorksheet(book)
    count = len(panel["series"])
    window = panel.get("smoothing", {}).get("window")
    sheet.Cols = 1 + count * (2 if window is not None else 1)
    _set_column(sheet, 0, panel["xlabel"], panel["x"])
    for number, series in enumerate(panel["series"], 1):
        raw = series.get("raw_y", series["y"])
        _set_column(sheet, number, series["name"], raw)
        if window is not None:
            _smooth_column(app, book, sheet, panel, series, number, count + number)
        else:
            series["y"] = raw
    return book


def _graph_from_sheet(app, panel, index, book):
    sheet = app.FindWorksheet(book)
    offset = len(panel["series"]) if panel.get("smoothing", {}).get("window") is not None else 0
    graph = app.CreatePage(3, f"Panel{index}", "Origin", 2)
    layer = app.FindGraphLayer(graph)
    for number, series in enumerate(panel["series"], 1):
        data_range = app.NewDataRange()
        data_range.Add("X", sheet, 0, 0, -1, 0)
        data_range.Add("Y", sheet, 0, number + offset, -1, number + offset)
        layer.DataPlots.Add(data_range, 200)
        rgb = tuple(bytes.fromhex(series["color"].lstrip("#")))
        if len(rgb) != 3:
            raise ValueError("Expected a six-digit RGB color")
        r, g, b = rgb
        layer.Execute(f"layer.plot{number}.color=color({r},{g},{b});")
        layer.SetNumProp(f"plot{number}.line.width", 1.8)

    layer.Execute("layer.unit=1; layer.left=15; layer.top=5; layer.width=80; layer.height=76;")
    for letter in ("x", "y"):
        _configure_axis(layer, letter, panel[letter + "axis"])
    layer.Execute("legend -r;")
    for name, title in (("XB", panel["xlabel"]), ("YL", panel["ylabel"])):
        label = layer.GraphObjects.Item(name)
        label.Text = title
        layer.Execute(f"{name}.font=font(Times New Roman); {name}.fsize=20; {name}.bold=0;")
    legend = layer.GraphObjects.Item("Legend")
    legend.Text = "\r\n".join(rf"\l({n})" for n in range(1, len(panel["series"]) + 1))
    layer.Execute("legend.showframe=0; legend.font=font(Times New Roman); legend.fsize=18;")
    xlow, xhigh = panel["xaxis"]["limits"]
    ylow, yhigh = panel["yaxis"]["limits"]
    legend.X = xlow + .10 * (xhigh - xlow)
    legend.Y = ylow + .13 * (yhigh - ylow)
    return layer


def _add_panel(app, panel, index):
    """Build one standalone panel with precomputed axes, including legacy callers."""
    return _graph_from_sheet(app, panel, index, _prepare_sheet(app, panel, index))


def write_origin(panels, path, export_bases=True, finalize_panels=None):
    """Write a new .opju, optionally with sibling -panel-N.svg/.emf files.

    Requires desktop Origin and pywin32. Call from a fresh Python process.
    Each SVG keeps tick numerals and curves. PPT supplies titles and legend.
    On smoothing, raw_y preserves the input and y contains the native output.
    finalize_panels(panels) may assign shared axes after every filter has run.
    Returns SVG paths, or an empty list when only the project was requested.
    """
    import win32com.client

    path = Path(path).resolve()
    if path.suffix.lower() != ".opju" or not panels:
        raise ValueError("Expected panels and an .opju output path")
    svg_outputs = ([path.with_name(f"{path.stem}-panel-{i}.svg")
                    for i in range(1, len(panels) + 1)] if export_bases else [])
    outputs = [path] + svg_outputs + [svg.with_suffix(".emf") for svg in svg_outputs]
    for output in outputs:
        if output.exists():
            raise FileExistsError(output)
    path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="mentor-origin-") as staging:
        tmp = Path(staging)
        project = tmp / "source.opju"
        svgs = []
        # Origin.Application is a multi-instance server. ApplicationSI can attach
        # to a session already containing someone else's unsaved work.
        app = win32com.client.DispatchEx("Origin.Application")
        try:
            books = [_prepare_sheet(app, panel, i) for i, panel in enumerate(panels, 1)]
            if finalize_panels is not None:
                finalize_panels(panels)
            layers = [_graph_from_sheet(app, panel, i, book)
                      for i, (panel, book) in enumerate(zip(panels, books), 1)]
            if not app.Save(str(project)) or not project.is_file():
                raise RuntimeError("Origin could not save its native project")
            for i, layer in enumerate(layers if export_bases else (), 1):
                layer.Activate()
                for name in ("XB", "YL", "Legend"):
                    layer.GraphObjects.Item(name).Show = False
                svg = tmp / f"panel{i}.svg"
                for filetype in ("svg", "emf"):
                    layer.Execute(
                        f'expGraph type:={filetype} path:="{tmp}" filename:="panel{i}" '
                        'overwrite:=replace tr.Margin:=2 tr.SpeedMode:=2;'
                    )
                xml = ET.parse(svg).getroot()
                if not xml.tag.endswith("svg") or any(n.tag.endswith("}image") for n in xml.iter()):
                    raise RuntimeError("Origin did not export a vector-only SVG")
                if any(node.tag.endswith("}text") and node.get("fill", "").lower() == "#00ffff"
                       and "".join(node.itertext()).strip().lower() == "demo" for node in xml.iter()):
                    warnings.warn("Origin added a demo watermark to this export.", stacklevel=2)
                svgs.append(svg)
        finally:
            layers = layer = None
            app.IsModified = False
            app.NewProject()
            if not app.Exit():
                warnings.warn("Origin reported that the dedicated instance did not exit.", stacklevel=2)
            del app
        # Exclusive creation also protects outputs if another run races us.
        import shutil
        created = []
        try:
            for source, output in zip([project, *svgs, *(svg.with_suffix(".emf") for svg in svgs)], outputs):
                with source.open("rb") as src, output.open("xb") as dest:
                    created.append(output)
                    shutil.copyfileobj(src, dest)
        except BaseException:
            for output in created:
                os.unlink(output)
            raise
    return svg_outputs
