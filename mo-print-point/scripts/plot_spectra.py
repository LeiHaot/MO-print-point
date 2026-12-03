"""Build the selected MATLAB or Origin figure and its PowerPoint companion."""

import argparse
import csv
import json
import math
import re
import sys
import tempfile
from pathlib import Path

from axis_layout import choose_axis
from smoothing import MENU, resolve_smoothing


PALETTE = ("#0072B2", "#D55E00", "#009E73", "#CC79A7", "#333333", "#8052A1")
MISSING = {"", "--", "nan", "na", "n/a"}


def measurement(raw, allow_gap):
    if allow_gap and raw.strip().lower() in MISSING:
        return None
    value = float(raw)
    if not math.isfinite(value):
        raise ValueError(f"Expected a finite measurement, got {raw!r}.")
    return value


def load_panel(spec, folder, colors):
    source = folder / spec["file"]
    xcol = spec["x"]
    series = []
    with source.open(encoding=spec.get("encoding", "utf-8-sig"), newline="") as data:
        rows = csv.DictReader(data, delimiter=spec.get("delimiter", ","))
        fields = rows.fieldnames or []
        if len(set(fields)) != len(fields):
            raise ValueError(f"{source.name} has duplicate column headers.")
        for item in spec["series"]:
            col = item["column"]
            name = item.get("name", col)
            color = item.get("color", colors.get(name, PALETTE[len(colors) % len(PALETTE)]))
            if not re.fullmatch(r"#[A-Fa-f0-9]{6}", color):
                raise ValueError(f"Invalid RGB color for {name!r}: {color!r}")
            colors[name] = color
            series.append(dict(name=name, column=col, color=color, y=[]))
        if not series:
            raise ValueError("A panel needs at least one series.")
        for col in [xcol] + [s["column"] for s in series]:
            if col not in fields:
                raise ValueError(f"Column {col!r} not found in {source.name}.")
        xs = []
        for row in rows:
            try:
                if None in row or None in row.values():
                    raise ValueError("The number of fields differs from the header.")
                xs.append(measurement(row[xcol], False))
                for s in series:
                    s["y"].append(measurement(row[s["column"]], True))
            except ValueError as exc:
                raise ValueError(f"{source.name}, line {rows.line_num}: {exc}") from exc
    for s in series:
        if not any(a is not None and b is not None for a, b in zip(s["y"], s["y"][1:])):
            raise ValueError(f"{s['name']} needs at least two consecutive valid samples for a line.")
    if not all(str(spec.get(key, "")).strip() for key in ("xlabel", "ylabel")):
        raise ValueError("Specify both axis titles, with the actual measurement units.")
    return dict(x=xs, series=series, xlabel=spec["xlabel"], ylabel=spec["ylabel"],
                legend_position=spec.get("legend_position", "auto"))


def lower_body(values):
    # A deep notch can extend below the main band. A lower quintile is more
    # representative of the band's lower edge than the single lowest sample.
    ordered = sorted(values)
    rank = (len(ordered) - 1) * 0.2
    i = math.floor(rank)
    return ordered[i] + (ordered[math.ceil(rank)] - ordered[i]) * (rank - i)


def load_panels(config, folder):
    specs = config["panels"]
    if not specs:
        raise ValueError("Supply at least one panel.")
    colors = {}
    return [load_panel(p, folder, colors) for p in specs]


def assign_axes(config, panels):
    specs = config["panels"]
    for axis in ("x", "y"):
        share = config.get("share_" + axis, False)
        if not isinstance(share, bool):
            raise ValueError(f"share_{axis} must be true or false.")
        groups = [list(range(len(panels)))] if share else [[i] for i in range(len(panels))]
        for group in groups:
            if len(group) > 1:
                titles = [panels[i][axis + "label"].strip() for i in group]
                units = [re.search(r"(?:\(([^()]*)\)|\[([^\[\]]*)\])$", t) for t in titles]
                if all(units):
                    symbols = {(m.group(1) or m.group(2) or "").strip() for m in units}
                    if len(symbols) > 1:
                        raise ValueError(f"Convert to common units before sharing {axis}: {titles}")
            curves = [s["y"] for i in group for s in panels[i]["series"]]
            if axis == "x":
                values = [v for i in group for v in panels[i]["x"]]
            else:
                curves = [[v for v in y if v is not None] for y in curves]
                values = [v for y in curves for v in y]
            settings = {}
            for arg, suffix in (("limits", "lim"), ("ticks", "ticks")):
                key = axis + suffix
                settings_list = [specs[i][key] for i in group if key in specs[i]]
                if any(s != settings_list[0] for s in settings_list):
                    raise ValueError(f"Conflicting {key} for shared panels.")
                if settings_list:
                    settings[arg] = settings_list[0]
            upper = axis == "y" and not (share and len(group) > 1)
            body = min(map(lower_body, curves)) if upper else None
            layout = choose_axis(values, "upper" if upper else "x", body=body, **settings)
            for i in group:
                panels[i][axis + "axis"] = layout
    return panels


def prepare(config, folder):
    """Inspect raw input and axes without creating graphs or launching Origin."""
    return assign_axes(config, load_panels(config, folder))


SOFTWARE_MENU = "1. MATLAB\n2. Origin"


class SoftwareChoiceRequired(ValueError):
    """No plotting software was selected for this request."""


def resolve_backend(config, interactive=False):
    choice = config.get("backend")
    if choice is None:
        if not interactive:
            raise SoftwareChoiceRequired("本次用哪个软件画图？\n" + SOFTWARE_MENU)
        print(SOFTWARE_MENU)
        choice = input("请选择 MATLAB 或 Origin：").strip()
        choice = {"1": "matlab", "2": "origin"}.get(choice, choice)
    if not isinstance(choice, str) or choice.strip().lower() not in ("matlab", "origin"):
        raise ValueError("绘图软件可选 MATLAB 或 Origin。")
    return choice.strip().lower()


def terminal_choice(config):
    selection = config.get("smoothing")
    unanswered = selection is None or (isinstance(selection, dict) and selection.get("mode") is None)
    if unanswered and config.get("kind", "spectrum") == "spectrum":
        print(MENU)
        number = input("请选择 1–5：").strip()
        modes = {"1": "none", "2": "auto", "3": "custom", "4": "5", "5": "7"}
        if number not in modes:
            raise ValueError("请输入菜单序号 1–5。")
        selection = config["smoothing"] = {"mode": modes[number]}
    if isinstance(selection, dict) and selection.get("mode") == "custom" and selection.get("window") is None:
        selection["window"] = int(input("请给出平滑窗口点数（例如 11、15 或 21）："))


def processing_record(config, panels, smoothing):
    """Record the actual draw path and sampled maxima, using original X units."""
    report = {"skill": "mo-print-point", "version": "v3", "backend": config["backend"],
              "smoothing": dict(smoothing), "panels": []}
    if smoothing["window"] is not None:
        report["smoothing"]["boundary_detail"] = "symmetric reflection including each finite segment's endpoints"
    for spec, panel in zip(config["panels"], panels):
        entries = []
        for series in panel["series"]:
            entry = {"series": series["name"], "input_column": series["column"]}
            if smoothing["window"] is not None:
                for key, values in (("raw_max", series["raw_y"]), ("plotted_max", series["y"])):
                    i = max((i for i, y in enumerate(values) if y is not None), key=values.__getitem__)
                    entry[key] = {"x": panel["x"][i], "y": values[i]}
            entries.append(entry)
        report["panels"].append({"source": spec["file"], "xlabel": panel["xlabel"],
                                 "ylabel": panel["ylabel"], "series": entries})
    return report


def render(config_file, destination, *, interactive=False):
    config = json.loads(config_file.read_text(encoding="utf-8-sig"))
    backend = config["backend"] = resolve_backend(config, interactive)
    if interactive:
        terminal_choice(config)
    panels = load_panels(config, config_file.parent)
    smoothing = resolve_smoothing(config, panels)
    for panel in panels:
        panel["smoothing"] = smoothing
    destination = destination.resolve()
    if destination.exists():
        raise FileExistsError(f"Choose a new output directory: {destination}")
    from ppt_export import write_ppt
    from emf_export import export_emf

    destination.parent.mkdir(parents=True, exist_ok=True)
    # Publish the directory together after both applications have saved.
    with tempfile.TemporaryDirectory(prefix="line-plot-", dir=destination.parent) as temp:
        output = Path(temp) / "figure"
        output.mkdir()
        def finalize_panels(processed):
            return assign_axes(config, processed)

        if backend == "matlab":
            from matlab_source import write_matlab
            bases = write_matlab(panels, output, finalize_panels)
            native_files = [output / f"panel-{i}.fig" for i in range(1, len(panels) + 1)]
        else:
            from origin_source import write_origin
            from vector_base import write_base
            project = output / "figure.opju"
            write_origin(panels, project, export_bases=False, finalize_panels=finalize_panels)
            native_files = [project]
            bases = [write_base(p, output / f"panel-{i}.svg") for i, p in enumerate(panels, 1)]
        write_ppt(panels, bases, output / "figure.pptx")
        emf_files = export_emf(output / "figure.pptx", output)
        record = processing_record(config, panels, smoothing)
        record["emf_files"] = [file.name for file in emf_files]
        (output / "processing.json").write_text(
            json.dumps(record, ensure_ascii=False, indent=2, allow_nan=False) + "\n", encoding="utf-8")
        for p in [*native_files, output / "figure.pptx", *map(Path, bases)]:
            if not p.is_file() or not p.stat().st_size:
                raise RuntimeError(f"Missing output: {p.name}")
        output.rename(destination)
    for i, p in enumerate(panels, 1):
        print(f"Panel {i}: X {p['xaxis']['ticks']}, Y {p['yaxis']['ticks']}")
        for note in p["yaxis"]["notes"]:
            print(note)
    print(f"Smoothing: {smoothing['method']}, window={smoothing['window']}. {smoothing['reason']}")
    return destination


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path)
    parser.add_argument("output_dir", type=Path)
    args = parser.parse_args()
    try:
        print(render(args.config.resolve(), args.output_dir, interactive=sys.stdin.isatty()))
    except (ValueError, EOFError) as error:
        parser.exit(2, f"{error}\n")
