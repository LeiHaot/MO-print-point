"""Run native MATLAB processing and figure export using exact double-precision data."""

import json
import os
import shutil
import subprocess
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree

import numpy as np

from axis_layout import tick_strings


def _write_manifest(path, panels):
    path.write_text(json.dumps({"panels": panels}, ensure_ascii=False, allow_nan=False),
                    encoding="utf-8")


def _write_inputs(work, panels):
    manifest = []
    for index, panel in enumerate(panels, 1):
        series = panel["series"]
        # Both MATLAB fread and NumPy read this as rows of X, Y1, ..., Yn.
        raw = [s.get("raw_y", s["y"]) for s in series]
        matrix = np.column_stack([panel["x"], *raw]).astype("<f8")
        matrix.tofile(work / f"input-{index}.bin")
        manifest.append({
            "xlabel": panel["xlabel"], "ylabel": panel["ylabel"],
            "smoothing": panel["smoothing"],
            "legend_position": panel.get("legend_position", "auto"),
            "series": [{"name": s["name"], "column": s["column"], "color": s["color"]}
                       for s in series],
        })
    _write_manifest(work / "input.json", manifest)


def _read_plotted(work, panels):
    for index, panel in enumerate(panels, 1):
        count = len(panel["series"]) + 1
        shape = (len(panel["x"]), count)
        path = work / f"processed-{index}.bin"
        if path.stat().st_size != shape[0] * count * 8:
            raise RuntimeError(f"Unexpected number of MATLAB output values for panel {index}.")
        matrix = np.fromfile(path, dtype="<f8").reshape(shape)
        if not np.array_equal(matrix[:, 0], panel["x"]):
            raise RuntimeError(f"MATLAB changed the X values in panel {index}.")
        for column, series in enumerate(panel["series"], 1):
            raw = series.get("raw_y", series["y"])
            measured = np.asarray(raw, dtype=float)
            plotted = matrix[:, column]
            if np.isinf(plotted).any() or not np.array_equal(np.isnan(plotted), np.isnan(measured)):
                raise RuntimeError(f"Unexpected missing or infinite values in {series['name']}.")
            if panel["smoothing"]["window"] is None and not np.array_equal(measured, plotted, equal_nan=True):
                raise RuntimeError(f"MATLAB changed the unsmoothed series {series['name']}.")
            series["raw_y"] = raw
            series["y"] = [None if np.isnan(y) else float(y) for y in plotted]


@contextmanager
def matlab_commands(work, variables, prefs):
    """Run MATLAB commands with the requested batch or dedicated Windows COM launcher."""
    transport = os.environ.get("MENTOR_MATLAB_TRANSPORT", "batch").strip().lower()
    if transport == "batch":
        executable = os.environ.get("MATLAB_EXE") or shutil.which("matlab")
        if not executable:
            raise FileNotFoundError("找不到 MATLAB。请将其 bin 加入 PATH 或设置 MATLAB_EXE。")
        environment = dict(os.environ, MATLAB_PREFDIR=str(prefs), **variables)

        def execute(command):
            args = [executable, "-wait", "-batch", command]
            result = subprocess.run(args, cwd=work, env=environment, stdout=subprocess.PIPE,
                                    stderr=subprocess.STDOUT, check=False)
            if result.returncode:
                try:
                    detail = result.stdout.decode("utf-8")
                except UnicodeDecodeError:
                    detail = result.stdout.decode("mbcs" if os.name == "nt" else "utf-8", errors="replace")
                raise RuntimeError(f"MATLAB batch failed (exit {result.returncode}).\n{detail[-5000:]}")

        yield execute
        return

    if transport != "com" or os.name != "nt":
        raise ValueError("MENTOR_MATLAB_TRANSPORT must be batch or, on Windows, com.")

    from win32com.client import DispatchEx

    def execute(command):
        app.PutWorkspaceData("mentorCommand", "base", command)
        result = app.Execute("try, eval(mentorCommand); disp('MENTOR_MATLAB_COMMAND_OK'); "
                             "catch err, disp(getReport(err,'extended','hyperlinks','off')); end;")
        if "MENTOR_MATLAB_COMMAND_OK" not in result.splitlines():
            raise RuntimeError(f"MATLAB COM failed.\n{result[-5000:]}")

    app = DispatchEx("Matlab.Application.Single")
    try:
        app.Visible = 0
        for name, value in variables.items():
            app.PutWorkspaceData("mentorEnvName", "base", name)
            app.PutWorkspaceData("mentorEnvValue", "base", value)
            execute("setenv(mentorEnvName,mentorEnvValue);")
        yield execute
    finally:
        app.Quit()


def write_matlab(panels, output, finalize_panels):
    """Save per-panel FIG, SVG and PNG; return SVGs and update caller panels on success."""
    output = Path(output).resolve()
    names = [f"panel-{i}.{ext}" for i in range(1, len(panels) + 1) for ext in ("fig", "svg", "png")]
    for name in names:
        if (output / name).exists():
            raise FileExistsError(output / name)

    # The caller's raw series remain available if either MATLAB phase fails.
    processed = [dict(p, series=[dict(s) for s in p["series"]]) for p in panels]
    output.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix="mentor-matlab-") as tmp:
        work = Path(tmp).resolve()
        prefs = work / "prefs"
        prefs.mkdir()
        variables = dict(MENTOR_MATLAB_SCRIPTS=str(Path(__file__).resolve().parent),
                         MENTOR_MATLAB_WORK=str(work))
        _write_inputs(work, processed)
        with matlab_commands(work, variables, prefs) as run:
            command = ("addpath(getenv('MENTOR_MATLAB_SCRIPTS')); "
                       "mentor_matlab('{}',getenv('MENTOR_MATLAB_WORK'));")
            run(command.format("process"))
            _read_plotted(work, processed)
            finalize_panels(processed)
            layout = [{key: {"limits": p[key]["limits"], "ticks": p[key]["ticks"],
                             "labels": tick_strings(p[key]["ticks"])} for key in ("xaxis", "yaxis")}
                      for p in processed]
            _write_manifest(work / "layout.json", layout)
            run(command.format("draw"))

        for name in names:
            source = work / name
            if not source.is_file() or not source.stat().st_size:
                raise RuntimeError(f"Missing MATLAB export: {name}")
            if source.suffix == ".svg":
                svg = ElementTree.parse(source).getroot()
                if svg.tag != "{http://www.w3.org/2000/svg}svg" or svg.findall(".//{*}image"):
                    raise RuntimeError(f"MATLAB did not export a vector-only plot: {name}")
        published = []
        try:
            for name in names:
                dest = output / name
                with (work / name).open("rb") as src, dest.open("xb") as dst:
                    published.append(dest)
                    shutil.copyfileobj(src, dst)
        except BaseException:
            for dest in published:
                dest.unlink()
            raise
    for target, result in zip(panels, processed):
        target.update(result)
    return [output / f"panel-{i}.svg" for i in range(1, len(panels) + 1)]
