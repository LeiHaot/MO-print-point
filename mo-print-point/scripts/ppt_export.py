"""Place vector plots, native axis titles and editable legends in a PowerPoint deck."""

import math
import os
import re
import struct
import tempfile
from pathlib import Path
from xml.etree import ElementTree

try:
    import pptx
except ModuleNotFoundError as error:
    if error.name != "pptx":
        raise
    raise ImportError("Install python-pptx in the Python environment used for plotting.") from error

from lxml import etree
from PIL import ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Pt


PAGE_WIDTH = 460  # points per panel at its intended slide size
LEGEND_SIZE = 11
TITLE_SIZE = 12
ROW = LEGEND_SIZE * 1.35
SAMPLE = 28
GAP = 4
FONT = "Times New Roman"
POSITIONS = ("bottom-left", "bottom-right", "top-left", "top-right")


def _aspect(base):
    if base.suffix.lower() == ".svg":
        root = ElementTree.parse(base).getroot()
        view = re.split(r"[\s,]+", root.get("viewBox", "").strip())
        if len(view) == 4:
            return float(view[2]) / float(view[3])
        dimensions = [re.fullmatch(r"([0-9.+eE-]+)([A-Za-z]*)", root.get(k, ""))
                      for k in ("width", "height")]
        if all(dimensions) and dimensions[0][2] == dimensions[1][2]:
            return float(dimensions[0][1]) / float(dimensions[1][1])
    elif base.suffix.lower() == ".emf":
        with base.open("rb") as source:
            header = source.read(44)
        if header[40:44] == b" EMF":
            x0, y0, x1, y1 = struct.unpack_from("<4i", header, 24)
            return (x1 - x0) / (y1 - y0)
    raise ValueError(f"Cannot identify vector page dimensions in {base}.")


def _image_part(slide, filename, mime, data):
    part = Part(PackURI("/ppt/media/" + filename), mime, slide.part.package, data)
    return slide.part.relate_to(part, RT.IMAGE)


def _put_vector(slide, base, number, left, top, width, height):
    emf = base if base.suffix.lower() == ".emf" else base.with_suffix(".emf")
    if emf.is_file():
        fallback = _image_part(slide, f"plot{number}.emf", "image/x-emf", emf.read_bytes())
    elif base.with_suffix(".png").is_file():
        fallback = _image_part(slide, f"plot{number}.png", "image/png", base.with_suffix(".png").read_bytes())
    else:
        # Older presentations software can render the PNG if it lacks SVG support.
        # Modern PowerPoint receives the original SVG in the standard svgBlip element.
        try:
            import pymupdf
        except ImportError:
            import fitz as pymupdf
        with pymupdf.open(stream=base.read_bytes(), filetype="svg") as doc:
            page = doc[0]
            preview = page.get_pixmap(matrix=pymupdf.Matrix(1600 / page.rect.width,
                                                            1600 / page.rect.width))
            fallback = _image_part(slide, f"plot{number}.png", "image/png", preview.tobytes("png"))
    pic = slide.shapes._spTree.add_pic(slide.shapes._next_shape_id, f"Plot {number}",
                                       base.name, fallback, Pt(left), Pt(top), Pt(width), Pt(height))
    if base.suffix.lower() == ".svg":
        svg_id = _image_part(slide, f"plot{number}.svg", "image/svg+xml", base.read_bytes())
        extlist = etree.SubElement(pic.blipFill.blip, qn("a:extLst"))
        ext = etree.SubElement(extlist, qn("a:ext"), uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        ns = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
        svg = etree.SubElement(ext, f"{{{ns}}}svgBlip", nsmap={"asvg": ns})
        svg.set(qn("r:embed"), svg_id)


def _text_width(text, size):
    font = None
    if os.environ.get("WINDIR"):
        font_path = Path(os.environ["WINDIR"]) / "Fonts" / "times.ttf"
        try:
            font = ImageFont.truetype(str(font_path), size=100)
        except OSError:
            pass
    if font is not None:
        return font.getlength(text) * size / 100
    return len(text) * size * 0.58


def _textbox(slide, name, text, cx, cy, width, size, centered=True, rotation=0):
    size = min(size, size * (width - 2) / max(1, _text_width(text, size)))
    height = 1.45 * size
    box = slide.shapes.add_textbox(Pt(cx - width / 2), Pt(cy - height / 2), Pt(width), Pt(height))
    box.name = name
    box.rotation = rotation
    frame = box.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.word_wrap = False
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER if centered else PP_ALIGN.LEFT
    run = paragraph.add_run()
    run.text = text
    run.font.name, run.font.size = FONT, Pt(size)
    run.font.color.rgb = RGBColor(0, 0, 0)


def _hits(panel, rect):
    """Count actual line segments crossing a proposed legend rectangle in data space."""
    left, bottom, right, top = rect
    count = 0
    for series in panel["series"]:
        previous = None
        for x, y in zip(panel["x"], series["y"]):
            if y is None or not math.isfinite(y):
                previous = None
                continue
            if previous is not None:
                x0, y0 = previous
                if max(x, x0) >= left and min(x, x0) <= right and max(y, y0) >= bottom and min(y, y0) <= top:
                    if x == x0:
                        count += 1
                    else:
                        aa = max(min(x, x0), left)
                        bb = min(max(x, x0), right)
                        ya = y0 + (aa - x0) / (x - x0) * (y - y0)
                        yb = y0 + (bb - x0) / (x - x0) * (y - y0)
                        count += min(ya, yb) <= top and max(ya, yb) >= bottom
            previous = (x, y)
    return count


def _legend(panel, height):
    width = SAMPLE + GAP + max(_text_width(s["name"], LEGEND_SIZE) for s in panel["series"]) + 5
    width = min(width, 0.88 * PAGE_WIDTH)
    block = ROW * len(panel["series"])
    outside = (0.15 * PAGE_WIDTH, height + 3, width, block + 8)
    position = panel.get("legend_position", "auto")
    if position not in (*POSITIONS, "auto", "outside"):
        raise ValueError(f"Unknown legend position {position!r}.")
    if position == "outside" or width > 0.75 * PAGE_WIDTH or block > 0.65 * height:
        return outside
    x0, x1 = panel["xaxis"]["limits"]
    y0, y1 = panel["yaxis"]["limits"]
    for corner in POSITIONS if position == "auto" else [position]:
        left = 0.15 * PAGE_WIDTH + 8 if corner.endswith("left") else 0.95 * PAGE_WIDTH - 8 - width
        top = 0.05 * height + 5 if corner.startswith("top") else 0.81 * height - 5 - block
        fx = lambda pos: x0 + (pos / PAGE_WIDTH - 0.15) / 0.80 * (x1 - x0)
        fy = lambda pos: y1 - (pos / height - 0.05) / 0.76 * (y1 - y0)
        if position != "auto" or not _hits(panel, (fx(left), fy(top + block), fx(left + width), fy(top))):
            return left, top, width, 0
    return outside


def write_ppt(panels, bases, path):
    """Save up to two panels side by side per slide. Return the new PPTX path."""
    path = Path(path).resolve()
    if path.suffix.lower() != ".pptx" or not panels or len(panels) != len(bases):
        raise ValueError("Supply panels with matching SVG/EMF files and an output .pptx path.")
    if path.exists():
        raise FileExistsError(path)
    bases = [Path(base) for base in bases]
    heights = [PAGE_WIDTH / _aspect(base) for base in bases]
    legends = [_legend(p, h) for p, h in zip(panels, heights)]
    deck = pptx.Presentation()
    gutter, margin = 10, 6
    columns = min(len(panels), 2)
    deck.slide_width = Pt(PAGE_WIDTH * columns + gutter * (columns - 1) + 2 * margin)
    deck.slide_height = Pt(max(h + info[3] for h, info in zip(heights, legends)) + 2 * margin)
    for i, (panel, base, height, legend) in enumerate(zip(panels, bases, heights, legends)):
        if i % 2 == 0:
            slide = deck.slides.add_slide(deck.slide_layouts[6])
        offset = margin + (i % 2) * (PAGE_WIDTH + gutter)
        _put_vector(slide, base, i + 1, offset, margin, PAGE_WIDTH, height)
        _textbox(slide, f"X title {i+1}", panel["xlabel"], offset + 0.55 * PAGE_WIDTH,
                 margin + 0.91 * height, 0.8 * PAGE_WIDTH, TITLE_SIZE)
        tick_width = max((_text_width(f"{t:g}", LEGEND_SIZE) for t in panel["yaxis"].get("ticks", [])),
                         default=20)
        title_x = max(5, min(0.058 * PAGE_WIDTH, 0.15 * PAGE_WIDTH - tick_width - TITLE_SIZE - 6))
        _textbox(slide, f"Y title {i+1}", panel["ylabel"], offset + title_x,
                 margin + 0.43 * height, 0.74 * height, TITLE_SIZE, rotation=270)
        lx, ly, box_width, _ = legend
        for row, series in enumerate(panel["series"]):
            left = offset + lx
            cy = margin + ly + (row + 0.5) * ROW
            line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(left), Pt(cy),
                                              Pt(left + SAMPLE), Pt(cy))
            line.name = f"Legend sample {i+1}.{row+1}"
            line.shadow.inherit = False
            line.line.color.rgb = RGBColor.from_string(series["color"].lstrip("#"))
            line.line.width = Pt(1.1)
            remaining = box_width - SAMPLE - GAP
            _textbox(slide, f"Legend text {i+1}.{row+1}", series["name"],
                     left + SAMPLE + GAP + remaining / 2, cy, remaining, LEGEND_SIZE, centered=False)
    # Build before opening the final path. Exclusive creation protects existing results.
    import shutil
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryFile() as staged:
        deck.save(staged)
        staged.seek(0)
        with path.open("xb") as output:
            try:
                shutil.copyfileobj(staged, output)
            except BaseException:
                output.close()
                path.unlink()
                raise
    return path
