"""Export complete slides as standalone Windows enhanced metafiles."""

import argparse
import shutil
import struct
import tempfile
from pathlib import Path


def check_emf(path):
    data = path.read_bytes()
    if (len(data) < 88 or struct.unpack_from("<I", data)[0] != 1 or data[40:44] != b" EMF" or
            struct.unpack_from("<I", data, 48)[0] != len(data)):
        raise ValueError(f"Invalid EMF header: {path}")
    offset = 0
    records = set()
    while offset < len(data):
        if len(data) - offset < 8:
            raise ValueError(f"Truncated EMF record in {path}")
        kind, size = struct.unpack_from("<II", data, offset)
        if size < 8 or size % 4 or offset + size > len(data):
            raise ValueError(f"Invalid EMF record in {path}")
        # PDF-like backgrounds may use a source-free BITBLT for a solid fill.
        # A data-bearing bitmap transfer instead makes the plotted page raster
        # even though legend samples and titles may still be vector records.
        if kind in (76, 77, 114, 116):  # BITBLT, STRETCHBLT, ALPHABLEND, TRANSPARENTBLT
            if size < 100 or struct.unpack_from("<I", data, offset + 96)[0]:
                raise ValueError(f"Bitmap transfer in vector EMF: {path}")
        elif kind in (78, 79, 80, 81):  # MASKBLT, PLGBLT, SETDIBITSTODEVICE, STRETCHDIBITS
            raise ValueError(f"Raster image in vector EMF: {path}")
        records.add(kind)
        offset += size
    # A slide-size bitmap inside an EMF wrapper is insufficient for line plots.
    if kind != 14 or not records.intersection({2, 3, 4, 5, 6, 54, 85, 86, 87, 88, 89}):
        raise ValueError(f"Missing EMF vector geometry: {path}")


def export_emf(presentation, destination):
    from win32com.client import DispatchEx

    presentation = Path(presentation).resolve(strict=True)
    destination = Path(destination).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="slide-emf-", dir=destination) as scratch:
        app = DispatchEx("PowerPoint.Application")
        # An untitled, read-only copy keeps an already open user's deck independent.
        deck = app.Presentations.Open(str(presentation), -1, -1, 0)
        try:
            count = deck.Slides.Count
            names = ["figure.emf"] if count == 1 else [f"figure-{i}.emf" for i in range(1, count + 1)]
            for i, name in enumerate(names, 1):
                if (destination / name).exists():
                    raise FileExistsError(destination / name)
                staged = Path(scratch) / name
                deck.Slides.Item(i).Export(str(staged), "EMF")
                check_emf(staged)
        finally:
            deck.Close()
        published = []
        try:
            for name in names:
                target = destination / name
                with (Path(scratch) / name).open("rb") as source, target.open("xb") as output:
                    published.append(target)
                    shutil.copyfileobj(source, output)
        except BaseException:
            for path in published:
                path.unlink()
            raise
    return published


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("presentation", type=Path)
    parser.add_argument("destination", type=Path)
    args = parser.parse_args()
    for file in export_emf(args.presentation, args.destination):
        print(file)
