"""Keep raster fallback slides with vector legend strokes out of EMF deliveries."""

import struct
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "mo-print-point" / "scripts"))
from emf_export import check_emf


class TestEmf(unittest.TestCase):
    def test_vector_legend_cannot_mask_raster_plot(self):
        header = bytearray(88)
        struct.pack_into("<II", header, 0, 1, len(header))
        header[40:44] = b" EMF"
        line = struct.pack("<IIii", 54, 16, 12, 12)
        bitmap = bytearray(124)
        struct.pack_into("<II", bitmap, 0, 81, len(bitmap))
        struct.pack_into("<4I", bitmap, 48, 80, 40, 120, 4)
        eof = struct.pack("<5I", 14, 20, 0, 0, 20)
        struct.pack_into("<II", header, 48, len(header + line + bitmap + eof), 4)
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "raster-with-legend.emf"
            path.write_bytes(header + line + bitmap + eof)
            with self.assertRaisesRegex(ValueError, "Raster image"):
                check_emf(path)
