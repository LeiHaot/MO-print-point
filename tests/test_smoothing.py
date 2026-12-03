"""V2 choice handling and data-dependent window checks, without desktop Office."""

import json
import math
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "mo-print-point" / "scripts"))

from plot_spectra import render, resolve_backend, SoftwareChoiceRequired, terminal_choice
from smoothing import MENU, SmoothingChoiceRequired, resolve_smoothing


class TestSmoothing(unittest.TestCase):
    def setUp(self):
        self.panels = [{"series": [{"name": "A", "y": list(range(25))}]}]

    def resolve(self, **choice):
        return resolve_smoothing({"smoothing": choice}, self.panels)

    def test_missing_software_precedes_smoothing_or_file_access(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            recipe = folder / "config.json"
            recipe.write_text(json.dumps({"smoothing": {"mode": "7"}}), encoding="utf8")
            with self.assertRaises(SoftwareChoiceRequired) as missing:
                render(recipe, folder / "new")
            self.assertEqual(str(missing.exception).splitlines()[-2:], ["1. MATLAB", "2. Origin"])
            self.assertFalse((folder / "new").exists())

    def test_software_choice_is_independent_of_smoothing(self):
        cfg = {"smoothing": {"mode": "custom", "window": 15}}
        with patch("builtins.input", side_effect=["1"]), redirect_stdout(StringIO()):
            self.assertEqual(resolve_backend(cfg, interactive=True), "matlab")
            terminal_choice(cfg)
        with patch("builtins.input", side_effect=AssertionError("unexpected prompt")):
            for name in ("MATLAB", "Origin"):
                self.assertEqual(resolve_backend({"backend": name}, interactive=True), name.lower())
        with self.assertRaises(ValueError):
            resolve_backend({"backend": "unknown"})

    def test_unanswered_render_does_not_create_files(self):
        example = ROOT / "示例"
        cfg = json.loads((example / "绘图配置.json").read_text(encoding="utf8"))
        cfg.pop("smoothing", None)
        cfg["panels"][0]["file"] = str(example / cfg["panels"][0]["file"])
        expected = ["1. 不平滑", "2. 平滑（Codex 决定）", "3. 平滑自定义",
                    "4. 平滑 5 点", "5. 平滑 7 点"]
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            config = folder / "config.json"
            config.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf8")
            with self.assertRaises(SmoothingChoiceRequired) as caught:
                render(config, folder / "unpublished")
            self.assertEqual(str(caught.exception).splitlines()[-5:], expected)
            self.assertEqual(sorted(folder.iterdir()), [config])

    def test_terminal_gets_custom_window_and_respects_an_explicit_choice(self):
        cfg = {}
        with patch("builtins.input", side_effect=["3", "15"]), redirect_stdout(StringIO()) as prompt:
            terminal_choice(cfg)
        self.assertIn(MENU, prompt.getvalue())
        self.assertEqual(resolve_smoothing(cfg, self.panels)["window"], 15)
        with patch("builtins.input", side_effect=AssertionError("unexpected prompt")):
            terminal_choice(cfg)
            terminal_choice({"smoothing": {"mode": "auto"}})

    def test_none_and_non_spectral_paths(self):
        self.assertIsNone(self.resolve(mode="none")["window"])
        self.assertIsNone(resolve_smoothing({"kind": "line"}, self.panels)["window"])
        self.assertEqual(resolve_smoothing({"kind": "line", "smoothing": {"mode": "7"}},
                                           self.panels)["window"], 7)

    def test_preset_and_custom_method(self):
        for mode, window in (("5", 5), ("7", 7), ("custom", 11), ("custom", 21)):
            with self.subTest(mode=mode, window=window):
                result = self.resolve(mode=mode, **({"window": window} if mode == "custom" else {}))
                self.assertEqual((result["method"], result["order"], result["boundary"], result["window"]),
                                 ("Savitzky-Golay", 2, "reflect", window))
        with self.assertRaisesRegex(SmoothingChoiceRequired, "11、15 或 21"):
            self.resolve(mode="custom")

    def test_invalid_or_conflicting_choices(self):
        for window in (True, 2, 3, 6, "7", 11.5):
            with self.subTest(window=window), self.assertRaises(ValueError):
                self.resolve(mode="custom", window=window)
        for mode, window in (("none", 7), ("7", 5)):
            with self.assertRaises(ValueError):
                self.resolve(mode=mode, window=window)

    def test_each_finite_run_must_fit_even_if_series_is_long(self):
        self.panels[0]["series"][0]["y"] = [None] + [0] * 21 + [None] + [3] * 5
        self.assertEqual(self.resolve(mode="5")["window"], 5)
        with self.assertRaisesRegex(ValueError, r"A.*5 个连续有效值.*7 点"):
            self.resolve(mode="7")

    def test_codex_selection_with_supplied_rationale_is_preserved(self):
        reason = "窄峰约 40 个采样点，本图关注峰位，采用 7 点。"
        result = self.resolve(mode="auto", window=7, reason=reason)
        self.assertEqual((result["window"], result["reason"]), (7, reason))
        for fields in ({"window": 7}, {"reason": reason}):
            with self.assertRaises(ValueError):
                self.resolve(mode="auto", **fields)

    def test_automatic_choice_considers_purpose_and_data(self):
        self.assertEqual(self.resolve(mode="auto")["window"], 5)
        # A broad line with alternating sample noise tolerates a wider
        # overview filter than a panel used to compare extremum heights.
        samples = [math.sin(i / 40) + .055 * (-1)**i for i in range(221)]
        self.panels[0]["series"][0]["y"] = samples
        peaks = self.resolve(mode="auto", purpose="peaks")
        overview = self.resolve(mode="auto", purpose="overview")
        self.assertLess(peaks["window"], overview["window"])
        self.assertIn("峰位和峰高", peaks["reason"])
        self.assertIn("整体谱形", overview["reason"])


if __name__ == "__main__":
    unittest.main()
