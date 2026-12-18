"""DSC segment discovery and PNG-only plot regression tests."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import matplotlib
matplotlib.use("Agg")
import numpy as np
import pandas as pd
from matplotlib.figure import Figure
from PIL import Image
import gradio as gr
import tab_dsc as dsc


def render(files, selected, exo=dsc.NO_PEAK, endo=dsc.NO_PEAK, enthalpy=None):
    return dsc.run_dsc_tab_plot(
        files, "Shared chart title", "", False, 0, "Melting Phase",
        0, enthalpy, 0, 0, 0, selected, exo, 0, 0, endo, 0, 0,
        -999, -999, 5, 2.5, "Default", "Default", 72
    )


class DSCSegmentTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.sta = self.root / "test.mdsc"
        text = ["//Sample Name :Example", "//Sample Mass :7.500 mg"]
        for seg in (0, 1, 2):
            text.append(f"//Segment {seg}:")
            for i in range(8):
                text.append(f"{i+1} {seg*10+i*0.5} {i+seg*10} {i*0.1}")
        self.sta.write_text("\n".join(text), encoding="utf-8")

    def test_metadata_and_segment_discovery(self):
        df, _, name, mass = dsc.read_dsc_file(self.sta)
        self.assertEqual(name, "Example")
        self.assertEqual(mass, 7.5)
        self.assertEqual(dsc.segment_keys(df), ["0", "1", "2"])
        self.assertEqual(len(dsc.segment_data(df, "0")), 8)
        keys, summary = dsc.discover_dsc_segments([self.sta])
        self.assertEqual(keys, ["0", "1", "2"])
        self.assertIn("Segment 2: 8", summary)

    def test_common_and_unsegmented_excel(self):
        path = self.root / "partial.xlsx"
        pd.DataFrame({"segment": [1, 2], "Temperature": [5, 6],
                      "DSC_mW": [0, 1]}).to_excel(path, index=False)
        self.assertEqual(dsc.discover_dsc_segments([self.sta, path])[0], ["1", "2"])
        path2 = self.root / "plain.xlsx"
        pd.DataFrame({"Temperature": [5, 6], "DSC_mW": [0, 1]}).to_excel(path2, index=False)
        self.assertEqual(dsc.discover_dsc_segments([path2])[0], [dsc.ALL_DATA])
        self.assertEqual(dsc.discover_dsc_segments([self.sta, path2])[0], [])

    def test_none_missing_and_incompatible_peak_rejected(self):
        for selected, exo in [([], dsc.NO_PEAK), (["9"], dsc.NO_PEAK), (["0"], "1")]:
            with self.subTest(selected=selected, exo=exo):
                with self.assertRaises(gr.Error):
                    render([self.sta], selected, exo=exo, enthalpy=100)
        with self.assertRaises(gr.Error):
            render([self.sta], ["2"], endo="2")

    def test_repeated_reversing_temperature_slope(self):
        temp = np.linspace(-20, 30, 501)
        temp = np.repeat(temp, 2)
        temp[20:24] = temp[20:24][::-1]
        values = -10 * np.exp(-((temp - 5) / 3) ** 2)
        with np.errstate(divide="raise", invalid="raise"):
            bounds = dsc.auto_find_integration_bounds(temp, values)
        self.assertLess(bounds[0], 0)
        self.assertGreater(bounds[1], 10)

    def test_auto_bounds_asymmetric_sloped_and_reversed(self):
        x = np.linspace(-30, 50, 1601)
        baseline = 0.02 * x + 0.3
        peak = 10 * np.exp(-((x - 8) / np.where(x < 8, 6, 3)) ** 2)
        for mode, sign in (("endo", -1), ("exo", 1)):
            y = baseline + sign * peak
            lo, hi = dsc.auto_find_integration_bounds(x, y, mode)
            self.assertLess(lo, -2)
            self.assertGreater(hi, 13)
            self.assertLess(hi - lo, 35)
            self.assertEqual((lo, hi), dsc.auto_find_integration_bounds(x[::-1], y[::-1], mode))

    def test_multi_lobe_and_noise(self):
        x = np.linspace(-30, 50, 1601)
        y = -8 * np.exp(-((x - 2) / 3) ** 2) - 10 * np.exp(-((x - 7) / 3) ** 2)
        y += np.random.default_rng(42).normal(0, 0.02, len(x))
        lo, hi = dsc.auto_find_integration_bounds(x, y)
        self.assertLess(lo, -3)
        self.assertGreater(hi, 12)

    def test_flat_and_truncated_peak_rejected(self):
        x = np.linspace(-30, 50, 1601)
        for y in (0.02 * x, 0.02 * x - 10 * np.exp(-((x - 49) / 4) ** 2)):
            with self.assertRaises(ValueError):
                dsc.auto_find_integration_bounds(x, y)

    def test_manual_bounds_and_auto_warning(self):
        x = np.linspace(-20, 30, 501)
        path = self.root / "peak.xlsx"
        pd.DataFrame({"Temperature": x, "DSC_mW": -10 * np.exp(-((x - 5) / 3) ** 2),
                      "Time_min": np.arange(len(x)) / 60}).to_excel(path, index=False)
        with patch.object(gr, "Warning") as warn:
            gallery, outputs = render([path], [dsc.ALL_DATA], endo=dsc.ALL_DATA, enthalpy=345)
            self.assertTrue(any("Cần kiểm tra lại" in call.args[0] for call in warn.call_args_list))
        import shutil
        shutil.rmtree(Path(outputs[0]).parent)
        df, *_ = dsc.read_dsc_file(path)
        _, bounds, automatic = dsc.resolve_dsc_peak(df, 0, 12, "endo", 1)
        self.assertEqual(bounds, (0, 12))
        self.assertFalse(automatic)
        with self.assertRaises(gr.Error):
            dsc.resolve_dsc_peak(df, 10, 2, "endo", 1)

    def test_png_only_independent_curves_and_unique_paths(self):
        captured = []
        original = Figure.savefig

        def save(fig, *args, **kwargs):
            captured.append([line.get_label() for line in fig.axes[0].lines
                             if "Segment" in line.get_label()])
            return original(fig, *args, **kwargs)

        with patch.object(Figure, "savefig", save):
            gallery, outputs = render([self.sta, self.sta], ["0", "2"])
        self.assertEqual(gallery, outputs)
        self.assertEqual(len(set(outputs)), 2)
        self.assertEqual(len(captured), 2)
        for labels in captured:
            self.assertEqual(len(labels), 2)
            self.assertIn("Segment 0", labels[0])
            self.assertIn("Segment 2", labels[1])
        for output in outputs:
            self.assertEqual(Path(output).suffix, ".png")
            with Image.open(output) as im:
                self.assertEqual(im.format, "PNG")
                im.verify()
        import shutil
        shutil.rmtree(Path(outputs[0]).parent)


if __name__ == "__main__":
    unittest.main()
