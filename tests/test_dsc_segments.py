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
        temp = np.array([0, 1, 2, 1, 2, 3, 3, 4, 5, 4, 5, 6,
                         7, 8, 8, 9, 8, 9, 10, 11, 12], dtype=float)
        values = -(temp - 5) ** 2
        with np.errstate(divide="raise", invalid="raise"):
            bounds = dsc.auto_find_integration_bounds(temp, values)
        self.assertTrue(np.isfinite(bounds).all())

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
