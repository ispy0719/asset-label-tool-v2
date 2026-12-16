# -*- coding: utf-8 -*-
"""打印机 dpi 自动识别与按分辨率换算二维码模块密度。"""
from __future__ import annotations

import os
import struct
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import label_template as lt                                      # noqa: E402
from label_renderer import LabelRenderer                         # noqa: E402
import zpl_printer                                                # noqa: E402

ROW = {
    "row": 5, "cz": "310101E78803438219000005",
    "zc": "06-71-1-1-04-0306-0390", "dept": "信息科（黄）",
    "name": "应用服务器", "model": "HP HPE 580G9",
    "date": "2025-11-19", "raw": {},
}


def make_devmode(yres: int) -> bytes:
    return b"\x00" * 96 + struct.pack("<H", yres) + b"\x00" * 8


class ParseDpiTextTest(unittest.TestCase):
    def test_driver_model_and_name_patterns(self):
        self.assertEqual(zpl_printer.parse_dpi_text("DL_DESK_ZPL_203DPI"), 203)
        self.assertEqual(
            zpl_printer.parse_dpi_text("ZDesigner ZT411-300dpi ZPL"), 300)
        self.assertEqual(zpl_printer.parse_dpi_text("300 DPI"), 300)
        self.assertEqual(zpl_printer.parse_dpi_text("600dpi"), 600)

    def test_text_without_dpi_marker_returns_none(self):
        self.assertIsNone(zpl_printer.parse_dpi_text("DASCOM DL-210Z"))
        self.assertIsNone(zpl_printer.parse_dpi_text(""))
        self.assertIsNone(zpl_printer.parse_dpi_text(None))


class ResolveDpiTest(unittest.TestCase):
    def test_driver_model_has_priority(self):
        info = zpl_printer.resolve_dpi_from_values(
            {"Printer Driver": "DASCOM DL-210Z"},
            {"Model": "DL_DESK_ZPL_203DPI"},
            make_devmode(300))
        self.assertEqual(info["dpi"], 203)
        self.assertEqual(info["source"], "驱动型号")

    def test_driver_name_used_when_model_missing(self):
        info = zpl_printer.resolve_dpi_from_values(
            {"Printer Driver": "ZDesigner ZD420-300dpi ZPL"}, {}, b"")
        self.assertEqual(info["dpi"], 300)
        self.assertEqual(info["evidence"], "ZDesigner ZD420-300dpi ZPL")

    def test_devmode_yresolution_fallback(self):
        info = zpl_printer.resolve_dpi_from_values(
            {"Printer Driver": "Generic Label Printer"}, {}, make_devmode(300))
        self.assertEqual(info["dpi"], 300)
        self.assertEqual(info["source"], "默认打印设置")

    def test_falls_back_to_default_when_nothing_found(self):
        info = zpl_printer.resolve_dpi_from_values(
            {}, {}, b"", default=203)
        self.assertEqual(info["dpi"], 203)
        self.assertEqual(info["source"], "默认值")

    def test_unknown_printer_does_not_raise(self):
        info = zpl_printer.printer_dpi_info("__不存在的打印机__")
        self.assertEqual(info["dpi"], 203)
        self.assertEqual(zpl_printer.detect_printer_dpi(
            "__不存在的打印机__", default=300), 300)


class QrModuleDensityTest(unittest.TestCase):
    def test_min_module_width_scales_with_dpi(self):
        template = lt.default_template("60x40")
        expected_min_dots = {203: 3, 300: 4, 600: 8}
        for dpi, min_dots in expected_min_dots.items():
            renderer = LabelRenderer(dpi=dpi, template=template)
            payload = renderer.qr_payload(ROW)
            size, n = renderer.qr_size_mm(payload)
            box = round(size / 25.4 * dpi)
            dots = box // n
            self.assertGreaterEqual(dots, min_dots, f"{dpi}dpi 模块点数不足")
            self.assertGreaterEqual(dots / dpi * 25.4, 0.33,
                                    f"{dpi}dpi 模块落纸宽度不足")

    def test_203dpi_keeps_existing_three_dot_modules(self):
        renderer = LabelRenderer(dpi=203, template=lt.default_template("60x40"))
        payload = renderer.qr_payload(ROW)
        size, n = renderer.qr_size_mm(payload)
        box = round(size / 25.4 * 203)
        self.assertEqual(box // n, 3)


class PrintLabelsAutoDpiTest(unittest.TestCase):
    def test_print_labels_without_dpi_detects_printer_resolution(self):
        template = lt.default_template("60x40")
        source = LabelRenderer(template=template, dpi=300)
        sizes = []

        def fake_zpl(img, *_args, **_kwargs):
            sizes.append(img.size)
            return b"x"

        with mock.patch.object(zpl_printer, "detect_printer_dpi",
                               return_value=300) as detect, \
                mock.patch.object(zpl_printer, "send_raw", return_value=1), \
                mock.patch.object(zpl_printer, "to_zpl", side_effect=fake_zpl):
            zpl_printer.print_labels(
                [ROW], printer="fake-300dpi", guard=False, gap_s=0,
                renderer=source)
        detect.assert_called_with("fake-300dpi")
        # 300dpi 下 60×40mm = 709×472 点，且原渲染器不被修改
        self.assertEqual(sizes, [(709, 472)])
        self.assertEqual(source.dpi, 300)


if __name__ == "__main__":
    unittest.main()
