# -*- coding: utf-8 -*-
"""主界面帮助入口、机构身份和快捷键说明测试。"""
from __future__ import annotations

import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import app  # noqa: E402


class TestHelpDialog(unittest.TestCase):
    def test_identity_contains_hospital_department_and_version(self):
        self.assertEqual(app.APP_HOSPITAL, "上海市黄浦区香山中医医院")
        self.assertEqual(app.APP_DEPARTMENT, "信息科")
        self.assertEqual(app.APP_VERSION, "1.0.6")
        self.assertIn(app.APP_HOSPITAL, app.APP_IDENTITY)
        self.assertIn(app.APP_DEPARTMENT, app.APP_IDENTITY)
        self.assertIn(f"v{app.APP_VERSION}", app.APP_IDENTITY)

    def test_help_lists_all_custom_shortcut_families(self):
        required = (
            "F1", "Esc", "Tab", "Enter", "Ctrl+A", "Ctrl+C",
            "Ctrl+Z", "Ctrl+Y", "Ctrl+单击", "Shift+单击",
            "Ctrl+方向键", "Ctrl+鼠标滚轮", "小键盘 Enter",
            "空格", "方向键",
        )
        for text in required:
            with self.subTest(text=text):
                self.assertIn(text, app.SHORTCUT_HELP)


class TestManualHelp(unittest.TestCase):
    def test_manual_html_and_pdf_are_available(self):
        self.assertTrue(os.path.isfile(app.MANUAL_HTML_PATH))
        self.assertTrue(os.path.isfile(app.MANUAL_PDF_PATH))

    def test_manual_text_contains_current_user_guide(self):
        text = app.load_manual_text()
        self.assertIn("新版概览与阅读路线", text)
        self.assertIn("Excel 导入与表头校验", text)
        self.assertIn("二维码内容与主键", text)
        self.assertIn("打印流程与审核门禁", text)
        self.assertNotIn("@font-face", text)

    def test_manual_files_match_versioned_names(self):
        self.assertTrue(app.MANUAL_HTML_PATH.endswith(app.MANUAL_HTML_NAME))
        self.assertTrue(app.MANUAL_PDF_PATH.endswith(app.MANUAL_PDF_NAME))

    def test_packaging_includes_both_manual_files(self):
        for name in ("label_app.spec", "label_app_onefile.spec"):
            with open(os.path.join(ROOT, "packaging", name),
                      encoding="utf-8") as file:
                spec = file.read()
            with self.subTest(spec=name):
                self.assertIn(app.MANUAL_HTML_NAME, spec)
                self.assertIn(app.MANUAL_PDF_NAME, spec)
        with open(os.path.join(ROOT, "packaging", "setup.iss"),
                  encoding="utf-8") as file:
            setup = file.read()
        self.assertIn(app.MANUAL_HTML_NAME, setup)
        self.assertIn(app.MANUAL_PDF_NAME, setup)
        self.assertNotIn("DestName: \"使用说明.md\"", setup)


if __name__ == "__main__":
    unittest.main()
