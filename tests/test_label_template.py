# -*- coding: utf-8 -*-
"""标签尺寸、模板配置、渲染确定性和纸张布局测试。"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))

import label_template as lt                                      # noqa: E402
from label_renderer import (LabelRenderer, ORG_DEFAULT as            # noqa: E402
                            RENDERER_ORG_DEFAULT)
from label_renderer import verify                                 # noqa: E402
from pdf_writer import write_label_pdf                            # noqa: E402

ROW = {
    "row": 2,
    "dept": "信息科（机房）",
    "name": "高清视讯终端",
    "model": "视联动力：Venus-MGO-HDU2",
    "date": "2025-11-19",
    "cz": "310101E00000000000000008",
    "zc": "06-00-0-0-00-0000-0001",
}


class TestTemplateConfig(unittest.TestCase):
    def test_label_and_qr_keep_full_hospital_name(self):
        expected = "上海市黄浦区香山中医医院（黄家路院区）"
        self.assertEqual(lt.ORG_DEFAULT, expected)
        self.assertEqual(RENDERER_ORG_DEFAULT, expected)

        template = lt.default_template("60x40")
        template["qr"].update({"content_mode": "label", "content_fields": []})
        renderer = LabelRenderer(template=template)
        self.assertIn(f"医院：{expected}", renderer.qr_payload(ROW))

        path = os.path.join(ROOT, "label-app", "label-templates.json")
        with open(path, encoding="utf-8") as f:
            config = json.load(f)
        self.assertTrue(all(
            template["header"]["hospital_text"] == expected
            for template in config["templates"]))

    def test_default_has_all_common_sizes(self):
        cfg = lt.default_config()
        self.assertEqual([t["preset"] for t in cfg["templates"]],
                         list(lt.PRESET_ORDER))
        self.assertEqual(len(cfg["templates"]), 5)
        self.assertTrue(next(t for t in cfg["templates"]
                             if t["preset"] == "a4_8")["sheet"]["enabled"])

    def test_save_load_and_schema(self):
        folder = tempfile.mkdtemp(prefix="label_templates_")
        path = os.path.join(folder, "label-templates.json")
        cfg = lt.default_config()
        cfg["templates"][0]["name"] = "信息科专用"
        cfg["templates"][0]["revision"] = 3
        saved = lt.save_config(path, cfg)
        self.assertEqual(saved["templates"][0]["name"], "信息科专用")
        self.assertTrue(os.path.isfile(
            os.path.join(folder, "label-templates.schema.json")))
        loaded, warning = lt.load_config(path)
        self.assertEqual(warning, "")
        self.assertEqual(loaded["templates"][0]["revision"], 3)
        with open(os.path.join(folder, "label-templates.schema.json"),
                  encoding="utf-8") as f:
            schema = json.load(f)
        self.assertIn("templates", schema["properties"])

    def test_binding_prefers_department_then_generic(self):
        cfg = lt.default_config()
        special = lt.duplicate_template(cfg, "70x50-default")
        special["name"] = "信息科 70×50"
        special["bind"] = {"dept": "信息科", "asset_type": ""}
        cfg["templates"].append(lt.normalize_template(special))
        chosen = lt.choose_template(cfg, "70x50", "信息科（机房）", "打印机")
        self.assertEqual(chosen["id"], special["id"])
        fallback = lt.choose_template(cfg, "70x50", "财务科", "打印机")
        self.assertEqual(fallback["preset"], "70x50")
        self.assertEqual(fallback["id"], "70x50-default")

    def test_corrupt_config_falls_back(self):
        folder = tempfile.mkdtemp(prefix="label_templates_bad_")
        path = os.path.join(folder, "label-templates.json")
        with open(path, "w", encoding="utf-8") as f:
            f.write("{broken")
        cfg, warning = lt.load_config(path)
        self.assertTrue(warning)
        self.assertEqual(len(cfg["templates"]), 5)

    def test_printer_advice_by_template_size(self):
        label = lt.printer_advice(lt.default_template("60x40"))
        self.assertIn("热敏/热转印", label["printer_type"])
        self.assertIn("60×40mm", label["minimum_media"])
        a4 = lt.printer_advice(lt.default_template("a4_8"))
        self.assertIn("激光", a4["printer_type"])
        self.assertIn("A4", a4["minimum_media"])
        custom = lt.default_template("60x40")
        custom.update({"preset": "custom", "width_mm": 20, "height_mm": 10})
        tiny = lt.printer_advice(lt.normalize_template(custom, "custom"))
        self.assertIn("20×10mm", tiny["minimum_media"])
        title, body = lt.format_printer_advice(lt.default_template("70x50"))
        self.assertTrue(title)
        self.assertIn("当前标签：70×50mm", body)

    def test_custom_preset_survives_normalization(self):
        template = lt.default_template("60x40")
        template.update({
            "preset": "custom", "width_mm": 60.0, "height_mm": 100.0,
        })
        normalized = lt.normalize_template(template, "custom")
        self.assertEqual(normalized["preset"], "custom")
        self.assertEqual(normalized["width_mm"], 60.0)
        self.assertEqual(normalized["height_mm"], 100.0)

    def test_logo_is_optional_and_normalized(self):
        template = lt.default_template("60x40")
        self.assertFalse(template["logo"]["visible"])
        self.assertEqual(template["logo"]["path"], "")

        template["logo"].update({
            "visible": True,
            "path": r"C:\temp\logo.png",
            "x_mm": 3.0,
            "y_mm": 2.0,
            "width_mm": 12.0,
            "height_mm": 8.0,
        })
        normalized = lt.normalize_template(template)
        self.assertTrue(normalized["logo"]["visible"])
        self.assertEqual(normalized["logo"]["path"], r"C:\temp\logo.png")


class TestTemplateRenderer(unittest.TestCase):
    def test_dpi_and_mm_dimensions(self):
        for key in lt.PRESET_ORDER:
            template = lt.default_template(key)
            renderer = LabelRenderer(template=template)
            expected_w = round(template["width_mm"] / 25.4 * template["dpi"])
            expected_h = round(template["height_mm"] / 25.4 * template["dpi"])
            self.assertEqual((renderer.W, renderer.H),
                             (expected_w, expected_h))

    def test_same_template_is_deterministic_for_preview_and_print(self):
        template = lt.default_template("70x50")
        a = LabelRenderer(template=template, dpi=300).render(ROW)
        b = LabelRenderer(template=template, dpi=300).render(ROW)
        self.assertEqual(a.tobytes(), b.tobytes())
        self.assertEqual(a.size, b.size)

    def test_renderer_reuses_payload_primary_key_and_qr_matrix_cache(self):
        renderer = LabelRenderer(template=lt.default_template("60x40"))

        first_payload = renderer.qr_payload(ROW)
        first_mapping = renderer.primary_key_mapping(ROW)
        renderer.qr_size_mm(first_payload)
        second_payload = renderer.qr_payload(ROW)
        second_mapping = renderer.primary_key_mapping(ROW)

        self.assertEqual(first_payload, second_payload)
        self.assertEqual(first_mapping, second_mapping)
        self.assertEqual(len(renderer._qr_payload_cache), 1)
        self.assertEqual(len(renderer._primary_key_mapping_cache), 1)
        self.assertGreaterEqual(len(renderer._qr_matrix_cache), 1)

    def test_field_style_changes_pixels(self):
        template = lt.default_template("60x40")
        plain = LabelRenderer(template=template).render(ROW)
        styled = lt.normalize_template(template)
        dept = next(f for f in styled["fields"] if f["key"] == "dept")
        dept["font_mm"] = 3.2
        dept["bold"] = True
        changed = LabelRenderer(template=styled).render(ROW)
        self.assertNotEqual(plain.tobytes(), changed.tobytes())

    def test_logo_supports_jpg_jpeg_and_png_formats(self):
        folder = tempfile.mkdtemp(prefix="label_logo_")
        paths = []
        for extension, color in ((".png", "#E53935"),
                                 (".jpg", "#1E88E5"),
                                 (".jpeg", "#43A047")):
            path = os.path.join(folder, "logo" + extension)
            Image.new("RGB", (80, 40), color).save(path)
            paths.append(path)

        base = lt.default_template("60x40")
        base["logo"].update({
            "visible": True, "x_mm": 2.0, "y_mm": 1.0,
            "width_mm": 12.0, "height_mm": 6.0,
        })
        baseline = LabelRenderer(template=lt.default_template("60x40")).render(
            ROW)
        for path in paths:
            base["logo"]["path"] = path
            template = lt.normalize_template(base)
            renderer = LabelRenderer(template=template)
            image = renderer.render(ROW)
            self.assertNotEqual(image.tobytes(), baseline.tobytes())
            self.assertIn("logo", renderer.element_boxes(ROW))

    def test_missing_logo_file_is_reported(self):
        template = lt.default_template("60x40")
        template["logo"].update({
            "visible": True, "path": r"C:\missing\logo.png",
        })
        problems = LabelRenderer(
            template=lt.normalize_template(template)).layout_audit(ROW)
        self.assertIn("Logo图片文件不存在", [item[0] for item in problems])

    def test_logo_is_not_added_to_qr_payload(self):
        folder = tempfile.mkdtemp(prefix="label_logo_qr_")
        path = os.path.join(folder, "hospital-logo.png")
        Image.new("RGB", (20, 20), "red").save(path)
        template = lt.default_template("60x40")
        template["logo"].update({
            "visible": True,
            "path": path,
        })
        renderer = LabelRenderer(template=lt.normalize_template(template))

        payload = renderer.qr_payload(ROW)

        self.assertNotIn("hospital-logo", payload)
        self.assertNotIn(path, payload)

    def test_chinese_primary_key_generates_stable_ascii_mapping(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "dept"
        renderer = LabelRenderer(template=lt.normalize_template(template))

        first = renderer.primary_key_mapping(ROW)
        second = LabelRenderer(
            template=lt.normalize_template(template)).primary_key_mapping(ROW)

        self.assertRegex(first["primary_key"], r"^AK[A-F0-9]{10}$")
        self.assertEqual(first["primary_key"], second["primary_key"])
        self.assertEqual(first["original"], ROW["dept"])
        changed_value = renderer.primary_key_mapping(
            dict(ROW, dept="医务科（黄）"))
        self.assertEqual(
            changed_value["primary_key"], first["primary_key"])
        self.assertEqual(changed_value["original"], "医务科（黄）")
        self.assertIn(f"PRIMARY_KEY:{first['primary_key']}",
                      renderer.qr_payload(ROW))

    def test_ascii_primary_key_uses_excel_value_directly(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "zc"
        renderer = LabelRenderer(template=lt.normalize_template(template))

        mapping = renderer.primary_key_mapping(ROW)

        self.assertEqual(mapping["primary_key"], ROW["zc"])
        self.assertEqual(mapping["original"], ROW["zc"])

    def test_no_primary_key_keeps_qr_payload_unchanged(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = ""
        renderer = LabelRenderer(template=lt.normalize_template(template))

        self.assertNotIn("PRIMARY_KEY:", renderer.qr_payload(ROW))
        audit = renderer.primary_key_audit([ROW])
        self.assertFalse(audit["ok"])
        self.assertIn("未绑定", LabelRenderer.primary_key_audit_message(audit))

    def test_primary_key_audit_rejects_duplicate_chinese_values(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "dept"
        renderer = LabelRenderer(template=lt.normalize_template(template))
        rows = [
            dict(ROW, row=5, cz="C001", dept="信息科"),
            dict(ROW, row=8, cz="C002", dept="信息科"),
        ]

        audit = renderer.primary_key_audit(rows)

        self.assertFalse(audit["ok"])
        self.assertIn("信息科", audit["duplicate_values"])
        self.assertIn("重复原值",
                      LabelRenderer.primary_key_audit_message(audit))

    def test_primary_key_audit_rejects_duplicate_ascii_values(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "zc"
        renderer = LabelRenderer(template=lt.normalize_template(template))
        rows = [
            dict(ROW, row=5, zc="Z-DUP"),
            dict(ROW, row=8, zc="Z-DUP"),
        ]

        audit = renderer.primary_key_audit(rows)

        self.assertFalse(audit["ok"])
        self.assertIn("Z-DUP", audit["duplicate_values"])
        self.assertIn("Z-DUP", audit["generated_duplicates"])

    def test_primary_key_audit_rejects_empty_values(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "name"
        renderer = LabelRenderer(template=lt.normalize_template(template))

        audit = renderer.primary_key_audit([dict(ROW, row=9, name="")])

        self.assertFalse(audit["ok"])
        self.assertEqual(audit["missing_rows"], [9])

    def test_free_layout_moves_label_and_value_independently(self):
        template = lt.default_template("100x60")
        template["free_layout"] = True
        dept = next(f for f in template["fields"] if f["key"] == "dept")
        dept["label_box"].update({"x_mm": 4, "y_mm": 8,
                                  "font_mm": 1.8, "color": "#C00000"})
        dept["value_box"].update({"x_mm": 22, "y_mm": 18,
                                  "font_mm": 3.0, "font_family": "宋体",
                                  "color": "#0055AA", "bold": True,
                                  "max_lines": 2})
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        image = renderer.render(ROW)
        boxes = renderer.component_boxes(ROW)
        self.assertIn("label:dept", boxes)
        self.assertIn("value:dept", boxes)
        self.assertNotEqual(boxes["label:dept"][:2],
                            boxes["value:dept"][:2])
        colors = image.getcolors(maxcolors=image.width * image.height)
        self.assertTrue(any(r > 80 and r > g + 20 for _, (r, g, b) in colors))
        self.assertTrue(any(b > 80 and b > r + 20 for _, (r, g, b) in colors))

    def test_imported_column_can_display_on_label_and_follow_qr(self):
        template = lt.default_template("80x50")
        template["qr"].update({"content_mode": "label", "content_fields": []})
        template["fields"].append({
            "key": "raw:供应商", "label": "供应商", "source": "供应商",
            "raw_key": "供应商", "kind": "raw", "visible": True,
            "font_mm": 2.0, "bold": False, "max_lines": 1, "indent_mm": 0,
        })
        template = lt.normalize_template(template)
        row = dict(ROW, raw={"供应商": "甲供应商"})
        renderer = LabelRenderer(template=template)
        payload = renderer.qr_payload(row)
        self.assertIn("供应商：甲供应商", payload)
        result = verify(renderer.render(row), payload)
        if result.get("skipped"):
            self.skipTest("zxing-cpp 不可用")
        self.assertTrue(result["ok"])
        self.assertEqual(result["required_fields"], 8)

    def test_manual_field_content_only_replaces_label_display(self):
        template = lt.default_template("80x50")
        template["qr"].update({"content_mode": "label", "content_fields": []})
        model = next(f for f in template["fields"] if f["key"] == "model")
        model["content_mode"] = "manual"
        model["content_text"] = "人工填写型号\n第二行型号"
        model["value_box"]["line_height_mm"] = 5.0
        template = lt.normalize_template(template)

        normalized_model = next(
            f for f in template["fields"] if f["key"] == "model")
        self.assertEqual(normalized_model["content_mode"], "manual")
        self.assertEqual(normalized_model["content_text"],
                         "人工填写型号\n第二行型号")
        self.assertEqual(normalized_model["value_box"]["line_height_mm"], 5.0)

        renderer = LabelRenderer(template=template)
        self.assertEqual(
            renderer._field_value(ROW, normalized_model),
            "人工填写型号\n第二行型号")
        self.assertEqual(
            renderer.source_field_value(ROW, normalized_model), ROW["model"])
        payload = renderer.qr_payload(ROW)
        self.assertIn(f"型号：{ROW['model']}", payload)
        self.assertNotIn("人工填写型号", payload)

    def test_custom_qr_selection_still_uses_excel_source_value(self):
        template = lt.default_template("80x50")
        template["qr"]["content_mode"] = "custom"
        template["qr"]["content_fields"] = ["model", "cz"]
        model = next(f for f in template["fields"] if f["key"] == "model")
        model["content_mode"] = "manual"
        model["content_text"] = "标签上的人工型号"
        template = lt.normalize_template(template)

        payload = LabelRenderer(template=template).qr_payload(ROW)

        self.assertIn(f"型号：{ROW['model']}", payload)
        self.assertIn(f"财政编号：{ROW['cz']}", payload)
        self.assertNotIn("标签上的人工型号", payload)

    def test_manual_content_also_overrides_code_field(self):
        template = lt.default_template("80x50")
        cz = next(f for f in template["fields"] if f["key"] == "cz")
        cz["content_mode"] = "manual"
        cz["content_text"] = "人工财政编号"
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        parts, _bottom, _problems = renderer._code_layout(ROW, 20.0, 18.0)
        values = [p["text"] for p in parts
                  if p.get("key") == "cz" and p.get("role") == "value"]
        self.assertTrue(values)
        self.assertIn("人工财政编号", "".join(values))

    def test_manual_newline_and_custom_line_spacing_are_used(self):
        template = lt.default_template("100x60")
        template["free_layout"] = True
        for field in template["fields"]:
            field["visible"] = field["key"] == "model"
        model = next(f for f in template["fields"] if f["key"] == "model")
        model["content_mode"] = "manual"
        model["content_text"] = "第一行型号\n第二行型号"
        model["label_box"].update({"x_mm": 4.0, "y_mm": 12.0})
        model["value_box"].update({
            "x_mm": 20.0, "y_mm": 12.0, "width_mm": 60.0,
            "font_mm": 2.2, "max_lines": 3, "line_height_mm": 6.0,
        })
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        model = next(f for f in template["fields"] if f["key"] == "model")

        parts = renderer._free_layout_parts(ROW)
        values = [part for part in parts
                  if part["key"] == "model" and part["role"] == "value"]

        self.assertEqual([part["text"] for part in values],
                         ["第一行型号", "第二行型号"])
        self.assertAlmostEqual(values[1]["y_mm"] - values[0]["y_mm"], 6.0)
        self.assertEqual(
            renderer._field_line_height(2.2, model["value_box"]), 6.0)

    def test_qr_custom_fields_can_add_and_remove_defaults(self):
        template = lt.default_template("80x50")
        template["qr"]["content_mode"] = "custom"
        template["qr"]["content_fields"] = [
            "hospital", "cz", "raw:供应商"]
        template["fields"].append({
            "key": "raw:供应商", "label": "供应商", "source": "供应商",
            "raw_key": "供应商", "kind": "raw", "visible": False,
            "font_mm": 2.0, "bold": False, "max_lines": 1, "indent_mm": 0,
        })
        template = lt.normalize_template(template)
        row = dict(ROW, raw={"供应商": "甲供应商"})
        payload = LabelRenderer(template=template).qr_payload(row)
        self.assertIn("医院：", payload)
        self.assertIn("财政编号：", payload)
        self.assertIn("供应商：甲供应商", payload)
        self.assertNotIn("科室：", payload)

    def test_qr_supports_free_position(self):
        template = lt.default_template("100x60")
        template["qr"]["position"] = "custom"
        template["qr"]["x_mm"] = 75.0
        template["qr"]["y_mm"] = 35.0
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        box = renderer.element_boxes(ROW)["qr"]
        self.assertEqual(box[0], round(renderer.mm(75.0)))
        self.assertEqual(box[1], round(renderer.mm(35.0)))
        result = verify(renderer.render(ROW), renderer.qr_payload(ROW))
        if result.get("skipped"):
            self.skipTest("zxing-cpp 不可用")
        self.assertTrue(result["ok"])

    def test_default_qr_stays_in_bottom_right_safe_area(self):
        template = lt.default_template("60x40")
        renderer = LabelRenderer(template=template)
        protected = renderer.element_boxes(ROW)["qr_protected"]
        safe_right = round(renderer.mm(renderer.width_mm - renderer.margin))
        safe_bottom = round(renderer.mm(renderer.height_mm - renderer.margin))
        self.assertLessEqual(abs(protected[2] - safe_right), 1)
        self.assertLessEqual(abs(protected[3] - safe_bottom), 1)
        self.assertGreater(protected[0], renderer.W / 2)
        self.assertGreater((protected[1] + protected[3]) / 2,
                           renderer.H / 2)

    def test_large_qr_is_allowed_when_it_stays_in_safe_label_area(self):
        template = lt.default_template("60x40")
        template["qr"].update({
            "size_mode": "fixed", "size_mm": 21.6, "min_mm": 21.6,
            "position": "bottom_right", "protect_mm": 1.0,
        })
        template = lt.normalize_template(template)

        problems = LabelRenderer(template=template).layout_audit(ROW)
        labels = [item[0] for item in problems]

        self.assertNotIn("二维码超过可用区域", labels)
        self.assertNotIn("二维码保护框超出安全打印区", labels)

    def test_qr_reports_text_overlap_without_size_ratio_rule(self):
        template = lt.default_template("100x60")
        template["free_layout"] = True
        template["qr"].update({
            "position": "custom", "x_mm": 55.0, "y_mm": 20.0,
            "size_mode": "fixed", "size_mm": 24.0, "min_mm": 24.0,
            "protect_mm": 1.0,
        })
        dept = next(f for f in template["fields"] if f["key"] == "dept")
        dept["label_box"].update({"x_mm": 55.0, "y_mm": 20.0})
        template = lt.normalize_template(template)

        problems = LabelRenderer(template=template).layout_audit(ROW)
        labels = [item[0] for item in problems]

        self.assertNotIn("二维码超过可用区域", labels)
        self.assertIn("二维码被文字遮挡", labels)

    def test_qr_protection_clears_underlying_color(self):
        template = lt.default_template("100x60")
        template["qr"].update({
            "position": "custom", "x_mm": 30.0, "y_mm": 20.0,
            "protect_mm": 2.0,
        })
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        canvas = Image.new("RGB", (renderer.W, renderer.H), "#C00000")
        renderer.qr_draw(ImageDraw.Draw(canvas), renderer.qr_payload(ROW))
        protected = renderer.element_boxes(ROW)["qr_protected"]
        # 保护区左上角位于二维码模块之外，必须被清成白色。
        self.assertEqual(canvas.getpixel(
            (protected[0] + 2, protected[1] + 2)), (255, 255, 255))

    def test_text_wraps_before_qr_protected_area(self):
        template = lt.default_template("60x40")
        template["free_layout"] = True
        template["qr"].update({
            "position": "custom", "x_mm": 30.0, "y_mm": 5.0,
            "protect_mm": 1.0,
        })
        for field in template["fields"]:
            if field["key"] != "dept":
                field["visible"] = False
        dept = next(f for f in template["fields"] if f["key"] == "dept")
        dept.update({"visible": True, "label": "科室"})
        dept["label_box"].update({"x_mm": 2.0, "y_mm": 8.0})
        dept["value_box"].update({
            "x_mm": 10.0, "y_mm": 8.0, "width_mm": 48.0,
            "font_mm": 2.2, "max_lines": 5,
        })
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        row = dict(ROW, dept="信息科这是一个很长很长的科室名称需要自动换行避开二维码")
        parts = renderer._free_layout_parts(row)
        values = [p for p in parts if p["key"] == "dept"
                  and p["role"] == "value"]
        self.assertGreaterEqual(len(values), 3)
        qr_left = renderer.qr_protected_box_mm(row)[0]
        overlapping = [p for p in values
                       if p["y_mm"] < renderer.qr_protected_box_mm(row)[3]]
        self.assertTrue(overlapping)
        for part in overlapping:
            self.assertLessEqual(
                part["x_mm"] + renderer.wmm(
                    part["text"], part["size"], part.get("family")),
                qr_left + 0.6)

    def test_safe_margin_audit_reports_text_and_qr_overflow(self):
        template = lt.default_template("60x40")
        template["free_layout"] = True
        dept = next(f for f in template["fields"] if f["key"] == "dept")
        dept["label_box"].update({"x_mm": 0.5, "y_mm": 0.5})
        dept["value_box"].update({
            "x_mm": 30.0, "y_mm": 38.0, "width_mm": 30.0,
            "max_lines": 2,
        })
        template["qr"].update({
            "position": "custom", "x_mm": 55.0, "y_mm": 35.0,
            "protect_mm": 2.0,
        })
        template = lt.normalize_template(template)
        problems = LabelRenderer(template=template).audit(ROW)
        labels = [item[0] for item in problems]
        self.assertTrue(any("安全打印区" in label for label in labels), labels)
        self.assertIn("二维码保护框超出安全打印区", labels)

    def test_element_boxes_cover_all_adjustable_regions(self):
        renderer = LabelRenderer(template=lt.default_template("60x40"))
        boxes = renderer.element_boxes(ROW)
        for key in ("label", "header", "hospital", "asset_tag", "dept",
                    "name", "model", "date", "cz", "zc", "code", "qr"):
            self.assertIn(key, boxes)
            x1, y1, x2, y2 = boxes[key]
            self.assertTrue(0 <= x1 < x2 <= renderer.W)
            self.assertTrue(0 <= y1 < y2 <= renderer.H)

    def test_element_boxes_follow_a4_first_cell(self):
        renderer = LabelRenderer(template=lt.default_template("a4_8"))
        label = renderer.element_boxes(ROW)
        sheet = renderer.element_boxes(ROW, include_sheet=True)
        self.assertIn("page", sheet)
        self.assertEqual(sheet["page"],
                         (0, 0, renderer.sheet_geometry()["page_w"],
                          renderer.sheet_geometry()["page_h"]))
        self.assertGreater(sheet["qr"][0], label["qr"][0])
        self.assertGreater(sheet["qr"][1], label["qr"][1])

    def test_a4_sheet_is_physical_page_size(self):
        template = lt.default_template("a4_8")
        renderer = LabelRenderer(template=template)
        page = renderer.render_sheet([ROW, dict(ROW, zc="Z-2")])
        self.assertEqual(page.size,
                         (round(210 / 25.4 * 300),
                          round(297 / 25.4 * 300)))

    def test_custom_size_pdf_uses_template_dpi(self):
        template = lt.default_template("70x50")
        template["dpi"] = 203
        renderer = LabelRenderer(template=template)
        out = os.path.join(tempfile.mkdtemp(prefix="label_size_pdf_"),
                           "custom.pdf")
        pages = write_label_pdf([renderer.render(ROW)], out,
                                dpi=renderer.dpi)
        self.assertEqual(pages, 1)
        with open(out, "rb") as f:
            data = f.read()
        expected_w = renderer.W / renderer.dpi * 72
        expected_h = renderer.H / renderer.dpi * 72
        self.assertIn(f"/MediaBox [0 0 {expected_w:.4f} {expected_h:.4f}]"
                      .encode("ascii"), data)


class QrPrintDensityTest(unittest.TestCase):
    def test_default_qr_is_compact_and_uses_at_least_three_dots_203dpi(self):
        template = lt.default_template("60x40")
        renderer = LabelRenderer(dpi=203, template=template)
        payload = renderer.qr_payload(ROW)
        self.assertIn(f"财政编号：{ROW['cz']}", payload)
        self.assertIn(f"资产编号：{ROW['zc']}", payload)
        self.assertNotIn("医院：", payload)

        size, modules = renderer.qr_size_mm(payload)
        box_px = round(renderer.mm(size))
        self.assertGreaterEqual(box_px // modules, 3)

    def test_203dpi_rendered_qr_passes_thermal_blur_verify(self):
        renderer = LabelRenderer(dpi=203, template=lt.default_template("60x40"))
        result = verify(renderer.render(ROW), renderer.qr_payload(ROW))
        if result.get("skipped"):
            self.skipTest("zxing-cpp 不可用")
        self.assertTrue(result["ok"])

    def test_too_dense_payload_needs_more_than_min_size(self):
        template = lt.default_template("60x40")
        template["qr"].update({"content_mode": "label", "content_fields": []})
        renderer = LabelRenderer(dpi=203, template=template)
        size, modules = renderer.qr_size_mm(renderer.qr_payload(ROW))
        self.assertGreater(size, 17.2)
        self.assertGreaterEqual(round(renderer.mm(size)) // modules, 3)


if __name__ == "__main__":
    unittest.main()
