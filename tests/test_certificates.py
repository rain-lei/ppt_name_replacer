"""Run with: python -m unittest discover -s tests -v"""
import io
import os
from pathlib import Path
import random
import subprocess
import sys
import tempfile
import types
import unittest
from unittest.mock import Mock, patch
import zipfile

from openpyxl import Workbook
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

import app as web
from src import optimized_ppt_certificates as core


class Fixtures(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def excel(self, rows=None):
        path = self.root / "names.xlsx"
        wb = Workbook()
        for row in rows if rows is not None else [["姓名"], ["张三"], ["李四"]]:
            wb.active.append(row)
        wb.save(path)
        wb.close()
        return path

    def template(self, parts=None):
        path = self.root / "template.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        p = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2)).text_frame.paragraphs[0]
        for index, text in enumerate(parts if parts is not None else ["祝贺 ", "<<na", "me>>", " 获奖！"]):
            run = p.add_run()
            run.text = text
            run.font.name = "Arial"
            run.font.size = Pt(18 + index)
            run.font.bold = index == 1
            run.font.color.rgb = RGBColor(20, 80 + index, 90)
        prs.save(path)
        return path

    def generate(self, names, template=None):
        return core.replace_names_in_ppt(template or self.template(), names, output_dir=self.root / "out")


class ExcelTests(Fixtures):
    def test_trim_blank_long_and_duplicate_names(self):
        path = self.excel([["姓名"], [" 张三 "], [None], ["   "], ["Alexandra Montgomery"], ["张三"], [0]])
        self.assertEqual(core.get_names_from_excel(path), ["张三", "Alexandra Montgomery", "张三", "0"])

    def test_column_and_no_header(self):
        path = self.excel([[1, "甲"], [2, "乙"]])
        self.assertEqual(core.get_names_from_excel(path, 1, skip_header=False), ["甲", "乙"])

    def test_invalid_excel_and_empty_sheet(self):
        with self.assertRaises(core.CertificateError):
            core.get_names_from_excel(self.excel([]))
        invalid = self.root / "broken.xlsx"
        invalid.write_bytes(b"not an excel")
        with self.assertRaises(core.CertificateError):
            core.get_names_from_excel(invalid)
        with self.assertRaises(core.CertificateError):
            core.get_names_from_excel(self.root / "names.xls")

    def test_limit_and_workbook_closed(self):
        wb = Mock()
        wb.active.iter_rows.return_value = iter([("甲",), ("乙",)])
        with patch.object(core, "load_workbook", return_value=wb):
            with self.assertRaises(core.CertificateError):
                core.get_names_from_excel("names.xlsx", max_names=1)
        wb.close.assert_called_once()
        wb.active.iter_rows.assert_called_once()
        wb.active.cell.assert_not_called()

    def test_column_bounds(self):
        for column in (-1, 16384):
            with self.subTest(column=column), self.assertRaises(core.CertificateError):
                core.get_names_from_excel(self.excel(), column)


class ReplacementTests(Fixtures):
    def test_split_placeholder_preserves_format_and_template(self):
        template = self.template()
        before = template.read_bytes()
        files = self.generate(["张三", "Alexandra Montgomery"], template)
        for file, name in zip(files, ["张三", "Alexandra Montgomery"]):
            p = Presentation(file).slides[0].shapes[0].text_frame.paragraphs[0]
            self.assertEqual(p.text, f"祝贺 {name} 获奖！")
            self.assertTrue(p.runs[1].font.bold)
            self.assertEqual(p.runs[1].font.size, Pt(19))
            self.assertEqual(p.runs[3].font.color.rgb, RGBColor(20, 83, 90))
            self.assertEqual(p.runs[3].text, " 获奖！")
        self.assertEqual(template.read_bytes(), before)

    def test_repeated_placeholders_and_names_do_not_leak(self):
        template = self.template(["<<name>><<", "name>>尾"])
        files = self.generate(["甲", "乙"], template)
        for file, name in zip(files, ["甲", "乙"]):
            self.assertEqual(Presentation(file).slides[0].shapes[0].text, name + name + "尾")

    def test_nested_groups_and_table(self):
        template = self.template()
        prs = Presentation(template)
        slide = prs.slides[0]
        group = slide.shapes.add_group_shape().shapes.add_group_shape()
        group.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = "<<name>>"
        table = slide.shapes.add_table(1, 1, 0, 0, Inches(2), Inches(1)).table
        table.cell(0, 0).text = "<<name>>"
        prs.save(template)
        result = Presentation(self.generate(["甲"], template)[0])
        texts = [p.text for p in core._paragraphs(result.slides[0].shapes)]
        self.assertEqual(texts.count("甲"), 2)
        self.assertFalse(any("<<name>>" in text for text in texts))

    def test_does_not_join_across_line_break(self):
        template = self.template(["<<na"])
        prs = Presentation(template)
        p = prs.slides[0].shapes[0].text_frame.paragraphs[0]
        p.add_line_break()
        p.add_run().text = "me>>"
        prs.save(template)
        with self.assertRaises(core.CertificateError):
            self.generate(["甲"], template)

    def test_template_parsed_once(self):
        template = self.template()
        with patch.object(core, "Presentation", wraps=Presentation) as loader:
            self.generate(["甲", "乙", "丙"], template)
        loader.assert_called_once_with(template)

    def test_duplicate_filenames_and_existing_files(self):
        template = self.template()
        first = Path(self.generate(["甲"], template)[0])
        before = first.read_bytes()
        files = self.generate(["甲", "甲", "///"], template)
        self.assertEqual([Path(file).name for file in files], ["甲_奖状_1.pptx", "甲_奖状_2.pptx", "未命名_奖状.pptx"])
        self.assertEqual(first.read_bytes(), before)

    def test_missing_placeholder_and_bad_template(self):
        with self.assertRaises(core.CertificateError):
            self.generate(["甲"], self.template(["没有占位符"]))
        self.assertFalse((self.root / "out").exists())
        invalid = self.root / "bad.pptx"
        invalid.write_bytes(b"bad")
        with self.assertRaises(core.CertificateError):
            self.generate(["甲"], invalid)

    def test_failed_save_leaves_no_partial_file(self):
        template = self.template()
        from pptx.presentation import Presentation as PresentationClass
        with patch.object(PresentationClass, "save", side_effect=OSError("disk full")):
            with self.assertRaises(OSError):
                self.generate(["甲"], template)
        self.assertEqual(list((self.root / "out").iterdir()), [])

    def test_random_run_boundaries(self):
        rng = random.Random(14)
        text = "开头<<name>>中间<<name>><<name>>结尾"
        for _ in range(100):
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            p = slide.shapes.add_textbox(0, 0, Inches(6), Inches(1)).text_frame.paragraphs[0]
            offset = 0
            while offset < len(text):
                size = rng.randint(1, 9)
                p.add_run().text = text[offset:offset + size]
                offset += size
                if rng.random() < 0.3:
                    p.add_run().text = ""
            plans = core._replacement_plans(prs, core.PLACEHOLDER)
            for name in ["甲", "名字<<name>>", "Longer Name"]:
                for plan in plans:
                    core._apply_plan(plan, name)
                self.assertEqual(p.text, text.replace("<<name>>", name))


class WebTests(Fixtures):
    def setUp(self):
        super().setUp()
        self.client = web.app.test_client()

    def post(self, **fields):
        data = {
            "template": (io.BytesIO(self.template().read_bytes()), "中文模板.pptx"),
            "excel": (io.BytesIO(self.excel().read_bytes()), "中文姓名.xlsx"),
        }
        data.update(fields)
        response = self.client.post("/generate", data=data)
        self.addCleanup(response.close)
        return response

    def test_download_zip_contains_readable_certificates(self):
        response = self.post(output_dir="我的奖状")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/zip")
        self.assertIn("attachment", response.headers["Content-Disposition"])
        self.assertEqual(response.headers["X-Certificate-Count"], "2")
        with zipfile.ZipFile(io.BytesIO(response.data)) as bundle:
            self.assertEqual(bundle.namelist(), ["我的奖状/张三_奖状.pptx", "我的奖状/李四_奖状.pptx"])
            for member, name in zip(bundle.namelist(), ["张三", "李四"]):
                ppt = Presentation(io.BytesIO(bundle.read(member)))
                self.assertEqual(ppt.slides[0].shapes[0].text, f"祝贺 {name} 获奖！")

    def test_path_traversal_and_reserved_folders_rejected(self):
        for folder in ["../escape", "C:\\escape", "/tmp/escape", "..", ".", "CON", "bad.", ""]:
            with self.subTest(folder=folder):
                self.assertEqual(self.post(output_dir=folder).status_code, 400)

    def test_bad_uploads(self):
        response = self.client.post("/generate", data={})
        self.assertEqual(response.status_code, 400)
        self.assertIn("error", response.json)
        self.assertEqual(self.post(excel=(io.BytesIO(b"bad"), "names.xls")).status_code, 400)
        self.assertEqual(self.post(excel=(io.BytesIO(b"bad"), "names.xlsx")).status_code, 400)
        self.assertEqual(self.post(template=(io.BytesIO(b"bad"), "template.pptx")).status_code, 400)

    def test_missing_placeholder_is_an_error(self):
        content = self.template(["无占位符"]).read_bytes()
        self.assertEqual(self.post(template=(io.BytesIO(content), "template.pptx")).status_code, 400)

    def test_size_limit_returns_json(self):
        with patch.dict(web.app.config, MAX_CONTENT_LENGTH=100):
            response = self.post()
        self.assertEqual(response.status_code, 413)
        self.assertIn("error", response.json)

    def test_count_limit(self):
        with patch.dict(web.app.config, MAX_CERTIFICATES=1):
            self.assertEqual(self.post().status_code, 400)

    def test_column_validation(self):
        for value in ("no", "0", "16385"):
            self.assertEqual(self.post(column=value).status_code, 400)

    def test_pdf_error_is_not_reported_as_success(self):
        with patch.object(web, "convert_ppt_to_pdf", side_effect=core.CertificateError("PDF unavailable")):
            response = self.post(convert_to_pdf="true")
        self.assertEqual(response.status_code, 400)
        self.assertEqual(response.json["error"], "PDF unavailable")

    def test_pdf_files_are_included(self):
        def convert(files, output):
            output.mkdir()
            pdf = output / "sample.pdf"
            pdf.write_bytes(b"%PDF-test")
            return {"files": [str(pdf)], "converted_count": 1}
        with patch.object(web, "convert_ppt_to_pdf", side_effect=convert):
            response = self.post(convert_to_pdf="true")
        self.assertEqual(response.status_code, 200)
        with zipfile.ZipFile(io.BytesIO(response.data)) as bundle:
            self.assertIn("批量生成的奖状PDF/sample.pdf", bundle.namelist())


class PdfTests(Fixtures):
    def test_com_cleanup_on_success_open_save_and_quit_failure(self):
        for failure in (None, "open", "save", "quit"):
            with self.subTest(failure=failure):
                pythoncom = types.ModuleType("pythoncom")
                pythoncom.CoInitialize = Mock()
                pythoncom.CoUninitialize = Mock()
                win32com = types.ModuleType("win32com")
                win32com.client = types.ModuleType("win32com.client")
                power = Mock()
                presentation = power.Presentations.Open.return_value
                win32com.client.DispatchEx = Mock(return_value=power)
                if failure == "open":
                    power.Presentations.Open.side_effect = RuntimeError("open")
                if failure == "save":
                    presentation.SaveAs.side_effect = RuntimeError("save")
                if failure == "quit":
                    power.Quit.side_effect = RuntimeError("quit")
                modules = {"pythoncom": pythoncom, "win32com": win32com, "win32com.client": win32com.client}
                with patch.dict(sys.modules, modules), patch.object(core.sys, "platform", "win32"):
                    if failure:
                        with self.assertRaises((core.CertificateError, RuntimeError)):
                            core.convert_ppt_to_pdf(["input.pptx"], self.root / "pdf")
                    else:
                        result = core.convert_ppt_to_pdf(["input.pptx"], self.root / "pdf")
                        self.assertEqual(result["converted_count"], 1)
                pythoncom.CoInitialize.assert_called_once()
                pythoncom.CoUninitialize.assert_called_once()
                power.Quit.assert_called_once()
                if failure != "open":
                    presentation.Close.assert_called_once()
                    args = presentation.SaveAs.call_args.args
                    self.assertTrue(Path(args[0]).is_absolute())
                open_args = power.Presentations.Open.call_args
                self.assertFalse(open_args.kwargs["WithWindow"])

    def test_non_windows_pdf_has_actionable_error(self):
        with patch.object(core.sys, "platform", "linux"):
            with self.assertRaisesRegex(core.CertificateError, "Windows"):
                core.convert_ppt_to_pdf([], self.root / "pdf")


class CliTests(Fixtures):
    def test_chinese_output_with_legacy_windows_encoding(self):
        script = Path(core.__file__).resolve()
        environment = dict(os.environ, PYTHONIOENCODING="cp1252", PYTHONUTF8="0")
        result = subprocess.run(
            [sys.executable, str(script), "-t", str(self.template()), "-e", str(self.excel()),
             "-o", str(self.root / "中文奖状")],
            stdin=subprocess.DEVNULL, capture_output=True, timeout=30, env=environment,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("成功生成 2 份 PPT", result.stdout.decode("utf-8"))
        self.assertEqual(len(list((self.root / "中文奖状").glob("*.pptx"))), 2)
        failure = subprocess.run(
            [sys.executable, str(script), "-t", "missing.pptx", "-e", "missing.xlsx"],
            stdin=subprocess.DEVNULL, capture_output=True, timeout=30, env=environment,
        )
        self.assertEqual(failure.returncode, 1)
        self.assertIn("错误:", failure.stderr.decode("utf-8"))
        self.assertNotIn(b"UnicodeEncodeError", failure.stderr)

    def test_explicit_arguments_do_not_prompt(self):
        script = Path(core.__file__).resolve()
        result = subprocess.run(
            [sys.executable, str(script), "-t", str(self.template()), "-e", str(self.excel()),
             "-o", str(self.root / "cli")],
            stdin=subprocess.DEVNULL, capture_output=True, timeout=30,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(list((self.root / "cli").glob("*.pptx"))), 2)

    def test_invalid_input_exits_nonzero(self):
        with patch("builtins.print"):
            self.assertEqual(core.main(["-t", "missing.pptx", "-e", "missing.xlsx"]), 1)


if __name__ == "__main__":
    unittest.main()
