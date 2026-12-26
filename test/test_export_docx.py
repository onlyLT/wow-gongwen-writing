"""Run from the repository root with uv run --with python-docx python -m unittest discover -s test."""
import contextlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import export_docx as exporter


class ExportTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.spec_path = self.root / "输入.json"
        self.dest = self.root / "测试.docx"

    def invoke(self, spec, *options):
        data = json.dumps(spec, ensure_ascii=False) if not isinstance(spec, str) else spec
        self.spec_path.write_text(data, encoding="utf-8-sig")
        stdout, stderr = io.StringIO(), io.StringIO()
        args = ["export_docx.py", str(self.spec_path), "-o", str(self.dest), *options]
        with mock.patch.object(sys, "argv", args), contextlib.redirect_stdout(stdout), \
                contextlib.redirect_stderr(stderr):
            try:
                exporter.main()
            except SystemExit as exc:
                return exc.code, stdout.getvalue(), stderr.getvalue()
        return 0, stdout.getvalue(), stderr.getvalue()

    def render(self, spec):
        status, output, error = self.invoke(spec)
        self.assertEqual(status, 0, error)
        self.assertIn("SAVED:", output)
        self.assertFalse(error)
        return Document(self.dest)

    def reject(self, spec, path):
        self.dest.write_bytes(b"previous document")
        status, output, error = self.invoke(spec)
        self.assertNotEqual(status, 0)
        self.assertNotIn("SAVED:", output)
        self.assertIn(path, error)
        self.assertNotIn("Traceback", error)
        self.assertEqual(self.dest.read_bytes(), b"previous document")

    @staticmethod
    def text(doc):
        return [p.text for p in doc.paragraphs if p.text]

    def test_two_attachments_implicit_labels(self):
        doc = self.render({
            "fujian": ["实施细则", "测算表"],
            "attachments": [
                {"title": "实施细则", "body": [{"text": "任务一"}]},
                {"title": "测算表", "body": [{"text": "任务二"}]},
            ],
        })
        self.assertEqual(self.text(doc), ["附件：1.实施细则", "2.测算表", "附件1", "实施细则",
                                          "任务一", "附件2", "测算表", "任务二"])
        page_starts = [p.text for p in doc.paragraphs if p.paragraph_format.page_break_before]
        self.assertEqual(page_starts, ["附件1", "附件2"])
        first = next(p for p in doc.paragraphs if p.text == "附件：1.实施细则")
        self.assertTrue(first.paragraph_format.keep_with_next)

    def test_reordered_titles_fail_even_with_explicit_labels(self):
        self.reject({"fujian": ["实施细则", "测算表"],
                     "attachments": [{"label": "附件1", "title": "测算表"},
                                     {"label": "附件2", "title": "实施细则"}]},
                    "attachments[0].title")

    def test_misspelled_attachment_body(self):
        self.reject({"attachments": [{"title": "分工表", "content": [{"text": "不可丢失"}]}]},
                    "attachments[0].content")

    def test_pagebreak_cannot_consume_text(self):
        self.reject({"body": [{"pagebreak": True, "text": "本条自发布之日起执行。"}]},
                    "body[0].pagebreak")

    def test_implicit_description_single_legacy_label_and_newline(self):
        doc = self.render({"attachments": [{"label": "附件1", "title": "学校食堂改造\n测算表。"}]})
        self.assertEqual(self.text(doc), ["附件：学校食堂改造测算表", "附件", "学校食堂改造\n测算表"])

    def test_legacy_explicit_description_and_wrapped_title(self):
        doc = self.render({"fujian": ["学校食堂改造测算表。", "任务清单"],
                           "attachments": [{"title": "学校食堂改造\n测算表", "label": "附件 1"},
                                           {"body": [{"text": "第二项"}]}]})
        self.assertEqual(self.text(doc), ["附件：1.学校食堂改造测算表", "2.任务清单", "附件1",
                                          "学校食堂改造\n测算表", "附件2", "任务清单", "第二项"])

    def test_list_only_external_attachments(self):
        for value in ("另附资料", ["另附资料。"]):
            doc = self.render({"fujian": value})
            self.assertEqual(self.text(doc), ["附件：另附资料"])

    def test_issued_document_is_not_an_attachment(self):
        doc = self.render({"body": [{"text": "现将《工作方案》印发给你们。"}],
                           "attachments": [{"kind": "issued", "title": "工作方案",
                                            "body": [{"h1": "一、任务", "text": "落实。"}]}]})
        self.assertEqual(self.text(doc), ["现将《工作方案》印发给你们。", "工作方案", "一、任务落实。"])
        self.assertTrue(doc.paragraphs[1].paragraph_format.page_break_before)

    def test_mixed_external_bound_issued_order_preserves_numbering(self):
        items = [{"kind": "external", "title": "经费表"},
                 {"kind": "issued", "title": "实施方案"}, {"title": "责任分工"}]
        doc = self.render({"fujian": ["经费表", "责任分工"], "attachments": items})
        self.assertEqual(self.text(doc), ["附件：1.经费表", "2.责任分工", "实施方案", "附件2", "责任分工"])

    def test_bad_attachment_correspondence_or_type(self):
        cases = [
            ({"fujian": ["甲", "乙"], "attachments": [{"title": "甲"}]}, "fujian"),
            ({"attachments": [{"title": "甲", "label": "附件2"}]}, "attachments[0].label"),
            ({"attachments": [{"kind": "external", "title": "甲", "body": [{"text": "保留"}]}]},
             "attachments[0].body"),
            ({"attachments": [{"kind": "issued", "label": "附件"}]}, "attachments[0].label"),
            ({"attachments": [{"kind": "wrong"}]}, "attachments[0].kind"),
            ({"attachments": [{"title": "。"}]}, "attachments[0].title"),
            ({"attachments": [{}]}, "attachments[0].title"),
            ({"attachments": [None]}, "attachments[0]"),
            ({"attachments": {}}, "attachments"),
            ({"fujian": ["甲", 2]}, "fujian[1]"),
        ]
        for spec, path in cases:
            with self.subTest(spec=spec):
                self.reject(spec, path)

    def test_bad_nested_fields_and_types(self):
        cases = [
            ([], "$"),
            ({"body": "内容"}, "body"),
            ({"body": ["内容"]}, "body[0]"),
            ({"body": [{"text": 123}]}, "body[0].text"),
            ({"attachments": [{"title": "标题", "body": [{"text": "甲"}, {"ttext": "乙"}]}]},
             "attachments[0].body[1].ttext"),
            ({"attachments": [{"title": "标题", "body": None}]}, "attachments[0].body"),
            ({"fonts": {"hed": "宋体"}}, "fonts.hed"),
            ({"fonts": {"h1": None}}, "fonts.h1"),
            ({"page_number": 0}, "page_number"),
            ({"title": ["标题"]}, "title"),
            ({"red_header": "甲", "brief_header": "乙"}, "brief_header"),
            ({"chaosong": "甲", "fensong": "乙"}, "fensong"),
            ({"body": [{"text": "坏\x00字"}]}, "body[0].text"),
        ]
        for spec, path in cases:
            with self.subTest(path=path):
                self.reject(spec, path)

    def test_invalid_block_combinations(self):
        for block in [
            {"h1": "一", "h2": "二"}, {"h3": "1", "plain": "二"},
            {"plain": "保留", "text": "丢失"}, {"align": "left", "text": "甲"},
            {"plain": "甲", "color": "yellow"}, {"plain": "甲", "line": 0},
            {"plain": "甲", "align": "centre"}, {"plain": "甲", "size": True},
            {"plain": "甲", "bold": 1}, {"pagebreak": False}, {},
        ]:
            with self.subTest(block=block):
                self.reject({"body": [block]}, "body[0]")

    def test_duplicate_json_keys_fail_with_path(self):
        self.reject('{"attachments":[{"body":[{"text":"甲","text":"乙"}]}]}',
                    "attachments[0].body[0].text")

    def test_compat_top_level_unknown_warning(self):
        status, output, error = self.invoke({"title": "甲", "unrecognized": "乙"})
        self.assertEqual(status, 0)
        self.assertIn("WARNING: unknown key(s)", error)
        self.assertIn("SAVED:", output)
        self.assertEqual(self.text(Document(self.dest)), ["甲"])

    def test_strict_top_level_typo_preserves_output(self):
        self.dest.write_bytes(b"previous version")
        status, output, error = self.invoke({"title": "标题", "boby": [{"text": "正文"}]}, "--strict")
        self.assertEqual(status, 2)
        self.assertIn("boby", error)
        self.assertNotIn("SAVED:", output)
        self.assertEqual(self.dest.read_bytes(), b"previous version")

    def test_demo_replays_in_strict_mode(self):
        with mock.patch.object(sys, "argv", ["export_docx.py", "--demo", str(self.spec_path)]), \
                contextlib.redirect_stdout(io.StringIO()):
            exporter.main()
        data = self.spec_path.read_text(encoding="utf-8")
        status, output, error = self.invoke(data, "--strict")
        self.assertEqual(status, 0, error)
        self.assertIn("SAVED:", output)
        lines = self.text(Document(self.dest))
        self.assertEqual(sum("【待补：本次申请追加金额】" in s for s in lines), 2)
        self.assertIn("附件", lines)
        self.assertIn("附件：场馆维修经费测算说明", lines)

    def test_legacy_demo_header_body_footer_and_page_settings(self):
        doc = self.render({
            "red_header": "××县教育局文件", "wenhao": "×教〔2026〕1号", "signer": "×××",
            "title": "××县教育局关于追加2026年\n学校食堂改造经费的请示",
            "zhusong": "县人民政府：", "body": [{"text": "妥否，请批复。"}],
            "fujian": ["2026年学校食堂改造项目经费测算表"],
            "signoff_name": "××县教育局", "signoff_date": "2026年×月×日",
            "chaosong": "县财政局", "yinfa_org": "××县教育局办公室",
            "yinfa_date": "2026年×月×日"
        })
        self.assertIn("×教〔2026〕1号\t签发人：×××", self.text(doc))
        self.assertIn("附件：2026年学校食堂改造项目经费测算表", self.text(doc))
        self.assertIn("抄送：县财政局。", doc.tables[0].cell(0, 0).text)
        self.assertIn("2026年×月×日印发", doc.tables[0].cell(0, 0).text)
        section = doc.sections[0]
        self.assertAlmostEqual(section.page_width, Mm(210), delta=Mm(.02))
        self.assertAlmostEqual(section.top_margin, Mm(37), delta=Mm(.02))
        grid = section._sectPr.find(qn("w:docGrid"))
        self.assertEqual(grid.get(qn("w:type")), "linesAndChars")
        self.assertEqual(grid.get(qn("w:linePitch")), "579")
        for footer in (section.footer, section.even_page_footer):
            self.assertIn(" PAGE ", footer._element.xml)

    def test_brief_minutes_custom_styles_and_placeholders(self):
        doc = self.render({
            "brief_header": "专报", "issue_no": "第【待补：期号】期", "issuer_left": "办公室",
            "issuer_right": "【待补：日期】", "title": "【待补：主题】\n工作进展", "seal": False,
            "body": [{"h1": "一、标题"}, {"h2": "（一）事项。", "text": "说明。"},
                     {"h3": "1.措施。", "text": "正文\n换行\t续行"}, {"pagebreak": True},
                     {"plain": "自由行", "align": "center", "bold": True, "color": "red",
                      "font": "宋体", "size": 14, "line": 24, "no_indent": True}],
            "chuxi": "甲", "liexi": "乙", "qingjia": "丙", "fuzhu": "（附注）",
            "fensong": "办公室", "fonts": {"h2": "楷体"}, "page_number": False,
        })
        self.assertIn("办公室\t【待补：日期】", self.text(doc))
        self.assertIn("1.措施。正文\n换行\t续行", self.text(doc))
        self.assertIn("出席：甲", self.text(doc))
        self.assertIn("分送：办公室。", doc.tables[0].cell(0, 0).text)

    def test_post_save_check_rejects_renderer_omission_and_cleans_tempfile(self):
        # Deliberately make the renderer drop repeated content, independently of validation.
        with mock.patch.object(exporter, "render_blocks", return_value=None):
            self.reject({"title": "重复", "body": [{"text": "重复"}]}, "body[0]")
        self.assertEqual(set(self.root.iterdir()), {self.dest, self.spec_path})

    def test_post_save_check_includes_table(self):
        with mock.patch.object(exporter, "render_banji", return_value=None):
            self.reject({"title": "标题", "chaosong": "乙"}, "chaosong")

    def test_no_overwrite_of_input_spec(self):
        data = json.dumps({"title": "标题", "output": str(self.spec_path)})
        self.spec_path.write_text(data, encoding="utf-8")
        with mock.patch.object(sys, "argv", ["export_docx.py", str(self.spec_path)]), \
                contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            exporter.main()
        self.assertEqual(self.spec_path.read_text(encoding="utf-8"), data)


if __name__ == "__main__":
    unittest.main()
