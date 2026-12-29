"""Native note regression tests. Run with uv run --with python-docx python -m unittest discover -s test."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock
from zipfile import ZipFile

from docx import Document
from docx.document import Document as WordDocument
from docx.oxml.ns import qn
from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import export_docx as exporter


REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml."
KINDS = ("footnote", "endnote")


def w(name):
    return qn("w:" + name)


def read_package(path):
    with ZipFile(path) as archive:
        return {name: ET.fromstring(archive.read(name)) for name in archive.namelist()
                if name.endswith((".xml", ".rels"))}


def anchors(doc):
    """Visible text before each anchor in its paragraph, including heading text."""
    for paragraph in doc.iter(w("p")):
        prefix = ""
        for elem in paragraph.iter():
            if elem.tag == w("t"):
                prefix += elem.text or ""
            for kind in KINDS:
                if elem.tag == w(kind + "Reference"):
                    yield kind, prefix, elem.get(w("id"))


class NativeNoteTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dest = Path(tmp.name) / "注释.docx"

    def export(self, spec):
        exporter.save_verified(spec, self.dest, strict=True)
        return read_package(self.dest)

    def check_part(self, xml, kind, expected):
        """Follow native references. Internal IDs need not equal the displayed numbers."""
        path = f"word/{kind}s.xml"
        rels = [r for r in xml["word/_rels/document.xml.rels"] if r.get("Type") == REL + kind + "s"]
        overrides = [o for o in xml["[Content_Types].xml"] if o.get("PartName") == "/" + path]
        ids = [num for k, _, num in anchors(xml["word/document.xml"]) if k == kind]
        if not expected:
            self.assertNotIn(path, xml)
            self.assertEqual((rels, overrides, ids), ([], [], []))
            return
        self.assertEqual(len(rels), 1)
        self.assertNotEqual(rels[0].get("TargetMode"), "External")
        self.assertIn(rels[0].get("Target"), (kind + "s.xml", "/" + path))
        self.assertEqual([o.get("ContentType") for o in overrides], [MIME + kind + "s+xml"])
        self.assertEqual(xml[path].tag, w(kind + "s"))
        notes = xml[path].findall(w(kind))
        note_ids = [note.get(w("id")) for note in notes]
        self.assertNotIn(None, note_ids)
        self.assertEqual(len(note_ids), len(set(note_ids)))
        for role in ("separator", "continuationSeparator"):
            special = [n for n in notes if n.get(w("type")) == role]
            self.assertEqual(len(special), 1)
            self.assertIsNotNone(special[0].find(".//" + w(role)))
        ordinary = {n.get(w("id")): n for n in notes if n.get(w("type"), "normal") == "normal"}
        self.assertCountEqual(ids, ordinary.keys())
        values = []
        for num in ids:
            note = ordinary[num]
            self.assertEqual(len(list(note.iter(w(kind + "Ref")))), 1)
            values.append("".join(t.text or "" for t in note.iter(w("t"))).strip())
        self.assertEqual(values, expected)
        for ref in xml["word/document.xml"].iter(w(kind + "Reference")):
            self.assertNotIn(ref.get(w("customMarkFollows")), ("1", "true", "on"))
        props = [p for name in ("word/settings.xml", "word/document.xml")
                 for p in xml[name].iter(w(kind + "Pr"))]
        formats = [node.get(w("val")) for p in props for node in p.findall(w("numFmt"))]
        self.assertEqual(set(formats), {"decimal" if kind == "footnote" else "lowerRoman"})
        for p in props:
            for node in p.findall(w("numRestart")):
                self.assertEqual(node.get(w("val")), "continuous")
            for node in p.findall(w("numStart")):
                self.assertEqual(node.get(w("val")), "1")

    def test_old_fuzhu_remains_a_paragraph_without_note_parts(self):
        xml = self.export({"body": [{"text": "正文。"}], "signoff_date": "【待补：日期】",
                           "fuzhu": "（联系人：【待补：联系人】）"})
        for kind in KINDS:
            self.check_part(xml, kind, [])
        self.assertEqual([p.text for p in Document(self.dest).paragraphs if p.text],
                         ["正文。", "【待补：日期】", "（联系人：【待补：联系人】）"])

    def test_single_kind_only_and_independent_exports(self):
        for kind in KINDS:
            with self.subTest(kind=kind):
                note = "口径：仅含 A&B <试点>，依据【待核对原文】。"
                xml = self.export({"body": [{"runs": ["对象", {kind: note}, "。"]}]})
                for which in KINDS:
                    self.check_part(xml, which, [note] if which == kind else [])
                self.assertEqual([p.text for p in Document(self.dest).paragraphs], ["对象。"])

    def test_mixed_anchors_across_pages_attachments_and_footer(self):
        spec = {
            "body": [
                {"h1": "一、范围。", "runs": ["样本", {"footnote": "抽样说明"},
                                         {"endnote": "来源甲"}, "与对照组", {"footnote": "抽样说明"}, "。"]},
                {"pagebreak": True},
                {"h2": "（一）方法。", "runs": ["现场核查", {"endnote": "来源乙"}, "。"]},
            ],
            "signoff_name": "【待补：机关】", "signoff_date": "【待补：日期】",
            "fuzhu": "（内部讨论稿）",
            "attachments": [
                {"kind": "external", "title": "另附资料"},
                {"title": "调查说明", "body": [{"h3": "1.样本。", "runs": [
                    "按人次计", {"footnote": "统计口径"}, "。"]}]},
                {"kind": "issued", "title": "调查方案", "body": [
                    {"runs": ["依据", {"endnote": "【待补：文件名称】"}, "。"]}]},
            ],
            "chaosong": "【待补：抄送单位】", "yinfa_org": "【待补：印发机关】",
            "yinfa_date": "【待补：印发日期】",
        }
        xml = self.export(spec)
        self.check_part(xml, "footnote", ["抽样说明", "抽样说明", "统计口径"])
        self.check_part(xml, "endnote", ["来源甲", "来源乙", "【待补：文件名称】"])
        self.assertEqual([(k, prefix) for k, prefix, _ in anchors(xml["word/document.xml"])], [
            ("footnote", "一、范围。样本"), ("endnote", "一、范围。样本"),
            ("footnote", "一、范围。样本与对照组"), ("endnote", "（一）方法。现场核查"),
            ("footnote", "1.样本。按人次计"), ("endnote", "依据"),
        ])
        doc = Document(self.dest)
        lines = [p.text for p in doc.paragraphs if p.text.strip()]
        self.assertEqual(lines, ["一、范围。样本与对照组。", "（一）方法。现场核查。", "附件：1.另附资料",
                                 "2.调查说明", "【待补：机关】", "【待补：日期】", "（内部讨论稿）",
                                 "附件2", "调查说明", "1.样本。按人次计。", "调查方案", "依据。"])
        self.assertIn("【待补：印发日期】印发", doc.tables[0].cell(0, 0).text)
        self.assertIn(" PAGE ", doc.sections[0].footer._element.xml)

    def test_reject_malformed_runs_with_location(self):
        invalid = [None, "非数组", [], [""], ["   "], [{"footnote": "无锚点"}],
                   ["正文", {}], ["正文", 3], ["正文", {"footnote": None}],
                   ["正文", {"footnote": "  "}], ["正文", {"endnote": ""}],
                   ["正文", {"endnote": "非法\x00字符"}], ["正文", {"note": "拼错字段"}],
                   ["正文", {"footnote": "甲", "endnote": "乙"}],
                   ["正文", {"endnote": "甲", "extra": "乙"}]]
        for runs in invalid:
            with self.subTest(runs=runs):
                with self.assertRaisesRegex(ValueError, r"body\[0\]\.runs"):
                    self.export({"body": [{"runs": runs}]})
        with self.assertRaisesRegex(ValueError, r"attachments\[0\]\.body\[0\]\.runs\[1\]"):
            self.export({"attachments": [{"title": "说明", "body": [
                {"runs": ["正文", {"footnote": 123}]}]}]})

    def test_no_conflicting_fields_or_separate_unanchored_lists(self):
        for extra in [{"plain": "乙"}, {"text": "乙"}, {"pagebreak": True},
                      {"h1": "甲", "h3": "乙"}, {"bold": True}]:
            with self.subTest(extra=extra), self.assertRaisesRegex(ValueError, r"body\[0\]"):
                self.export({"body": [{"runs": ["甲", {"footnote": "说明"}], **extra}]})
        for key in ("footnotes", "endnotes"):
            with self.subTest(key=key), self.assertRaisesRegex(ValueError, key):
                self.export({"body": [{"text": "甲"}], key: ["无锚点"]})

    def check_tamper(self, part_name, tamper):
        """Change serialized OOXML after WordDocument.save, before the exporter's readback."""
        original_save = WordDocument.save
        spec = {"body": [{"runs": ["第一处", {"footnote": "脚注甲"}, "第二处",
                                   {"endnote": "尾注乙"}, "。"]}]}
        self.dest.write_bytes(b"previous document")
        modified = []

        def save_and_edit(doc, path):
            original_save(doc, path)
            with ZipFile(path) as z:
                parts = {n: z.read(n) for n in z.namelist()}
            xml = ET.fromstring(parts[part_name])
            tamper(xml)
            parts[part_name] = ET.tostring(xml, encoding="UTF-8", xml_declaration=True)
            with ZipFile(path, "w") as z:
                for n, data in parts.items():
                    z.writestr(n, data)
            modified.append(part_name)

        with mock.patch.object(WordDocument, "save", save_and_edit), self.assertRaises(ValueError):
            self.export(spec)
        self.assertEqual(modified, [part_name])
        self.assertEqual(self.dest.read_bytes(), b"previous document")
        self.assertEqual(list(self.dest.parent.iterdir()), [self.dest])

    def test_readback_detects_altered_note_text(self):
        def replace_text(root):
            next(t for t in root.iter(w("t")) if (t.text or "").strip()).text = "已替换"

        for kind in KINDS:
            with self.subTest(kind=kind):
                self.check_tamper(f"word/{kind}s.xml", replace_text)

    def test_readback_detects_displaced_anchor_without_changing_text(self):
        def move_anchor(root):
            run = next(root.iter(w("footnoteReference"))).getparent()
            run.getparent().append(run)

        self.check_tamper("word/document.xml", move_anchor)

    def test_paginate_imprint_only_for_annotated_documents(self):
        for kind in KINDS:
            with self.subTest(kind=kind):
                spec = {"body": [{"runs": ["甲", {kind: "注甲"}]}]}
                self.export(spec)
                self.assertEqual(len(Document(self.dest).sections), 1)
                xml = self.export({**spec, "yinfa_org": "模拟办公室"})
                self.assertEqual(len(Document(self.dest).sections), 2)
                notepr = xml["word/settings.xml"].find(w(kind+"Pr"))
                self.assertEqual(notepr.find(w("pos")).get(w("val")),
                                 "sectEnd" if kind == "endnote" else "pageBottom")
        self.export({"body": [{"text": "甲"}], "yinfa_org": "模拟办公室"})
        self.assertEqual(len(Document(self.dest).sections), 1)

    def test_add_to_existing_docx_preserves_old_notes_tables_and_run_styles(self):
        self.export({"body": [{"runs": ["甲乙", {"footnote": "原注"}, "丙丁"]}]})
        doc = Document(self.dest)
        p = doc.add_paragraph()
        p.add_run("研究").bold = True
        p.add_run("结论及其局限").italic = True
        doc.add_table(1, 1).cell(0, 0).text = "表格保留"
        doc.sections[0].header.paragraphs[0].text = "页眉保留"
        doc.save(self.dest)
        initial = self.dest.read_bytes()
        new = self.dest.with_name("增注.docx")
        exporter.annotate_copy(self.dest, {"annotations": [
            {"after": "研究结论", "endnote": "资料出处"},
            {"after": "甲", "footnote": "前插说明"},
            {"after": "局限", "footnote": "后插说明"}]}, new)
        self.assertEqual(initial, self.dest.read_bytes())
        xml = read_package(new)
        self.check_part(xml, "footnote", ["前插说明", "原注", "后插说明"])
        self.check_part(xml, "endnote", ["资料出处"])
        self.assertEqual([(k, txt) for k, txt, _ in anchors(xml["word/document.xml"])],
                         [("footnote", "甲"), ("footnote", "甲乙"),
                          ("endnote", "研究结论"), ("footnote", "研究结论及其局限")])
        copy = Document(new)
        self.assertEqual(copy.tables[0].cell(0, 0).text, "表格保留")
        self.assertEqual(copy.sections[0].header.paragraphs[0].text, "页眉保留")
        self.assertEqual(copy.paragraphs[-1].text, "研究结论及其局限")
        self.assertTrue(copy.paragraphs[-1].runs[0].bold)
        self.assertTrue(copy.paragraphs[-1].runs[-2].italic)
        with ZipFile(self.dest) as orig, ZipFile(new) as edited:
            self.assertEqual(orig.read("word/header1.xml"), edited.read("word/header1.xml"))

    def test_annotation_boundaries_and_refuse_ambiguity(self):
        self.export({"body":[{"text": "甲乙甲乙与丙丁。"}]})
        old = self.dest.read_bytes()
        out = self.dest.with_name("new.docx")
        for anchor in ("甲乙", "不存在", ""):
            with self.subTest(anchor=anchor), self.assertRaisesRegex(ValueError, "after"):
                exporter.annotate_copy(self.dest, {"annotations": [
                    {"after": anchor, "endnote": "注释"}]}, out)
        self.assertFalse(out.exists())
        good = {"annotations": [{"after": "丙", "footnote": "一"},
                                {"after": "丁", "footnote": "二"}]}
        with self.assertRaises(ValueError):
            exporter.annotate_copy(self.dest, good, self.dest)
        self.assertEqual(old, self.dest.read_bytes())
        exporter.annotate_copy(self.dest, good, out)
        self.check_part(read_package(out), "footnote", ["一","二"])
        after = out.read_bytes()
        with self.assertRaises(ValueError):
            exporter.annotate_copy(self.dest, good, out)
        self.assertEqual(out.read_bytes(), after)

    def test_existing_floating_imprint_needs_review(self):
        self.export({"body": [{"text": "已有正文"}], "chaosong": "模拟单位"})
        with self.assertRaisesRegex(ValueError, "版记"):
            exporter.annotate_copy(self.dest, {"annotations": [
                {"after": "正文", "footnote": "不应遮挡"}]}, self.dest.with_name("新稿.docx"))


if __name__ == "__main__":
    unittest.main()
