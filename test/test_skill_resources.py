"""Offline checks for the authoring tree. Does not install or package the skill."""
import json
import re
import unittest
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from docx import Document
from docx.shared import Mm
import yaml

from check_answers import check

ROOT = Path(__file__).resolve().parents[1]


def read(path):
    return (ROOT / path).read_text(encoding="utf-8-sig")


class SkillResources(unittest.TestCase):
    def setUp(self):
        self.skill = read("SKILL.md")
        self.entry = yaml.safe_load(self.skill.split("---", 2)[1])
        self.manifest = json.loads(read("manifest.json"))
        self.adapter = yaml.safe_load(read("agents/interface.yaml"))
        self.package = json.loads(read("package.json"))

    def test_identity_and_invocation(self):
        ui = yaml.safe_load(read("agents/openai.yaml"))
        self.assertEqual(self.entry["name"], self.manifest["name"])
        self.assertEqual(self.entry["name"], self.adapter["skill"])
        self.assertEqual(self.entry["name"], self.package["name"])
        self.assertEqual(self.manifest["version"], self.adapter["version"])
        self.assertEqual(self.manifest["version"], self.entry["metadata"]["version"])
        self.assertEqual(self.manifest["version"], self.package["version"])
        self.assertEqual(self.entry["metadata"]["build"], self.manifest["build"])
        self.assertEqual(self.adapter["build"], self.manifest["build"])
        self.assertEqual(self.package["gongwenBuild"], self.manifest["build"])
        self.assertEqual(ui["interface"], self.adapter["interface"])
        self.assertIn("$" + self.entry["name"], ui["interface"]["default_prompt"])
        self.assertIs(ui["policy"]["allow_implicit_invocation"], True)

    def test_sources_reachable_from_entry_and_adapter(self):
        for group in ("references", "templates"):
            with self.subTest(group=group):
                files = {p.relative_to(ROOT).as_posix() for p in (ROOT / group).glob("*.md")}
                self.assertEqual(files, set(self.adapter[group]))
                self.assertIn(group, self.package["files"])
                for path in files:
                    self.assertIn("`" + path + "`", self.skill)
        for record in self.adapter["scripts"]:
            for path in record.values():
                self.assertTrue((ROOT / path).is_file(), path)
                self.assertIn(Path(path).parts[0], self.package["files"])

    def test_reference_links_from_subdirectories(self):
        for group in ("templates", "references"):
            for source in (ROOT / group).glob("*.md"):
                text = read(source)
                for path in re.findall(r"`([a-zA-Z0-9_./-]+\.(?:py|md|yaml))`", text):
                    with self.subTest(source=source.name, path=path):
                        self.assertTrue((ROOT / path).is_file() or (source.parent / path).is_file())

    def test_readme_local_links(self):
        for url in re.findall(r"\]\(([^()\n]+)\)", read("README.md")):
            if not urlsplit(url).scheme:
                with self.subTest(url=url):
                    self.assertTrue((ROOT / unquote(url.split("#")[0])).exists())

    def test_examples_open_and_have_a4_sections(self):
        paths = sorted((ROOT / "examples").glob("*.docx"))
        self.assertGreaterEqual(len(paths), 6)
        for path in paths:
            with self.subTest(path=path.name):
                with ZipFile(path) as archive:
                    self.assertIsNone(archive.testzip())
                doc = Document(path)
                self.assertGreater(len(doc.paragraphs), 1)
                for section in doc.sections:
                    self.assertAlmostEqual(section.page_width, Mm(210), delta=Mm(.1))
                    self.assertAlmostEqual(section.page_height, Mm(297), delta=Mm(.1))

    def test_case_ids_and_review_coverage(self):
        cases = json.loads(read("test/prompts.json"))
        ids = [case["id"] for case in cases]
        self.assertEqual(len(set(ids)), len(ids))
        self.assertGreaterEqual(len(ids), 16)
        rubric = read("test/acceptance.md")
        for case in cases:
            self.assertIn("| " + case["id"] + " |", rubric)
            self.assertTrue(case["prompt"].strip())
            self.assertTrue(check(case, ""))

    def test_answer_checker_detects_regressions(self):
        self.assertTrue(check({"id": "GW03"}, "2027年1月10日"))
        self.assertTrue(check({"id": "GW05"}, "共有800人就餐"))
        self.assertTrue(check({"id": "GW06"}, "100中已建成80。" + "字" * 41))
        self.assertTrue(check({"id": "GW09"}, "申请80万元。"))
        self.assertFalse(check({"id": "GW09"}, "缺口100万元，申请80万元，另筹20万元。"))
        case = {"id": "GW12", "prompt": "只改错字。“约35万元，待在行决定。”"}
        self.assertTrue(check(case, "35万元，待再行决定。"))
        self.assertFalse(check(case, "约35万元，待再行决定。"))
        self.assertFalse(check(case, "“约35万元，待再行决定。”"))
        self.assertTrue(check(case, "“约35万元，待再行决定。"))
        self.assertTrue(check(case, "“约35万元待再行决定。”"))


if __name__ == "__main__":
    unittest.main()
