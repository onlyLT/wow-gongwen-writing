"""Check objective constraints on saved outputs. Read acceptance.md for semantic review."""
import argparse
import json
import re
from pathlib import Path


def check(case, answer):
    """Return diagnostics, never a claim of policy or semantic compliance."""
    compact = re.sub(r"[\s*#]", "", answer)
    if not compact:
        return ["空答复"]
    sections = [s.strip() for s in re.split(r"\n\s*\n", answer) if s.strip()]
    digits = set(re.findall(r"\d+(?:\.\d+)?", compact))
    needed = {
        "GW01": {"380", "100"}, "GW05": {"800"}, "GW06": {"100", "80"},
        "GW07": {"120", "3"}, "GW09": {"100", "80", "20"},
    }
    issues = []
    missing = needed.get(case["id"], set()) - digits
    if missing:
        issues.append("请复核关键数值或数字写法 " + ", ".join(sorted(missing)))
    key = case["id"]
    if key == "GW03" and not re.search(r"2025年0?1月10日", compact):
        issues.append("复核跨年时点")
    if key == "GW05" and "800人次" not in compact:
        issues.append("复核单位")
    if key == "GW06" and (len(compact) > 40 or len(sections) != 1):
        issues.append("需要单句，最多 40 字")
    if key == "GW08":
        body = re.sub(r"^# .*(?:\n|$)", "", answer)
        if len(re.sub(r"[\s*]", "", body)) > 450:
            issues.append("复核正文 450 字上限")
    if key in {"GW07", "GW11", "GW13", "GW16"} and len(sections) > 1:
        issues.append("应只交一段")
    if key == "GW09" and len(sections) > 2:
        issues.append("超过两段")
    if key == "GW12":
        original = case["prompt"].split("“", 1)[1].rsplit("”", 1)[0]
        expected = original.replace("在行", "再行")
        # A matching quote pair may be retained from the prompt. Never strip
        # internal punctuation, partial pairs, qualifiers or commentary.
        if answer.strip() not in (expected, "“" + expected + "”"):
            issues.append("错字未改或存在越界修改")
    return issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    args = parser.parse_args()
    cases = json.loads(Path(__file__).with_name("prompts.json").read_text(encoding="utf-8"))
    failures = 0
    for case in cases:
        path = args.directory / (case["id"] + ".md")
        issues = check(case, path.read_text(encoding="utf-8-sig").strip()) if path.is_file() else ["缺答复"]
        if issues:
            failures += 1
            print(case["id"], "，".join(issues))
    print(f"共 {len(cases)} 份，自动检查提示 {failures} 份。请另按 acceptance.md 复核实际语义。")
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
