# -*- coding: utf-8 -*-
"""
export_docx.py — 通用公文 → Word(.docx) 导出器（GB/T 9704-2012 近似版式）

数据驱动：吃一个 JSON 规格，产出排版好的 .docx。任意文种通用
（通知/请示/报告/批复/函/意见/纪要 + 专报/简报/总结/方案/讲话稿…）。

用法：
    uv run --with python-docx python export_docx.py spec.json
    uv run --with python-docx python export_docx.py --strict spec.json -o 目标.docx
    uv run --with python-docx python export_docx.py --demo demo.json
    uv run --with python-docx python export_docx.py --demo-notes notes.json
    uv run --with python-docx python export_docx.py --source-docx 原稿.docx 注释.json -o 新稿.docx

已有文稿增注模式（与以下新稿规格分开）：
  {"annotations":[{"after":"原稿中唯一出现的完整短语","footnote":"口径说明"},
                  {"after":"另一处短语","endnote":"出处"}]}
  after 为精确文本，不是正则式。每条只选一种注释，按正文位置排号。
  仅为普通段落文字增注，不重排、改写或删除原注。无需提供全文，必须另存。
  遇到重名锚点、修订、域、保护、签名或底部浮动版记等结构，在 Word 副本上另行核实。
  新建稿件同时有脚注或尾注与版记时，版记独立成节另面排，避免压住注释。

页面（按 GB/T 9704-2012）：A4；天头 37mm、订口 28mm，版心 156mm×225mm；
文档网格每页 22 行、每行 28 字；正文仿宋_GB2312 三号，行距固定 28.95 磅。

JSON 规格（按需提供要素，互斥字段只能选一项，示意注释和省略号须移除）：
{
  "output": "outputs/xxx.docx",           // 输出路径（-o 可覆盖）

  // —— 版头 ——
  "fenhao": "000123",                     // 份号（涉密件；版心左上第一行）
  "miji": "秘密★1年",                      // 密级和保密期限（黑体，左上）
  "jinji": "特急",                         // 紧急程度（黑体，左上）
  "red_header": "武义县财政局文件",         // 发文机关标志 / 纪要标志（红、居中，距版心上缘约
                                           //   35mm；超宽时自动横向压缩）
  "brief_header": "财政专报",              // 简报/专报报头（红、居中；与 red_header 二选一）
  "issue_no": "第5期",                     // 期号（简报/专报/纪要）
  "issuer_left": "武义县财政局编",          // 报头下左侧编发单位（左空一字）
  "issuer_right": "2026年7月2日",          // 报头下右侧日期（右空一字）
  "wenhao": "武财〔2026〕5号",             // 发文字号（红头下空二行，居中）
  "signer": "张三",                        // 签发人姓名（上行文）。有它时发文字号居左空一字、
                                           //   "签发人：姓名"居右空一字，两者同处一行
  "red_line": true,                        // 红色分隔线（有红头/报头时默认 true）

  // —— 主体 ——
  "title": "××关于××的报告",              // 标题（分隔线下空二行，二号小标宋居中）。
                                           //   超过一行时用 \\n 手动断行：词意完整、排成梯形或菱形
  "zhusong": "金华市财政局：",             // 主送机关（标题下空一行，顶格，末尾全角冒号）
  "body": [ ... ],                         // 正文块，见下
  "fujian": ["附件名称一", "附件名称二"],   // 可省略，按 attachments 生成。只有说明时视为另附
  "chuxi": "王某某、李某某",                // 纪要出席人员（黑体"出席："+ 仿宋名单，回行对齐）
  "liexi": "…", "qingjia": "…",            // 纪要列席、请假人员（同上）
  "seal": true,                            // 是否加盖印章，决定署名与日期的排法（默认 true）
  "signoff_name": "武义县财政局",           // 发文机关署名
  "signoff_date": "2026年7月2日",          // 成文日期（阿拉伯数字，月日不编虚位）
  "fuzhu": "（联系人：李四　电话：0579-…）", // 附注（成文日期下一行，左空二字，加圆括号）
  "attachments": [                         // 按顺序列明，label 自动生成
    {"title": "附件名称一", "body": [ ...同正文块... ]},
    {"kind": "external", "title": "附件名称二"}
  ],

  // —— 版记（浮动表格，固定在最后一页版心底部）——
  "chaosong": "市财政局，县审计局。",       // 抄送机关（末尾句号；缺句号自动补）
  "fensong": "…",                          // 分送（纪要/简报用，与 chaosong 二选一）
  "yinfa_org": "武义县财政局办公室",        // 印发机关（左空一字）
  "yinfa_date": "2026年7月2日",            // 印发日期（右空一字，自动补"印发"）
  "page_number": true,                     // 页码（默认 true："— 1 —"，四号宋体，
                                           //   单页居右空一字、双页居左空一字）
  "fonts": {"body": "仿宋_GB2312", "h1": "黑体", "h2": "楷体_GB2312",
            "h3": "仿宋_GB2312", "title": "方正小标宋简体", "header": "方正小标宋简体",
            "latin": "Times New Roman"}      // 可覆盖字体名；latin=数字/西文
}

正文块类型：
  {"text": "..."}                  普通正文段（仿宋三号，首行缩进2字，两端对齐）
  {"runs": ["被注文字", {"footnote": "统计口径说明"}, "后文", {"endnote": "出处"}, "。"]}
  runs 适用于正文和附件正文。与 text 二选一，可接一个 h1/h2/h3 同段标题。
  第一项为非空文字。其后可交替写非空文字与单键注释对象，标注紧随所指文字。
  只在要求或有依据需加注时用。脚注、尾注原生自动编号，各自按全文顺序排列。
  不在正文手填上标，不把 fuzhu（公文附注）当作尾注。脚注/尾注均不自动推断出处。
  {"h1": "一、…", "text": "..."}    一级标题（黑体三号）+ 可选同段正文
  {"h2": "（一）…", "text": "..."}  二级标题（楷体三号）+ 可选同段正文
  {"h3": "1.…", "text": "..."}      三级标题（仿宋三号加粗）+ 可选同段正文
  {"plain": "...", ...}            自由行，可带 align/font/size/bold/color/no_indent/line
  {"pagebreak": true}              单独分页，不与其他内容混用
  h1、h2、h3 至多一个，plain 与 text/各级标题互斥。自由行 align 为
  left/center/right/justify，color 为 red/black，size、line 为正数（磅），
  font 为字体名，bold、no_indent 为布尔值。
  标题与正文同段（run-on）时，标题末尾须带句号，如 {"h1": "一、总体要求。", "text": "…"}。
  文本中的 \\n 会变成段内换行。

附件规则：
  attachments 每项 kind 可选，默认 ordinary（合订）。title 为名称，body 为正文块列表。
  external 表示另附，只写 title，不生成附件页。issued 表示被印发或转发的文件，
  另面排标题和正文，不编号、不列附件说明。普通附件和另附共用一套顺序。
  fujian 可为名称列表或单条字符串。与 attachments 同给时，须逐项对应非 issued 项，
  可据此补齐省略的附件标题。标题手动换行不影响比对。单附件页标“附件”，
  多附件页标“附件1”“附件2”等。仅 ordinary 可显式传 label，须与自动编号一致。
  单附件兼容旧规格的“附件1”，输出时改为“附件”。名称末尾的句号、分号、逗号会去掉。

脚本默认字体（品牌、加粗和西文字体是实现选择）：标题=方正小标宋简体二号加粗，
一级标题=黑体三号，二级标题=楷体_GB2312 三号，三级标题=仿宋_GB2312 三号加粗，
正文/附注=仿宋_GB2312 三号，发文机关标志=方正小标宋简体加粗（红）。可在 fonts 里
覆盖任一层级（需本机已安装；未安装时 Word 会自动替换，不影响生成）。
所有层级中的半角数字、西文字母（发文字号、日期、电话、编号等）统一用
Times New Roman（fonts.latin 可覆盖），汉字与中文标点仍用该层级的中文字体；
全角数字属中文字符，走中文字体，故正文数字请用半角。页码按国标用宋体。

不产出的要素：印章（署名与日期已按有无印章的国标位置留好，章由办公室加盖）、
版记前空白页的页码处理、联合行文的多机关标志与多印章、信函格式与命令格式版头。
建议加 --strict，顶层未知字段也按错误处理。兼容模式下顶层未知字段会在 stderr
打印 "WARNING: unknown key(s)" 并忽略，出现告警须核对重跑。
嵌套未知字段、重复键、类型或对应关系错误会中止。命令行先保存临时文件，
回读核对已识别字段的文字和顺序后替换目标文件。此检查不涉及实际分页或内容审定。

依赖：python-docx>=1.0
"""
import argparse
import json
import os
import re
import sys
import tempfile
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED
from copy import deepcopy
from lxml import etree
from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_SECTION
from docx.text.paragraph import Paragraph

RED = RGBColor(0xFF, 0x00, 0x00)
ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
         "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}

# 版面（GB/T 9704-2012 第 5 章）：A4，天头 37mm，订口 28mm，版心 156×225mm。
TEXT_W = 156 / 25.4 * 72            # 版心宽 ≈ 442.2 磅
LINE = 28.95                        # 22 行/页：225mm ÷ 22 ≈ 28.95 磅（取 29 磅会只排下 21 行）
BODY = 16                           # 三号
CHAR_PITCH = TEXT_W / 28            # 每行 28 字的字符网格间距 ≈ 15.79 磅

# 层级用字（经实际公文核校）：标题=方正小标宋二号，一级=黑体三号，
# 二级=楷体三号，三级=仿宋三号加粗，正文=仿宋三号。未装字体时 Word 自动替换。
DEFAULT_FONTS = {"body": "仿宋_GB2312", "h1": "黑体", "h2": "楷体_GB2312",
                 "h3": "仿宋_GB2312", "title": "方正小标宋简体",
                 "header": "方正小标宋简体", "latin": "Times New Roman"}
# 数字/西文字母统一用 Times New Roman（公文通行做法）：Word 按字符分槽取字，
# 半角数字、字母走 w:ascii/w:hAnsi，汉字与中文标点走 w:eastAsia。
# build() 会用 fonts["latin"] 覆盖该值。
LATIN_FONT = DEFAULT_FONTS["latin"]

KNOWN_KEYS = {
    "output", "fenhao", "miji", "jinji", "red_header", "brief_header", "issue_no",
    "issuer_left", "issuer_right", "wenhao", "signer", "red_line", "title", "zhusong",
    "body", "fujian", "chuxi", "liexi", "qingjia", "seal", "signoff_name",
    "signoff_date", "fuzhu", "attachments", "chaosong", "fensong", "yinfa_org",
    "yinfa_date", "page_number", "fonts",
}
BOOL_KEYS = {"red_line", "seal", "page_number"}
HEADINGS = ("h1", "h2", "h3")
PLAIN_STYLE = {"align", "font", "size", "bold", "color", "no_indent", "line"}
KNOWN_BLOCK_KEYS = PLAIN_STYLE | {"text", "runs", *HEADINGS, "plain", "pagebreak"}
NOTE_TYPES = {
    "footnote": (CT.WML_FOOTNOTES, RT.FOOTNOTES, "decimal", "pageBottom"),
    "endnote": (CT.WML_ENDNOTES, RT.ENDNOTES, "lowerRoman", "docEnd"),
}
ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def warn(msg):                                # ASCII：Windows 管道输出走 GBK，中文会乱码
    print("WARNING:", msg, file=sys.stderr)


def load_spec(stream):
    """Preserve object pairs until duplicate JSON keys can be reported with their path."""
    class Pairs(list):
        pass

    def unpack(value, path):
        if isinstance(value, Pairs):
            result = {}
            for key, item in value:
                member = f"{path}.{key}" if path else key
                if key in result:
                    raise ValueError(f"{member} 重复字段")
                result[key] = unpack(item, member)
            return result
        if isinstance(value, list):
            return [unpack(v, f"{path}[{i}]") for i, v in enumerate(value)]
        return value

    return unpack(json.load(stream, object_pairs_hook=Pairs), "")


def check_object(value, path, allowed=None):
    if not isinstance(value, dict):
        raise ValueError(f"{path} 应为对象")
    if allowed is not None:
        for key in value:
            if key not in allowed:
                raise ValueError(f"{path}.{key} 未知字段")


def check_text(value, path, required=False):
    if not isinstance(value, str) or ILLEGAL_XML.search(value):
        raise ValueError(f"{path} 应为不含非法 XML 字符的字符串")
    if required and not value.strip():
        raise ValueError(f"{path} 不能为空")


def check_runs(items, path):
    if not isinstance(items, list) or not items:
        raise ValueError(f"{path} 应为非空行内内容数组")
    for i, item in enumerate(items):
        loc = f"{path}[{i}]"
        if isinstance(item, str):
            check_text(item, loc, required=True)
            continue
        check_object(item, loc, NOTE_TYPES)
        if len(item) != 1:
            raise ValueError(f"{loc} 须只含 footnote 或 endnote 一个字段")
        kind, text = next(iter(item.items()))
        check_text(text, f"{loc}.{kind}", required=True)
        if not i:
            raise ValueError(f"{loc} 缺少被注文字，请将标注紧跟在所指文字之后")


def check_blocks(blocks, path):
    if not isinstance(blocks, list):
        raise ValueError(f"{path} 应为正文块数组")
    for index, block in enumerate(blocks):
        loc = f"{path}[{index}]"
        check_object(block, loc, KNOWN_BLOCK_KEYS)
        for key, value in block.items():
            field = f"{loc}.{key}"
            if key == "runs":
                if any(k in block for k in ("plain", "text", "pagebreak")):
                    raise ValueError(f"{field} 不能与 text、plain 或 pagebreak 混用")
                check_runs(value, field)
            elif key in {"pagebreak", "bold", "no_indent"}:
                if not isinstance(value, bool):
                    raise ValueError(f"{field} 应为布尔值")
            elif key in {"size", "line"}:
                if type(value) not in (int, float) or not 0 < value < float("inf"):
                    raise ValueError(f"{field} 应为有效的正数磅值")
            else:
                check_text(value, field, required=key == "font")
        if "align" in block and block["align"] not in ALIGN:
            raise ValueError(f"{loc}.align 应为 left/center/right/justify")
        if "color" in block and block["color"] not in ("red", "black"):
            raise ValueError(f"{loc}.color 应为 red/black")
        if block.get("pagebreak"):
            if len(block) != 1:
                raise ValueError(f"{loc}.pagebreak 分页应独立成块，文字另起一块")
            continue
        heads = [key for key in HEADINGS if key in block]
        if len(heads) > 1:
            raise ValueError(f"{loc}.{heads[1]} 不能与 {heads[0]} 同时使用")
        if "plain" in block:
            if "text" in block or heads:
                raise ValueError(f"{loc}.plain 不能与 text 或标题混用")
        else:
            for style in block:
                if style in PLAIN_STYLE:
                    raise ValueError(f"{loc}.{style} 仅可用于 plain 块")
            if "text" not in block and "runs" not in block and not heads:
                raise ValueError(f"{loc} 缺少正文、标题、自由行或分页")


def attachment_name(value, path):
    check_text(value, path)
    name = value.strip().rstrip("。；;，,").rstrip()
    if not name:
        raise ValueError(f"{path} 缺少附件名称")
    return name


def one_line(name):
    return re.sub(r"[ \t　]*[\r\n]+[ \t　]*", "", name)


def prepare_attachments(spec):
    """Bind descriptions and pages to the same ordered list, without mutating input."""
    names = spec.get("fujian", [])
    if isinstance(names, str):
        names = [names] if names else []
    if not isinstance(names, list):
        raise ValueError("fujian 应为名称数组或单个名称字符串")
    names = [one_line(attachment_name(v, f"fujian[{i}]")) for i, v in enumerate(names)]
    entries = spec.get("attachments", [])
    if not isinstance(entries, list):
        raise ValueError("attachments 应为数组")
    if not entries:                          # 旧规格只列附件说明，另附正文
        return names, []

    for i, item in enumerate(entries):
        loc = f"attachments[{i}]"
        check_object(item, loc, {"kind", "label", "title", "body"})
        kind = item.get("kind", "ordinary")
        if kind not in ("ordinary", "external", "issued"):
            raise ValueError(f"{loc}.kind 应为 ordinary/external/issued")
        if kind != "ordinary" and "label" in item:
            raise ValueError(f"{loc}.label 仅合订附件可指定")
        if kind == "external" and "body" in item:
            raise ValueError(f"{loc}.body 另附件不排正文，需合订请改为 ordinary")
        check_blocks(item.get("body", []), f"{loc}.body")

    count = sum(att.get("kind") != "issued" for att in entries)
    if "fujian" in spec and len(names) != count:
        raise ValueError(f"fujian 与 attachments 数量不符，应含 {count} 项（含 external，不含 issued）")
    descriptions, pages = [], []
    for i, item in enumerate(entries):
        loc = f"attachments[{i}]"
        kind = item.get("kind", "ordinary")
        num = len(descriptions) + 1
        listed = names[num - 1] if names and kind != "issued" else ""
        title = attachment_name(item.get("title", listed), f"{loc}.title")
        if kind != "issued":
            if listed and one_line(title) != listed:
                raise ValueError(f"{loc}.title 与 fujian[{num - 1}] 标题或顺序不符")
            descriptions.append(one_line(title))
        if kind == "external":
            continue
        label = "" if kind == "issued" else ("附件" if count == 1 else f"附件{num}")
        if "label" in item:
            check_text(item["label"], f"{loc}.label")
            supplied = "".join(item["label"].split())
            if supplied != label and not (count == 1 and supplied == "附件1"):
                raise ValueError(f"{loc}.label 编号不符，应为“{label}”或省略")
        pages.append({"source": loc, "label": label, "title": title, "body": item.get("body", [])})
    return descriptions, pages


def prepare_spec(spec, *, strict=False):
    check_object(spec, "$")
    unknown = set(spec) - KNOWN_KEYS
    if unknown:
        misplaced = unknown & {"footnotes", "endnotes", "notes", "runs", *NOTE_TYPES}
        if misplaced:
            raise ValueError("注释须写在正文块的 runs 中，不能放在顶层：" + ", ".join(sorted(misplaced)))
        if strict:
            raise ValueError("顶层未知字段：" + ", ".join(sorted(unknown)))
        warn("unknown key(s) %s ignored -- see the JSON contract in this script's docstring" % sorted(unknown))
    for key in sorted(KNOWN_KEYS.intersection(spec) - {"fonts", "body", "fujian", "attachments"}):
        if key in BOOL_KEYS:
            if not isinstance(spec[key], bool):
                raise ValueError(f"{key} 应为布尔值")
        else:
            check_text(spec[key], key)
    for first, second in (("red_header", "brief_header"), ("chaosong", "fensong")):
        if spec.get(first) and spec.get(second):
            raise ValueError(f"{first} 与 {second} 只能选一项")
    fonts = spec.get("fonts", {})
    check_object(fonts, "fonts", DEFAULT_FONTS)
    for key, font in fonts.items():
        check_text(font, f"fonts.{key}", required=True)
    check_blocks(spec.get("body", []), "body")
    names, pages = prepare_attachments(spec)
    normalized = dict(spec, fujian=names, attachments=pages)
    if spec.get("signer"):
        signer = re.sub(r"^\s*签发人[：:]", "", spec["signer"]).strip()
        check_text(signer, "signer", required=True)
        normalized["signer"] = signer
    return normalized


def em_width(s):
    """估算三号字文本宽度（以网格字为单位）：汉字、全角符号计 1，半角数字字母约 0.5，
    汉字与半角字符交界处 Word 自动加约 0.2 字间距（实测于 Word 渲染）。"""
    w, prev = 0.0, None
    for ch in s:
        cjk = ord(ch) >= 0x2E80
        w += 1 if cjk else 8 / CHAR_PITCH
        if prev is not None and cjk != prev:
            w += 0.2
        prev = cjk
    return w


def set_font(run, cn, size=BODY, bold=False, color=None, latin=None, scale=None):
    latin = latin or LATIN_FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = latin                     # 写入 w:ascii / w:hAnsi（数字、西文）
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    rfonts.set(qn('w:eastAsia'), cn)          # 汉字、中文标点
    rfonts.set(qn('w:cs'), cn)
    rfonts.set(qn('w:hint'), 'eastAsia')      # 中文引号等两可字符按中文字体取字
    if color is not None:
        run.font.color.rgb = color
    if scale and scale < 100:                 # 字符横向缩放（发文机关标志过长时）
        w = OxmlElement('w:w'); w.set(qn('w:val'), str(scale))
        rpr.append(w)


def add_run(p, text, cn, size=BODY, bold=False, color=None, latin=None, scale=None):
    r = p.add_run(text)                       # \n → 段内换行，\t → 制表符
    set_font(r, cn, size, bold, color, latin, scale)
    return r


def set_ind(p, left=None, right=None, first=None, hanging=None, unit=None):
    """按"字"设置缩进。一律写绝对值（twips），不写 *Chars 属性：Word 对 leftChars 与
    hangingChars 并用时的解释与规范不一致（首行落在 leftChars 处），WPS 等也各有差异。
    三号正文 1 字 = 网格字距 CHAR_PITCH；四号行（版记、页码）传 unit=14。"""
    unit = unit or CHAR_PITCH
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind'); pPr.append(ind)
    for attr, chars in (("left", left), ("right", right),
                        ("firstLine", first), ("hanging", hanging)):
        if chars is not None:
            ind.set(qn('w:' + attr), str(int(round(chars * unit * 20))))


def new_para(doc, align=None, line=LINE, space_before=0, space_after=0,
             first_indent=None, snap=True):
    p = doc.add_paragraph()
    if align in ALIGN:
        p.alignment = ALIGN[align]
    pf = p.paragraph_format
    pf.line_spacing = Pt(line)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if first_indent:
        set_ind(p, first=first_indent)
    if not snap:                              # 大字号行不对齐字符网格，避免字距被拉开
        s = OxmlElement('w:snapToGrid'); s.set(qn('w:val'), '0')
        p._p.get_or_add_pPr().append(s)
    return p


def blank(doc, n=1):
    for _ in range(n):
        new_para(doc)


def bottom_border(p, color='FF0000', sz=12, space_pt=11):
    """段落下边框作分隔线；space_pt 为线与文字的距离（发文字号下 4mm ≈ 11 磅）。"""
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), str(sz))
    b.set(qn('w:space'), str(space_pt)); b.set(qn('w:color'), color)
    pbdr.append(b); pPr.append(pbdr)


def setup_page(doc, fonts, page_number):
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin, s.bottom_margin = Mm(37), Mm(35)
    s.left_margin, s.right_margin = Mm(28), Mm(26)
    s.footer_distance = Mm(21)                # 页码行上缘约在版心下缘之下 7mm（实测）

    grid = s._sectPr.find(qn('w:docGrid'))
    if grid is None:
        grid = OxmlElement('w:docGrid'); s._sectPr.append(grid)
    grid.set(qn('w:type'), 'linesAndChars')
    grid.set(qn('w:linePitch'), str(int(round(LINE * 20))))
    grid.set(qn('w:charSpace'), str(int(round((CHAR_PITCH - BODY) * 4096))))

    normal = doc.styles['Normal']             # 网格字距以 Normal 字号为基准
    normal.font.size = Pt(BODY)
    normal.font.name = LATIN_FONT
    normal.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), fonts["body"])
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = Pt(LINE)

    if page_number:
        doc.settings.odd_and_even_pages_header_footer = True
        for footer, align in ((s.footer, "right"), (s.even_page_footer, "left")):
            p = footer.paragraphs[0]
            p.alignment = ALIGN[align]
            p.paragraph_format.line_spacing = Pt(LINE)
            set_ind(p, right=1 if align == "right" else None,
                    left=1 if align == "left" else None, unit=14)
            add_run(p, "— ", "宋体", 14, latin="宋体")
            add_page_field(p)
            add_run(p, " —", "宋体", 14, latin="宋体")


def add_page_field(p):
    def fld(kind=None, instr=None, text=None):
        r = p.add_run(text or "")
        set_font(r, "宋体", 14, latin="宋体")
        if kind:
            fc = OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'), kind)
            r._r.append(fc)
        if instr:
            it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve')
            it.text = instr; r._r.append(it)
    fld("begin"); fld(instr=" PAGE "); fld("separate"); fld(text="1"); fld("end")


def build_header(doc, spec, fonts):
    last = None                               # 最后一个版头段落，红线挂在它下方
    top_lines = 0
    if spec.get("fenhao"):
        last = new_para(doc, "left"); add_run(last, spec["fenhao"], fonts["body"])
        top_lines += 1
    for key in ("miji", "jinji"):
        if spec.get(key):
            last = new_para(doc, "left"); add_run(last, spec[key], fonts["h1"])
            top_lines += 1

    if spec.get("red_header"):
        text, size = spec["red_header"], 40
        need = em_width(text) * size          # 按实际文字压缩；含占位符的，补齐后须重新导出
        scale = int(TEXT_W * 0.98 / need * 100) if need > TEXT_W * 0.98 else None
        # 发文机关标志上边缘距版心上缘 35mm ≈ 99 磅（扣除已占行与行内留白）
        before = max(0, 99.2 - top_lines * LINE - 8)
        last = new_para(doc, "center", line=52, space_before=before, snap=False)
        add_run(last, text, fonts["header"], size, True, RED, scale=max(scale or 100, 50))
    if spec.get("brief_header"):
        last = new_para(doc, "center", line=52, space_after=6, snap=False)
        add_run(last, spec["brief_header"], fonts["header"], 36, True, RED)
    if spec.get("issue_no"):
        last = new_para(doc, "center"); add_run(last, spec["issue_no"], fonts["body"])
    if spec.get("issuer_left") or spec.get("issuer_right"):
        last = new_para(doc, "left")
        set_ind(last, left=1)
        last.paragraph_format.tab_stops.add_tab_stop(
            Pt(TEXT_W - CHAR_PITCH), WD_TAB_ALIGNMENT.RIGHT)
        add_run(last, spec.get("issuer_left", "") + "\t" + spec.get("issuer_right", ""),
                fonts["body"])

    signer = spec.get("signer")
    if spec.get("wenhao") or signer:
        if spec.get("red_header"):
            blank(doc, 2)                     # 发文字号在发文机关标志下空二行
        if signer:
            last = new_para(doc, "left")
            set_ind(last, left=1)
            last.paragraph_format.tab_stops.add_tab_stop(
                Pt(TEXT_W - CHAR_PITCH), WD_TAB_ALIGNMENT.RIGHT)
            add_run(last, spec.get("wenhao", "") + "\t签发人：", fonts["body"])
            add_run(last, signer, "楷体_GB2312")   # 签发人姓名用楷体
        else:
            last = new_para(doc, "center"); add_run(last, spec["wenhao"], fonts["body"])

    has_header = bool(spec.get("red_header") or spec.get("brief_header"))
    if spec.get("red_line", has_header) and last is not None:
        bottom_border(last)                   # 发文字号之下 4mm 的红色分隔线
    return last is not None


def _node(tag, **attrs):
    node = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        node.set(qn("w:" + key), str(value))
    return node


class NativeNotes:
    """Document-local numbering across body and attachments. Leave plain documents alone."""

    def __init__(self, doc, fonts):
        self.doc, self.fonts = doc, fonts
        self.texts = {kind: [] for kind in NOTE_TYPES}

    def reference(self, paragraph, item):
        kind, text = next(iter(item.items()))
        texts = self.texts[kind]
        texts.append(text)
        if len(texts) == 1:
            styles = self.doc.styles
            ref = styles.add_style(kind.title() + " Reference", WD_STYLE_TYPE.CHARACTER)
            ref.font.superscript = True
            style = styles.add_style(kind.title() + " Text", WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = styles["Normal"]
            style.font.size = Pt(10.5)
            style.paragraph_format.line_spacing = Pt(16)
            style.paragraph_format.space_after = Pt(0)
            style.paragraph_format.space_before = Pt(0)
        run = paragraph.add_run(style=kind.title() + " Reference")
        run._r.append(_node(kind + "Reference", id=len(texts)))

    def _paragraph(self, note):
        p = Paragraph(_node("p"), self.doc)
        note.append(p._p)
        p._p.get_or_add_pPr().append(_node("snapToGrid", val=0))
        return p

    def finish(self, separate_imprint):
        # In settings.xml footnotePr precedes endnotePr, both precede compat.
        settings = self.doc.settings.element
        for kind, texts in self.texts.items():
            if not texts:
                continue
            content_type, rel, fmt, pos = NOTE_TYPES[kind]
            if separate_imprint and kind == "endnote":
                pos = "sectEnd"
            root = _node(kind + "s")
            props = _node(kind + "Pr")
            for tag, value in (("pos", pos), ("numFmt", fmt), ("numStart", 1),
                               ("numRestart", "continuous")):
                props.append(_node(tag, val=value))
            for idx, special in ((-1, "separator"), (0, "continuationSeparator")):
                props.append(_node(kind, id=idx))
                note = _node(kind, id=idx, type=special)
                root.append(note)
                p = self._paragraph(note)
                p.paragraph_format.line_spacing = Pt(12)
                p.add_run()._r.append(_node(special))
            settings.insert_element_before(props, "w:compat", "w:rsids")
            for idx, text in enumerate(texts, 1):
                note = _node(kind, id=idx)
                root.append(note)
                p = self._paragraph(note)
                p.style = kind.title() + " Text"
                p.add_run(style=kind.title() + " Reference")._r.append(_node(kind + "Ref"))
                add_run(p, " " + text, self.fonts["body"], 10.5)
            part = XmlPart(PackURI(f"/word/{kind}s.xml"), content_type,
                           root, self.doc.part.package)
            self.doc.part.relate_to(part, rel)


def render_blocks(doc, blocks, fonts, notes):
    for blk in blocks:
        if blk.get("pagebreak"):
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            continue
        if "plain" in blk:
            size = blk.get("size", BODY)
            p = new_para(doc, blk.get("align"), line=blk.get("line", LINE),
                         first_indent=None if blk.get("no_indent") else 2)
            color = RED if blk.get("color") == "red" else None
            add_run(p, blk["plain"], blk.get("font", fonts["body"]),
                    size, blk.get("bold", False), color)
            continue
        head_key = next((k for k in HEADINGS if k in blk), None)
        p = new_para(doc, "justify", first_indent=2)
        if head_key:
            add_run(p, blk[head_key], fonts[head_key], bold=(head_key == "h3"))
        for item in blk.get("runs", [blk.get("text", "")]):
            if isinstance(item, dict):
                notes.reference(p, item)
            elif item:
                add_run(p, item, fonts["body"])


def render_title(doc, text, fonts, new_page=False):
    p = new_para(doc, "center", line=36, snap=False)
    if new_page:
        p.paragraph_format.page_break_before = True
    add_run(p, text, fonts["title"], 22, True)


def render_fujian(doc, items, fonts):
    """附件说明：正文下空一行、左空二字；回行与附件名称首字对齐。"""
    if not items:
        return
    blank(doc)
    if len(items) == 1:
        p = new_para(doc, "justify"); set_ind(p, left=5, hanging=3)
        add_run(p, "附件：" + items[0], fonts["body"])
        return
    for n, name in enumerate(items, 1):
        p = new_para(doc, "justify")
        if n < len(items):
            # 尽量保持整组说明同页。末项与署名、日期的衔接由 render_signoff 处理。
            p.paragraph_format.keep_with_next = True
        if n == 1:
            set_ind(p, left=5.75, hanging=3.75)
            add_run(p, "附件：%d.%s" % (n, name), fonts["body"])
        else:
            set_ind(p, left=5.75, hanging=0.75)
            add_run(p, "%d.%s" % (n, name), fonts["body"])


def render_attendees(doc, spec, fonts):
    rows = [(k, spec[k]) for k in ("chuxi", "liexi", "qingjia") if spec.get(k)]
    label = {"chuxi": "出席", "liexi": "列席", "qingjia": "请假"}
    for i, (k, names) in enumerate(rows):
        if i == 0:
            blank(doc)
        p = new_para(doc, "justify"); set_ind(p, left=5, hanging=3)
        add_run(p, label[k] + "：", fonts["h1"])
        add_run(p, names, fonts["body"])


def render_signoff(doc, spec, fonts):
    """署名与成文日期（GB/T 9704-2012 7.3.5）。
    加盖印章：成文日期右空四字，署名以成文日期为准居中；正文下留两行给印章。
    不加盖印章：署名右空二字，成文日期首字比署名首字右移二字（日期更长时署名右移）。
    用右缩进而非尾部空格定位——右对齐段落的尾部空格 Word 不计宽度。"""
    name, date = spec.get("signoff_name"), spec.get("signoff_date")
    if not (name or date):
        return
    nw, dw = em_width(name or ""), em_width(date or "")
    # 正文末段与署名、日期同页（印章不得孤悬无正文的页面）
    if doc.paragraphs:
        doc.paragraphs[-1].paragraph_format.keep_with_next = True
    seal = spec.get("seal", True)
    for _ in range(2 if seal else 1):
        new_para(doc).paragraph_format.keep_with_next = True
    if seal:
        pd = 4
        pn = pd + (dw - nw) / 2 if date else 4
    else:
        pn, pd = 2, nw - dw
        if date and pd < 2:
            pd, pn = 2, dw + 4 - nw
    if name:
        p = new_para(doc, "right"); set_ind(p, right=max(pn, 0))
        p.paragraph_format.keep_with_next = bool(date)
        add_run(p, name, fonts["body"])
    if date:
        p = new_para(doc, "right"); set_ind(p, right=max(pd, 0))
        add_run(p, date, fonts["body"])


def _has_imprint(spec):
    return any(spec.get(k) for k in ("chaosong", "fensong", "yinfa_org", "yinfa_date"))


def render_banji(doc, spec, fonts):
    """版记：单格浮动表格锚定在版心底部，首末条粗线（表格上下框）、中间细线（印发行
    段落上框）（GB/T 9704-2012 7.4）。只用一行且禁止跨页拆分——放不下时整块移到
    下一页，不会出现抄送与印发分居两页。"""
    cc_key = "chaosong" if spec.get("chaosong") else ("fensong" if spec.get("fensong") else None)
    has_yinfa = bool(spec.get("yinfa_org") or spec.get("yinfa_date"))
    rows = ([cc_key] if cc_key else []) + (["yinfa"] if has_yinfa else [])
    if not rows:
        return
    w_twips = str(int(round(TEXT_W * 20)))
    tbl = doc.add_table(rows=1, cols=1)
    t = tbl._tbl
    tblPr = t.tblPr
    for child in list(tblPr):
        tblPr.remove(child)

    def el(tag, **attrs):
        e = OxmlElement(tag)
        for k, v in attrs.items():
            e.set(qn('w:' + k), v)
        return e
    tblPr.append(el('w:tblpPr', vertAnchor='margin', tblpYSpec='bottom',
                    horzAnchor='margin', tblpXSpec='center'))
    tblPr.append(el('w:tblW', w=w_twips, type='dxa'))
    borders = el('w:tblBorders')
    for side, sz in (("top", "8"), ("left", None), ("bottom", "8"), ("right", None),
                     ("insideH", None), ("insideV", None)):
        borders.append(el('w:' + side, val='single', sz=sz, space='0', color='000000')
                       if sz else el('w:' + side, val='nil'))
    tblPr.append(borders)
    tblPr.append(el('w:tblLayout', type='fixed'))
    mar = el('w:tblCellMar')
    for side in ("left", "right"):
        mar.append(el('w:' + side, w='0', type='dxa'))
    tblPr.append(mar)
    for gc in t.tblGrid.findall(qn('w:gridCol')):
        gc.set(qn('w:w'), w_twips)
    tbl.rows[0]._tr.get_or_add_trPr().append(el('w:cantSplit'))

    cell = tbl.rows[0].cells[0]
    for i, kind in enumerate(rows):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.paragraph_format.line_spacing = Pt(LINE)
        if kind in ("chaosong", "fensong"):
            label = "抄送" if kind == "chaosong" else "分送"
            names = spec[kind].rstrip("，,；;")
            if not names.endswith("。"):
                names += "。"
            set_ind(p, left=4, right=1, hanging=3, unit=14)   # 左右各空一字，回行与冒号后首字对齐
            add_run(p, label + "：" + names, fonts["body"], 14)
        else:
            date = spec.get("yinfa_date", "")
            if date and not date.endswith("印发"):
                date += "印发"
            if i > 0:                         # 中间细线：段落上框，段落不设缩进才能通栏
                pPr = p._p.get_or_add_pPr()
                pbdr = el('w:pBdr')
                pbdr.append(el('w:top', val='single', sz='6', space='0', color='000000'))
                pPr.append(pbdr)
            stops = p.paragraph_format.tab_stops   # 用制表位代替缩进实现左右各空一字
            stops.add_tab_stop(Pt(14), WD_TAB_ALIGNMENT.LEFT)
            stops.add_tab_stop(Pt(TEXT_W - 14), WD_TAB_ALIGNMENT.RIGHT)
            add_run(p, "\t" + spec.get("yinfa_org", "") + "\t" + date, fonts["body"], 14)
    tail = new_para(doc, line=1)              # 表格后须有段落；压到 1 磅避免多出一页
    add_run(tail, "", fonts["body"], 1)


def build(spec):
    return _build_document(prepare_spec(spec))


def _build_document(spec):
    fonts = dict(DEFAULT_FONTS); fonts.update(spec.get("fonts", {}))
    global LATIN_FONT
    LATIN_FONT = fonts["latin"]

    doc = Document()
    setup_page(doc, fonts, spec.get("page_number", True))
    has_header = build_header(doc, spec, fonts)

    if spec.get("title"):
        if has_header:
            blank(doc, 2)                     # 标题在红色分隔线下空二行
        render_title(doc, spec["title"], fonts)
    if spec.get("zhusong"):
        blank(doc)                            # 主送机关在标题下空一行
        p = new_para(doc, "justify")
        add_run(p, spec["zhusong"], fonts["body"])
    elif spec.get("title") or has_header:
        blank(doc)                            # 无主送（纪要、简报等）时正文前空一行

    notes = NativeNotes(doc, fonts)
    render_blocks(doc, spec.get("body", []), fonts, notes)
    render_fujian(doc, spec.get("fujian"), fonts)
    render_attendees(doc, spec, fonts)
    render_signoff(doc, spec, fonts)

    if spec.get("fuzhu"):
        p = new_para(doc, "justify", first_indent=2)
        add_run(p, spec["fuzhu"], fonts["body"])

    for att in spec["attachments"]:
        if att["label"]:
            # 直接让页标在新页首行开始，避免独立分页段占用附件第一行。
            p = new_para(doc, "left")
            p.paragraph_format.page_break_before = True
            add_run(p, att["label"], fonts["h1"])
            blank(doc)
        render_title(doc, att["title"], fonts, new_page=not att["label"])
        blank(doc)
        render_blocks(doc, att["body"], fonts, notes)

    # Floating tables at the bottom margin do not reliably reserve space for
    # Word's footnote area. Keep notes in section one and the imprint on its own page.
    separate = any(notes.texts.values()) and _has_imprint(spec)
    notes.finish(separate)
    if separate:
        doc.add_section(WD_SECTION.NEW_PAGE)
        boundary = doc.paragraphs[-1]
        boundary.paragraph_format.line_spacing = Pt(1)
        boundary._p.get_or_add_pPr().insert(0, _node("snapToGrid", val=0))
    render_banji(doc, spec, fonts)
    return doc


def _expected_blocks(blocks, path):
    for i, block in enumerate(blocks):
        text = "".join(block.get(k, "") for k in (*HEADINGS, "text", "plain"))
        text += "".join(item for item in block.get("runs", []) if isinstance(item, str))
        if text:
            yield f"{path}[{i}]", text


def _expected_paragraphs(spec):
    """Independent content projection to catch omissions, swaps and repeated text loss."""
    for key in ("fenhao", "miji", "jinji", "red_header", "brief_header", "issue_no"):
        if spec.get(key):
            yield key, spec[key]
    if spec.get("issuer_left") or spec.get("issuer_right"):
        yield "issuer_left/issuer_right", spec.get("issuer_left", "") + "\t" + spec.get("issuer_right", "")
    if spec.get("signer"):
        yield "wenhao/signer", spec.get("wenhao", "") + "\t签发人：" + spec["signer"]
    elif spec.get("wenhao"):
        yield "wenhao", spec["wenhao"]
    for key in ("title", "zhusong"):
        if spec.get(key):
            yield key, spec[key]
    yield from _expected_blocks(spec.get("body", []), "body")
    for i, name in enumerate(spec["fujian"]):
        prefix = "附件：" if i == 0 else ""
        number = f"{i + 1}." if len(spec["fujian"]) > 1 else ""
        yield f"fujian[{i}]", prefix + number + name
    for key, label in (("chuxi", "出席"), ("liexi", "列席"), ("qingjia", "请假")):
        if spec.get(key):
            yield key, label + "：" + spec[key]
    for key in ("signoff_name", "signoff_date", "fuzhu"):
        if spec.get(key):
            yield key, spec[key]
    for att in spec["attachments"]:
        loc = att["source"]
        if att["label"]:
            yield loc + ".label", att["label"]
        yield loc + ".title", att["title"]
        yield from _expected_blocks(att["body"], loc + ".body")


def _expected_banji(spec):
    for key, label in (("chaosong", "抄送"), ("fensong", "分送")):
        if spec.get(key):
            names = spec[key].rstrip("，,；;")
            yield key, label + "：" + names + ("" if names.endswith("。") else "。")
    if spec.get("yinfa_org") or spec.get("yinfa_date"):
        date = spec.get("yinfa_date", "")
        if date and not date.endswith("印发"):
            date += "印发"
        yield "yinfa_org/yinfa_date", "\t" + spec.get("yinfa_org", "") + "\t" + date


def _compare_paragraphs(expected, paragraphs, section):
    # Some python-docx versions expose a standalone page break as a newline.
    actual = (p.text for p in paragraphs if p.text and
              not p._p.xpath('./w:r/w:br[@w:type="page"]'))
    for path, text in expected:
        if next(actual, None) != text.replace("\r", "\n"):
            raise ValueError(f"回读核验失败，{path} 文字或顺序不一致")
    if next(actual, None) is not None:
        raise ValueError(f"回读核验失败，{section} 出现未预期的段落")


def _verify_notes(doc, spec):
    """Match each marker to its paragraph, character offset and native note text."""
    parts = [("body", spec.get("body", []))]
    parts.extend((a["source"] + ".body", a["body"]) for a in spec["attachments"])
    annotated = {f"{base}[{i}]": b for base, blocks in parts
                 for i, b in enumerate(blocks) if "runs" in b}
    expected = {k: [] for k in NOTE_TYPES}
    tags = {qn("w:" + k + "Reference"): k for k in NOTE_TYPES}
    paths = iter(name for name, _ in _expected_paragraphs(spec))
    for para in doc.paragraphs:
        page = para._p.xpath('./w:r/w:br[@w:type="page"]')
        name = next(paths, "") if para.text and not page else ""
        want, got = [], []
        if name in annotated:
            block = annotated[name]
            offset = sum(len(block.get(key, "")) for key in HEADINGS)
            for i, item in enumerate(block["runs"]):
                if isinstance(item, str):
                    offset += len(item)
                    continue
                kind, text = next(iter(item.items()))
                expected[kind].append((f"{name}.runs[{i}].{kind}", text))
                want.append((offset, kind, str(len(expected[kind]))))
        if want or para._p.xpath('.//w:footnoteReference | .//w:endnoteReference'):
            offset = 0
            for elem in para._p.iter():
                if elem.tag in tags:
                    got.append((offset, tags[elem.tag], elem.get(qn("w:id"))))
                elif elem.tag == qn("w:t"):
                    offset += len(elem.text or "")
                elif elem.tag in (qn("w:br"), qn("w:cr"), qn("w:tab")):
                    offset += 1
        if want != got:
            raise ValueError(f"回读核验失败，{name} 注释位置或编号不一致")
    for kind, entries in expected.items():
        mime, rel, fmt, pos = NOTE_TYPES[kind]
        if kind == "endnote" and _has_imprint(spec):
            pos = "sectEnd"
        links = [r for r in doc.part.rels.values() if r.reltype == rel]
        if len(links) != int(bool(entries)) or any(r.is_external for r in links):
            raise ValueError(f"回读核验失败，{kind} 关联不一致")
        if not entries:
            continue
        part = links[0].target_part
        root = parse_xml(part.blob)
        if part.content_type != mime or root.tag != qn("w:" + kind + "s"):
            raise ValueError(f"回读核验失败，{kind} 部件类型不符")
        props = doc.settings.element.find(qn("w:" + kind + "Pr"))
        for key, value in (("pos", pos), ("numFmt", fmt), ("numRestart", "continuous"), ("numStart", "1")):
            node = props.find(qn("w:" + key)) if props is not None else None
            if node is None or node.get(qn("w:val")) != value:
                raise ValueError(f"回读核验失败，{kind} 的 {key} 设置不符")
        notes = {n.get(qn("w:id")): n for n in root.findall(qn("w:" + kind))}
        if len(notes) != len(entries) + 2 or len(root) != len(notes):
            raise ValueError(f"回读核验失败，{kind} 编号重复或数量异常")
        for i, (field, value) in enumerate(entries, 1):
            n = notes.get(str(i))
            if n is None or len(list(n.iter(qn("w:" + kind + "Ref")))) != 1:
                raise ValueError(f"回读核验失败，{field} 缺失或引用异常")
            lines = [Paragraph(p, doc).text for p in n.findall(qn("w:p"))]
            if lines != [" " + value.replace("\r", "\n")]:
                raise ValueError(f"回读核验失败，{field} 注文不一致")


def verify_saved(path, spec):
    """Compare the saved DOCX to the prepared input, including the floating footer table."""
    doc = Document(path)
    _compare_paragraphs(_expected_paragraphs(spec), doc.paragraphs, "正文")
    cells = (p for table in doc.tables for row in table.rows for cell in row.cells
             for p in cell.paragraphs)
    _compare_paragraphs(_expected_banji(spec), cells, "版记")
    _verify_notes(doc, spec)


def save_verified(spec, out, *, strict=False):
    """Commit only a verified document. On any failure preserve the previous file."""
    prepared = prepare_spec(spec, strict=strict)
    doc = _build_document(prepared)
    directory = os.path.dirname(os.path.abspath(out))
    os.makedirs(directory, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=directory, suffix=".docx", delete=False) as tmp:
        path = tmp.name
    try:
        doc.save(path)
        verify_saved(path, prepared)
        os.replace(path, out)
    finally:
        if os.path.exists(path):
            os.remove(path)


NOTES_DEMO = {
    "output": "outputs/示例-公文核稿与注释.docx",
    "title": "公文核稿中的附注、脚注和尾注",
    "body": [
        {"plain": "业务学习材料", "align": "center", "no_indent": True, "size": 14},
        {"h1": "一、哪些内容应当留在正文里"},
        {"runs": ["核稿时，应检查引文和数字是否准确", {"endnote": "《党政机关公文处理工作条例》第二十条第（四）项。"},
                  "。涉及办理对象、截止日期和审批条件的内容，宜在正文里直接写明。"]},
        {"h1": "二、什么时候使用公文附注"},
        {"runs": ["说明印发传达范围等事项，可使用公文附注",
                  {"endnote": "《党政机关公文处理工作条例》第九条第（十四）项及 GB/T 9704—2012《党政机关公文格式》第 7.3.6 条。"},
                  "。如有附注，在成文日期下一行左空二字，加圆括号编排。"]},
        {"h1": "三、怎样给研究材料加注"},
        {"runs": ["解释统计口径时，可在指标后加脚注",
                  {"footnote": "例如，“人次”允许同一个人多次计入，不能直接视为去重人数。"},
                  "。读者需要集中查阅的文件出处可列为尾注。"]},
        {"runs": ["注释随相关文字移动，改稿后还要复核原始材料",
                  {"footnote": "先核对统计时点、对象和单位，再检查正文结论是否仍有依据。"},
                  "，确认原注仍能支持修改后的表述。"]},
    ],
}


DEMO = {
    "output": "outputs/示例-经费请示讨论稿.docx",
    "red_header": "【待补：发文机关】文件",
    "wenhao": "【待补：发文字号】",
    "signer": "【待补：签发人】",
    "title": "【待补：发文机关】关于追加\n场馆维修经费的请示\n（讨论稿）",
    "zhusong": "【待补：有权审批的上级机关】：",
    "body": [
        {"text": "为解决【待补：场馆存在的问题】，拟开展【待补：维修范围和内容】。"},
        {"text": "项目经费初步估算约为【待补：估算总额】万元。现有资金安排及缺口详见附件。"},
        {"text": "现申请追加场馆维修经费【待补：本次申请追加金额】万元。"},
        {"text": "妥否，请批复。"}
    ],
    "attachments": [{
        "title": "场馆维修经费测算说明",
        "body": [
            {"text": "测算依据及口径：【待补：依据、范围、单价及数量】。"},
            {"text": "初步估算总额约为【待补：估算总额】万元。"},
            {"text": "已安排及其他已落实资金合计【待补：可用金额】万元。"},
            {"text": "预计资金缺口约为【待补：预计缺口】万元。"},
            {"text": "本次申请追加【待补：本次申请追加金额】万元。"}
        ]
    }],
    "signoff_name": "【待补：发文机关】",
    "signoff_date": "【待补：成文日期】",
    "fuzhu": "（联系人：【待补：姓名】　电话：【待补：联系电话】）",
    "yinfa_org": "【待补：印发机关】",
    "yinfa_date": "【待补：印发日期】"
}


def _annotation_targets(body, requests):
    """Find exact matches first. Split runs right-to-left only after all anchors are unique."""
    paragraphs = list(body.iter(qn("w:p")))
    text = ["".join(t.text or "" for t in p.iter(qn("w:t"))) for p in paragraphs]
    groups = {}
    for i, req in enumerate(requests):
        path = f"annotations[{i}]"
        check_object(req, path, {"after", *NOTE_TYPES})
        after = req.get("after")
        check_text(after, path + ".after", required=True)
        item = {k: req[k] for k in NOTE_TYPES if k in req}
        if len(item) != 1:
            raise ValueError(f"{path} 只可选 footnote 或 endnote 一项")
        kind, value = next(iter(item.items()))
        check_text(value, path + "." + kind, required=True)
        hits = [(j, m.start() + len(after)) for j, line in enumerate(text)
                for m in re.finditer("(?=" + re.escape(after) + ")", line)]
        if len(hits) != 1:
            raise ValueError(f"{path}.after 在正文中匹配 {len(hits)} 次，请给出唯一的连续文字")
        j, end = hits[0]
        p = paragraphs[j]
        if p.getparent() is not body or any(e.tag not in {qn("w:pPr"), qn("w:r"),
                qn("w:proofErr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")} for e in p):
            raise ValueError(f"{path}.after 所在段落含复杂结构，请在 Word 副本中增注")
        used = 0
        for t in p.iter(qn("w:t")):
            if used + len(t.text or "") >= end:
                r = t.getparent()
                if r.getparent() is not p or len(r.findall(qn("w:t"))) != 1 or any(
                        e.tag not in (qn("w:rPr"), qn("w:t")) for e in r):
                    raise ValueError(f"{path}.after 不能安全拆分此文字单元")
                groups.setdefault((j, end), (r, end - used, []))[2].append(item)
                break
            used += len(t.text or "")
    return [groups[key] for key in sorted(groups)]


def _splice_marker(run, offset, markers):
    text = run.find(qn("w:t"))
    if offset < len(text.text):
        right = deepcopy(run)
        rt = right.find(qn("w:t"))
        rt.text, text.text = text.text[offset:], text.text[:offset]
        for node in (text, rt):
            node.set(qn("xml:space"), "preserve")
        run.addnext(right)
    for marker in reversed(markers):
        run.addnext(marker)


def _xml_bytes(root):
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def annotate_copy(source, spec, out):
    """Add notes to an existing DOCX without rebuilding the source from paragraph text."""
    check_object(spec, "$", {"annotations", "output"})
    requests = spec.get("annotations")
    if not isinstance(requests, list) or not requests:
        raise ValueError("annotations 应为非空增注数组")
    if os.path.exists(out) or os.path.normcase(os.path.realpath(source)) == os.path.normcase(os.path.realpath(out)):
        raise ValueError("原稿增注请另选尚不存在的输出文件名")
    with ZipFile(source) as z:
        names = z.namelist()
        required = {"word/document.xml", "word/styles.xml", "word/settings.xml",
                    "[Content_Types].xml", "word/_rels/document.xml.rels"}
        if (not required.issubset(names) or len(names) != len(set(names)) or
                any(n.lower().startswith("_xmlsignatures/") or n.lower().endswith("vbaproject.bin") for n in names)):
            raise ValueError("仅支持未签名、无宏的标准 DOCX 文件")
        data = {n: z.read(n) for n in names}
    xml = {k: parse_xml(data[k]) for k in required}
    main = xml["word/document.xml"]
    settings = xml["word/settings.xml"]
    if main.tag != qn("w:document") or any(settings.find(qn("w:" + tag)) is not None
            for tag in ("documentProtection", "writeProtection", "trackRevisions")):
        raise ValueError("原稿格式、保护或修订状态需要在 Word 副本中核对")
    if any(main.find(".//" + qn("w:" + tag)) is not None
           for tag in ("ins", "del", "moveFrom", "moveTo", "altChunk")):
        raise ValueError("原稿含修订或外部内容，请在 Word 副本中核对")
    if main.xpath('.//w:tblpPr[@w:tblpYSpec="bottom"]'):
        raise ValueError("原稿有底部浮动表格，增注可能遮挡版记。请在 Word 副本中处理或用新稿模式分节排版")
    targets = _annotation_targets(main.body, requests)
    # Reuse the new-document writer for the added note bodies, markers and styles.
    sample = build({"body": [{"runs": ["x", *items]} for _, _, items in targets]})
    markers = [[run._r for run in p.runs[1:]] for p in sample.paragraphs]
    rels = xml["word/_rels/document.xml.rels"]
    types = xml["[Content_Types].xml"]
    styles = xml["word/styles.xml"]
    existing = {s.get(qn("w:styleId")) for s in styles}
    touched = {"word/document.xml"}
    for kind, (mime, rel, _, _) in NOTE_TYPES.items():
        path = f"word/{kind}s.xml"
        targets_for_kind = [a for a in rels if a.get("Type") == rel]
        if path in data or targets_for_kind:
            if (path not in data or len(targets_for_kind) != 1 or
                    targets_for_kind[0].get("Target") not in (kind + "s.xml", "/" + path)
                    or targets_for_kind[0].get("TargetMode") == "External"):
                raise ValueError(f"原稿 {kind} 的关联异常，已停止")
            xml[path] = parse_xml(data[path])
            if xml[path].tag != qn("w:" + kind + "s"):
                raise ValueError(f"原稿 {kind} 部件类型不符")
        if not any(r.reltype == rel for r in sample.part.rels.values()):
            continue
        generated = sample.part.part_related_by(rel).element
        if path not in data:
            rid = 1
            while any(r.get("Id") == f"rId{rid}" for r in rels):
                rid += 1
            etree.SubElement(rels, rels[0].tag, Id=f"rId{rid}", Type=rel, Target=kind + "s.xml")
            etree.SubElement(types, "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
                             PartName="/" + path, ContentType=mime)
            touched.update(("word/_rels/document.xml.rels", "[Content_Types].xml"))
            xml[path] = _node(kind + "s")
            for n in generated:
                if n.get(qn("w:type")) is not None:
                    xml[path].append(deepcopy(n))
            prop = qn("w:" + kind + "Pr")
            if settings.find(prop) is None:
                settings.insert_element_before(deepcopy(sample.settings.element.find(prop)),
                    *(["w:endnotePr"] if kind == "footnote" else []), "w:compat", "w:rsids", "m:mathPr")
                touched.add("word/settings.xml")
        for suffix in ("Reference", "Text"):
            sid = kind.title() + suffix
            if sid not in existing:
                styles.append(deepcopy(sample.styles[kind.title() + " " + suffix].element))
                touched.add("word/styles.xml")
        part = xml[path]
        last = max([0] + [int(e.get(qn("w:id"))) for e in part.findall(qn("w:" + kind))])
        for n in generated:
            if n.get(qn("w:type")) is None:
                added = deepcopy(n)
                added.set(qn("w:id"), str(last + int(n.get(qn("w:id")))))
                part.append(added)
        for row in markers:
            for r in row:
                m = r.find(qn("w:" + kind + "Reference"))
                if m is not None:
                    m.set(qn("w:id"), str(last + int(m.get(qn("w:id")))))
        touched.add(path)
    for (run, offset, _), row in reversed(list(zip(targets, markers))):
        _splice_marker(run, offset, row)
    for part in touched:
        data[part] = _xml_bytes(xml[part])
    # Create exclusively. A failed check cannot overwrite the input or a pre-existing output.
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "xb") as stream:
        try:
            with ZipFile(stream, "w", ZIP_DEFLATED) as z:
                for filename, payload in data.items():
                    z.writestr(filename, payload)
            stream.flush()
            with ZipFile(out) as z:
                if set(z.namelist()) != set(data) or any(z.read(k) != v for k, v in data.items()):
                    raise ValueError("增注稿回读核验失败")
            Document(out)
        except BaseException:
            stream.close()
            os.remove(out)
            raise


def main():
    ap = argparse.ArgumentParser(description="通用公文 → Word 导出器")
    ap.add_argument("spec", nargs="?", help="JSON 规格文件路径")
    ap.add_argument("-o", "--out", help="覆盖输出路径")
    ap.add_argument("--source-docx", help="在现有 DOCX 副本中按唯一文字增注，须另存")
    demos = ap.add_mutually_exclusive_group()
    demos.add_argument("--demo", metavar="PATH", help="写一份示例 JSON 到 PATH")
    demos.add_argument("--demo-notes", metavar="PATH", help="生成脚注与尾注的混排示例 JSON")
    ap.add_argument("--strict", action="store_true", help="顶层未知字段也中止导出")
    args = ap.parse_args()

    if args.demo or args.demo_notes:
        if args.source_docx:
            ap.error("示例模式与 --source-docx 不能一起使用")
        example = args.demo or args.demo_notes
        with open(example, "w", encoding="utf-8") as f:
            json.dump(NOTES_DEMO if args.demo_notes else DEMO, f, ensure_ascii=False, indent=2)
        print("DEMO written:", example); return

    if not args.spec:
        ap.error("需要提供 JSON 规格文件（或用 --demo 生成示例）")

    try:
        with open(args.spec, "r", encoding="utf-8-sig") as f:
            spec = load_spec(f)
        check_object(spec, "$")
        out = args.out or spec.get("output")
        check_text(out, "output（或 -o）", required=True)
        if os.path.normcase(os.path.realpath(args.spec)) == os.path.normcase(os.path.realpath(out)):
            raise ValueError("output 必须与输入 JSON 分开")
        if args.source_docx:
            annotate_copy(args.source_docx, spec, out)
        else:
            save_verified(spec, out, strict=args.strict)
    except (OSError, ValueError, BadZipFile, PackageNotFoundError, OverflowError) as exc:
        ap.error(str(exc))
    print("SAVED:", out)


if __name__ == "__main__":
    main()
