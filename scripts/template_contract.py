#!/usr/bin/env python3
"""Template-understanding core for template-constrained DOCX workflows.

The module deliberately separates deterministic OOXML evidence extraction from
agent-authored content.  It computes effective paragraph/run formatting,
extracts visible/comment requirements, infers conservative semantic roles, and
compiles a provenance-carrying template contract.
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

try:
    import yaml
except ImportError:  # pragma: no cover - runtime normally bundles PyYAML
    yaml = None


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
}

PROTECTED_PARTS = [
    "word/styles.xml",
    "word/numbering.xml",
    "word/settings.xml",
    "word/fontTable.xml",
    "word/theme/theme1.xml",
]

SOURCE_PRIORITY = {
    "user_override": 1,
    "explicit_requirement": 2,
    "comment_requirement": 3,
    "repeated_exemplar": 4,
    "named_style": 5,
    "single_exemplar": 6,
    "word_default": 7,
}

CHINESE_SIZE_PT = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

FONT_ALIASES = {
    "楷体gb2312": "楷体_GB2312",
    "楷体_gb2312": "楷体_GB2312",
    "仿宋gb2312": "仿宋_GB2312",
    "仿宋_gb2312": "仿宋_GB2312",
    "方正小标宋简体": "方正小标宋简体",
}

FORMAT_KEYWORDS = re.compile(
    r"格式要求|填写说明|总体要求|排版|字体|字号|[初小一二三四五六七八]号|"
    r"黑体|宋体|仿宋|楷体|标宋|Arial|Times New Roman|磅|行距|段前|段后|"
    r"页边距|边距|居中|两端对齐|左对齐|右对齐|首行缩进|页眉|页脚|页码",
    re.I,
)

ROLE_PATTERNS = [
    ("title_en", re.compile(r"英文(?:封面)?题目|英文标题")),
    ("abstract_zh", re.compile(r"中文摘要")),
    ("abstract_en", re.compile(r"英文摘要|Abstract内容", re.I)),
    ("cover_label", re.compile(r"封面栏目|栏目名称")),
    ("cover_value", re.compile(r"栏目内容")),
    ("cover_logo", re.compile(r"校徽|校名标志")),
    ("cover_footer", re.compile(r"版权标识|部门版权")),
    ("cover_date", re.compile(r"完成日期")),
    ("toc_title", re.compile(r"目录[”\"']?二字|目录标题")),
    ("toc_entry", re.compile(r"目录内容|目录条目")),
    ("title", re.compile(r"封面标题|文档标题|论文标题|中文题目|题目采用|项目名称标题|主标题")),
    ("heading_3", re.compile(r"三级标题|三层标题|第三级标题")),
    ("heading_2", re.compile(r"二级标题|二层标题|第二级标题|节标题")),
    ("heading_1", re.compile(r"一级标题|一层标题|第一级标题|章标题")),
    ("table_header", re.compile(r"表头|表格标题行")),
    ("table_body", re.compile(r"表格正文|表内正文|表格内容")),
    ("caption", re.compile(r"图题|图注|表题|表注|题注")),
    ("toc", re.compile(r"目录")),
    ("page_number", re.compile(r"页码")),
    ("header", re.compile(r"页眉")),
    ("footer", re.compile(r"页脚")),
    ("body", re.compile(r"正文|主体文字|正文内容")),
]


def qn(name: str) -> str:
    prefix, local = name.split(":", 1)
    return f"{{{NS[prefix]}}}{local}"


def local_name(value: str | ET.Element) -> str:
    tag = value.tag if isinstance(value, ET.Element) else value
    return tag.rsplit("}", 1)[-1]


def attr_local(element: ET.Element | None, name: str, default: Any = None) -> Any:
    if element is None:
        return default
    for key, value in element.attrib.items():
        if local_name(key) == name:
            return value
    return default


def word_bool(element: ET.Element | None, default: bool = True) -> bool | None:
    if element is None:
        return None
    raw = attr_local(element, "val")
    if raw is None:
        return default
    return str(raw).lower() not in {"0", "false", "off", "no"}


def normalize_font_name(value: str | None) -> str | None:
    if not value:
        return None
    value = value.strip().split(";", 1)[0].strip()
    return FONT_ALIASES.get(value.lower(), value)


def round_num(value: float | int, digits: int = 3) -> float:
    return round(float(value), digits)


def half_points(value: str | None) -> float | None:
    try:
        return round_num(int(value) / 2)
    except (TypeError, ValueError):
        return None


def twips_to_pt(value: str | None) -> float | None:
    try:
        return round_num(int(value) / 20)
    except (TypeError, ValueError):
        return None


def twips_to_cm(value: str | None) -> float | None:
    try:
        return round_num(int(value) / 1440 * 2.54)
    except (TypeError, ValueError):
        return None


def text_of(element: ET.Element | None) -> str:
    if element is None:
        return ""
    parts = []
    for node in element.iter():
        if local_name(node) in {"t", "delText", "instrText"} and node.text:
            parts.append(node.text)
        elif local_name(node) in {"br", "cr"}:
            parts.append("\n")
        elif local_name(node) == "tab":
            parts.append("\t")
    return "".join(parts)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def merge_props(*sources: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for source in sources:
        source = source or {}
        # OOXML stores exact/at-least line spacing and automatic multiple line
        # spacing in the same w:spacing/@w:line slot.  A more specific layer
        # therefore replaces, rather than supplements, the inherited mode.
        line_rule = source.get("paragraph.spacing.line_rule")
        if line_rule in {"exact", "atLeast"} or "paragraph.spacing.line_pt" in source:
            out.pop("paragraph.spacing.line_multiple", None)
        if line_rule == "auto" or "paragraph.spacing.line_multiple" in source:
            out.pop("paragraph.spacing.line_pt", None)
        for key, value in source.items():
            if value is not None:
                out[key] = deepcopy(value)
    return out


def extract_rpr(rpr: ET.Element | None) -> dict[str, Any]:
    if rpr is None:
        return {}
    out: dict[str, Any] = {}
    fonts = rpr.find("w:rFonts", NS)
    if fonts is not None:
        for key, value in fonts.attrib.items():
            name = local_name(key)
            if name in {"ascii", "hAnsi", "eastAsia", "cs"}:
                normalized = normalize_font_name(value)
                if normalized:
                    out[f"run.font.{name}"] = normalized
            elif name in {"asciiTheme", "hAnsiTheme", "eastAsiaTheme", "csTheme"}:
                out[f"run.font_theme.{name}"] = value
    size = half_points(attr_local(rpr.find("w:sz", NS), "val"))
    size_cs = half_points(attr_local(rpr.find("w:szCs", NS), "val"))
    if size is not None:
        out["run.size_pt"] = size
    if size_cs is not None:
        out["run.size_cs_pt"] = size_cs
    for tag, key in [("b", "run.bold"), ("i", "run.italic"), ("caps", "run.caps"), ("smallCaps", "run.small_caps")]:
        node = rpr.find(f"w:{tag}", NS)
        if node is not None:
            out[key] = word_bool(node)
    underline = rpr.find("w:u", NS)
    if underline is not None:
        out["run.underline"] = attr_local(underline, "val", "single")
    color = rpr.find("w:color", NS)
    if color is not None and attr_local(color, "val"):
        out["run.color"] = attr_local(color, "val")
    lang = rpr.find("w:lang", NS)
    if lang is not None:
        for key, value in lang.attrib.items():
            out[f"run.language.{local_name(key)}"] = value
    rstyle = rpr.find("w:rStyle", NS)
    if rstyle is not None and attr_local(rstyle, "val"):
        out["run.style_id"] = attr_local(rstyle, "val")
    return out


def extract_ppr(ppr: ET.Element | None) -> dict[str, Any]:
    if ppr is None:
        return {}
    out: dict[str, Any] = {}
    style = ppr.find("w:pStyle", NS)
    if style is not None and attr_local(style, "val"):
        out["paragraph.style_id"] = attr_local(style, "val")
    align = ppr.find("w:jc", NS)
    if align is not None and attr_local(align, "val"):
        out["paragraph.alignment"] = attr_local(align, "val")
    spacing = ppr.find("w:spacing", NS)
    if spacing is not None:
        for attr_name, prop in [("before", "before_pt"), ("after", "after_pt")]:
            value = twips_to_pt(attr_local(spacing, attr_name))
            if value is not None:
                out[f"paragraph.spacing.{prop}"] = value
        line_raw = attr_local(spacing, "line")
        line_rule = attr_local(spacing, "lineRule", "auto")
        if line_raw is not None:
            out["paragraph.spacing.line_rule"] = line_rule
            try:
                if line_rule in {"exact", "atLeast"}:
                    out["paragraph.spacing.line_pt"] = round_num(int(line_raw) / 20)
                else:
                    out["paragraph.spacing.line_multiple"] = round_num(int(line_raw) / 240)
            except ValueError:
                pass
    indent = ppr.find("w:ind", NS)
    if indent is not None:
        for attr_name, prop in [
            ("left", "left_pt"),
            ("right", "right_pt"),
            ("firstLine", "first_line_pt"),
            ("hanging", "hanging_pt"),
        ]:
            value = twips_to_pt(attr_local(indent, attr_name))
            if value is not None:
                out[f"paragraph.indent.{prop}"] = value
        for attr_name, prop in [("firstLineChars", "first_line_chars"), ("leftChars", "left_chars"), ("rightChars", "right_chars")]:
            raw = attr_local(indent, attr_name)
            if raw is not None:
                try:
                    out[f"paragraph.indent.{prop}"] = round_num(int(raw) / 100)
                except ValueError:
                    pass
    for tag, key in [
        ("keepNext", "paragraph.keep_next"),
        ("keepLines", "paragraph.keep_lines"),
        ("pageBreakBefore", "paragraph.page_break_before"),
        ("widowControl", "paragraph.widow_control"),
    ]:
        node = ppr.find(f"w:{tag}", NS)
        if node is not None:
            out[key] = word_bool(node)
    outline = ppr.find("w:outlineLvl", NS)
    if outline is not None and attr_local(outline, "val") is not None:
        try:
            out["paragraph.outline_level"] = int(attr_local(outline, "val"))
        except ValueError:
            pass
    num_pr = ppr.find("w:numPr", NS)
    if num_pr is not None:
        ilvl = attr_local(num_pr.find("w:ilvl", NS), "val")
        num_id = attr_local(num_pr.find("w:numId", NS), "val")
        if ilvl is not None:
            out["paragraph.numbering.level"] = int(ilvl) if str(ilvl).isdigit() else ilvl
        if num_id is not None:
            out["paragraph.numbering.num_id"] = int(num_id) if str(num_id).isdigit() else num_id
    return out


def read_xml(zf: ZipFile, name: str) -> ET.Element | None:
    if name not in zf.namelist():
        return None
    return ET.fromstring(zf.read(name))


def story_parts(names: Iterable[str]) -> list[str]:
    names = set(names)
    parts = ["word/document.xml"]
    parts.extend(sorted(name for name in names if name.startswith("word/header") or name.startswith("word/footer")))
    parts.extend(name for name in ["word/footnotes.xml", "word/endnotes.xml"] if name in names)
    return [part for part in parts if part in names]


def parent_map(root: ET.Element) -> dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in parent}


def ancestor(node: ET.Element, parents: dict[ET.Element, ET.Element], wanted: str) -> ET.Element | None:
    current = node
    while current in parents:
        current = parents[current]
        if local_name(current) == wanted:
            return current
    return None


def parse_styles(styles_root: ET.Element | None) -> dict[str, Any]:
    defaults_p: dict[str, Any] = {}
    defaults_r: dict[str, Any] = {}
    styles: dict[str, dict[str, Any]] = {}
    if styles_root is None:
        return {"defaults": {"paragraph": {}, "run": {}}, "styles": {}, "resolved": {}}
    doc_defaults = styles_root.find("w:docDefaults", NS)
    if doc_defaults is not None:
        ppr_default = doc_defaults.find("w:pPrDefault/w:pPr", NS)
        rpr_default = doc_defaults.find("w:rPrDefault/w:rPr", NS)
        defaults_p = extract_ppr(ppr_default)
        defaults_r = extract_rpr(rpr_default)
    for style in styles_root.findall("w:style", NS):
        sid = attr_local(style, "styleId")
        if not sid:
            continue
        name_node = style.find("w:name", NS)
        based_on = style.find("w:basedOn", NS)
        styles[sid] = {
            "id": sid,
            "type": attr_local(style, "type"),
            "name": attr_local(name_node, "val", sid),
            "based_on": attr_local(based_on, "val"),
            "paragraph": extract_ppr(style.find("w:pPr", NS)),
            "run": extract_rpr(style.find("w:rPr", NS)),
        }
    resolved: dict[str, dict[str, Any]] = {}

    def resolve(sid: str, stack: tuple[str, ...] = ()) -> dict[str, Any]:
        if sid in resolved:
            return resolved[sid]
        row = styles.get(sid)
        if not row or sid in stack:
            return {"paragraph": {}, "run": {}}
        parent = resolve(row.get("based_on"), stack + (sid,)) if row.get("based_on") else {"paragraph": {}, "run": {}}
        value = {
            "paragraph": merge_props(parent["paragraph"], row["paragraph"]),
            "run": merge_props(parent["run"], row["run"]),
        }
        resolved[sid] = value
        return value

    for sid in styles:
        resolve(sid)
    return {"defaults": {"paragraph": defaults_p, "run": defaults_r}, "styles": styles, "resolved": resolved}


def weighted_mode(rows: list[tuple[Any, float]]) -> tuple[Any, float]:
    if not rows:
        return None, 0.0
    totals: dict[str, float] = defaultdict(float)
    values: dict[str, Any] = {}
    for value, weight in rows:
        key = json.dumps(value, ensure_ascii=False, sort_keys=True)
        totals[key] += max(0.01, float(weight))
        values[key] = value
    top_key, top_weight = max(totals.items(), key=lambda item: (item[1], item[0]))
    total = sum(totals.values())
    return values[top_key], round_num(top_weight / total if total else 0)


def paragraph_effective_format(para: ET.Element, style_model: dict[str, Any]) -> tuple[dict[str, Any], dict[str, Any]]:
    ppr = para.find("w:pPr", NS)
    direct_p = extract_ppr(ppr)
    sid = direct_p.get("paragraph.style_id")
    style_value = style_model["resolved"].get(sid, {"paragraph": {}, "run": {}})
    effective_p = merge_props(style_model["defaults"]["paragraph"], style_value["paragraph"], direct_p)
    base_r = merge_props(style_model["defaults"]["run"], style_value["run"])
    run_values: list[tuple[dict[str, Any], int]] = []
    direct_run_values: list[dict[str, Any]] = []
    for run in para.findall(".//w:r", NS):
        direct_r = extract_rpr(run.find("w:rPr", NS))
        rstyle_id = direct_r.get("run.style_id")
        rstyle = style_model["resolved"].get(rstyle_id, {"run": {}})["run"] if rstyle_id else {}
        effective_r = merge_props(base_r, rstyle, direct_r)
        weight = max(1, len(text_of(run).strip()))
        run_values.append((effective_r, weight))
        if direct_r:
            direct_run_values.append(direct_r)
    effective_r: dict[str, Any] = {}
    all_keys = sorted({key for row, _ in run_values for key in row} | set(base_r))
    for key in all_keys:
        candidates = [(row[key], weight) for row, weight in run_values if key in row]
        if not candidates and key in base_r:
            candidates = [(base_r[key], 1)]
        value, _ = weighted_mode(candidates)
        if value is not None:
            effective_r[key] = value
    effective = merge_props(effective_p, effective_r)
    direct = merge_props(direct_p, *direct_run_values)
    return effective, direct


def is_requirement_text(text: str) -> bool:
    text = re.sub(r"\s+", "", text or "")
    if len(text) < 4:
        return False
    return bool(FORMAT_KEYWORDS.search(text)) and bool(
        re.search(
            r"要求|说明|字体|字号|号字|[初小一二三四五六七八]号|黑体|宋体|仿宋|楷体|标宋|"
            r"磅|行距|边距|居中|对齐|缩进|页眉|页脚|页码|封面标题|栏目",
            text,
        )
    )


def role_from_requirement(text: str) -> str:
    compact = re.sub(r"\s+", "", text)
    for role, pattern in ROLE_PATTERNS:
        if pattern.search(compact):
            return role
    if re.search(r"上边距|下边距|左边距|右边距|页边距|A4", compact, re.I):
        return "document"
    return "unknown"


def parse_requirement_properties(text: str) -> dict[str, Any]:
    compact = re.sub(r"\s+", "", text)
    props: dict[str, Any] = {}
    font_patterns = [
        r"(方正小标宋简体|小标宋|黑体|仿宋[_]?GB2312|仿宋GB2312|仿宋|楷体[_]?GB2312|楷体GB2312|楷体|宋体|华文楷体|Arial|TimesNewRoman)",
    ]
    for pattern in font_patterns:
        match = re.search(pattern, compact, re.I)
        if match:
            font = match.group(1).replace("TimesNewRoman", "Times New Roman")
            if font == "小标宋":
                font = "方正小标宋简体"
            if re.match(r"Arial|Times", font, re.I):
                props["run.font.ascii"] = font
                props["run.font.hAnsi"] = font
            else:
                props["run.font.eastAsia"] = normalize_font_name(font)
            break
    size_pt = None
    for match in re.finditer(r"(\d+(?:\.\d+)?)磅", compact):
        prefix = compact[max(0, match.start() - 5) : match.start()]
        suffix = compact[match.end() : match.end() + 8]
        if re.search(r"(?:行距|段前|段后|边距)$", prefix):
            continue
        if re.match(r"(?:字|字体|字号|黑体|宋体|仿宋|楷体|标宋|Arial|Times)", suffix, re.I):
            size_pt = float(match.group(1))
            break
    if size_pt is not None:
        props["run.size_pt"] = size_pt
        props["run.size_cs_pt"] = size_pt
    else:
        for label, pt in sorted(CHINESE_SIZE_PT.items(), key=lambda item: (not item[0].startswith("小"), -len(item[0]))):
            if re.search(re.escape(label) + r"(?:字|字体|字号)?", compact):
                props["run.size_pt"] = pt
                props["run.size_cs_pt"] = pt
                break
    if "居中" in compact:
        props["paragraph.alignment"] = "center"
    elif "两端对齐" in compact:
        props["paragraph.alignment"] = "both"
    elif "右对齐" in compact:
        props["paragraph.alignment"] = "right"
    elif "左对齐" in compact:
        props["paragraph.alignment"] = "left"
    line = re.search(r"(?:固定(?:值)?行距|行距固定(?:值)?|行距(?:为|[:：])?)(\d+(?:\.\d+)?)磅", compact)
    if line:
        props["paragraph.spacing.line_rule"] = "exact"
        props["paragraph.spacing.line_pt"] = float(line.group(1))
    else:
        line = re.search(r"(\d+(?:\.\d+)?)倍行距", compact)
        if line:
            props["paragraph.spacing.line_rule"] = "auto"
            props["paragraph.spacing.line_multiple"] = float(line.group(1))
    for label, key in [("段前", "paragraph.spacing.before_pt"), ("段后", "paragraph.spacing.after_pt")]:
        match = re.search(label + r"(\d+(?:\.\d+)?)磅", compact)
        if match:
            props[key] = float(match.group(1))
    cn_numbers = {"一": 1.0, "一个": 1.0, "二": 2.0, "两": 2.0, "两个": 2.0, "三": 3.0, "三个": 3.0, "四": 4.0, "四个": 4.0}
    indent = re.search(r"(?:首行|行首)缩进(\d+(?:\.\d+)?|一|一个|二|两|两个|三|三个|四|四个)(?:个)?(?:汉字|字符|字)", compact)
    if indent:
        props["paragraph.indent.first_line_chars"] = cn_numbers.get(indent.group(1), float(indent.group(1)) if re.match(r"\d", indent.group(1)) else None)
    elif re.search(r"标题", compact):
        indent = re.search(r"缩进(\d+(?:\.\d+)?|一|一个|二|两|两个|三|三个|四|四个)(?:个)?(?:汉字|字符|字)", compact)
        if indent:
            props["paragraph.indent.left_chars"] = cn_numbers.get(indent.group(1), float(indent.group(1)) if re.match(r"\d", indent.group(1)) else None)
    latin = re.search(r"英文(?:为|用|采用)?(?:小?[初一二三四五六七八]号)?(TimesNewRoman|Times New Roman|Arial)", text, re.I)
    if latin:
        font = latin.group(1).replace("TimesNewRoman", "Times New Roman")
        props["run.font.ascii"] = font
        props["run.font.hAnsi"] = font
    if re.search(r"加粗|粗体", compact):
        props["run.bold"] = True
    if re.search(r"不加粗|非粗体", compact):
        props["run.bold"] = False
    if re.search(r"A4", compact, re.I):
        props["page.size"] = "A4"
    for label, key in [
        ("上", "page.margin.top_cm"),
        ("下", "page.margin.bottom_cm"),
        ("左", "page.margin.left_cm"),
        ("右", "page.margin.right_cm"),
    ]:
        match = re.search(label + r"(?:页)?边距(?:为|[:：])?(\d+(?:\.\d+)?)(厘米|cm|毫米|mm)", compact, re.I)
        if match:
            value = float(match.group(1))
            if match.group(2).lower() in {"毫米", "mm"}:
                value /= 10
            props[key] = round_num(value)
    return props


def parse_requirement_rules(text: str) -> list[tuple[str, dict[str, Any], str]]:
    """Split common compound instructions into property-scoped semantic rules."""
    compact = re.sub(r"\s+", "", text)
    common = parse_requirement_properties(text)
    rows: list[tuple[str, dict[str, Any], str]] = []
    if "表头" in compact and re.search(r"(?:内容|表内)", compact):
        common_size = common.get("run.size_pt")
        header_match = re.search(r"表头([^、，）)]+)", compact)
        body_matches = list(re.finditer(r"(?:内容|表内)([^、，）)]+)", compact))
        body_match = body_matches[-1] if body_matches else None
        header_props = parse_requirement_properties(header_match.group(1) if header_match else "")
        body_props = parse_requirement_properties(body_match.group(1) if body_match else "")
        if common_size is not None:
            header_props.setdefault("run.size_pt", common_size)
            body_props.setdefault("run.size_pt", common_size)
        if header_props:
            rows.append(("table_header", header_props, text))
        if body_props:
            rows.append(("table_body", body_props, text))
        return rows
    if "目录" in compact and ("目录内容" in compact or re.search(r"目录[”\"']?二字", compact)):
        title_match = re.search(r"目录[”\"']?二字([^，。；]+)", compact)
        entry_match = re.search(r"目录内容([^，。；]+)", compact)
        title_props = parse_requirement_properties(title_match.group(1) if title_match else "")
        entry_props = parse_requirement_properties(entry_match.group(1) if entry_match else "")
        line_props = {key: value for key, value in common.items() if key.startswith("paragraph.spacing.line")}
        entry_props.update(line_props)
        if title_props:
            rows.append(("toc_title", title_props, text))
        if entry_props:
            rows.append(("toc_entry", entry_props, text))
        return rows
    return [(role_from_requirement(text), common, text)] if common else []


def split_requirement_segments(text: str) -> list[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    segments = [item.strip(" ：:，,") for item in re.split(r"[。；;\n]+", cleaned) if item.strip(" ：:，,")]
    return [item for item in segments if is_requirement_text(item)] or ([cleaned] if is_requirement_text(cleaned) else [])


def style_role(style_name: str | None, style_id: str | None, outline_level: Any = None) -> str | None:
    name = f"{style_name or ''} {style_id or ''}".lower().replace(" ", "")
    if "toc" in name or "目录" in name:
        return "toc"
    if "caption" in name or "题注" in name:
        return "caption"
    if "title" in name or "标题" in name and not re.search(r"标题[123一二三]", name):
        return "title"
    for level in [1, 2, 3]:
        if any(token in name for token in [f"heading{level}", f"标题{level}", f"标题{['一','二','三'][level-1]}"]):
            return f"heading_{level}"
    if isinstance(outline_level, int) and 0 <= outline_level <= 2:
        return f"heading_{outline_level + 1}"
    return None


def infer_role(row: dict[str, Any]) -> str:
    text = (row.get("text") or "").strip()
    part = row.get("part") or ""
    if row.get("is_requirement") or re.match(r"^【(?:说明|总体要求|填写说明|注意事项?)】", text):
        return "instruction"
    field_text = row.get("field_instructions") or ""
    if part.startswith("word/header"):
        return "page_number" if re.search(r"\bPAGE\b", field_text, re.I) else "header"
    if part.startswith("word/footer"):
        return "page_number" if re.search(r"\bPAGE\b", field_text, re.I) else "footer"
    if row.get("table"):
        return "table_header" if row["table"].get("row_index") == 0 else "table_body"
    by_style = style_role(row.get("style_name"), row.get("style_id"), row.get("effective_format", {}).get("paragraph.outline_level"))
    if by_style:
        return by_style
    normalized = re.sub(r"\s+", "", text)
    if re.match(r"^\d+\.\d+\.\d+(?:\D|$)", normalized):
        return "heading_3"
    if re.match(r"^\d+\.\d+(?:\D|$)", normalized) or re.match(r"^[（(][一二三四五六七八九十\d]+[）)]", normalized):
        return "heading_2"
    if re.match(r"^(第[一二三四五六七八九十\d]+[章节篇]|[一二三四五六七八九十]+、|\d+[、.](?!\d))", normalized):
        return "heading_1"
    if re.match(r"^[图表]\s*[A-Za-z一二三四五六七八九十\d]+(?:[-—.]\d+)?", text):
        return "caption"
    effective = row.get("effective_format", {})
    size = effective.get("run.size_pt", 0) or 0
    if row.get("part") == "word/document.xml" and row.get("index", 999) < 35 and len(normalized) <= 40:
        if effective.get("paragraph.alignment") == "center" and size >= 18:
            return "title"
    return "body"


def comments_inventory(zf: ZipFile, story_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    root = read_xml(zf, "word/comments.xml")
    if root is None:
        return []
    bodies: dict[str, dict[str, Any]] = {}
    for comment in root.findall("w:comment", NS):
        cid = attr_local(comment, "id")
        if cid is None:
            continue
        bodies[cid] = {
            "id": cid,
            "author": attr_local(comment, "author"),
            "date": attr_local(comment, "date"),
            "text": text_of(comment).strip(),
        }
    anchors: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in story_rows:
        for cid in row.get("comment_ids", []):
            anchors[cid].append({
                "part": row["part"],
                "paragraph_index": row["index"],
                "para_id": row.get("para_id"),
                "anchored_text": row.get("text", "")[:300],
            })
    out = []
    for cid, body in bodies.items():
        out.append({**body, "anchors": anchors.get(cid, [])})
    return out


def section_inventory(document: ET.Element) -> list[dict[str, Any]]:
    sections = []
    for index, sect in enumerate(document.findall(".//w:sectPr", NS)):
        pg_sz = sect.find("w:pgSz", NS)
        pg_mar = sect.find("w:pgMar", NS)
        pg_num = sect.find("w:pgNumType", NS)
        row: dict[str, Any] = {"index": index}
        if pg_sz is not None:
            width = attr_local(pg_sz, "w")
            height = attr_local(pg_sz, "h")
            row["page"] = {
                "width_cm": twips_to_cm(width),
                "height_cm": twips_to_cm(height),
                "orientation": attr_local(pg_sz, "orient", "portrait"),
            }
        if pg_mar is not None:
            row["margins_cm"] = {
                name: twips_to_cm(attr_local(pg_mar, name))
                for name in ["top", "bottom", "left", "right", "header", "footer", "gutter"]
                if attr_local(pg_mar, name) is not None
            }
        row["different_first_page"] = sect.find("w:titlePg", NS) is not None
        row["headers"] = [
            {"type": attr_local(node, "type"), "relationship_id": attr_local(node, "id")}
            for node in sect.findall("w:headerReference", NS)
        ]
        row["footers"] = [
            {"type": attr_local(node, "type"), "relationship_id": attr_local(node, "id")}
            for node in sect.findall("w:footerReference", NS)
        ]
        if pg_num is not None:
            row["page_number"] = {local_name(key): value for key, value in pg_num.attrib.items()}
        sections.append(row)
    return sections


def paragraph_section_indexes(document: ET.Element) -> dict[ET.Element, int]:
    mapping: dict[ET.Element, int] = {}
    body = document.find("w:body", NS)
    if body is None:
        return mapping
    current = 0
    for child in body:
        if local_name(child) == "p":
            for para in child.findall(".//w:p", NS) or [child]:
                mapping[para] = current
            ppr = child.find("w:pPr", NS)
            if ppr is not None and ppr.find("w:sectPr", NS) is not None:
                current += 1
        elif local_name(child) == "tbl":
            for para in child.findall(".//w:p", NS):
                mapping[para] = current
    return mapping


def table_context(para: ET.Element, root: ET.Element, parents: dict[ET.Element, ET.Element]) -> dict[str, Any] | None:
    table = ancestor(para, parents, "tbl")
    row = ancestor(para, parents, "tr")
    cell = ancestor(para, parents, "tc")
    if table is None or row is None or cell is None:
        return None
    tables = root.findall(".//w:tbl", NS)
    rows = table.findall("w:tr", NS)
    cells = row.findall("w:tc", NS)
    return {
        "table_index": tables.index(table) if table in tables else None,
        "row_index": rows.index(row) if row in rows else None,
        "cell_index": cells.index(cell) if cell in cells else None,
    }


def extract_story_rows(zf: ZipFile, style_model: dict[str, Any]) -> list[dict[str, Any]]:
    names = set(zf.namelist())
    rows: list[dict[str, Any]] = []
    document = read_xml(zf, "word/document.xml")
    section_map = paragraph_section_indexes(document) if document is not None else {}
    for part in story_parts(names):
        root = read_xml(zf, part)
        if root is None:
            continue
        parents = parent_map(root)
        for index, para in enumerate(root.findall(".//w:p", NS)):
            effective, direct = paragraph_effective_format(para, style_model)
            ppr = para.find("w:pPr", NS)
            style_id = attr_local(ppr.find("w:pStyle", NS), "val") if ppr is not None else None
            style_row = style_model["styles"].get(style_id, {})
            comment_ids = []
            for node in para.iter():
                if local_name(node) in {"commentRangeStart", "commentRangeEnd", "commentReference"}:
                    cid = attr_local(node, "id")
                    if cid is not None and cid not in comment_ids:
                        comment_ids.append(cid)
            field_instructions = " ".join(
                (node.text or "").strip() for node in para.findall(".//w:instrText", NS) if (node.text or "").strip()
            )
            row = {
                "part": part,
                "index": index,
                "para_id": para.get(qn("w14:paraId"), ""),
                "text_id": para.get(qn("w14:textId"), ""),
                "text": text_of(para).strip(),
                "style_id": style_id,
                "style_name": style_row.get("name"),
                "section_index": section_map.get(para) if part == "word/document.xml" else None,
                "table": table_context(para, root, parents),
                "effective_format": effective,
                "direct_format": direct,
                "comment_ids": comment_ids,
                "field_instructions": field_instructions,
            }
            row["is_requirement"] = is_requirement_text(row["text"])
            row["semantic_role"] = infer_role(row)
            rows.append(row)
    return rows


def style_requirement_evidence(style_model: dict[str, Any], rows: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    used_styles_by_role: dict[str, set[str]] = defaultdict(set)
    roles_with_exemplars: set[str] = set()
    for sample in rows or []:
        role = sample.get("semantic_role")
        style_id = sample.get("style_id")
        if role and role != "instruction" and sample.get("text"):
            roles_with_exemplars.add(role)
            if style_id:
                used_styles_by_role[role].add(style_id)
    out = []
    for sid, row in style_model["styles"].items():
        resolved = style_model["resolved"].get(sid, {})
        role = style_role(row.get("name"), sid, (resolved.get("paragraph") or {}).get("paragraph.outline_level"))
        if not role:
            continue
        # If the document contains exemplars for a role, only the named style
        # actually used by those exemplars is relevant.  This prevents unused
        # built-in Heading/Title variants from contaminating a custom template
        # contract while still retaining configured styles when no exemplar is
        # available.
        if role in roles_with_exemplars and sid not in used_styles_by_role[role]:
            continue
        props = merge_props(resolved.get("paragraph", {}), resolved.get("run", {}))
        props.pop("paragraph.style_id", None)
        props.pop("run.style_id", None)
        props = {key: value for key, value in props.items() if not key.startswith("run.language.")}
        out.append({
            "source_type": "named_style",
            "target_role": role,
            "style_id": sid,
            "style_name": row.get("name"),
            "parsed_properties": props,
            "confidence": 0.72,
        })
    return out


def exemplar_evidence(rows: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in rows:
        role = row.get("semantic_role")
        if role in {None, "instruction"} or not row.get("text"):
            continue
        grouped[role].append(row)
    evidence = []
    references: dict[str, dict[str, Any]] = {}
    for role, samples in sorted(grouped.items()):
        properties: dict[str, Any] = {}
        confidences: dict[str, float] = {}
        keys = sorted({key for row in samples for key in row.get("effective_format", {}) if key not in {"paragraph.style_id", "run.style_id"}})
        keys = [key for key in keys if not key.startswith("run.language.")]
        for key in keys:
            value, confidence = weighted_mode([(row["effective_format"][key], 1) for row in samples if key in row["effective_format"]])
            if value is not None:
                properties[key] = value
                confidences[key] = confidence
        source_type = "repeated_exemplar" if len(samples) > 1 else "single_exemplar"
        evidence.append({
            "source_type": source_type,
            "target_role": role,
            "sample_count": len(samples),
            "parsed_properties": properties,
            "property_confidence": confidences,
            "confidence": round_num(sum(confidences.values()) / len(confidences)) if confidences else 0.5,
            "samples": [
                {"part": row["part"], "paragraph_index": row["index"], "para_id": row.get("para_id"), "text": row["text"][:120]}
                for row in samples[:8]
            ],
        })
        def score(sample: dict[str, Any]) -> tuple[int, int]:
            matches = sum(sample.get("effective_format", {}).get(key) == value for key, value in properties.items())
            return matches, -sample["index"]
        reference = max(samples, key=score)
        signature = sha256_bytes(json.dumps(reference.get("effective_format", {}), ensure_ascii=False, sort_keys=True).encode("utf-8"))
        references[role] = {
            "id": f"ref-{role}",
            "part": reference["part"],
            "paragraph_index": reference["index"],
            "para_id": reference.get("para_id") or None,
            "style_id": reference.get("style_id"),
            "text_sample": reference.get("text", "")[:160],
            "format_signature": signature,
        }
    return evidence, references


def explicit_requirement_evidence(rows: list[dict[str, Any]], comments: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for row in rows:
        for segment in split_requirement_segments(row.get("text", "")):
            for target_role, properties, rule_text in parse_requirement_rules(segment):
                out.append({
                    "source_type": "explicit_requirement",
                    "target_role": target_role,
                    "part": row["part"],
                    "paragraph_index": row["index"],
                    "para_id": row.get("para_id"),
                    "section_index": row.get("section_index"),
                    "text": rule_text,
                    "parsed_properties": properties,
                    "confidence": 0.96,
                })
    for comment in comments:
        for segment in split_requirement_segments(comment.get("text", "")):
            for target_role, properties, rule_text in parse_requirement_rules(segment):
                out.append({
                    "source_type": "comment_requirement",
                    "target_role": target_role,
                    "comment_id": comment.get("id"),
                    "author": comment.get("author"),
                    "anchors": comment.get("anchors", []),
                    "text": rule_text,
                    "parsed_properties": properties,
                    "confidence": 0.92,
                })
    deduped = []
    seen = set()
    for item in out:
        key = (
            item.get("source_type"),
            item.get("target_role"),
            re.sub(r"\s+", "", item.get("text", "")),
            json.dumps(item.get("parsed_properties", {}), ensure_ascii=False, sort_keys=True),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
    return deduped


def load_structured(path: str | Path | None) -> dict[str, Any]:
    if not path:
        return {}
    path = Path(path)
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() in {".yaml", ".yml"}:
        if yaml is None:
            raise RuntimeError("PyYAML is required to read YAML overrides")
        return yaml.safe_load(text) or {}
    return json.loads(text)


def override_evidence(overrides: dict[str, Any]) -> list[dict[str, Any]]:
    out = []
    for role, row in (overrides.get("roles") or {}).items():
        props = row.get("properties", row) if isinstance(row, dict) else {}
        normalized = {}
        for key, value in props.items():
            normalized[key] = value.get("value") if isinstance(value, dict) and "value" in value else value
        out.append({
            "source_type": "user_override",
            "target_role": role,
            "parsed_properties": normalized,
            "confidence": 1.0,
            "text": "User-supplied template override",
        })
    page = overrides.get("page") or {}
    props = page.get("properties", page) if isinstance(page, dict) else {}
    if props:
        out.append({
            "source_type": "user_override",
            "target_role": "document",
            "parsed_properties": {key: value.get("value") if isinstance(value, dict) and "value" in value else value for key, value in props.items()},
            "confidence": 1.0,
            "text": "User-supplied page override",
        })
    return out


def assign_evidence_ids(evidence: list[dict[str, Any]]) -> None:
    for index, row in enumerate(evidence, 1):
        row["id"] = f"ev-{index:04d}"
        row["priority"] = SOURCE_PRIORITY.get(row.get("source_type"), 99)


def resolve_candidates(evidence: list[dict[str, Any]], role: str) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    candidates: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in evidence:
        if row.get("target_role") != role:
            continue
        for prop, value in (row.get("parsed_properties") or {}).items():
            confidence = (row.get("property_confidence") or {}).get(prop, row.get("confidence", 0.5))
            candidates[prop].append({
                "value": value,
                "source_type": row["source_type"],
                "priority": row["priority"],
                "confidence": confidence,
                "evidence": row["id"],
            })
    resolved: dict[str, Any] = {}
    conflicts = []
    for prop, rows in sorted(candidates.items()):
        rows.sort(key=lambda item: (item["priority"], -item["confidence"], json.dumps(item["value"], ensure_ascii=False, sort_keys=True)))
        best_priority = rows[0]["priority"]
        best = [row for row in rows if row["priority"] == best_priority]
        by_value: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for row in best:
            by_value[json.dumps(row["value"], ensure_ascii=False, sort_keys=True)].append(row)
        selected_key, selected_rows = max(by_value.items(), key=lambda item: (sum(r["confidence"] for r in item[1]), len(item[1]), item[0]))
        selected = max(selected_rows, key=lambda item: item["confidence"])
        resolved[prop] = {
            "value": selected["value"],
            "source_type": selected["source_type"],
            "priority": selected["priority"],
            "confidence": round_num(sum(row["confidence"] for row in selected_rows) / len(selected_rows)),
            "evidence": sorted({row["evidence"] for row in selected_rows}),
        }
        if len(by_value) > 1:
            conflicts.append({
                "role": role,
                "property": prop,
                "priority": best_priority,
                "selected": json.loads(selected_key),
                "candidates": [
                    {"value": json.loads(key), "evidence": sorted({row["evidence"] for row in value_rows})}
                    for key, value_rows in by_value.items()
                ],
            })
    line_rule = (resolved.get("paragraph.spacing.line_rule") or {}).get("value")
    if line_rule in {"exact", "atLeast"}:
        resolved.pop("paragraph.spacing.line_multiple", None)
    elif line_rule == "auto":
        resolved.pop("paragraph.spacing.line_pt", None)
    elif "paragraph.spacing.line_pt" in resolved:
        resolved.pop("paragraph.spacing.line_multiple", None)
    elif "paragraph.spacing.line_multiple" in resolved:
        resolved.pop("paragraph.spacing.line_pt", None)
    return resolved, conflicts


def part_hashes(zf: ZipFile) -> dict[str, str]:
    names = set(zf.namelist())
    protected = list(PROTECTED_PARTS)
    protected.extend(sorted(name for name in names if name.startswith("word/header") or name.startswith("word/footer")))
    return {name: sha256_bytes(zf.read(name)) for name in protected if name in names}


def analyze_template_contract(docx: str | Path, overrides: dict[str, Any] | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    docx = Path(docx).resolve()
    with ZipFile(docx) as zf:
        names = set(zf.namelist())
        styles_root = read_xml(zf, "word/styles.xml")
        style_model = parse_styles(styles_root)
        rows = extract_story_rows(zf, style_model)
        comments = comments_inventory(zf, rows)
        document = read_xml(zf, "word/document.xml")
        sections = section_inventory(document) if document is not None else []
        explicit = explicit_requirement_evidence(rows, comments)
        exemplars, references = exemplar_evidence(rows)
        named = style_requirement_evidence(style_model, rows)
        defaults_props = merge_props(style_model["defaults"]["paragraph"], style_model["defaults"]["run"])
        defaults_props = {key: value for key, value in defaults_props.items() if not key.startswith("run.language.")}
        defaults = [{
            "source_type": "word_default",
            "target_role": "body",
            "parsed_properties": defaults_props,
            "confidence": 0.55,
        }] if defaults_props else []
        evidence = override_evidence(overrides or {}) + explicit + exemplars + named + defaults
        assign_evidence_ids(evidence)
        roles = sorted({row.get("target_role") for row in evidence if row.get("target_role") not in {None, "unknown", "document"}} | set(references))
        role_rules = {}
        conflicts = []
        for role in roles:
            properties, role_conflicts = resolve_candidates(evidence, role)
            role_rules[role] = {
                "reference": references.get(role, {}).get("id"),
                "properties": properties,
                "sample_count": next((row.get("sample_count") for row in exemplars if row.get("target_role") == role), 0),
            }
            conflicts.extend(role_conflicts)
        page_properties, page_conflicts = resolve_candidates(evidence, "document")
        conflicts.extend(page_conflicts)
        if sections:
            first = sections[0]
            inferred_page = {
                "page.width_cm": (first.get("page") or {}).get("width_cm"),
                "page.height_cm": (first.get("page") or {}).get("height_cm"),
                "page.orientation": (first.get("page") or {}).get("orientation"),
                **{f"page.margin.{key}": value for key, value in (first.get("margins_cm") or {}).items()},
            }
            for prop, value in inferred_page.items():
                if value is not None and prop not in page_properties:
                    page_properties[prop] = {
                        "value": value,
                        "source_type": "section_setting",
                        "priority": 4,
                        "confidence": 1.0,
                        "evidence": [],
                    }
        protected = part_hashes(zf)
        evidence_report = {
            "schema_version": 1,
            "template": {"source": str(docx), "sha256": sha256_file(docx)},
            "styles": {
                "count": len(style_model["styles"]),
                "defaults": style_model["defaults"],
                "items": list(style_model["styles"].values()),
            },
            "paragraphs": rows,
            "comments": comments,
            "sections": sections,
            "evidence": evidence,
            "reference_registry": references,
            "protected_parts": protected,
            "docx_parts": sorted(names),
        }
        warnings = []
        if any(not row.get("para_id") for row in rows if row.get("part") == "word/document.xml"):
            warnings.append("Some paragraphs have no w14:paraId; paragraph-index fallback is recorded for reference resolution.")
        unknown_requirements = [row["id"] for row in evidence if row.get("target_role") == "unknown"]
        if unknown_requirements:
            warnings.append(f"{len(unknown_requirements)} requirement statements need semantic-role review.")
        spec = {
            "schema_version": 1,
            "template": {
                "source": str(docx),
                "sha256": sha256_file(docx),
            },
            "precedence": [
                "user_override",
                "explicit_requirement",
                "comment_requirement",
                "repeated_exemplar",
                "named_style",
                "single_exemplar",
                "word_default",
            ],
            "page": {"properties": page_properties, "sections": sections},
            "roles": role_rules,
            "reference_registry": references,
            "protected_parts": protected,
            "unresolved_conflicts": conflicts,
            "unknown_requirement_evidence": unknown_requirements,
            "warnings": warnings,
        }
        review_reasons = []
        if conflicts:
            review_reasons.append("unresolved_conflicts")
        if unknown_requirements:
            review_reasons.append("unknown_requirements")
        spec["status"] = "needs_review" if review_reasons else "ready"
        spec["review_reasons"] = review_reasons
        return evidence_report, spec


def dump_yaml(path: str | Path, value: dict[str, Any]) -> None:
    if yaml is None:
        raise RuntimeError("PyYAML is required to write template_spec.yaml")
    Path(path).write_text(yaml.safe_dump(value, allow_unicode=True, sort_keys=False, width=120), encoding="utf-8")


def render_preflight_markdown(spec: dict[str, Any], evidence: dict[str, Any]) -> str:
    lines = [
        "# Template Preflight Report",
        "",
        f"- Template: `{spec['template']['source']}`",
        f"- SHA-256: `{spec['template']['sha256']}`",
        f"- Status: `{spec.get('status', 'needs_review')}`",
        f"- Paragraphs inspected: {len(evidence.get('paragraphs', []))}",
        f"- Comments extracted: {len(evidence.get('comments', []))}",
        f"- Evidence items: {len(evidence.get('evidence', []))}",
        f"- Unresolved conflicts: {len(spec.get('unresolved_conflicts', []))}",
        "",
        "## Semantic Roles",
        "",
        "| Role | Samples | Reference | Properties |",
        "|---|---:|---|---:|",
    ]
    for role, row in spec.get("roles", {}).items():
        lines.append(f"| {role} | {row.get('sample_count', 0)} | {row.get('reference') or ''} | {len(row.get('properties', {}))} |")
    lines.extend(["", "## Parsed Requirements", ""])
    requirements = [row for row in evidence.get("evidence", []) if row.get("source_type") in {"explicit_requirement", "comment_requirement", "user_override"}]
    if not requirements:
        lines.append("No explicit format requirements were parsed.")
    for row in requirements:
        lines.append(f"- `{row['id']}` [{row.get('target_role')}] {row.get('text', '')}")
        for key, value in (row.get("parsed_properties") or {}).items():
            lines.append(f"  - `{key}`: `{value}`")
    if spec.get("unresolved_conflicts"):
        lines.extend(["", "## Conflicts Requiring Review", ""])
        for row in spec["unresolved_conflicts"]:
            lines.append(f"- `{row['role']}.{row['property']}` at priority {row['priority']}")
    if spec.get("warnings"):
        lines.extend(["", "## Warnings", ""])
        lines.extend(f"- {warning}" for warning in spec["warnings"])
    return "\n".join(lines) + "\n"


def convert_legacy_doc(source: str | Path, output_dir: str | Path, soffice: str = "soffice") -> Path:
    source = Path(source).resolve()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix="template_contract_lo_"))
    try:
        command = [
            soffice,
            "--headless",
            f"-env:UserInstallation=file://{profile}",
            "--convert-to",
            "docx",
            "--outdir",
            str(output_dir),
            str(source),
        ]
        result = subprocess.run(command, capture_output=True, text=True, timeout=180)
        target = output_dir / f"{source.stem}.docx"
        if result.returncode != 0 or not target.exists():
            raise RuntimeError(f"Legacy DOC conversion failed: {result.stderr or result.stdout}")
        return target
    finally:
        shutil.rmtree(profile, ignore_errors=True)


def pack_directory(source_dir: Path, output_docx: Path) -> None:
    output_docx.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_docx, "w", ZIP_DEFLATED) as zf:
        for path in sorted(source_dir.rglob("*")):
            if path.is_file():
                zf.write(path, path.relative_to(source_dir).as_posix())


def load_spec(path: str | Path) -> dict[str, Any]:
    return load_structured(path)


def spec_value(spec: dict[str, Any], role: str, prop: str, default: Any = None) -> Any:
    row = (((spec.get("roles") or {}).get(role) or {}).get("properties") or {}).get(prop)
    if isinstance(row, dict) and "value" in row:
        return row["value"]
    return default if row is None else row


def json_dump(path: str | Path, value: Any) -> None:
    Path(path).write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")


def ensure_child(parent: ET.Element, tag: str, first: bool = False) -> ET.Element:
    child = parent.find(tag, NS)
    if child is None:
        child = ET.Element(qn(tag))
        if first:
            parent.insert(0, child)
        else:
            parent.append(child)
    return child


def set_word_attr(element: ET.Element, name: str, value: Any) -> None:
    element.set(qn(f"w:{name}"), str(value))


def set_bool_child(parent: ET.Element, tag: str, value: bool) -> None:
    node = ensure_child(parent, f"w:{tag}")
    set_word_attr(node, "val", "1" if value else "0")


def apply_constraints(paragraph: ET.Element, run: ET.Element, properties: dict[str, Any]) -> None:
    ppr = ensure_child(paragraph, "w:pPr", first=True)
    rpr = ensure_child(run, "w:rPr", first=True)
    values = {key: row.get("value") if isinstance(row, dict) and "value" in row else row for key, row in properties.items()}
    font_keys = {key: value for key, value in values.items() if key.startswith("run.font.") and value}
    if font_keys:
        fonts = ensure_child(rpr, "w:rFonts")
        for key, value in font_keys.items():
            set_word_attr(fonts, key.rsplit(".", 1)[-1], value)
    if values.get("run.size_pt") is not None:
        half = int(round(float(values["run.size_pt"]) * 2))
        set_word_attr(ensure_child(rpr, "w:sz"), "val", half)
        if values.get("run.size_cs_pt") is None:
            set_word_attr(ensure_child(rpr, "w:szCs"), "val", half)
    if values.get("run.size_cs_pt") is not None:
        half_cs = int(round(float(values["run.size_cs_pt"]) * 2))
        set_word_attr(ensure_child(rpr, "w:szCs"), "val", half_cs)
    for key, tag in [("run.bold", "b"), ("run.italic", "i")]:
        if key in values:
            set_bool_child(rpr, tag, bool(values[key]))
    if values.get("run.color") is not None:
        set_word_attr(ensure_child(rpr, "w:color"), "val", values["run.color"])
    if values.get("run.underline") is not None:
        set_word_attr(ensure_child(rpr, "w:u"), "val", values["run.underline"])
    for key, tag in [("run.caps", "caps"), ("run.small_caps", "smallCaps")]:
        if key in values:
            set_bool_child(rpr, tag, bool(values[key]))
    if values.get("paragraph.alignment"):
        set_word_attr(ensure_child(ppr, "w:jc"), "val", values["paragraph.alignment"])
    spacing_values = {key: value for key, value in values.items() if key.startswith("paragraph.spacing.")}
    if spacing_values:
        spacing = ensure_child(ppr, "w:spacing")
        if "paragraph.spacing.before_pt" in values:
            set_word_attr(spacing, "before", int(round(float(values["paragraph.spacing.before_pt"]) * 20)))
        if "paragraph.spacing.after_pt" in values:
            set_word_attr(spacing, "after", int(round(float(values["paragraph.spacing.after_pt"]) * 20)))
        rule = values.get("paragraph.spacing.line_rule")
        if rule:
            set_word_attr(spacing, "lineRule", rule)
        if values.get("paragraph.spacing.line_pt") is not None:
            set_word_attr(spacing, "line", int(round(float(values["paragraph.spacing.line_pt"]) * 20)))
        elif values.get("paragraph.spacing.line_multiple") is not None:
            set_word_attr(spacing, "line", int(round(float(values["paragraph.spacing.line_multiple"]) * 240)))
    indent_values = {key: value for key, value in values.items() if key.startswith("paragraph.indent.")}
    if indent_values:
        indent = ensure_child(ppr, "w:ind")
        mapping = {
            "paragraph.indent.left_pt": ("left", 20),
            "paragraph.indent.left_chars": ("leftChars", 100),
            "paragraph.indent.right_pt": ("right", 20),
            "paragraph.indent.first_line_pt": ("firstLine", 20),
            "paragraph.indent.hanging_pt": ("hanging", 20),
            "paragraph.indent.first_line_chars": ("firstLineChars", 100),
        }
        for key, (attr_name, factor) in mapping.items():
            if key in values:
                set_word_attr(indent, attr_name, int(round(float(values[key]) * factor)))
    if values.get("paragraph.outline_level") is not None:
        set_word_attr(ensure_child(ppr, "w:outlineLvl"), "val", int(values["paragraph.outline_level"]))
    for key, tag in [
        ("paragraph.keep_next", "keepNext"),
        ("paragraph.keep_lines", "keepLines"),
        ("paragraph.page_break_before", "pageBreakBefore"),
        ("paragraph.widow_control", "widowControl"),
    ]:
        if key in values:
            set_bool_child(ppr, tag, bool(values[key]))


def safe_para_id(block_id: str, used: set[str]) -> str:
    salt = 0
    while True:
        value = hashlib.sha256(f"{block_id}:{salt}".encode("utf-8")).hexdigest()[:8].upper()
        if value not in used:
            used.add(value)
            return value
        salt += 1


def clear_paragraph_content(paragraph: ET.Element) -> ET.Element | None:
    seed_rpr = None
    for run in paragraph.findall(".//w:r", NS):
        rpr = run.find("w:rPr", NS)
        if rpr is not None:
            seed_rpr = deepcopy(rpr)
            break
    for child in list(paragraph):
        if local_name(child) != "pPr":
            paragraph.remove(child)
    return seed_rpr


def build_run(text: str, seed_rpr: ET.Element | None, marks: list[str] | None = None) -> ET.Element:
    run = ET.Element(qn("w:r"))
    if seed_rpr is not None:
        run.append(deepcopy(seed_rpr))
    marks = set(marks or [])
    rpr = ensure_child(run, "w:rPr", first=True)
    if "bold" in marks:
        set_bool_child(rpr, "b", True)
    if "italic" in marks:
        set_bool_child(rpr, "i", True)
    if "underline" in marks:
        set_word_attr(ensure_child(rpr, "w:u"), "val", "single")
    lines = str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for index, line in enumerate(lines):
        if index:
            run.append(ET.Element(qn("w:br")))
        node = ET.Element(qn("w:t"))
        if line.startswith(" ") or line.endswith(" ") or line == "":
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        node.text = line
        run.append(node)
    return run


def find_paragraph(root: ET.Element, locator: dict[str, Any]) -> ET.Element | None:
    para_id = locator.get("para_id")
    text = locator.get("text")
    index = locator.get("paragraph_index")
    paragraphs = root.findall(".//w:p", NS)
    if para_id:
        for para in paragraphs:
            if para.get(qn("w14:paraId"), "") == para_id:
                return para
    if text:
        normalized = re.sub(r"\s+", "", str(text))
        matches = [para for para in paragraphs if normalized in re.sub(r"\s+", "", text_of(para))]
        exact = [para for para in matches if normalized == re.sub(r"\s+", "", text_of(para))]
        if len(exact) == 1:
            return exact[0]
        if len(matches) == 1:
            return matches[0]
        # Never guess between a TOC result, an instruction paragraph, and a
        # real body heading.  Callers can use w14:paraId or paragraph_index.
        return None
    if isinstance(index, int) and 0 <= index < len(paragraphs):
        return paragraphs[index]
    return None


def role_for_block(block: dict[str, Any], spec: dict[str, Any]) -> str:
    if block.get("role"):
        return block["role"]
    if block.get("type") == "heading":
        role = f"heading_{min(3, max(1, int(block.get('level', 1))))}"
        if role in spec.get("roles", {}):
            return role
        return "heading_1" if "heading_1" in spec.get("roles", {}) else "body"
    if block.get("type") == "caption":
        return "caption"
    return "body"


def fill_content_blocks(
    template_spec: dict[str, Any],
    content_ir: dict[str, Any],
    output_docx: str | Path,
    anchor_locator: dict[str, Any],
    insert: str = "after",
) -> dict[str, Any]:
    template = Path(template_spec["template"]["source"]).resolve()
    output_docx = Path(output_docx).resolve()
    work = Path(tempfile.mkdtemp(prefix="template_contract_fill_"))
    report = {"template": str(template), "output": str(output_docx), "blocks": [], "warnings": []}
    try:
        with ZipFile(template) as zf:
            zf.extractall(work)
        document_path = work / "word/document.xml"
        tree = ET.parse(document_path)
        root = tree.getroot()
        anchor = find_paragraph(root, anchor_locator)
        if anchor is None:
            raise RuntimeError(f"Content insertion anchor not found: {anchor_locator}")
        parents = parent_map(root)
        parent = parents.get(anchor)
        if parent is None:
            raise RuntimeError("Content insertion anchor has no parent")
        references: dict[str, ET.Element] = {}
        for role, ref in (template_spec.get("reference_registry") or {}).items():
            if ref.get("part") != "word/document.xml":
                continue
            para = find_paragraph(root, {"para_id": ref.get("para_id"), "paragraph_index": ref.get("paragraph_index")})
            if para is not None:
                references[role] = deepcopy(para)
        if "body" not in references:
            raise RuntimeError("Template contract has no usable body reference paragraph")
        used_ids = {para.get(qn("w14:paraId"), "") for para in root.findall(".//w:p", NS) if para.get(qn("w14:paraId"), "")}
        new_nodes: list[ET.Element] = []
        for index, block in enumerate(content_ir.get("blocks", [])):
            block_id = str(block.get("id") or f"block-{index + 1:04d}")
            special_warnings = {
                "table": "table_block_requires_explicit_table_loop_mapping",
                "image": "image_block_requires_explicit_image_fields_mapping",
                "page_break": "page_break_requires_explicit_section_aware_mapping",
            }
            if block.get("type") in special_warnings:
                report["warnings"].append({"block_id": block_id, "warning": special_warnings[block["type"]]})
                continue
            role = role_for_block(block, template_spec)
            source = references.get(role) or references["body"]
            paragraph = deepcopy(source)
            seed_rpr = clear_paragraph_content(paragraph)
            para_id = safe_para_id(block_id, used_ids)
            paragraph.set(qn("w14:paraId"), para_id)
            paragraph.set(qn("w14:textId"), "77777777")
            runs = block.get("runs") or [{"text": block.get("text", ""), "marks": []}]
            inserted_runs = []
            for run_data in runs:
                run = build_run(run_data.get("text", ""), seed_rpr, run_data.get("marks"))
                inserted_runs.append((run, run_data.get("marks") or []))
                paragraph.append(run)
            if not inserted_runs:
                run = build_run("", seed_rpr)
                inserted_runs.append((run, []))
                paragraph.append(run)
            properties = ((template_spec.get("roles") or {}).get(role) or {}).get("properties", {})
            for run, marks in inserted_runs:
                apply_constraints(paragraph, run, properties)
                # Inline content marks are semantic content, so reapply them
                # after the role's base formatting has been established.
                rpr = ensure_child(run, "w:rPr", first=True)
                if "bold" in marks:
                    set_bool_child(rpr, "b", True)
                if "italic" in marks:
                    set_bool_child(rpr, "i", True)
                if "underline" in marks:
                    set_word_attr(ensure_child(rpr, "w:u"), "val", "single")
            new_nodes.append(paragraph)
            report["blocks"].append({
                "block_id": block_id,
                "type": block.get("type"),
                "role": role,
                "para_id": para_id,
                "reference": ((template_spec.get("roles") or {}).get(role) or {}).get("reference"),
                "status": "inserted",
            })
        position = list(parent).index(anchor)
        if insert == "replace":
            ppr = anchor.find("w:pPr", NS)
            if ppr is not None and ppr.find("w:sectPr", NS) is not None:
                raise RuntimeError("Refusing to replace an anchor paragraph that carries section properties")
            parent.remove(anchor)
        elif insert == "after":
            position += 1
        elif insert != "before":
            raise ValueError("insert must be before, after, or replace")
        for offset, node in enumerate(new_nodes):
            parent.insert(position + offset, node)
        ET.register_namespace("w", NS["w"])
        ET.register_namespace("w14", NS["w14"])
        ET.register_namespace("r", NS["r"])
        tree.write(document_path, encoding="UTF-8", xml_declaration=True)
        pack_directory(work, output_docx)
        report["status"] = "passed" if not report["warnings"] else "needs_review"
        return report
    finally:
        shutil.rmtree(work, ignore_errors=True)


def comparable(value: Any) -> Any:
    if isinstance(value, float):
        return round(value, 2)
    return value


def validate_inserted_content(
    template_spec: dict[str, Any],
    output_docx: str | Path,
    insertion_report: dict[str, Any],
) -> dict[str, Any]:
    output_docx = Path(output_docx).resolve()
    evidence, _ = analyze_template_contract(output_docx)
    by_para_id = {row.get("para_id"): row for row in evidence.get("paragraphs", []) if row.get("para_id")}
    checks = []
    for block in insertion_report.get("blocks", []):
        row = by_para_id.get(block.get("para_id"))
        if row is None:
            checks.append({"block_id": block.get("block_id"), "passed": False, "error": "inserted_paragraph_not_found"})
            continue
        expected = (((template_spec.get("roles") or {}).get(block.get("role")) or {}).get("properties") or {})
        mismatches = []
        for prop, rule in expected.items():
            expected_value = rule.get("value") if isinstance(rule, dict) and "value" in rule else rule
            actual_value = row.get("effective_format", {}).get(prop)
            if isinstance(expected_value, (int, float)) and isinstance(actual_value, (int, float)):
                passed = math.isclose(float(expected_value), float(actual_value), abs_tol=0.15)
            else:
                passed = comparable(expected_value) == comparable(actual_value)
            if not passed:
                mismatches.append({"property": prop, "expected": expected_value, "actual": actual_value})
        checks.append({
            "block_id": block.get("block_id"),
            "role": block.get("role"),
            "para_id": block.get("para_id"),
            "passed": not mismatches,
            "mismatches": mismatches,
        })
    protected_checks = []
    with ZipFile(output_docx) as zf:
        names = set(zf.namelist())
        for part, expected_hash in (template_spec.get("protected_parts") or {}).items():
            actual_hash = sha256_bytes(zf.read(part)) if part in names else None
            protected_checks.append({"part": part, "passed": actual_hash == expected_hash, "expected": expected_hash, "actual": actual_hash})
    unresolved = template_spec.get("unresolved_conflicts") or []
    failed = [row for row in checks + protected_checks if not row.get("passed")]
    status = "blocked" if failed else (
        "needs_review"
        if template_spec.get("status") == "needs_review" or unresolved or insertion_report.get("warnings")
        else "ready"
    )
    return {
        "status": status,
        "output": str(output_docx),
        "inserted_format_checks": checks,
        "protected_part_checks": protected_checks,
        "unresolved_conflicts": unresolved,
        "warnings": insertion_report.get("warnings", []),
    }
