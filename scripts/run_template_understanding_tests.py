#!/usr/bin/env python3
"""Regression tests for template understanding, content IR, and contract fill."""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))

from content_ir import parse_markdown, validate as validate_ir  # noqa: E402
from template_contract import (  # noqa: E402
    analyze_template_contract,
    fill_content_blocks,
    validate_inserted_content,
)


def check(condition, message):
    if not condition:
        raise AssertionError(message)


def set_east_asia_font(run, name):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)


def set_para_id(paragraph, value):
    paragraph._p.set(qn("w14:paraId"), value)
    paragraph._p.set(qn("w14:textId"), "77777777")


def build_fixture(path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.size = Pt(10)
    set_east_asia_font(normal, "宋体")

    base = doc.styles.add_style("Contract Body Base", WD_STYLE_TYPE.PARAGRAPH)
    base.base_style = normal
    base.font.size = Pt(11)
    set_east_asia_font(base, "宋体")
    base.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    base.paragraph_format.line_spacing = Pt(24)

    body = doc.styles.add_style("Contract Body", WD_STYLE_TYPE.PARAGRAPH)
    body.base_style = base
    body.font.size = Pt(12)

    heading = doc.styles.add_style("Heading 1 Contract", WD_STYLE_TYPE.PARAGRAPH)
    heading.base_style = normal
    heading.font.size = Pt(15)
    set_east_asia_font(heading, "宋体")

    title = doc.add_paragraph()
    set_para_id(title, "A0000001")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run("模板契约测试文档")
    title_run.font.size = Pt(20)
    set_east_asia_font(title_run, "黑体")

    requirement = doc.add_paragraph()
    set_para_id(requirement, "A0000002")
    requirement.add_run(
        "【格式要求】一级标题三号黑体；正文小四号宋体，固定行距28.6磅，首行缩进2字符；"
        "表格内容小四号（表头黑体、内容仿宋_GB2312）。"
    )

    heading_para = doc.add_paragraph(style=heading)
    set_para_id(heading_para, "A0000003")
    heading_para.add_run("一、测试章节")

    for index in range(3):
        paragraph = doc.add_paragraph(style=body)
        set_para_id(paragraph, f"A000001{index}")
        paragraph.paragraph_format.first_line_indent = Pt(24)
        run = paragraph.add_run(f"这是第{index + 1}段正文示例，用于形成重复样式证据。")
        if index == 0:
            run.font.size = Pt(14)
        set_east_asia_font(run, "宋体")

    anchor = doc.add_paragraph(style=body)
    set_para_id(anchor, "A0000020")
    anchor.add_run("写作锚点")

    table = doc.add_table(rows=2, cols=2)
    for cell_index, cell in enumerate(table.rows[0].cells):
        run = cell.paragraphs[0].add_run(f"表头{cell_index + 1}")
        set_east_asia_font(run, "黑体")
        run.font.size = Pt(12)
    for cell_index, cell in enumerate(table.rows[1].cells):
        run = cell.paragraphs[0].add_run(f"内容{cell_index + 1}")
        set_east_asia_font(run, "仿宋_GB2312")
        run.font.size = Pt(12)

    comment_target = doc.add_paragraph()
    set_para_id(comment_target, "A0000030")
    comment_run = comment_target.add_run("批注锚点")
    doc.add_comment(runs=[comment_run], text="二级标题三号楷体_GB2312", author="test")
    doc.save(path)


def property_value(spec, role, prop):
    return spec["roles"][role]["properties"][prop]["value"]


def test_style_cascade_and_direct_format(work):
    fixture = work / "fixture.docx"
    build_fixture(fixture)
    evidence, _ = analyze_template_contract(fixture)
    row = next(item for item in evidence["paragraphs"] if item["text"].startswith("这是第1段"))
    check(row["effective_format"]["run.size_pt"] == 14.0, "direct run size must override basedOn style size")
    check(row["effective_format"]["run.font.eastAsia"] == "宋体", "East Asian font must survive style cascade")
    check(row["effective_format"]["paragraph.spacing.line_pt"] == 24.0, "base style line spacing must be inherited")


def test_requirement_and_comment_compilation(work):
    fixture = work / "fixture.docx"
    build_fixture(fixture)
    evidence, spec = analyze_template_contract(fixture)
    check(property_value(spec, "heading_1", "run.font.eastAsia") == "黑体", "explicit heading font must win")
    check(property_value(spec, "heading_1", "run.size_pt") == 16.0, "Chinese 三号 must map to 16 pt")
    check(property_value(spec, "body", "paragraph.spacing.line_pt") == 28.6, "body exact line spacing must compile")
    check(property_value(spec, "body", "paragraph.indent.first_line_chars") == 2.0, "body first-line indent must compile")
    check(property_value(spec, "table_header", "run.font.eastAsia") == "黑体", "compound table-header font must compile")
    check(property_value(spec, "table_body", "run.font.eastAsia") == "仿宋_GB2312", "compound table-body font must compile")
    check(property_value(spec, "heading_2", "run.font.eastAsia") == "楷体_GB2312", "comment requirement must compile")
    sources = {row["source_type"] for row in evidence["evidence"]}
    check("comment_requirement" in sources, "comment provenance must be retained")
    check(spec["roles"]["body"]["properties"]["run.size_pt"]["source_type"] == "explicit_requirement", "explicit requirements must outrank exemplars")


def test_conflict_and_user_override(work):
    fixture = work / "fixture.docx"
    build_fixture(fixture)
    doc = Document(fixture)
    doc.add_paragraph("【格式要求】正文五号仿宋_GB2312。")
    doc.save(fixture)
    _, conflicted = analyze_template_contract(fixture)
    check(conflicted["status"] == "needs_review", "same-priority explicit conflicts must require review")
    conflict_props = {(row["role"], row["property"]) for row in conflicted["unresolved_conflicts"]}
    check(("body", "run.font.eastAsia") in conflict_props, "font conflict provenance was lost")
    overrides = {
        "roles": {
            "body": {
                "properties": {
                    "run.font.eastAsia": "宋体",
                    "run.size_pt": 12.0,
                    "run.size_cs_pt": 12.0,
                }
            }
        }
    }
    _, resolved = analyze_template_contract(fixture, overrides)
    remaining = {(row["role"], row["property"]) for row in resolved["unresolved_conflicts"]}
    check(("body", "run.font.eastAsia") not in remaining, "user override must resolve lower-priority font conflicts")
    check(property_value(resolved, "body", "run.font.eastAsia") == "宋体", "user override value must win")


def test_markdown_ir(work):
    markdown = work / "content.md"
    markdown.write_text("# 新增章节\n\n这是**强调**正文。\n\n- 条目一\n", encoding="utf-8")
    ir = parse_markdown(markdown)
    check(not validate_ir(ir), "generated content IR must validate")
    check([block["type"] for block in ir["blocks"]] == ["heading", "paragraph", "list_item"], "Markdown block mapping changed")
    check(ir["blocks"][1]["runs"][1]["marks"] == ["bold"], "inline bold mark must be preserved")
    return ir


def test_fill_and_contract_validation(work):
    fixture = work / "fixture.docx"
    build_fixture(fixture)
    _, spec = analyze_template_contract(fixture)
    ir = test_markdown_ir(work)
    output = work / "filled.docx"
    insertion = fill_content_blocks(spec, ir, output, {"text": "写作锚点"}, "after")
    check(insertion["status"] == "passed", f"unexpected insertion status: {insertion}")
    result = validate_inserted_content(spec, output, insertion)
    check(result["status"] == "ready", json.dumps(result, ensure_ascii=False, indent=2))
    check(all(row["passed"] for row in result["inserted_format_checks"]), "all inserted blocks must satisfy role contracts")
    check(all(row["passed"] for row in result["protected_part_checks"]), "protected OOXML parts must remain byte-identical")
    filled = Document(output)
    texts = [paragraph.text for paragraph in filled.paragraphs]
    anchor_index = texts.index("写作锚点")
    check(texts[anchor_index + 1 : anchor_index + 4] == ["新增章节", "这是强调正文。", "条目一"], "inserted block order changed")

    drifted = work / "filled-styles-drift.docx"
    with ZipFile(output) as source, ZipFile(drifted, "w", ZIP_DEFLATED) as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "word/styles.xml":
                data += b"\n"
            target.writestr(name, data)
    drift_result = validate_inserted_content(spec, drifted, insertion)
    check(drift_result["status"] == "blocked", "protected OOXML drift must block delivery")
    styles_check = next(row for row in drift_result["protected_part_checks"] if row["part"] == "word/styles.xml")
    check(not styles_check["passed"], "styles.xml drift must be named in the report")


def main():
    tests = [
        test_style_cascade_and_direct_format,
        test_requirement_and_comment_compilation,
        test_conflict_and_user_override,
        test_markdown_ir,
        test_fill_and_contract_validation,
    ]
    results = []
    with tempfile.TemporaryDirectory(prefix="template_understanding_tests_") as temp:
        root = Path(temp)
        for test in tests:
            work = root / test.__name__
            work.mkdir()
            try:
                test(work)
                results.append({"name": test.__name__, "status": "passed"})
            except Exception as exc:
                results.append({"name": test.__name__, "status": "failed", "error": str(exc)})
    status = "passed" if all(row["status"] == "passed" for row in results) else "failed"
    print(json.dumps({"status": status, "tests": results}, ensure_ascii=False, indent=2))
    return 0 if status == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
