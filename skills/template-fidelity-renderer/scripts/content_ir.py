#!/usr/bin/env python3
"""Create and validate presentation-neutral content IR for DOCX template filling."""

import argparse
import json
import re
import sys
from pathlib import Path

from template_contract import json_dump


ALLOWED_TYPES = {"heading", "paragraph", "list_item", "caption", "table", "image", "page_break"}


def inline_runs(text):
    pattern = re.compile(r"(\*\*[^*]+\*\*|__[^_]+__|\*[^*]+\*|_[^_]+_)")
    runs = []
    position = 0
    for match in pattern.finditer(text):
        if match.start() > position:
            runs.append({"text": text[position : match.start()], "marks": []})
        token = match.group(0)
        if token.startswith(("**", "__")):
            runs.append({"text": token[2:-2], "marks": ["bold"]})
        else:
            runs.append({"text": token[1:-1], "marks": ["italic"]})
        position = match.end()
    if position < len(text):
        runs.append({"text": text[position:], "marks": []})
    return runs or [{"text": text, "marks": []}]


def parse_markdown(path):
    lines = Path(path).read_text(encoding="utf-8").splitlines()
    blocks = []
    paragraph = []
    counter = 1

    def block_id():
        nonlocal counter
        value = f"b{counter:04d}"
        counter += 1
        return value

    def flush():
        nonlocal paragraph
        if paragraph:
            text = " ".join(item.strip() for item in paragraph).strip()
            if text:
                blocks.append({"id": block_id(), "type": "paragraph", "role": "body", "runs": inline_runs(text)})
            paragraph = []

    index = 0
    while index < len(lines):
        line = lines[index]
        if not line.strip():
            flush()
            index += 1
            continue
        heading = re.match(r"^(#{1,6})\s+(.+)$", line)
        if heading:
            flush()
            blocks.append({
                "id": block_id(),
                "type": "heading",
                "level": len(heading.group(1)),
                "runs": inline_runs(heading.group(2).strip()),
            })
            index += 1
            continue
        bullet = re.match(r"^(\s*)[-*+]\s+(.+)$", line)
        ordered = re.match(r"^(\s*)\d+[.)]\s+(.+)$", line)
        if bullet or ordered:
            flush()
            match = bullet or ordered
            blocks.append({
                "id": block_id(),
                "type": "list_item",
                "ordered": bool(ordered),
                "level": len(match.group(1).replace("\t", "    ")) // 2,
                "runs": inline_runs(match.group(2).strip()),
            })
            index += 1
            continue
        if line.lstrip().startswith("|") and index + 1 < len(lines) and re.match(r"^\s*\|?\s*:?-+", lines[index + 1]):
            flush()
            table_lines = [line]
            index += 2  # skip delimiter
            while index < len(lines) and lines[index].lstrip().startswith("|"):
                table_lines.append(lines[index])
                index += 1
            rows = [[cell.strip() for cell in row.strip().strip("|").split("|")] for row in table_lines]
            blocks.append({"id": block_id(), "type": "table", "rows": rows, "header_rows": 1})
            continue
        image = re.match(r"^!\[([^]]*)\]\(([^)]+)\)\s*$", line.strip())
        if image:
            flush()
            blocks.append({"id": block_id(), "type": "image", "alt": image.group(1), "source": image.group(2)})
            index += 1
            continue
        paragraph.append(line)
        index += 1
    flush()
    return {"schema_version": 1, "source": {"type": "markdown", "path": str(Path(path).resolve())}, "blocks": blocks}


def role_from_docx_style(style_name):
    name = (style_name or "").lower().replace(" ", "")
    for level in [1, 2, 3, 4, 5, 6]:
        if f"heading{level}" in name or f"标题{level}" in name:
            return "heading", level
    if "caption" in name or "题注" in name:
        return "caption", None
    return "paragraph", None


def parse_docx(path):
    try:
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ImportError as exc:
        raise RuntimeError(f"python-docx is required for DOCX content import: {exc}")
    doc = Document(path)
    blocks = []
    counter = 1
    for child in doc.element.body.iterchildren():
        block_id = f"b{counter:04d}"
        counter += 1
        if child.tag.endswith("}p"):
            paragraph = Paragraph(child, doc)
            text = paragraph.text
            if not text.strip():
                counter -= 1
                continue
            kind, level = role_from_docx_style(paragraph.style.name if paragraph.style else None)
            runs = []
            for run in paragraph.runs:
                marks = []
                if run.bold:
                    marks.append("bold")
                if run.italic:
                    marks.append("italic")
                if run.underline:
                    marks.append("underline")
                runs.append({"text": run.text, "marks": marks})
            row = {"id": block_id, "type": kind, "runs": runs or [{"text": text, "marks": []}]}
            if level:
                row["level"] = level
            if kind == "paragraph":
                row["role"] = "body"
            blocks.append(row)
        elif child.tag.endswith("}tbl"):
            table = Table(child, doc)
            blocks.append({
                "id": block_id,
                "type": "table",
                "rows": [[cell.text for cell in row.cells] for row in table.rows],
                "header_rows": 1,
            })
        else:
            counter -= 1
    return {"schema_version": 1, "source": {"type": "docx", "path": str(Path(path).resolve())}, "blocks": blocks}


def validate(ir):
    errors = []
    if ir.get("schema_version") != 1:
        errors.append("schema_version must be 1")
    blocks = ir.get("blocks")
    if not isinstance(blocks, list):
        errors.append("blocks must be an array")
        return errors
    seen = set()
    for index, block in enumerate(blocks):
        block_id = block.get("id")
        if not block_id:
            errors.append(f"blocks[{index}].id is required")
        elif block_id in seen:
            errors.append(f"duplicate block id: {block_id}")
        seen.add(block_id)
        if block.get("type") not in ALLOWED_TYPES:
            errors.append(f"blocks[{index}].type is unsupported: {block.get('type')}")
        if block.get("type") in {"heading", "paragraph", "list_item", "caption"}:
            if not isinstance(block.get("runs"), list):
                errors.append(f"blocks[{index}].runs must be an array")
    return errors


def main():
    parser = argparse.ArgumentParser(description="Create or validate template-neutral document content IR.")
    sub = parser.add_subparsers(dest="command", required=True)
    md = sub.add_parser("from-markdown")
    md.add_argument("input")
    md.add_argument("--output", required=True)
    dx = sub.add_parser("from-docx")
    dx.add_argument("input")
    dx.add_argument("--output", required=True)
    check = sub.add_parser("validate")
    check.add_argument("input")
    args = parser.parse_args()
    if args.command == "from-markdown":
        ir = parse_markdown(args.input)
    elif args.command == "from-docx":
        ir = parse_docx(args.input)
    else:
        ir = json.loads(Path(args.input).read_text(encoding="utf-8"))
    errors = validate(ir)
    if args.command != "validate":
        json_dump(args.output, ir)
    print(json.dumps({"status": "passed" if not errors else "failed", "blocks": len(ir.get("blocks", [])), "errors": errors}, ensure_ascii=False, indent=2))
    return 0 if not errors else 1


if __name__ == "__main__":
    raise SystemExit(main())

