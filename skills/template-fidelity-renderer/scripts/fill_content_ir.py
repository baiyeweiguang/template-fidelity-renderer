#!/usr/bin/env python3
import argparse
import json
from pathlib import Path

from content_ir import validate as validate_content_ir
from template_contract import fill_content_blocks, json_dump, load_spec


def main():
    parser = argparse.ArgumentParser(description="Insert presentation-neutral content IR using references and constraints from template_spec.yaml.")
    parser.add_argument("spec")
    parser.add_argument("--content", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--report", required=True)
    anchor = parser.add_mutually_exclusive_group(required=True)
    anchor.add_argument("--anchor-text")
    anchor.add_argument("--anchor-para-id")
    anchor.add_argument("--anchor-index", type=int)
    parser.add_argument("--insert", choices=["before", "after", "replace"], default="after")
    args = parser.parse_args()
    spec = load_spec(args.spec)
    content = json.loads(Path(args.content).read_text(encoding="utf-8"))
    errors = validate_content_ir(content)
    if errors:
        report = {"status": "blocked", "errors": errors, "output": str(Path(args.output).resolve())}
        json_dump(args.report, report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 2
    locator = {
        key: value
        for key, value in {
            "text": args.anchor_text,
            "para_id": args.anchor_para_id,
            "paragraph_index": args.anchor_index,
        }.items()
        if value is not None
    }
    report = fill_content_blocks(spec, content, args.output, locator, args.insert)
    json_dump(args.report, report)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("status") in {"passed", "needs_review"} else 1


if __name__ == "__main__":
    raise SystemExit(main())
