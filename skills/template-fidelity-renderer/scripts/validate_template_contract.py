#!/usr/bin/env python3
import argparse
import json
from pathlib import Path

from template_contract import json_dump, load_spec, validate_inserted_content


def main():
    parser = argparse.ArgumentParser(description="Validate inserted paragraphs against a template contract and protected OOXML parts.")
    parser.add_argument("spec")
    parser.add_argument("output_docx")
    parser.add_argument("--insertion-report", required=True)
    parser.add_argument("--report", required=True)
    args = parser.parse_args()
    spec = load_spec(args.spec)
    insertion = json.loads(Path(args.insertion_report).read_text(encoding="utf-8"))
    report = validate_inserted_content(spec, args.output_docx, insertion)
    json_dump(args.report, report)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report.get("status") in {"ready", "needs_review"} else 1


if __name__ == "__main__":
    raise SystemExit(main())

