#!/usr/bin/env python3
import argparse
import json
import sys
from pathlib import Path

from template_contract import (
    analyze_template_contract,
    convert_legacy_doc,
    dump_yaml,
    json_dump,
    load_structured,
    render_preflight_markdown,
)


def main():
    parser = argparse.ArgumentParser(description="Compile a DOC/DOCX template into evidence and a provenance-carrying template spec.")
    parser.add_argument("template")
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--overrides", help="Optional JSON/YAML user overrides with role/page properties.")
    parser.add_argument("--soffice", default="soffice", help="LibreOffice executable used only for legacy .doc conversion.")
    args = parser.parse_args()

    source = Path(args.template).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if not source.exists():
        print(f"Template not found: {source}", file=sys.stderr)
        return 2
    legacy_source = None
    template = source
    if source.suffix.lower() == ".doc":
        legacy_source = source
        template = convert_legacy_doc(source, output_dir / "converted", args.soffice)
    if template.suffix.lower() != ".docx":
        print("Template Preflight supports editable .docx and legacy .doc inputs.", file=sys.stderr)
        return 2

    overrides = load_structured(args.overrides)
    evidence, spec = analyze_template_contract(template, overrides)
    if legacy_source:
        evidence["template"]["legacy_source"] = str(legacy_source)
        spec["template"]["legacy_source"] = str(legacy_source)
        warning = "Legacy .doc was converted to a working .docx copy with LibreOffice; conversion drift requires visual review."
        spec.setdefault("warnings", []).insert(0, warning)
        if "legacy_conversion" not in spec.setdefault("review_reasons", []):
            spec["review_reasons"].append("legacy_conversion")
        spec["status"] = "needs_review"
    evidence_path = output_dir / "template_evidence.json"
    spec_json_path = output_dir / "template_spec.json"
    spec_yaml_path = output_dir / "template_spec.yaml"
    report_path = output_dir / "template_preflight.md"
    json_dump(evidence_path, evidence)
    json_dump(spec_json_path, spec)
    dump_yaml(spec_yaml_path, spec)
    report_path.write_text(render_preflight_markdown(spec, evidence), encoding="utf-8")
    summary = {
        "status": spec.get("status", "needs_review"),
        "review_reasons": spec.get("review_reasons", []),
        "template": str(template),
        "legacy_source": str(legacy_source) if legacy_source else None,
        "roles": sorted(spec.get("roles", {})),
        "evidence_count": len(evidence.get("evidence", [])),
        "explicit_requirement_count": sum(
            row.get("source_type") in {"explicit_requirement", "comment_requirement", "user_override"}
            for row in evidence.get("evidence", [])
        ),
        "unresolved_conflicts": len(spec.get("unresolved_conflicts", [])),
        "unknown_requirements": len(spec.get("unknown_requirement_evidence", [])),
        "artifacts": {
            "evidence": str(evidence_path),
            "spec_yaml": str(spec_yaml_path),
            "spec_json": str(spec_json_path),
            "report": str(report_path),
        },
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
