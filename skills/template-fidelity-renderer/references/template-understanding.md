# Template Understanding and Content Bridge

Read this reference when a DOC/DOCX has incomplete styles, visible format instructions, Word comments, repeated examples, or content drafted by another skill.

## Artifacts

`template_evidence.json` is the raw audit layer. It records each paragraph's source part, paragraph ID/index, section/table context, inferred role, direct formatting, and effective formatting after the Word style cascade. Requirement evidence retains the original text, parsed properties, source type, priority, confidence, and location.

`template_spec.yaml` is the reviewed contract. Each property is resolved independently and carries its selected value, provenance, priority, confidence, and evidence IDs. `reference_registry` points to real paragraphs in the client template that can be cloned for new semantic blocks.

`status` is `ready` only when the compiler found no unresolved or unknown rules. Legacy `.doc` conversion adds `legacy_conversion` to `review_reasons` and keeps the contract at `needs_review` until the rendered working copy is visually accepted.

`content_ir.json` contains writing structure and content. It does not carry fonts, sizes, margins, line spacing, or other presentation properties. The final DOCX receives presentation from `template_spec.yaml`.

## Effective format cascade

The extractor resolves:

1. `w:docDefaults`
2. recursive `w:basedOn` style inheritance
3. paragraph style `w:pStyle`
4. character style `w:rStyle`
5. paragraph direct formatting
6. run direct formatting

Chinese fonts are tracked through `w:rFonts/@w:eastAsia`; Latin fonts use `ascii` and `hAnsi`. Sizes are stored in points. Twip-based margins, indents, and spacing receive point/centimeter projections while the original OOXML remains untouched.

## Overrides

Use JSON or YAML:

```yaml
roles:
  body:
    properties:
      run.font.eastAsia: 仿宋_GB2312
      run.size_pt: 16
      paragraph.spacing.line_rule: exact
      paragraph.spacing.line_pt: 28.6
page:
  properties:
    page.margin.top_cm: 3.7
```

Overrides become `user_override` evidence and have the highest priority.

## Content IR

Minimum text block:

```json
{
  "id": "b0001",
  "type": "paragraph",
  "role": "body",
  "runs": [
    {"text": "正文内容。", "marks": []}
  ]
}
```

Supported paragraph-like types are `heading`, `paragraph`, `list_item`, and `caption`. Inline marks support `bold`, `italic`, and `underline`. Heading levels map to `heading_1` through `heading_3`; a block may name a more specific role such as `abstract_zh` when the template contract defines it.

Tables stay in Content IR during writing and require an explicit `table_loop` mapping before final insertion. This keeps table selection auditable and preserves the exact template row/cell geometry.

## Delivery gates

Treat these as blocking until resolved:

- inserted paragraph missing from the output;
- effective output properties differ from the selected contract;
- protected styles, numbering, settings, header, or footer parts drift;
- unresolved placeholders or required fields;
- missing required fonts without an approved fallback;
- failed field-refresh evidence when TOC/page numbers/cross-references matter;
- visual clipping, broken tables, unexpected blank pages, or header/footer displacement.
