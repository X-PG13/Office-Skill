# DOCX engine

python-docx. Two paths.

**Prose** (legal, academic, memos). Real styles: Normal, Heading 1–3, Caption. A TOC field when the table of contents is included. Legal numbering is a numbering part, not typed digits. Header and footer are fields and text, with East Asian fonts set.

`format` is applied after the profile. Only keys that are present replace the profile value. Body, heading, title, header, footer, caption, table, and note runs each keep their own face and size. Page size, orientation, and margins come from `format.page` when set. Line spacing `multiple` is a factor (`w:lineRule` `auto`); `exact` and `at_least` are points. A TOC field uses `TOC \o "1-<depth>"`; depth stays 2 when unset. TOC level formatting is a `toc N` style. Footnotes and endnotes are real parts with `footnoteReference` and `endnoteReference`. Cross-references are `REF`, `PAGEREF`, and `NOTEREF` fields on bookmarks. Caption numbers are `SEQ` fields. Heading numbering is a second numbering definition (`decimal`, `legal`, `outline`, or `chinese`).

The `docx_format` gate reads the rendered package and fails when a requested property does not match, naming the property. A property the engine cannot apply is named the same way and copied into the delivery note.

**公文** (`doc_kind: gongwen`). GB/T 9704 margins, 16 pt body, 28 pt exact line spacing, red issuing authority, red separator, 版记, unless `format` states a different measurement. Read `profiles/government.md` before writing the plan. The red is `palette.header_red` and is not used anywhere else. Heading numbering is not applied to 公文 paragraphs; that limit is reported.

```bash
python -m office_skill render plan.json -o note.docx
```

Captions are numbered 表 1 / Table 1 in document order. Do not draw a table with tab characters.
