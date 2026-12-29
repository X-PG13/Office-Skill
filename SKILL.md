---
name: office-skill
description: >
  Generate a professional PPTX, DOCX, XLSX, or PDF from three inputs: file type,
  professional domain, and a prompt, plus optional source files. Use when the user
  wants a slide deck, memo, opinion, official notice, spreadsheet model, or PDF
  that should look like a domain expert made it. Chinese and English are both
  first-class. An existing .docx may be restyled from a prompt. Do not rewrite
  the content of an arbitrary existing Office file.
---

# Office-Skill

The user supplies `file_type`, `domain`, and a prompt. Optional source files may
come with the prompt. Do not ask them to pick a library, a theme, or a template.

Output language follows the prompt. Simplified Chinese and English are both
first-class. Do not mix them unless the prompt does.

## Input contract

| Input | Values |
| --- | --- |
| `file_type` | `pptx`, `docx`, `xlsx`, `pdf` |
| `domain` | `consulting`, `finance`, `legal`, `academic`, `product`, `brand` (also `marketing`), `government` (公文), `education` |
| prompt | What the document must decide, explain, or teach |
| sources | Optional. Figures in the file must come from these, or be marked illustrative |
| existing `.docx` | Optional. When the task is to change formatting, restyle that file |

If the domain is not in the list, pick the closest profile, say so in the delivery note, and do not invent a mood palette.

## What to load

Load exactly one profile and one engine. Do not read the other profiles.

1. `profiles/<domain>.md` and `profiles/<domain>.json`
2. `engines/<file_type>/README.md`
3. `references/plan-schema.md` for the primitive you will use
4. `references/anti-ai-traces.md`
5. If the output is Chinese, also `references/cjk-typography.md`
6. `references/library-gotchas.md` only when a render or a gate fails

## Pipeline

1. **Interpret.** Audience, decision, language, length, and whether each number is sourced or must be labeled illustrative. Do not invent precise statistics, cases, citations, or 文号.
2. **Plan before drawing.** Write a JSON plan (see `references/plan-schema.md`). Storyline, claims, exhibits, sources. No coordinates. For `docx`, also record formatting the prompt states. See [DOCX formatting](#docx-formatting).
3. **Render** with the engine. From the repo root:

```bash
python -m office_skill render plan.json -o deliverable.pptx
```

4. **Gate.** The script grades what you must not grade yourself:

```bash
python -m office_skill gate deliverable.pptx --plan plan.json --preview-dir /tmp/preview --result gate.json
```

The command writes `gate.json`. `passed: false` means fix the plan or the content and render again. Do not flip the flag by hand.

5. **Look at every page.** Open every PNG in the preview directory. This step is required even when the JSON says passed. Check the list in `references/visual-qa.md`. A fresh pass is better than the pass that just wrote the file: you will see the sentence you meant instead of the one on the page.
6. **Deliver** the file and a short note: profile used, what is illustrative, residual risks (font substitution, fields Word will refresh). The renderer writes `*.delivery.md` beside the file.

## Domain route

| Domain | Default file when the prompt does not specify | Read |
| --- | --- | --- |
| consulting | pptx | action titles, one exhibit, source line |
| finance | xlsx | formulas, assumption sheet, blue / yellow / green |
| legal | docx | numbered paragraphs, defined terms, no invented cases |
| academic | pdf | Typst article, real citations, limitations |
| product | pptx | problem, constraint, decision |
| brand | pdf or pptx | one idea, the product's own words |
| government | docx | 公文 profile, GB/T 9704 measurements |
| education | pdf or xlsx | a calculation shown in full |

## Hard rules

- Named primitives only. Do not hand-write OOXML or raw coordinates.
- Charts, tables, and formulas are native objects. Do not paste a picture of a chart.
- Placeholder text, emoji, and generic titles (`Overview`, `关键要点`) fail the gate.
- Generation creates a new file. Restyle changes formatting on an existing `.docx` and keeps that file's content and structure. Do not rebuild the document from a new plan when the user asked to edit an existing Word file.

## DOCX formatting

When `file_type` is `docx`, read the prompt for formatting before the plan is finished. Chinese and English are both in scope. Look for font family (Latin and East Asian separately), color, size in points or a Chinese size name, bold, italic, underline, highlight, strikethrough, superscript, subscript, line spacing, spacing before and after, first-line and hanging indents, alignment, page size and orientation, margins, gutter, columns, line numbers, watermark text or a picture watermark, vertical or horizontal text direction, header and footer text, different odd and even headers or footers, page numbers, a table of contents, footnotes, endnotes, cross-references, caption numbering, and heading numbering.

Record every stated property under `format`. Also store the prompt text in `prompt`. Do not copy a profile default into `format`. A property the prompt states overrides the profile. A property it does not state stays on the profile.

`python -m office_skill extract-format <prompt file>` prints the keys it recognized and any requirement it cannot apply. Merge the object into `format`. When `format` and `prompt` disagree on one property, the prompt value is rendered and the gate reports the conflict.

The `docx_format` check compares that request with the file. A failure names the property. Copy that sentence into the delivery note. Do not describe the requirement as applied.

## Existing Word document

When the user supplies an existing `.docx` and asks to change formatting, do not write a new plan from scratch and do not call `render`. Read the prompt, then restyle the file:

```bash
python -m office_skill extract-format prompt.txt
python -m office_skill restyle source.docx --prompt-file prompt.txt -o restyled.docx --domain legal
python -m office_skill gate restyled.docx --plan restyled.plan.json --preview-dir /tmp/preview --result gate.json
```

`restyle` opens the existing package, applies only the properties the prompt states, and writes `restyled.plan.json` beside the output. A picture watermark uses an image path in the prompt when that file exists. When the prompt gives no path, a single source image supplied with the restyle is used before images already in the document. If more than one source image is supplied, or if no source image is supplied and the document contains more than one image, the picture watermark is not applied and the gate reports that. If no image is available, the gate reports that the picture watermark image was not found. Body text, tables, images, headers, footnotes, and other structure stay unless the prompt asks to change that formatting. Properties the prompt does not state keep the values already in the file. A requested property that cannot be applied is named by the gate. When a restyled 公文 paragraph already carries its numbering in the text, that text stays and Word numbering is not added on top of it. Restyle writes Word numbering onto a 公文 heading paragraph that can be identified as a heading and whose text does not already start with a numbering marker, and leaves that paragraph text unchanged. An unmarked paragraph that cannot be identified as a heading is left unchanged. If no heading can be identified, numbering is not applied and the gate reports that.

When the prompt names one part of the existing document, restyle changes only that part. Chinese and English naming are both in scope. A paragraph may be named by position, by a range of positions, or by its text. A sentence may be named by position, by a range of positions, or by text it contains. A phrase may be named by quoted wording, or by wording the prompt clearly identifies as the part to restyle. A heading may be named by its text or by its order among headings. A table cell may be named by table, row, and column, by a table caption, by an occurrence when several tables share that cell position, or by text the cell contains. Named text in a header, footer, footnote, or endnote is searched in that story. Paragraph position counts non-empty body paragraphs and skips headings, unless the prompt is naming headings. An occurrence index, or a request to change every match, selects among repeats. If the named part is missing, or matches more than one place and the prompt does not say which one, restyle does not apply that request to the rest of the document, and the gate reports that the target was not applied. Alignment, line spacing, and indent cannot be limited to a sentence or phrase; those paragraph properties are not widened onto the containing paragraph, and the gate reports that they were not applied to only that span. A prompt that does not name a specific part still restyles by category: body, document title, heading levels, headers, footers, tables, captions, notes, and page setup.
