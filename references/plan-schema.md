# Plan schema

The renderer accepts one JSON object. Validate it with `python -m office_skill render`. Unknown keys on a primitive are ignored; missing required keys fail. Unknown keys under docx `format` are not ignored: the gate names them and the delivery note repeats that sentence.

Common fields: `file_type`, `domain` (canonical id, not an alias), `language` (`zh` or `en`), `title`, optional `author`, `subtitle`.

## pptx

`slides`: a list. Each slide has `primitive` and, except the cover, `title`.

| Primitive | Fields |
| --- | --- |
| `cover` | `kicker`, `title`, `subtitle`, `meta` (string or list) |
| `section` | `kicker`, `title`, `subtitle` |
| `action` | `title`, `paragraphs` (list of strings), optional `pull` |
| `chart` | `title`, `categories`, `series` (`name`, `values`), `chart_type` (`column`, `bar`, `line`), `unit`, `insight_lead`, `insight`, `emphasis_index`, `number_format`, `illustrative`, `source` |
| `table` | `title`, `columns`, `rows` (list of lists), optional `aligns`, `widths`, `note` |
| `matrix` | `title`, `x_axis`, `y_axis`, `quadrants` (4 items with `pos` of `tl`/`tr`/`bl`/`br`, `title`, `body`) |
| `timeline` | `title`, `items` (`label`, `title`, `detail`), 3–6 items |
| `comparison` | `title`, `columns` (`title`, `points`, optional `recommended`), 2–3 columns |
| `steps` | `title`, `steps` (`title`, `detail`), 3–4 steps |
| `close` | `kicker`, `title`, `decisions` (`label`, `text`) |

Content slides in a consulting deck need `source` or `illustrative: true`. A chart always does. `\n` in a title is a hard line break.

## docx

`blocks`: `heading` (`level` 1–3, `text`), `paragraph` (`text`, optional `numbered`, `level`), `definition` (`term`, `text`), `quote` (`text`, `cite`), `table` (`caption`, `columns`, `rows`), `signature` (`lines`), `page_break`.

Also `header_left`, `header_right`, `meta`, `include_toc` (default true), `numbering` (`legal` or omit), optional `prompt` (the user prompt, used only to recover formatting), and optional `format`.

`format` holds formatting the prompt states. Omitted keys keep the profile. Keys below are the whole set. A key that is not in this set is reported and not applied. Distances under `page` are millimetres. Font sizes and point indents are points. `color` is `RRGGBB`. A Chinese size name is accepted on `size` and stored as `size_pt`: 初号 42, 小初 36, 一号 26, 小一 24, 二号 22, 小二 18, 三号 16, 小三 15, 四号 14, 小四 12, 五号 10.5, 小五 9, 六号 7.5, 小六 6.5, 七号 5.5, 八号 5.

| Object | Fields |
| --- | --- |
| `page` | `paper` (`A3` `A4` `A5` `B5` `Letter` `Legal` `Tabloid`), `orientation` (`portrait` `landscape`), `width_mm`, `height_mm`, `margins_mm` (`top` `bottom` `left` `right`), `header_distance_mm`, `footer_distance_mm`, `gutter_mm`, `gutter_side` (`left` `right`), `columns` (count, or `count` and `space_mm`), `line_numbers` (boolean, or `present` `count_by` `restart` `start`), `watermark` (text, or `present` and `text`, or `kind` `picture` and `path`), `text_direction` (`horizontal` `vertical` `lrTb` `tbRl` `btLr` `tbLr` `lrTbV` `tbRlV`) |
| `body`, `title` | `latin`, `ea`, `size_pt` or `size`, `color`, `bold`, `italic`, `underline` (`none` `single` `double` `dotted` `dash` `wave` `thick` `words`), `highlight` (a Word highlight color, or `none`), `strike`, `superscript`, `subscript`, `align` (`left` `center` `right` `justify` `distribute`), `line_spacing` (`rule` `multiple` `exact` `at_least`, `value` is a factor for `multiple` and points otherwise), `space_before_pt`, `space_after_pt`, `space_before_lines`, `space_after_lines`, `first_line_indent_pt`, `first_line_indent_chars`, `hanging_indent_pt`, `hanging_indent_chars`, `left_indent_pt`, `right_indent_pt` |
| `headings` | keys `1` `2` `3`, each the same fields as `body` |
| `heading_numbering` | `none` `decimal` `legal` `outline` `chinese` |
| `header`, `footer` | `left`, `center`, `right`, `different_odd_and_even`, `even` (the same story fields), plus the run and paragraph fields |
| `page_number` | `present`, `position` (`header` `footer`), `align` (`left` `center` `right`), `format` (`decimal` `upperRoman` `lowerRoman` `upperLetter` `lowerLetter` `chineseCounting` `decimalEnclosedCircle`), `start`, `style` (`plain` `dash` `page_of`) |
| `toc` | `include`, `depth` (1–9), `title`, `levels` (keys `1`–`9`, run fields) |
| `footnotes`, `endnotes` | list of `id` (ASCII bookmark name), `text`, optional `block` (1-based), `position` (`start` `end`) |
| `footnote_required`, `endnote_required` | boolean. True with an empty list is unsatisfied |
| `notes` | run fields for footnote and endnote text |
| `cross_references` | list of `id`, `kind` (`heading` `table` `figure` `footnote` `endnote`), `target` (heading or caption text, 1-based index, or note id), `display` (`text` `page` `number` `text_page`), optional `block`, `position` |
| `cross_reference_kinds` | list of those kinds. One field is inserted for each kind that has a target |
| `captions` | `font` (run fields); `table` and `figure` have `prefix`, `numbering` (`arabic` `chinese`), `start` |
| `table` | run fields and `header_bold` |
| `targets` | restyle only. A list of named parts: `kind` (`paragraph` `sentence` `phrase` `heading` `cell`), optional `index`, `end_index`, `last`, `text`, `match`, `occurrence`, `story` (`header` `footer` `footnote` `endnote`), `table`, `caption`, `row`, `column`, `paragraph`, and `format` with the same fields as `body` |

A `heading` or `paragraph` block may carry the same paragraph fields on its own `format`. Those override the role for that block.

Paragraph text may contain `{fn:<id>}`, `{en:<id>}`, or `{xref:<id>}`. The token is replaced by the note reference or by a `REF`, `PAGEREF`, or `NOTEREF` field. Without a block index or a token, the field is appended and the delivery note says so.

When `prompt` and `format` both set a property and the values differ, the prompt value is rendered and the difference is reported. Profile defaults fill everything else. `include_toc` still defaults to true for prose; `format.toc.include` overrides it. `header_left` and `header_right` fill header slots that `format.header` does not set.

公文: `doc_kind` = `gongwen` and a `gongwen` object: `org`, `doc_number`, `recipients`, `signoff`, `date`, optional `copy_to`, `print_org`, `print_date`. Body blocks are paragraphs with `level` 0 (indent), 1 (一、), 2, or 3. Put the enumeration in the text.

## xlsx

`years` (2–8 labels), `assumptions` (`id`, `label`, `value`, `format`, `unit`, `note`, `source`), `rows`, optional `highlights`, `returns`, `charts`, `paragraphs`, `caveat`, `illustrative`.

A row is either an input (`values`, one per year) or a formula (`expr`, optional `prev_base`). Names in `expr` are assumption ids, row ids, or `year_index`. `prev(row_id)` is the previous year. Functions: `MAX MIN ROUND ROUNDUP ABS IF`. Arithmetic and comparisons use Python spellings (`**`, `==`); the compiler emits Excel.

`returns`: `cashflow_row`, `discount_rate` (an assumption id). The engine writes NPV and IRR.

`charts`: `type` (`col` or `line`), `title`, `row`. One row per chart.

Set `illustrative: true` unless every figure is from the named sources (`data_status: "sourced"`).

## pdf

`pdf_engine` defaults to `typst`. `sections`: `heading`, `level`, optional `unnumbered`, `blocks`.

Blocks: `paragraph`, `list` (`items`), `quote`, `math` (`tex` is Typst math, not LaTeX), `table` (`caption`, `columns`, `rows`), `page_break`.

Optional: `authors` (`name`, `affiliation`), `date`, `abstract`, `keywords`, `running_head`, `classification`, `references` (`id`, `label`, `text`). Cite with `[@id]` inside paragraph text. Academic plans need a limitations section. Do not include a `doi` key.

`pdf_engine: weasyprint` renders a plain HTML letter. It is optional.
