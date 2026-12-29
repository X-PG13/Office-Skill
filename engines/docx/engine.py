"""DOCX renderer.

Legal memos get real heading styles, a TOC field, and numbered paragraphs.
公文 follows the public GB/T 9704 measurements with open-license font fallbacks.
"""

from __future__ import annotations

from xml.sax.saxutils import escape

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips

from engines.docx.ooxml import (
    FieldWriter,
    apply_mark,
    apply_page_extras,
    apply_paragraph,
    apply_run,
    apply_style_font,
    apply_style_paragraph,
    ensure_toc_style,
    set_page_number_format,
)
from office_skill.docx_format import RunFmt, assess_docx_format, copy_para
from office_skill.plan import PlanError


def render(plan: dict, profile: dict, out_path) -> list[str]:
    assessment = assess_docx_format(plan, profile)
    document = Document()
    _set_core(document, plan, profile)
    if plan.get("doc_kind") == "gongwen" or plan.get("gongwen"):
        _render_gongwen(document, plan, profile, assessment)
    else:
        _render_prose(document, plan, profile, assessment)
    _ask_word_to_update_fields(document)
    document.save(str(out_path))
    return assessment.unsatisfied


def _set_core(document: Document, plan: dict, profile: dict) -> None:
    props = document.core_properties
    props.title = plan["title"]
    props.author = plan.get("author", "")
    props.subject = profile["id"]
    props.category = plan.get("doc_kind", plan["file_type"])


def _font(
    run, latin: str, ea: str, size_pt: float, *, bold=False, italic=False, color="111111"
) -> None:
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    r_fonts.set(qn("w:cs"), latin)
    r_fonts.set(qn("w:eastAsia"), ea)
    lang = r_pr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        r_pr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def _mark(paragraph, latin: str, ea: str, size_pt: float, *, bold=False) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    r_pr = p_pr.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        p_pr.append(r_pr)
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    r_fonts.set(qn("w:eastAsia"), ea)
    r_fonts.set(qn("w:cs"), latin)
    size = str(int(round(size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        node = r_pr.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            r_pr.append(node)
        node.set(qn("w:val"), size)
    if bold:
        if r_pr.find(qn("w:b")) is None:
            r_pr.append(OxmlElement("w:b"))


def _doc_defaults(document: Document, latin: str, ea: str, size_pt: float) -> None:
    styles = document.styles.element
    defaults = styles.find(qn("w:docDefaults"))
    if defaults is None:
        defaults = OxmlElement("w:docDefaults")
        styles.insert(0, defaults)
    r_default = defaults.find(qn("w:rPrDefault"))
    if r_default is None:
        r_default = OxmlElement("w:rPrDefault")
        defaults.append(r_default)
    r_pr = r_default.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        r_default.append(r_pr)
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    r_fonts.set(qn("w:eastAsia"), ea)
    r_fonts.set(qn("w:cs"), latin)
    existing = r_pr.find(qn("w:rFonts"))
    if existing is not None:
        r_pr.remove(existing)
    r_pr.append(r_fonts)
    half = str(int(round(size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        node = r_pr.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            r_pr.append(node)
        node.set(qn("w:val"), half)
    lang = r_pr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        r_pr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def _apply_numbering(paragraph, level: int, num_id: str = "1") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    existing = p_pr.find(qn("w:numPr"))
    if existing is not None:
        p_pr.remove(existing)
    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), str(level))
    num = OxmlElement("w:numId")
    num.set(qn("w:val"), num_id)
    num_pr.append(ilvl)
    num_pr.append(num)
    p_pr.append(num_pr)


_HEADING_NUMBERS = {
    "decimal": (("decimal", "%1"), ("decimal", "%1.%2"), ("decimal", "%1.%2.%3")),
    "legal": (("decimal", "%1."), ("decimal", "%1.%2."), ("decimal", "%1.%2.%3.")),
    "outline": (("upperRoman", "%1"), ("upperLetter", "%2"), ("decimal", "%3")),
    "chinese": (("chineseCounting", "%1、"), ("chineseCounting", "（%2）"), ("decimal", "%3.")),
}


def _install_numbering(
    document: Document, latin: str, ea: str, *, body: bool, headings: str | None
) -> None:
    numbering = document.part.numbering_part._element
    for child in list(numbering):
        numbering.remove(child)
    parts = ['<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">']
    if body:
        parts.append(_body_numbering_xml(latin, ea))
    if headings in _HEADING_NUMBERS:
        parts.append(_heading_numbering_xml(latin, ea, headings))
    parts.append("</w:numbering>")
    parsed = parse_xml("".join(parts))
    for child in list(parsed):
        numbering.append(child)


def _body_numbering_xml(latin: str, ea: str) -> str:
    face = _font_attrs(latin, ea)
    return f"""
      <w:abstractNum w:abstractNumId="1">
        <w:multiLevelType w:val="multilevel"/>
        <w:lvl w:ilvl="0">
          <w:start w:val="1"/>
          <w:numFmt w:val="decimal"/>
          <w:lvlText w:val="%1."/>
          <w:lvlJc w:val="left"/>
          <w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>
          <w:rPr><w:rFonts {face}/></w:rPr>
        </w:lvl>
        <w:lvl w:ilvl="1">
          <w:start w:val="1"/>
          <w:numFmt w:val="lowerLetter"/>
          <w:lvlText w:val="(%2)"/>
          <w:lvlJc w:val="left"/>
          <w:pPr><w:ind w:left="840" w:hanging="420"/></w:pPr>
          <w:rPr><w:rFonts {face}/></w:rPr>
        </w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    """


def _heading_numbering_xml(latin: str, ea: str, scheme: str) -> str:
    face = _font_attrs(latin, ea)
    levels = []
    for index, (num_fmt, text) in enumerate(_HEADING_NUMBERS[scheme]):
        left = 420 * (index + 1)
        levels.append(
            f"""
        <w:lvl w:ilvl="{index}">
          <w:start w:val="1"/>
          <w:numFmt w:val="{num_fmt}"/>
          <w:lvlText w:val="{escape(text)}"/>
          <w:lvlJc w:val="left"/>
          <w:pPr><w:ind w:left="{left}" w:hanging="420"/></w:pPr>
          <w:rPr><w:rFonts {face}/></w:rPr>
        </w:lvl>"""
        )
    return f"""
      <w:abstractNum w:abstractNumId="2">
        <w:multiLevelType w:val="multilevel"/>
        {"".join(levels)}
      </w:abstractNum>
      <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
    """


def _font_attrs(latin: str, ea: str) -> str:
    latin = escape(latin, {'"': "&quot;"})
    ea = escape(ea, {'"': "&quot;"})
    return f'w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="{ea}" w:cs="{latin}"'


def _paragraph_border(paragraph, *, color="222222", edge="left", size="8") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        p_pr.append(borders)
    node = OxmlElement(f"w:{edge}")
    node.set(qn("w:val"), "single")
    node.set(qn("w:sz"), size)
    node.set(qn("w:space"), "8")
    node.set(qn("w:color"), color)
    borders.append(node)


def _ask_word_to_update_fields(document: Document) -> None:
    settings = document.settings.element
    node = OxmlElement("w:updateFields")
    node.set(qn("w:val"), "true")
    settings.append(node)


def _page_setup(section, resolved) -> None:
    section.orientation = (
        WD_ORIENT.LANDSCAPE if resolved.orientation == "landscape" else WD_ORIENT.PORTRAIT
    )
    section.page_width = Mm(resolved.page_width_mm)
    section.page_height = Mm(resolved.page_height_mm)
    margins = resolved.margins_mm
    section.top_margin = Mm(margins["top"])
    section.bottom_margin = Mm(margins["bottom"])
    section.left_margin = Mm(margins["left"])
    section.right_margin = Mm(margins["right"])
    section.header_distance = Mm(resolved.header_distance_mm)
    section.footer_distance = Mm(resolved.footer_distance_mm)
    set_page_number_format(section, resolved.page_number.fmt, resolved.page_number.start)


def _apply_section_layout(document, section, resolved) -> None:
    apply_page_extras(document, section, resolved)


def _header_footer(section, resolved, writer: FieldWriter) -> None:
    header = section.header
    header.is_linked_to_previous = False
    _fill_story(
        header.paragraphs[0], section, resolved.header, resolved.page_number, "header", writer
    )
    footer = section.footer
    footer.is_linked_to_previous = False
    _fill_story(
        footer.paragraphs[0], section, resolved.footer, resolved.page_number, "footer", writer
    )
    if resolved.different_odd_even:
        even_header = section.even_page_header
        even_header.is_linked_to_previous = False
        _fill_story(
            even_header.paragraphs[0],
            section,
            resolved.even_header or resolved.header,
            resolved.page_number,
            "header",
            writer,
        )
        even_footer = section.even_page_footer
        even_footer.is_linked_to_previous = False
        _fill_story(
            even_footer.paragraphs[0],
            section,
            resolved.even_footer or resolved.footer,
            resolved.page_number,
            "footer",
            writer,
        )


def _fill_story(paragraph, section, story, page_number, part: str, writer: FieldWriter) -> None:
    show_number = page_number.present and page_number.position == part
    width = section.page_width - section.left_margin - section.right_margin
    slots = {"left": story.left, "center": story.center, "right": story.right}
    paragraph.alignment = _story_alignment(slots, story.align, show_number, page_number.align)
    _story_tabs(paragraph, width, slots, show_number, page_number.align)
    order = ("left", "center", "right")
    started = False
    for slot in order:
        page_here = show_number and page_number.align == slot
        text = slots[slot]
        if not text and not page_here:
            continue
        if started:
            writer.add_text(paragraph, "\t", story.run, [])
        if text:
            writer.add_text(paragraph, text, story.run, [])
        if page_here:
            if text:
                writer.add_text(paragraph, " ", story.run, [])
            _write_page_field(paragraph, page_number, story.run, writer)
        started = True
    if show_number and page_number.align not in order:
        _write_page_field(paragraph, page_number, story.run, writer)
    apply_mark(paragraph, story.run)


def _story_alignment(slots: dict, align: str | None, show_number: bool, page_align: str):
    used = [name for name in ("left", "center", "right") if slots[name]]
    if show_number and page_align not in used:
        used.append(page_align)
    if len(used) > 1:
        return WD_ALIGN_PARAGRAPH.LEFT
    if used == ["center"] or (
        show_number and page_align == "center" and not slots["left"] and not slots["right"]
    ):
        return WD_ALIGN_PARAGRAPH.CENTER
    if used == ["right"]:
        return WD_ALIGN_PARAGRAPH.RIGHT
    if align == "center":
        return WD_ALIGN_PARAGRAPH.CENTER
    if align == "right":
        return WD_ALIGN_PARAGRAPH.RIGHT
    if align == "justify":
        return WD_ALIGN_PARAGRAPH.JUSTIFY
    return WD_ALIGN_PARAGRAPH.LEFT


def _story_tabs(paragraph, width, slots: dict, show_number: bool, page_align: str) -> None:
    need_center = bool(slots["center"]) or (
        show_number and page_align == "center" and (slots["left"] or slots["right"])
    )
    need_right = bool(slots["right"]) or (
        show_number and page_align == "right" and (slots["left"] or slots["center"])
    )
    if (
        slots["left"]
        and slots["right"]
        and not slots["center"]
        and not (show_number and page_align == "center")
    ):
        paragraph.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)
        return
    if need_center:
        paragraph.paragraph_format.tab_stops.add_tab_stop(int(width / 2), WD_TAB_ALIGNMENT.CENTER)
    if need_right:
        paragraph.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)


def _write_page_field(paragraph, page_number, fmt: RunFmt, writer: FieldWriter) -> None:
    if page_number.style == "dash":
        writer.add_text(paragraph, "— ", fmt, [])
        writer.add_field(paragraph, " PAGE ", fmt, cached="1")
        writer.add_text(paragraph, " —", fmt, [])
    elif page_number.style == "page_of":
        writer.add_field(paragraph, " PAGE ", fmt, cached="1")
        writer.add_text(paragraph, " / ", fmt, [])
        writer.add_field(paragraph, " NUMPAGES ", fmt, cached="1")
    else:
        writer.add_field(paragraph, " PAGE ", fmt, cached="1")


def _configure_styles(document: Document, resolved) -> None:
    body = resolved.body
    _doc_defaults(document, body.run.latin, body.run.ea, body.run.size_pt)
    normal = document.styles["Normal"]
    apply_style_font(normal, body.run)
    apply_style_paragraph(normal, body)
    for level, spec in resolved.headings.items():
        style = document.styles[f"Heading {level}"]
        apply_style_font(style, spec.run)
        apply_style_paragraph(style, spec)
    caption = document.styles["Caption"]
    apply_style_font(caption, resolved.caption)
    caption.paragraph_format.space_before = Pt(10)
    caption.paragraph_format.space_after = Pt(4)
    for level, run in resolved.toc_levels.items():
        ensure_toc_style(document, level, run)


def _render_prose(document: Document, plan: dict, profile: dict, assessment) -> None:
    _ = profile
    resolved = assessment.resolved
    writer = FieldWriter(document)
    for note in assessment.footnotes:
        writer.queue_note("footnote", note["id"], note["text"], resolved.notes)
    for note in assessment.endnotes:
        writer.queue_note("endnote", note["id"], note["text"], resolved.notes)
    _configure_styles(document, resolved)
    body_numbers = plan.get("numbering", "legal") == "legal"
    head_numbers = resolved.heading_numbering
    if body_numbers or head_numbers not in {None, "none"}:
        _install_numbering(
            document,
            resolved.body.run.latin,
            resolved.body.run.ea,
            body=body_numbers,
            headings=head_numbers,
        )
    section = document.sections[0]
    _page_setup(section, resolved)
    _header_footer(section, resolved, writer)
    _apply_section_layout(document, section, resolved)
    _add_title_block(document, plan, resolved, writer)
    if resolved.toc_include:
        _add_toc(document, plan, resolved, writer)
    counters = {"table": 0, "figure": 0, "heading": 0}
    for index, block in enumerate(plan["blocks"], start=1):
        _render_block(document, plan, resolved, assessment, writer, block, index, counters)
    _flush_unplaced(document, assessment, writer, resolved)
    writer.finish(resolved.notes)


def _add_toc(document, plan: dict, resolved, writer: FieldWriter) -> None:
    label = resolved.toc_title or ("目录" if plan["language"] == "zh" else "Contents")
    run = RunFmt(resolved.body.run.latin, resolved.body.run.ea, 16, "111111", bold=True)
    paragraph = document.add_paragraph()
    writer.add_text(paragraph, label, run, [])
    apply_mark(paragraph, run, bold=True)
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(6)
    field = RunFmt(resolved.body.run.latin, resolved.body.run.ea, 11, "111111")
    toc = document.add_paragraph()
    headings = [block["text"] for block in plan["blocks"] if block.get("type") == "heading"]
    writer.add_field(
        toc,
        f' TOC \\o "1-{resolved.toc_depth}" \\h \\z \\u ',
        field,
        cached="  ·  ".join(headings),
    )
    apply_mark(toc, field)
    toc.paragraph_format.space_after = Pt(12)


def _render_block(
    document, plan, resolved, assessment, writer, block, index: int, counters: dict
) -> None:
    kind = block["type"]
    if kind == "heading":
        _render_heading(document, resolved, assessment, writer, block, index, counters)
    elif kind == "paragraph":
        _render_paragraph(document, resolved, assessment, writer, block, index, numbered=True)
    elif kind == "definition":
        _render_definition(document, resolved, assessment, writer, block, index)
    elif kind == "quote":
        _render_quote(document, resolved, assessment, writer, block, index)
    elif kind == "table":
        counters["table"] += 1
        _render_caption(document, plan, resolved, writer, block, counters["table"], "table")
        _write_table(document, block, resolved.table, resolved.table_header_bold)
    elif kind == "figure":
        counters["figure"] += 1
        _render_caption(document, plan, resolved, writer, block, counters["figure"], "figure")
    elif kind == "signature":
        _render_signature(document, resolved, writer, block)
    elif kind == "page_break":
        document.add_page_break()
    else:
        raise PlanError(f"Unhandled block {kind}")


def _block_spec(resolved, block, base):
    spec = copy_para(base)
    cleaned, _messages = _clean(block)
    from office_skill.docx_format import _overlay_para

    _overlay_para(spec, cleaned)
    return spec


def _clean(block):
    from office_skill.docx_format import clean_block_format

    return clean_block_format(block, "block.format")


def _render_heading(
    document, resolved, assessment, writer, block, index: int, counters: dict
) -> None:
    level = int(block["level"])
    spec = _block_spec(resolved, block, resolved.headings[level])
    counters["heading"] += 1
    paragraph = document.add_paragraph(style=f"Heading {level}")
    writer.add_text(paragraph, block.get("text", ""), spec.run, assessment.xrefs)
    _anchor(writer, paragraph, assessment, index, spec.run, block)
    apply_mark(paragraph, spec.run, bold=spec.run.bold)
    apply_paragraph(paragraph, spec)
    if resolved.heading_numbering not in {None, "none"}:
        _apply_numbering(paragraph, level - 1, "2")
    writer.bookmark_paragraph(paragraph, f"h{counters['heading']}")


def _render_paragraph(
    document, resolved, assessment, writer, block, index: int, *, numbered: bool
) -> None:
    spec = _block_spec(resolved, block, resolved.body)
    paragraph = document.add_paragraph()
    _anchor(writer, paragraph, assessment, index, spec.run, block, position="start")
    writer.add_text(paragraph, block.get("text", ""), spec.run, assessment.xrefs)
    _anchor(writer, paragraph, assessment, index, spec.run, block, position="end")
    apply_mark(paragraph, spec.run)
    apply_paragraph(paragraph, spec)
    if numbered and block.get("numbered"):
        _apply_numbering(paragraph, int(block.get("level", 0)))


def _render_definition(document, resolved, assessment, writer, block, index: int) -> None:
    spec = _block_spec(resolved, block, resolved.body)
    term = RunFmt(
        spec.run.latin,
        spec.run.ea,
        spec.run.size_pt,
        spec.run.color,
        True,
        spec.run.italic,
        spec.run.underline,
    )
    paragraph = document.add_paragraph()
    writer.add_text(paragraph, block.get("term", ""), term, assessment.xrefs)
    writer.add_text(paragraph, block.get("text", ""), spec.run, assessment.xrefs)
    _anchor(writer, paragraph, assessment, index, spec.run, block, position="end")
    apply_mark(paragraph, spec.run)
    apply_paragraph(paragraph, spec)


def _render_quote(document, resolved, assessment, writer, block, index: int) -> None:
    spec = _block_spec(resolved, block, resolved.body)
    spec.align = None
    spec.first_line_chars = None
    spec.first_line_pt = 0
    spec.left_indent_pt = 0.75 * 72 / 2.54
    paragraph = document.add_paragraph()
    writer.add_text(paragraph, block.get("text", ""), spec.run, assessment.xrefs)
    _anchor(writer, paragraph, assessment, index, spec.run, block, position="end")
    apply_mark(paragraph, spec.run)
    apply_paragraph(paragraph, spec)
    paragraph.paragraph_format.right_indent = Cm(0.4)
    paragraph.paragraph_format.space_before = Pt(6)
    paragraph.paragraph_format.space_after = Pt(2)
    _paragraph_border(paragraph)
    if block.get("cite"):
        cite_run = RunFmt(spec.run.latin, spec.run.ea, 10.5, "444444")
        cite = document.add_paragraph()
        writer.add_text(cite, block["cite"], cite_run, [])
        apply_mark(cite, cite_run)
        cite.paragraph_format.left_indent = Cm(0.75)
        cite.paragraph_format.space_after = Pt(8)


def _render_caption(document, plan, resolved, writer, block, number: int, kind: str) -> None:
    language = plan["language"]
    if kind == "table":
        prefix = resolved.caption_table_prefix or ("表" if language == "zh" else "Table")
        numbering = resolved.caption_table_numbering
        label = "Table"
        bookmark = f"t{number}"
        number_bookmark = f"tnum{number}"
    else:
        prefix = resolved.caption_figure_prefix or ("图" if language == "zh" else "Figure")
        numbering = resolved.caption_figure_numbering
        label = "Figure"
        bookmark = f"f{number}"
        number_bookmark = f"fnum{number}"
    caption = document.add_paragraph(style="Caption")
    writer.add_text(caption, f"{prefix} ", resolved.caption, [])
    writer.add_seq(caption, label, numbering, resolved.caption, str(number), number_bookmark)
    writer.add_text(caption, f"  {block.get('caption', '')}", resolved.caption, [])
    apply_mark(caption, resolved.caption)
    writer.bookmark_paragraph(caption, bookmark)


def _render_signature(document, resolved, writer, block) -> None:
    spec = copy_para(resolved.body)
    spec.align = "right"
    spec.first_line_chars = None
    spec.first_line_pt = None
    for line_index, line in enumerate(block.get("lines") or []):
        paragraph = document.add_paragraph()
        writer.add_text(paragraph, line, spec.run, [])
        apply_mark(paragraph, spec.run)
        apply_paragraph(paragraph, spec, indent=False)
        paragraph.paragraph_format.space_before = Pt(16 if line_index == 0 else 0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.right_indent = Cm(1.2)


def _anchor(
    writer, paragraph, assessment, index: int, fmt: RunFmt, block: dict, position: str = "end"
) -> None:
    blob = " ".join(str(block.get(key) or "") for key in ("text", "term", "caption", "cite"))
    for note in assessment.footnotes:
        token = "{fn:" + note["id"] + "}"
        if token in blob:
            continue
        if _note_lands(note, index, position):
            writer.emit_note(paragraph, "footnote", note["id"], fmt)
    for note in assessment.endnotes:
        token = "{en:" + note["id"] + "}"
        if token in blob:
            continue
        if _note_lands(note, index, position):
            writer.emit_note(paragraph, "endnote", note["id"], fmt)
    for ref in assessment.xrefs:
        token = "{xref:" + ref.id + "}"
        if token in blob or writer.placed(ref.id):
            continue
        if ref.block == index and ref.position == position:
            writer.emit_xref(paragraph, ref.id, fmt, assessment.xrefs)


def _note_lands(note: dict, index: int, position: str) -> bool:
    return note.get("block") == index and note.get("position", "end") == position


def _flush_unplaced(document, assessment, writer: FieldWriter, resolved) -> None:
    pending_notes = [
        note
        for note in [*assessment.footnotes, *assessment.endnotes]
        if note["id"] not in writer._inserted
    ]
    pending_refs = [ref for ref in assessment.xrefs if not writer.placed(ref.id)]
    if not pending_notes and not pending_refs:
        return
    paragraph = document.add_paragraph()
    for note in assessment.footnotes:
        if note["id"] not in writer._inserted:
            writer.emit_note(paragraph, "footnote", note["id"], resolved.notes)
    for note in assessment.endnotes:
        if note["id"] not in writer._inserted:
            writer.emit_note(paragraph, "endnote", note["id"], resolved.notes)
    for ref in pending_refs:
        writer.emit_xref(paragraph, ref.id, resolved.body.run, assessment.xrefs)
    apply_mark(paragraph, resolved.body.run)
    apply_paragraph(paragraph, resolved.body)


def _add_title_block(document: Document, plan: dict, resolved, writer: FieldWriter) -> None:
    title = document.add_paragraph()
    writer.add_text(title, plan["title"], resolved.title.run, [])
    apply_mark(title, resolved.title.run, bold=resolved.title.run.bold)
    apply_paragraph(title, resolved.title)
    if plan.get("subtitle"):
        subtitle_run = RunFmt(resolved.title.run.latin, resolved.title.run.ea, 12, "333333")
        subtitle = document.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        writer.add_text(subtitle, plan["subtitle"], subtitle_run, [])
        apply_mark(subtitle, subtitle_run)
        subtitle.paragraph_format.space_after = Pt(2)
    meta = plan.get("meta") or []
    if isinstance(meta, str):
        meta = [meta]
    if meta:
        meta_run = RunFmt(resolved.title.run.latin, resolved.title.run.ea, 10.5, "444444")
        line = document.add_paragraph()
        line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        writer.add_text(line, "  ·  ".join(meta), meta_run, [])
        apply_mark(line, meta_run)
        line.paragraph_format.space_after = Pt(8)


def _write_table(document: Document, block: dict, run: RunFmt, header_bold: bool = True) -> None:
    columns = block["columns"]
    rows = block["rows"]
    table = document.add_table(rows=1 + len(rows), cols=len(columns))
    table.alignment = 1  # center; WD_TABLE_ALIGNMENT.CENTER == 1
    table.autofit = False
    _set_table_width(table, columns)
    _set_table_borders(table)
    for index, header in enumerate(columns):
        _cell(table.rows[0].cells[index], header, run, bold=header_bold)
    for row_index, row in enumerate(rows, start=1):
        for col_index, value in enumerate(row):
            _cell(table.rows[row_index].cells[col_index], value, run, bold=False)


def _cell(cell, text, run: RunFmt, *, bold) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.clear()
    fmt = RunFmt(run.latin, run.ea, run.size_pt, run.color, bold, run.italic, run.underline)
    added = paragraph.add_run("" if text is None else str(text))
    apply_run(added, fmt)
    apply_mark(paragraph, fmt, bold=bold)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0


def _set_table_width(table, columns) -> None:
    total = 8800
    each = total // len(columns)
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), "8800")
    tbl_w.set(qn("w:type"), "dxa")
    for cell_width, cell in zip([each] * len(columns), table.rows[0].cells, strict=True):
        _ = cell_width
    for column in table.columns:
        column.width = Twips(each)


def _set_table_borders(table, color="222222") -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        if edge in {"top", "bottom", "insideH"}:
            node.set(qn("w:val"), "single")
            node.set(qn("w:sz"), "8" if edge != "top" else "12")
            node.set(qn("w:space"), "0")
            node.set(qn("w:color"), color)
        else:
            node.set(qn("w:val"), "nil")
        borders.append(node)
    tbl_pr.append(borders)


def _render_gongwen(document: Document, plan: dict, profile: dict, assessment) -> None:
    fonts = profile["type"]["docx"]
    latin = fonts["latin"]
    serif = fonts["ea"]
    sans = fonts.get("ea_sans", serif)
    red = profile["palette"].get("header_red", "FF0000")
    resolved = assessment.resolved
    writer = FieldWriter(document)
    for note in assessment.footnotes:
        writer.queue_note("footnote", note["id"], note["text"], resolved.notes)
    for note in assessment.endnotes:
        writer.queue_note("endnote", note["id"], note["text"], resolved.notes)
    _configure_styles(document, resolved)
    section = document.sections[0]
    _page_setup(section, resolved)
    _header_footer(section, resolved, writer)
    _apply_section_layout(document, section, resolved)
    meta = plan["gongwen"]
    _gongwen_line(
        document, meta["org"], latin, serif, 26, align="center", color=red, bold=False, exact=36
    )
    _gongwen_line(document, "", latin, serif, 16, exact=28)
    number = _gongwen_line(document, meta["doc_number"], latin, serif, 16, align="center", exact=28)
    _paragraph_border(number, color=red, edge="bottom", size="18")
    _gongwen_line(document, "", latin, serif, 16, exact=16)
    title_run = resolved.title.run
    _gongwen_line(
        document,
        plan["title"],
        title_run.latin,
        title_run.ea,
        title_run.size_pt,
        align="center",
        color=title_run.color,
        bold=True,
        exact=32,
    )
    _gongwen_line(document, "", latin, serif, 16, exact=28)
    if resolved.toc_include:
        _add_toc(document, plan, resolved, writer)
    _gongwen_line(document, meta["recipients"], latin, serif, 16, exact=28)
    body_req = assessment.request.get("body") or {}
    indent_requested = any(
        key in body_req
        for key in (
            "first_line_indent_chars",
            "first_line_indent_pt",
            "hanging_indent_chars",
            "hanging_indent_pt",
        )
    )
    for index, block in enumerate(plan["blocks"], start=1):
        if block["type"] == "paragraph":
            level = int(block.get("level", 0))
            spec = copy_para(resolved.body)
            if level == 1:
                spec.run = RunFmt(
                    latin,
                    sans,
                    spec.run.size_pt,
                    spec.run.color,
                    True,
                    spec.run.italic,
                    spec.run.underline,
                )
            paragraph = document.add_paragraph()
            _anchor(writer, paragraph, assessment, index, spec.run, block, position="start")
            writer.add_text(paragraph, block.get("text", ""), spec.run, assessment.xrefs)
            _anchor(writer, paragraph, assessment, index, spec.run, block, position="end")
            apply_mark(paragraph, spec.run, bold=spec.run.bold)
            apply_paragraph(paragraph, spec)
            if level == 0 and not indent_requested:
                paragraph.paragraph_format.first_line_indent = Pt(spec.run.size_pt * 2)
        elif block["type"] == "page_break":
            document.add_page_break()
        else:
            raise PlanError("公文 body blocks are paragraphs (the header is the gongwen object).")
    _flush_unplaced(document, assessment, writer, resolved)
    _gongwen_line(document, "", latin, serif, 16, exact=28)
    sign = _gongwen_line(document, meta["signoff"], latin, serif, 16, align="right", exact=28)
    sign.paragraph_format.right_indent = Cm(2.26)
    dated = _gongwen_line(document, meta["date"], latin, serif, 16, align="right", exact=28)
    dated.paragraph_format.right_indent = Cm(2.26)
    _gongwen_line(document, "", latin, serif, 16, exact=28)
    _banji(document, meta, latin, serif)
    writer.finish(resolved.notes)


def _gongwen_line(
    document,
    text,
    latin,
    ea,
    size,
    *,
    align="left",
    color="000000",
    bold=False,
    exact=28,
    indent=False,
):
    paragraph = document.add_paragraph()
    paragraph.alignment = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[align]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(exact)
    if text:
        run = paragraph.add_run(text)
        _font(run, latin, ea, size, bold=bold, color=color)
    _mark(paragraph, latin, ea, size, bold=bold)
    _ = indent
    return paragraph


def _banji(document: Document, meta: dict, latin: str, ea: str) -> None:
    table = document.add_table(rows=2, cols=2)
    table.autofit = False
    _set_table_width(table, ["a", "b"])
    copy = meta.get("copy_to", "")
    printed = meta.get("print_org", meta["signoff"])
    printed_on = meta.get("print_date", meta["date"] + "印发")
    table.rows[0].cells[0].merge(table.rows[0].cells[1])
    banji = RunFmt(latin, ea, 14, "000000")
    _cell(table.rows[0].cells[0], f"抄送：{copy}" if copy else "抄送：", banji, bold=False)
    _cell(table.rows[1].cells[0], printed, banji, bold=False)
    cell = table.rows[1].cells[1]
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run(printed_on)
    _font(run, latin, ea, 14)
    _mark(paragraph, latin, ea, 14)
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        if edge in {"top", "bottom", "insideH"}:
            node.set(qn("w:val"), "single")
            node.set(qn("w:sz"), "12")
            node.set(qn("w:space"), "0")
            node.set(qn("w:color"), "000000")
        else:
            node.set(qn("w:val"), "nil")
        borders.append(node)
    tbl_pr.append(borders)
