"""OOXML helpers for fonts, paragraph properties, fields, notes, and bookmarks."""

from __future__ import annotations

import re

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_UNDERLINE
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from office_skill.docx_format import BoundRef, ParaFmt, RunFmt

_TOKEN = re.compile(r"\{(xref|fn|en):([A-Za-z][A-Za-z0-9_]*)\}")
_ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "distribute": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
}
_UNDERLINE = {
    "none": WD_UNDERLINE.NONE,
    "single": WD_UNDERLINE.SINGLE,
    "double": WD_UNDERLINE.DOUBLE,
    "dotted": WD_UNDERLINE.DOTTED,
    "dash": WD_UNDERLINE.DASH,
    "wave": WD_UNDERLINE.WAVY,
    "thick": WD_UNDERLINE.THICK,
    "words": WD_UNDERLINE.WORDS,
}
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_FOOTNOTE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
_ENDNOTE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
_FOOTNOTE_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
_ENDNOTE_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"


def apply_run(run, fmt: RunFmt) -> None:
    run.font.name = fmt.latin
    run.font.size = Pt(fmt.size_pt)
    run.font.bold = fmt.bold
    run.font.italic = fmt.italic
    run.font.color.rgb = RGBColor.from_string(fmt.color)
    if fmt.underline:
        run.font.underline = _UNDERLINE.get(fmt.underline, WD_UNDERLINE.SINGLE)
    _rfonts(run._element.get_or_add_rPr(), fmt)
    _lang(run._element.get_or_add_rPr())


def apply_mark(paragraph, fmt: RunFmt, *, bold: bool | None = None) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    r_pr = p_pr.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        p_pr.append(r_pr)
    _rfonts(r_pr, fmt)
    _set_val(r_pr, "w:sz", str(int(round(fmt.size_pt * 2))))
    _set_val(r_pr, "w:szCs", str(int(round(fmt.size_pt * 2))))
    if bold or fmt.bold:
        if r_pr.find(qn("w:b")) is None:
            r_pr.append(OxmlElement("w:b"))
    if fmt.italic:
        _set_val(r_pr, "w:i", "true")
    if fmt.color:
        _set_val(r_pr, "w:color", fmt.color)
    if fmt.underline:
        _set_val(r_pr, "w:u", fmt.underline)


def apply_style_font(style, fmt: RunFmt) -> None:
    style.font.name = fmt.latin
    style.font.size = Pt(fmt.size_pt)
    style.font.bold = fmt.bold
    style.font.italic = fmt.italic
    style.font.color.rgb = RGBColor.from_string(fmt.color)
    if fmt.underline:
        style.font.underline = _UNDERLINE.get(fmt.underline, WD_UNDERLINE.SINGLE)
    r_pr = style.element.get_or_add_rPr()
    _rfonts(r_pr, fmt)


def apply_paragraph(paragraph, fmt: ParaFmt, *, indent: bool = True, align: bool = True) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    spacing = p_pr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        p_pr.append(spacing)
    spacing.set(qn("w:before"), str(int(round(fmt.space_before_pt * 20))))
    spacing.set(qn("w:after"), str(int(round(fmt.space_after_pt * 20))))
    if fmt.space_before_lines is not None:
        spacing.set(qn("w:beforeLines"), str(int(round(fmt.space_before_lines * 100))))
    if fmt.space_after_lines is not None:
        spacing.set(qn("w:afterLines"), str(int(round(fmt.space_after_lines * 100))))
    if fmt.line_rule == "exact":
        spacing.set(qn("w:line"), str(int(round(fmt.line_value * 20))))
        spacing.set(qn("w:lineRule"), "exact")
    elif fmt.line_rule == "at_least":
        spacing.set(qn("w:line"), str(int(round(fmt.line_value * 20))))
        spacing.set(qn("w:lineRule"), "atLeast")
    else:
        spacing.set(qn("w:line"), str(int(round(fmt.line_value * 240))))
        spacing.set(qn("w:lineRule"), "auto")
    if align and fmt.align:
        paragraph.alignment = _ALIGN[fmt.align]
    if indent:
        _apply_indent(p_pr, fmt)


def apply_style_paragraph(style, fmt: ParaFmt) -> None:
    p_pr = style.element.get_or_add_pPr()
    paragraph_format = style.paragraph_format
    paragraph_format.space_before = Pt(fmt.space_before_pt)
    paragraph_format.space_after = Pt(fmt.space_after_pt)
    if fmt.line_rule == "exact":
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        paragraph_format.line_spacing = Pt(fmt.line_value)
    elif fmt.line_rule == "at_least":
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        paragraph_format.line_spacing = Pt(fmt.line_value)
    else:
        paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        paragraph_format.line_spacing = fmt.line_value
    if fmt.align:
        style.paragraph_format.alignment = _ALIGN[fmt.align]
    spacing = p_pr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        p_pr.append(spacing)
    if fmt.space_before_lines is not None:
        spacing.set(qn("w:beforeLines"), str(int(round(fmt.space_before_lines * 100))))
    if fmt.space_after_lines is not None:
        spacing.set(qn("w:afterLines"), str(int(round(fmt.space_after_lines * 100))))
    _apply_indent(p_pr, fmt)


def ensure_toc_style(document, level: int, fmt: RunFmt) -> None:
    styles = document.styles.element
    style_id = f"TOC{level}"
    for node in styles.findall(qn("w:style")):
        if node.get(qn("w:styleId")) == style_id:
            styles.remove(node)
    style = OxmlElement("w:style")
    style.set(qn("w:type"), "paragraph")
    style.set(qn("w:styleId"), style_id)
    name = OxmlElement("w:name")
    name.set(qn("w:val"), f"toc {level}")
    style.append(name)
    based = OxmlElement("w:basedOn")
    based.set(qn("w:val"), "Normal")
    style.append(based)
    ui = OxmlElement("w:uiPriority")
    ui.set(qn("w:val"), "39")
    style.append(ui)
    style.append(OxmlElement("w:unhideWhenUsed"))
    r_pr = OxmlElement("w:rPr")
    _rfonts(r_pr, fmt)
    _set_val(r_pr, "w:sz", str(int(round(fmt.size_pt * 2))))
    _set_val(r_pr, "w:szCs", str(int(round(fmt.size_pt * 2))))
    _set_val(r_pr, "w:color", fmt.color)
    if fmt.bold:
        r_pr.append(OxmlElement("w:b"))
    if fmt.italic:
        _set_val(r_pr, "w:i", "true")
    if fmt.underline:
        _set_val(r_pr, "w:u", fmt.underline)
    style.append(r_pr)
    p_pr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str((level - 1) * 240))
    p_pr.append(ind)
    style.append(p_pr)
    styles.append(style)


def set_page_number_format(section, fmt: str | None, start: int | None) -> None:
    if not fmt and start is None:
        return
    sect = section._sectPr
    node = sect.find(qn("w:pgNumType"))
    if node is None:
        node = OxmlElement("w:pgNumType")
        sect.append(node)
    if fmt:
        node.set(qn("w:fmt"), fmt)
    if start is not None:
        node.set(qn("w:start"), str(start))


class FieldWriter:
    """Bookmarks, REF fields, footnotes, and endnotes for one document."""

    def __init__(self, document):
        self.document = document
        self._next_id = 0
        self._fn_seq = 0
        self._en_seq = 0
        self._inserted: set[str] = set()
        self._fn_part = None
        self._en_part = None
        self._fn_by_id: dict[str, int] = {}
        self._en_by_id: dict[str, int] = {}

    def add_text(self, paragraph, text: str, fmt: RunFmt, xrefs: list[BoundRef]) -> None:
        if not text:
            return
        position = 0
        for match in _TOKEN.finditer(text):
            if match.start() > position:
                self._plain(paragraph, text[position : match.start()], fmt)
            kind, ident = match.group(1), match.group(2)
            if kind == "xref":
                self.emit_xref(paragraph, ident, fmt, xrefs)
            else:
                self.emit_note(paragraph, "footnote" if kind == "fn" else "endnote", ident, fmt)
            position = match.end()
        if position < len(text):
            self._plain(paragraph, text[position:], fmt)

    def emit_note(self, paragraph, kind: str, ident: str, fmt: RunFmt, text: str = "") -> None:
        if ident in self._inserted:
            return
        self._inserted.add(ident)
        number = self._number_for(kind, ident)
        bookmark = f"fn_{ident}" if kind == "footnote" else f"en_{ident}"
        self._bookmark_around_next(paragraph, bookmark)
        self._note_reference(paragraph, kind, number, fmt)
        close_pending = getattr(self, "_open_bookmarks", {})
        if bookmark in close_pending:
            self._close_bookmark_after_append(paragraph, bookmark)
        if text:
            self._store_note(kind, number, text, fmt)

    def _number_for(self, kind: str, ident: str) -> int:
        if kind == "footnote":
            if ident not in self._fn_by_id:
                self._fn_seq += 1
                self._fn_by_id[ident] = self._fn_seq
            return self._fn_by_id[ident]
        if ident not in self._en_by_id:
            self._en_seq += 1
            self._en_by_id[ident] = self._en_seq
        return self._en_by_id[ident]

    def queue_note(self, kind: str, ident: str, text: str, fmt: RunFmt) -> None:
        """Remember note text before the reference run is written."""
        number = self._number_for(kind, ident)
        self._store_note(kind, number, text, fmt)

    def emit_xref(self, paragraph, ident: str, fmt: RunFmt, xrefs: list[BoundRef]) -> None:
        if ident in self._inserted:
            return
        match = next((item for item in xrefs if item.id == ident), None)
        if match is None:
            return
        self._inserted.add(ident)
        for instruction, cached in zip(match.instructions, match.cached, strict=True):
            self.add_field(paragraph, instruction, fmt, cached=cached)

    def add_field(self, paragraph, instruction: str, fmt: RunFmt, cached: str = "") -> None:
        begin = paragraph.add_run()
        apply_run(begin, fmt)
        fld = OxmlElement("w:fldChar")
        fld.set(qn("w:fldCharType"), "begin")
        begin._r.append(fld)
        instr = paragraph.add_run()
        apply_run(instr, fmt)
        node = OxmlElement("w:instrText")
        node.set(qn("xml:space"), "preserve")
        node.text = instruction
        instr._r.append(node)
        separate = paragraph.add_run()
        apply_run(separate, fmt)
        sep = OxmlElement("w:fldChar")
        sep.set(qn("w:fldCharType"), "separate")
        separate._r.append(sep)
        if cached:
            shown = paragraph.add_run(cached)
            apply_run(shown, fmt)
        end = paragraph.add_run()
        apply_run(end, fmt)
        end_el = OxmlElement("w:fldChar")
        end_el.set(qn("w:fldCharType"), "end")
        end._r.append(end_el)

    def add_seq(
        self, paragraph, label: str, numbering: str, fmt: RunFmt, cached: str, bookmark: str
    ) -> None:
        switch = "CHINESENUM3" if numbering == "chinese" else "ARABIC"
        start = len(paragraph._p)
        self.add_field(paragraph, f" SEQ {label} \\* {switch} ", fmt, cached=cached)
        self._wrap_from(paragraph, bookmark, start)

    def bookmark_paragraph(self, paragraph, name: str) -> None:
        bookmark_id = self._bid()
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(bookmark_id))
        start.set(qn("w:name"), name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(bookmark_id))
        p_pr = paragraph._p.find(qn("w:pPr"))
        if p_pr is not None:
            p_pr.addnext(start)
        else:
            paragraph._p.insert(0, start)
        paragraph._p.append(end)

    def placed(self, ident: str) -> bool:
        return ident in self._inserted

    def mark_placed(self, ident: str) -> None:
        self._inserted.add(ident)

    def finish(self, note_fmt: RunFmt) -> None:
        _ = note_fmt
        # Parts are written as notes are stored. Nothing else to flush.

    def _plain(self, paragraph, text: str, fmt: RunFmt) -> None:
        run = paragraph.add_run(text)
        apply_run(run, fmt)

    def _note_reference(self, paragraph, kind: str, number: int, fmt: RunFmt) -> None:
        run = paragraph.add_run()
        apply_run(run, fmt)
        tag = "w:footnoteReference" if kind == "footnote" else "w:endnoteReference"
        ref = OxmlElement(tag)
        ref.set(qn("w:id"), str(number))
        run._r.append(ref)

    def _store_note(self, kind: str, number: int, text: str, fmt: RunFmt) -> None:
        part = self._ensure_part(kind)
        root = part.element
        tag = "w:footnote" if kind == "footnote" else "w:endnote"
        existing = [node for node in root if node.get(qn("w:id")) == str(number)]
        for node in existing:
            root.remove(node)
        note = OxmlElement(tag)
        note.set(qn("w:id"), str(number))
        paragraph = OxmlElement("w:p")
        p_pr = OxmlElement("w:pPr")
        style = OxmlElement("w:pStyle")
        style.set(qn("w:val"), "FootnoteText" if kind == "footnote" else "EndnoteText")
        p_pr.append(style)
        paragraph.append(p_pr)
        ref_run = OxmlElement("w:r")
        r_pr = OxmlElement("w:rPr")
        _rfonts(r_pr, fmt)
        _set_val(r_pr, "w:sz", str(int(round(fmt.size_pt * 2))))
        _set_val(r_pr, "w:color", fmt.color)
        ref_run.append(r_pr)
        ref_run.append(OxmlElement("w:footnoteRef" if kind == "footnote" else "w:endnoteRef"))
        paragraph.append(ref_run)
        text_run = OxmlElement("w:r")
        text_pr = OxmlElement("w:rPr")
        _rfonts(text_pr, fmt)
        _set_val(text_pr, "w:sz", str(int(round(fmt.size_pt * 2))))
        _set_val(text_pr, "w:color", fmt.color)
        text_run.append(text_pr)
        node = OxmlElement("w:t")
        node.set(qn("xml:space"), "preserve")
        node.text = text if text.startswith(" ") else f" {text}"
        text_run.append(node)
        paragraph.append(text_run)
        note.append(paragraph)
        root.append(note)

    def _ensure_part(self, kind: str):
        if kind == "footnote":
            if self._fn_part is None:
                self._fn_part = _note_part(
                    self.document,
                    "/word/footnotes.xml",
                    _FOOTNOTE_TYPE,
                    _FOOTNOTE_REL,
                    "footnotes",
                    "footnote",
                )
            return self._fn_part
        if self._en_part is None:
            self._en_part = _note_part(
                self.document,
                "/word/endnotes.xml",
                _ENDNOTE_TYPE,
                _ENDNOTE_REL,
                "endnotes",
                "endnote",
            )
        return self._en_part

    def _bookmark_around_next(self, paragraph, name: str) -> None:
        bookmark_id = self._bid()
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(bookmark_id))
        start.set(qn("w:name"), name)
        paragraph._p.append(start)
        self._open_bookmarks = getattr(self, "_open_bookmarks", {})
        self._open_bookmarks[name] = bookmark_id

    def _close_bookmark_after_append(self, paragraph, name: str) -> None:
        bookmark_id = self._open_bookmarks.pop(name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(bookmark_id))
        paragraph._p.append(end)

    def _wrap_from(self, paragraph, name: str, start_index: int) -> None:
        bookmark_id = self._bid()
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(bookmark_id))
        start.set(qn("w:name"), name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(bookmark_id))
        paragraph._p.insert(start_index, start)
        paragraph._p.append(end)

    def _bid(self) -> int:
        self._next_id += 1
        return self._next_id


def _note_part(
    document, partname: str, content_type: str, reltype: str, root_tag: str, item_tag: str
):
    for rel in document.part.rels.values():
        if rel.reltype == reltype:
            return rel.target_part
    xml = (
        f'<w:{root_tag} xmlns:w="{_W}">'
        f'<w:{item_tag} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{item_tag}>'
        f'<w:{item_tag} w:type="continuationSeparator" w:id="0">'
        f"<w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{item_tag}>"
        f"</w:{root_tag}>"
    )
    element = parse_xml(xml)
    part = XmlPart(PackURI(partname), content_type, element, document.part.package)
    document.part.relate_to(part, reltype)
    return part


def _apply_indent(p_pr, fmt: ParaFmt) -> None:
    ind = p_pr.find(qn("w:ind"))
    needed = any(
        value is not None
        for value in (
            fmt.first_line_chars,
            fmt.first_line_pt,
            fmt.hanging_chars,
            fmt.hanging_pt,
            fmt.left_indent_pt,
            fmt.right_indent_pt,
        )
    )
    if not needed:
        return
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    size = fmt.run.size_pt
    if fmt.first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(int(round(fmt.first_line_chars * 100))))
        twips = fmt.first_line_pt if fmt.first_line_pt is not None else fmt.first_line_chars * size
        ind.set(qn("w:firstLine"), str(int(round(twips * 20))))
    elif fmt.first_line_pt is not None:
        ind.set(qn("w:firstLine"), str(int(round(fmt.first_line_pt * 20))))
    if fmt.hanging_chars is not None:
        ind.set(qn("w:hangingChars"), str(int(round(fmt.hanging_chars * 100))))
        twips = fmt.hanging_pt if fmt.hanging_pt is not None else fmt.hanging_chars * size
        ind.set(qn("w:hanging"), str(int(round(twips * 20))))
    elif fmt.hanging_pt is not None:
        ind.set(qn("w:hanging"), str(int(round(fmt.hanging_pt * 20))))
    if fmt.left_indent_pt is not None:
        ind.set(qn("w:left"), str(int(round(fmt.left_indent_pt * 20))))
    if fmt.right_indent_pt is not None:
        ind.set(qn("w:right"), str(int(round(fmt.right_indent_pt * 20))))


def _rfonts(r_pr, fmt: RunFmt) -> None:
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), fmt.latin)
    r_fonts.set(qn("w:hAnsi"), fmt.latin)
    r_fonts.set(qn("w:cs"), fmt.latin)
    r_fonts.set(qn("w:eastAsia"), fmt.ea)


def _lang(r_pr) -> None:
    lang = r_pr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        r_pr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def _set_val(parent, tag: str, value: str) -> None:
    node = parent.find(qn(tag))
    if node is None:
        node = OxmlElement(tag)
        parent.append(node)
    node.set(qn("w:val"), value)
