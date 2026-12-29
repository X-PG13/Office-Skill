"""OOXML helpers for fonts, paragraph properties, fields, notes, and bookmarks."""

from __future__ import annotations

import re

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_UNDERLINE
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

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
_V = "urn:schemas-microsoft-com:vml"
_O = "urn:schemas-microsoft-com:office:office"
_FOOTNOTE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
_DIRECTION = {
    "horizontal": "lrTb",
    "vertical": "tbRl",
    "lrTb": "lrTb",
    "tbRl": "tbRl",
    "btLr": "btLr",
    "tbLr": "tbLr",
    "lrTbV": "lrTbV",
    "tbRlV": "tbRlV",
}
_WATERMARK_MARK = "OfficeSkillWatermark"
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
    r_pr = run._element.get_or_add_rPr()
    _rfonts(r_pr, fmt)
    _lang(r_pr)
    _apply_run_marks(
        r_pr,
        {
            "highlight": fmt.highlight,
            "strike": fmt.strike,
            "superscript": fmt.superscript,
            "subscript": fmt.subscript,
        },
    )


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
    _apply_run_marks(
        r_pr,
        {
            "highlight": fmt.highlight,
            "strike": fmt.strike,
            "superscript": fmt.superscript,
            "subscript": fmt.subscript,
        },
    )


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


def apply_run_spec(run, spec: dict) -> None:
    """Apply only the run keys that are present."""
    if not spec:
        return
    element = getattr(run, "_element", None)
    if element is None:
        element = getattr(run, "_r")
    r_pr = (
        element.get_or_add_rPr()
        if hasattr(element, "get_or_add_rPr")
        else element.find(qn("w:rPr"))
    )
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        element.insert(0, r_pr)
    font = getattr(run, "font", None)
    if "latin" in spec or "ea" in spec:
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        if "latin" in spec:
            if font is not None:
                font.name = spec["latin"]
            r_fonts.set(qn("w:ascii"), spec["latin"])
            r_fonts.set(qn("w:hAnsi"), spec["latin"])
            r_fonts.set(qn("w:cs"), spec["latin"])
        if "ea" in spec:
            r_fonts.set(qn("w:eastAsia"), spec["ea"])
    if "size_pt" in spec:
        if font is not None:
            font.size = Pt(float(spec["size_pt"]))
        half = str(int(round(float(spec["size_pt"]) * 2)))
        _set_val(r_pr, "w:sz", half)
        _set_val(r_pr, "w:szCs", half)
    if "color" in spec:
        if font is not None:
            font.color.rgb = RGBColor.from_string(spec["color"])
        _set_val(r_pr, "w:color", spec["color"])
    if "bold" in spec:
        if font is not None:
            font.bold = bool(spec["bold"])
        _toggle(r_pr, "w:b", bool(spec["bold"]))
    if "italic" in spec:
        if font is not None:
            font.italic = bool(spec["italic"])
        _toggle(r_pr, "w:i", bool(spec["italic"]))
    if "underline" in spec:
        value = spec["underline"]
        if font is not None:
            font.underline = _UNDERLINE.get(value, WD_UNDERLINE.SINGLE)
        if value == "none":
            node = r_pr.find(qn("w:u"))
            if node is not None:
                r_pr.remove(node)
        else:
            _set_val(r_pr, "w:u", value)
    _apply_run_marks(r_pr, spec)


def _apply_run_marks(r_pr, spec: dict) -> None:
    if "highlight" in spec:
        value = spec["highlight"]
        node = r_pr.find(qn("w:highlight"))
        if value in {None, False, "none"}:
            if node is not None:
                r_pr.remove(node)
        else:
            if node is None:
                node = OxmlElement("w:highlight")
                r_pr.append(node)
            node.set(qn("w:val"), str(value))
    if "strike" in spec:
        _toggle(r_pr, "w:strike", bool(spec["strike"]))
    if (
        spec.get("superscript")
        or spec.get("subscript")
        or "superscript" in spec
        or "subscript" in spec
    ):
        node = r_pr.find(qn("w:vertAlign"))
        wanted = None
        if spec.get("superscript"):
            wanted = "superscript"
        elif spec.get("subscript"):
            wanted = "subscript"
        if wanted is None:
            if node is not None:
                r_pr.remove(node)
        else:
            if node is None:
                node = OxmlElement("w:vertAlign")
                r_pr.append(node)
            node.set(qn("w:val"), wanted)


def apply_paragraph_spec(paragraph, spec: dict) -> None:
    """Apply only the paragraph keys that are present."""
    if not spec:
        return
    p_pr = (
        paragraph._p.get_or_add_pPr()
        if hasattr(paragraph._p, "get_or_add_pPr")
        else paragraph._p.find(qn("w:pPr"))
    )
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        paragraph._p.insert(0, p_pr)
    if "align" in spec:
        paragraph.alignment = _ALIGN[spec["align"]]
    spacing_keys = {
        "line_spacing",
        "space_before_pt",
        "space_after_pt",
        "space_before_lines",
        "space_after_lines",
    }
    if spacing_keys & spec.keys():
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            p_pr.append(spacing)
        if "space_before_pt" in spec:
            spacing.set(qn("w:before"), str(int(round(float(spec["space_before_pt"]) * 20))))
        if "space_after_pt" in spec:
            spacing.set(qn("w:after"), str(int(round(float(spec["space_after_pt"]) * 20))))
        if "space_before_lines" in spec:
            spacing.set(
                qn("w:beforeLines"), str(int(round(float(spec["space_before_lines"]) * 100)))
            )
        if "space_after_lines" in spec:
            spacing.set(qn("w:afterLines"), str(int(round(float(spec["space_after_lines"]) * 100))))
        if "line_spacing" in spec:
            rule = spec["line_spacing"]["rule"]
            value = float(spec["line_spacing"]["value"])
            if rule == "exact":
                spacing.set(qn("w:line"), str(int(round(value * 20))))
                spacing.set(qn("w:lineRule"), "exact")
            elif rule == "at_least":
                spacing.set(qn("w:line"), str(int(round(value * 20))))
                spacing.set(qn("w:lineRule"), "atLeast")
            else:
                spacing.set(qn("w:line"), str(int(round(value * 240))))
                spacing.set(qn("w:lineRule"), "auto")
    indent_keys = {
        "first_line_indent_pt",
        "first_line_indent_chars",
        "hanging_indent_pt",
        "hanging_indent_chars",
        "left_indent_pt",
        "right_indent_pt",
    }
    if indent_keys & spec.keys():
        ind = p_pr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            p_pr.append(ind)
        size = float(spec.get("size_pt") or 12)
        if "first_line_indent_chars" in spec:
            chars = float(spec["first_line_indent_chars"])
            ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))
            twips = spec.get("first_line_indent_pt", chars * size)
            ind.set(qn("w:firstLine"), str(int(round(float(twips) * 20))))
        elif "first_line_indent_pt" in spec:
            ind.set(qn("w:firstLine"), str(int(round(float(spec["first_line_indent_pt"]) * 20))))
        if "hanging_indent_chars" in spec:
            chars = float(spec["hanging_indent_chars"])
            ind.set(qn("w:hangingChars"), str(int(round(chars * 100))))
            twips = spec.get("hanging_indent_pt", chars * size)
            ind.set(qn("w:hanging"), str(int(round(float(twips) * 20))))
        elif "hanging_indent_pt" in spec:
            ind.set(qn("w:hanging"), str(int(round(float(spec["hanging_indent_pt"]) * 20))))
        if "left_indent_pt" in spec:
            ind.set(qn("w:left"), str(int(round(float(spec["left_indent_pt"]) * 20))))
        if "right_indent_pt" in spec:
            ind.set(qn("w:right"), str(int(round(float(spec["right_indent_pt"]) * 20))))


def apply_style_spec(style, spec: dict) -> None:
    if not spec or style is None:
        return
    r_pr = style.element.get_or_add_rPr()
    if "latin" in spec or "ea" in spec:
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        if "latin" in spec:
            style.font.name = spec["latin"]
            r_fonts.set(qn("w:ascii"), spec["latin"])
            r_fonts.set(qn("w:hAnsi"), spec["latin"])
            r_fonts.set(qn("w:cs"), spec["latin"])
        if "ea" in spec:
            r_fonts.set(qn("w:eastAsia"), spec["ea"])
    if "size_pt" in spec:
        style.font.size = Pt(float(spec["size_pt"]))
    if "color" in spec:
        style.font.color.rgb = RGBColor.from_string(spec["color"])
    if "bold" in spec:
        style.font.bold = bool(spec["bold"])
    if "italic" in spec:
        style.font.italic = bool(spec["italic"])
    if "underline" in spec:
        style.font.underline = _UNDERLINE.get(spec["underline"], WD_UNDERLINE.SINGLE)
    _apply_run_marks(r_pr, spec)
    apply_paragraph_spec(_StyleParagraph(style), spec)


class _StyleParagraph:
    """Adapter so style paragraph properties can reuse paragraph writers."""

    def __init__(self, style):
        self._style = style
        self._p = style.element

    @property
    def alignment(self):
        return self._style.paragraph_format.alignment

    @alignment.setter
    def alignment(self, value):
        self._style.paragraph_format.alignment = value


def apply_page_extras(document, section, resolved) -> None:
    """Apply watermark, columns, line numbers, gutter, odd/even stories, and text direction."""
    if resolved.gutter_mm is not None:
        section.gutter = Mm(float(resolved.gutter_mm))
    sect = section._sectPr
    if resolved.gutter_side == "right":
        _ensure_child(sect, "w:rtlGutter")
    elif resolved.gutter_side == "left":
        node = sect.find(qn("w:rtlGutter"))
        if node is not None:
            sect.remove(node)
    if resolved.columns is not None:
        cols = sect.find(qn("w:cols"))
        if cols is None:
            cols = OxmlElement("w:cols")
            sect.append(cols)
        cols.set(qn("w:num"), str(resolved.columns))
        if resolved.column_space_mm is not None:
            cols.set(qn("w:space"), str(int(round(resolved.column_space_mm * 56.6929133858))))
    _set_line_numbers(sect, resolved.line_numbers)
    if resolved.text_direction:
        node = sect.find(qn("w:textDirection"))
        if node is None:
            node = OxmlElement("w:textDirection")
            sect.append(node)
        node.set(qn("w:val"), _DIRECTION.get(resolved.text_direction, "tbRl"))
    if resolved.different_odd_even:
        _enable_even_and_odd(document)
    if resolved.watermark_mode == "picture" and resolved.watermark_image:
        _set_picture_watermark(section, resolved.watermark_image)
    elif resolved.watermark_mode == "set":
        _set_watermark(section, resolved.watermark)
    elif resolved.watermark_mode == "clear":
        _set_watermark(section, None)
        _set_picture_watermark(section, None)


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


def _toggle(parent, tag: str, on: bool) -> None:
    node = parent.find(qn(tag))
    if on:
        if node is None:
            parent.append(OxmlElement(tag))
        else:
            node.set(qn("w:val"), "true")
        return
    if node is not None:
        parent.remove(node)
    off = OxmlElement(tag)
    off.set(qn("w:val"), "0")
    parent.append(off)


def _ensure_child(parent, tag: str):
    node = parent.find(qn(tag))
    if node is None:
        node = OxmlElement(tag)
        parent.append(node)
    return node


def _enable_even_and_odd(document) -> None:
    settings = document.settings.element
    if settings.find(qn("w:evenAndOddHeaders")) is None:
        settings.append(OxmlElement("w:evenAndOddHeaders"))


def _set_line_numbers(sect, spec: dict | None) -> None:
    existing = sect.find(qn("w:lnNumType"))
    if spec is None:
        return
    if spec.get("present") is False:
        if existing is not None:
            sect.remove(existing)
        return
    node = existing if existing is not None else OxmlElement("w:lnNumType")
    node.set(qn("w:countBy"), str(int(spec.get("count_by") or 1)))
    node.set(qn("w:restart"), spec.get("restart") or "newPage")
    if spec.get("start") is not None:
        node.set(qn("w:start"), str(int(spec["start"])))
    if existing is None:
        sect.append(node)


def _set_watermark(section, text: str | None) -> None:
    header = section.header
    header.is_linked_to_previous = False
    _remove_watermarks(header._element)
    if section.even_page_header is not None:
        _remove_watermarks(section.even_page_header._element)
    if not text:
        return
    _insert_watermark(header, text)
    try:
        even = section.even_page_header
    except Exception:
        even = None
    if even is not None and even._element is not header._element:
        _insert_watermark(even, text)


def _remove_watermarks(root) -> None:
    for pict in list(root.findall(".//" + qn("w:pict"))):
        blob = pict.xml if hasattr(pict, "xml") else ""
        if _WATERMARK_MARK in blob or "PowerPlusWaterMarkObject" in blob:
            parent = pict.getparent()
            if parent is not None:
                parent.remove(pict)


def _set_picture_watermark(section, path: str | None) -> None:
    header = section.header
    header.is_linked_to_previous = False
    _remove_picture_watermarks(header._element)
    if not path:
        return
    paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    run = paragraph.add_run()
    try:
        run.add_picture(path)
    except Exception:
        return
    drawing = run._r.find(qn("w:drawing"))
    if drawing is None:
        return
    inline = drawing.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline"
    )
    if inline is None:
        return
    inline.tag = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor"
    inline.set("behindDoc", "1")
    inline.set("locked", "0")
    inline.set("layoutInCell", "1")
    inline.set("allowOverlap", "1")
    mark = OxmlElement("w:drawing")
    _ = mark
    doc_pr = inline.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
    )
    if doc_pr is not None:
        doc_pr.set("name", "OfficeSkillPictureWatermark")
        doc_pr.set("descr", "OfficeSkillPictureWatermark")


def _remove_picture_watermarks(root) -> None:
    for drawing in list(root.findall(".//" + qn("w:drawing"))):
        blob = drawing.xml if hasattr(drawing, "xml") else ""
        if "OfficeSkillPictureWatermark" in blob:
            parent = drawing.getparent()
            if parent is not None:
                parent.remove(drawing)


def _insert_watermark(header, text: str) -> None:
    paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    run = paragraph.add_run()
    pict = parse_xml(_watermark_xml(text))
    run._r.append(pict)


def _watermark_xml(text: str) -> str:
    safe = (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )
    return f"""
    <w:pict xmlns:w="{_W}" xmlns:v="{_V}" xmlns:o="{_O}">
      <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800"
        path="m@7,l@8,m@5,21600l@6,21600e">
        <v:formulas>
          <v:f eqn="sum #0 0 10800"/>
          <v:f eqn="prod #0 2 1"/>
          <v:f eqn="sum 21600 0 @1"/>
          <v:f eqn="sum 0 0 @2"/>
          <v:f eqn="sum 21600 0 @3"/>
          <v:f eqn="if @0 @3 0"/>
          <v:f eqn="if @0 21600 @1"/>
          <v:f eqn="if @0 0 @2"/>
          <v:f eqn="if @0 @4 21600"/>
          <v:f eqn="mid @5 @6"/>
          <v:f eqn="mid @8 @5"/>
          <v:f eqn="mid @7 @8"/>
          <v:f eqn="mid @6 @7"/>
          <v:f eqn="sum @6 0 @5"/>
        </v:formulas>
        <v:path textpathok="t" o:connecttype="custom"
          o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>
        <v:textpath on="t" fitshape="t"/>
        <o:lock v:ext="edit" text="t" shapetype="t"/>
      </v:shapetype>
      <v:shape id="{_WATERMARK_MARK}" o:spid="_x0000_s2049" type="#_x0000_t136"
        style="position:absolute;margin-left:0;margin-top:0;width:415pt;height:207.5pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"
        o:allowincell="f" fillcolor="silver" stroked="f">
        <v:fill opacity=".5"/>
        <v:textpath style="font-family:&quot;宋体&quot;;font-size:1pt" string="{safe}"/>
      </v:shape>
    </w:pict>
    """
