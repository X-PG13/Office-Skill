"""Apply prompt formatting to an existing DOCX without rebuilding it.

The source package stays the document. Requested properties are written onto
styles, runs, sections, headers, and related parts. Unstated properties, body
text, tables, images, notes, and other structure stay as they are. When the
prompt names one paragraph, sentence, phrase, heading, or table cell, only that
part is restyled.
"""

from __future__ import annotations

import json
import re
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from engines.docx.ooxml import (
    apply_page_extras,
    apply_paragraph_spec,
    apply_run_spec,
    apply_style_spec,
    set_page_number_format,
)
from office_skill.docx_format import PAPER_MM, assess_docx_format
from office_skill.docx_target import (
    apply_target,
    flush_note_parts,
    note_part_root,
    resolve_target,
    span_limit_reports,
    target_label,
)
from office_skill.profiles import load_profile, resolve_domain

_HEADING = re.compile(r"^(?:Heading|标题)\s*([1-3])$", re.I)
_GONGWEN_MARK = re.compile(
    r"^(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\)|"
    r"[0-9]+[\.、．]|（[0-9]+）|\([0-9]+\))"
)
_WIDE = re.compile(r"全文|整篇|整个文档|entire document|whole document|document-wide", re.I)


def restyle_docx(
    source: Path,
    output: Path,
    prompt: str,
    *,
    domain: str = "legal",
    language: str | None = None,
    format_obj: dict | None = None,
    sources: list[Path] | None = None,
) -> dict:
    """Restyle ``source`` and write ``output``. Return the plan used for the gate."""
    source = Path(source)
    output = Path(output)
    document = Document(str(source))
    lang = language or _language(prompt, document)
    title = _title_text(document)
    plan = {
        "file_type": "docx",
        "domain": resolve_domain(domain),
        "language": lang,
        "title": title,
        "prompt": prompt,
        "include_toc": False,
        "restyle": True,
        "blocks": [],
    }
    if plan["domain"] == "government":
        plan["doc_kind"] = "gongwen"
        plan["gongwen"] = True
    if format_obj:
        plan["format"] = format_obj
    profile = load_profile(plan["domain"])
    assessment = assess_docx_format(plan, profile)
    request = assessment.request
    temporary_image = None
    try:
        watermark_report, temporary_image = _resolve_watermark_path(
            source, request, assessment, document, sources or []
        )
        _apply_request(document, request, prompt, assessment)
        flush_note_parts(document)
        reports = target_reports(document, request.get("targets") or [])
        if watermark_report:
            reports.append(watermark_report)
        watermark = (request.get("page") or {}).get("watermark")
        if isinstance(watermark, dict) and watermark.get("path"):
            plan.setdefault("format", {}).setdefault("page", {})["watermark"] = dict(watermark)
        reports.extend(span_limit_reports(document, request.get("targets") or []))
        if reports:
            plan["target_reports"] = reports
        output.parent.mkdir(parents=True, exist_ok=True)
        document.save(str(output))
        plan_path = output.with_suffix(".plan.json")
        plan_path.write_text(
            json.dumps(plan, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        return plan
    finally:
        if temporary_image is not None:
            temporary_image.unlink(missing_ok=True)


def _apply_request(document, request: dict, prompt: str, assessment) -> None:
    resolved = assessment.resolved
    page = request.get("page") or {}
    for section in document.sections:
        _apply_page(section, page)
        if _page_extras_requested(page, request):
            apply_page_extras(document, section, resolved)
        _apply_stories(section, request, resolved)
        _apply_page_number(section, request.get("page_number") or {}, resolved)
    body = request.get("body") or {}
    if body:
        _apply_style(document, "Normal", body)
        wide = bool(_WIDE.search(prompt or ""))
        for paragraph in document.paragraphs:
            if _heading_level(paragraph) and not wide:
                continue
            if _is_caption(paragraph) and not wide:
                continue
            _apply_paragraph(paragraph, body)
        if wide:
            for table in document.tables:
                _apply_table(table, body, header_bold=None)
    for level, spec in (request.get("headings") or {}).items():
        _apply_style(document, f"Heading {level}", spec)
        for paragraph in document.paragraphs:
            if _heading_level(paragraph) == int(level):
                _apply_paragraph(paragraph, spec)
    title = request.get("title") or {}
    if title:
        paragraph = _title_paragraph(document)
        if paragraph is not None:
            _apply_paragraph(paragraph, title)
    table = request.get("table") or {}
    if table:
        for item in document.tables:
            _apply_table(item, table, header_bold=table.get("header_bold"))
    captions = request.get("captions") or {}
    if captions.get("font"):
        _apply_style(document, "Caption", captions["font"])
        for paragraph in document.paragraphs:
            if _is_caption(paragraph):
                _apply_paragraph(paragraph, captions["font"])
    notes = request.get("notes") or {}
    if notes:
        _apply_notes(document, notes)
    numbering = request.get("heading_numbering")
    if numbering is not None:
        gongwen = bool(assessment.resolved and assessment.resolved.gongwen)
        _apply_heading_numbering(document, numbering, assessment, gongwen=gongwen)
    toc = request.get("toc") or {}
    if toc:
        _apply_toc(document, toc, request)
    _apply_targets(document, request.get("targets") or [])
    _apply_requested_notes(document, assessment)


def _apply_targets(document, targets: list) -> None:
    for target in targets:
        spec = target.get("format") or {}
        if not spec:
            continue
        resolution = resolve_target(document, target)
        if resolution.status != "ok":
            continue
        for match in resolution.matches:
            apply_target(match, spec)


def _resolve_watermark_path(
    source: Path, request: dict, assessment, document, sources: list[Path]
) -> tuple[str | None, Path | None]:
    watermark = (request.get("page") or {}).get("watermark")
    if not isinstance(watermark, dict) or watermark.get("kind") != "picture":
        return None, None
    temporary_image = None
    path = _existing_image_path(watermark.get("path"), source, sources)
    source_images = _source_images(sources)
    if path is None and not watermark.get("path"):
        if len(source_images) == 1:
            path = source_images[0]
        elif len(source_images) > 1:
            message = "page.watermark: more than one image is available; picture watermark was not applied"
            assessment.unsatisfied.append(message)
            return message, None
        else:
            extracted = _document_image_file(document)
            if extracted == "ambiguous":
                message = (
                    "page.watermark: more than one image is available; "
                    "picture watermark was not applied"
                )
                assessment.unsatisfied.append(message)
                return message, None
            if isinstance(extracted, Path):
                path = extracted
                temporary_image = extracted
    if path is not None and Path(path).is_file():
        watermark["path"] = str(path)
        if assessment.resolved is not None:
            assessment.resolved.watermark_image = str(path)
            assessment.resolved.watermark_mode = "picture"
        return None, temporary_image
    message = "page.watermark: picture watermark image was not found"
    assessment.unsatisfied.append(message)
    return message, temporary_image


def _existing_image_path(raw, source: Path, sources: list[Path]) -> Path | None:
    if not raw:
        return None
    path = Path(raw)
    if path.is_file():
        return path
    candidate = Path(source).parent / raw
    if candidate.is_file():
        return candidate
    for item in sources:
        if Path(item).name == Path(raw).name and Path(item).is_file():
            return Path(item)
    return None


def _source_images(sources: list[Path]) -> list[Path]:
    suffixes = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
    return [
        Path(item)
        for item in sources
        if Path(item).suffix.lower() in suffixes and Path(item).is_file()
    ]


def _document_image_file(document):
    images = []
    for rel in document.part.rels.values():
        if "image" in rel.reltype:
            images.append(rel.target_part)
    if not images:
        return None
    if len(images) > 1:
        return "ambiguous"
    part = images[0]
    suffix = Path(str(getattr(part, "partname", "") or "image.png")).suffix or ".png"
    handle = tempfile.NamedTemporaryFile(suffix=suffix, delete=False)
    try:
        handle.write(part.blob)
    finally:
        handle.close()
    return Path(handle.name)


def target_reports(document, targets: list) -> list[str]:
    reports: list[str] = []
    for index, target in enumerate(targets, start=1):
        spec = target.get("format") or {}
        if not spec:
            continue
        resolution = resolve_target(document, target)
        label = target_label(target, index)
        if resolution.status == "missing":
            reports.append(f"{label}: the named target was not found; formatting was not applied")
        elif resolution.status == "ambiguous":
            detail = resolution.detail or "the named target matches more than one place"
            reports.append(f"{label}: {detail}; formatting was not applied")
    return reports


def _apply_page(section, page: dict) -> None:
    if not page:
        return
    if "paper" in page or "width_mm" in page or "height_mm" in page or "orientation" in page:
        width, height, orientation = _geometry(section, page)
        section.orientation = (
            WD_ORIENT.LANDSCAPE if orientation == "landscape" else WD_ORIENT.PORTRAIT
        )
        section.page_width = Mm(width)
        section.page_height = Mm(height)
    margins = page.get("margins_mm") or {}
    if "top" in margins:
        section.top_margin = Mm(margins["top"])
    if "bottom" in margins:
        section.bottom_margin = Mm(margins["bottom"])
    if "left" in margins:
        section.left_margin = Mm(margins["left"])
    if "right" in margins:
        section.right_margin = Mm(margins["right"])
    if "header_distance_mm" in page:
        section.header_distance = Mm(page["header_distance_mm"])
    if "footer_distance_mm" in page:
        section.footer_distance = Mm(page["footer_distance_mm"])


def _geometry(section, page: dict) -> tuple[float, float, str]:
    paper = page.get("paper")
    if paper:
        base = PAPER_MM[paper]
        width = float(page.get("width_mm", base[0]))
        height = float(page.get("height_mm", base[1]))
    else:
        width = float(page.get("width_mm", section.page_width.mm))
        height = float(page.get("height_mm", section.page_height.mm))
    orientation = page.get("orientation")
    if orientation == "landscape" and width < height:
        width, height = height, width
    elif orientation == "portrait" and width > height:
        width, height = height, width
    elif orientation is None:
        orientation = "landscape" if width > height else "portrait"
    return width, height, orientation


def _page_extras_requested(page: dict, request: dict) -> bool:
    if any(
        key in page
        for key in (
            "watermark",
            "columns",
            "line_numbers",
            "gutter_mm",
            "gutter_side",
            "text_direction",
        )
    ):
        return True
    header = request.get("header") or {}
    footer = request.get("footer") or {}
    return bool(
        header.get("different_odd_and_even")
        or footer.get("different_odd_and_even")
        or header.get("even")
        or footer.get("even")
    )


def _apply_stories(section, request: dict, resolved) -> None:
    header = request.get("header") or {}
    footer = request.get("footer") or {}
    if header:
        _apply_story_part(section.header, header)
    if footer:
        _apply_story_part(section.footer, footer)
    if resolved.different_odd_even:
        even_header = header.get("even") or {
            key: header[key] for key in header if key not in {"even", "different_odd_and_even"}
        }
        even_footer = footer.get("even") or {
            key: footer[key] for key in footer if key not in {"even", "different_odd_and_even"}
        }
        section.even_page_header.is_linked_to_previous = False
        section.even_page_footer.is_linked_to_previous = False
        if not section.even_page_header.paragraphs[0].text and section.header.paragraphs:
            section.even_page_header.paragraphs[0].text = section.header.paragraphs[0].text
        if not section.even_page_footer.paragraphs[0].text and section.footer.paragraphs:
            section.even_page_footer.paragraphs[0].text = section.footer.paragraphs[0].text
        if even_header:
            _apply_story_part(section.even_page_header, even_header)
        if even_footer:
            _apply_story_part(section.even_page_footer, even_footer)


def _apply_story_part(part, spec: dict) -> None:
    part.is_linked_to_previous = False
    paragraph = part.paragraphs[0] if part.paragraphs else part.add_paragraph()
    slots = [spec[key] for key in ("left", "center", "right") if spec.get(key)]
    if slots and not _has_drawing(paragraph):
        paragraph.text = "  ".join(slots)
    elif slots:
        existing = paragraph.text
        missing = [item for item in slots if item not in existing]
        if missing:
            paragraph.add_run("  " + "  ".join(missing))
    typography = {
        key: value
        for key, value in spec.items()
        if key not in {"left", "center", "right", "even", "different_odd_and_even"}
    }
    if typography:
        _apply_paragraph(paragraph, typography)


def _apply_page_number(section, spec: dict, resolved) -> None:
    if not spec:
        return
    set_page_number_format(section, spec.get("format"), spec.get("start"))
    position = spec.get("position") or resolved.page_number.position
    host = section.header if position == "header" else section.footer
    paragraph = host.paragraphs[0] if host.paragraphs else host.add_paragraph()
    xml = paragraph._p.xml
    if spec.get("present") is False:
        _remove_page_fields(section.header)
        _remove_page_fields(section.footer)
        return
    if spec.get("present", True) and "PAGE" not in xml:
        paragraph.add_run(" ")
        _append_page_field(paragraph)


def _append_page_field(paragraph) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)
    instr_run = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    instr_run._r.append(instr)
    end_run = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    end_run._r.append(fld_end)


def _remove_page_fields(part) -> None:
    for paragraph in part.paragraphs:
        xml = paragraph._p.xml
        if "PAGE" not in xml:
            continue
        for child in list(paragraph._p):
            if child.tag == qn("w:r") and (
                child.find(qn("w:fldChar")) is not None or child.find(qn("w:instrText")) is not None
            ):
                paragraph._p.remove(child)


def _apply_style(document, name: str, spec: dict) -> None:
    try:
        style = document.styles[name]
    except KeyError:
        return
    apply_style_spec(style, spec)


def _apply_paragraph(paragraph, spec: dict) -> None:
    apply_paragraph_spec(paragraph, spec)
    for run in paragraph.runs:
        apply_run_spec(run, spec)
    if not paragraph.runs and any(key in spec for key in ("latin", "ea", "size_pt", "color")):
        run = paragraph.add_run("")
        apply_run_spec(run, spec)


def _apply_table(table, spec: dict, header_bold) -> None:
    run_spec = {key: value for key, value in spec.items() if key != "header_bold"}
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                apply_paragraph_spec(paragraph, run_spec)
                for run in paragraph.runs:
                    apply_run_spec(run, run_spec)
                    if header_bold is not None and row_index == 0:
                        apply_run_spec(run, {"bold": bool(header_bold)})


def _apply_notes(document, spec: dict) -> None:
    for rel in document.part.rels.values():
        if "footnotes" not in rel.reltype and "endnotes" not in rel.reltype:
            continue
        root = note_part_root(rel.target_part)
        for run in root.findall(".//" + qn("w:r")):
            if run.find(qn("w:t")) is None:
                continue
            _apply_run_element(run, spec)


def _apply_run_element(run, spec: dict) -> None:
    r_pr = run.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        run.insert(0, r_pr)
    if "latin" in spec or "ea" in spec:
        fonts = r_pr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, fonts)
        if "latin" in spec:
            fonts.set(qn("w:ascii"), spec["latin"])
            fonts.set(qn("w:hAnsi"), spec["latin"])
            fonts.set(qn("w:cs"), spec["latin"])
        if "ea" in spec:
            fonts.set(qn("w:eastAsia"), spec["ea"])
    if "size_pt" in spec:
        half = str(int(round(float(spec["size_pt"]) * 2)))
        for tag in ("w:sz", "w:szCs"):
            node = r_pr.find(qn(tag))
            if node is None:
                node = OxmlElement(tag)
                r_pr.append(node)
            node.set(qn("w:val"), half)
    if "color" in spec:
        node = r_pr.find(qn("w:color"))
        if node is None:
            node = OxmlElement("w:color")
            r_pr.append(node)
        node.set(qn("w:val"), spec["color"])
    from engines.docx.ooxml import _apply_run_marks

    _apply_run_marks(r_pr, spec)


def _apply_heading_numbering(document, scheme: str, assessment, *, gongwen: bool = False) -> None:
    headings = [
        paragraph for paragraph in document.paragraphs if _heading_level(paragraph) is not None
    ]
    if not headings:
        headings = _gongwen_heading_paragraphs(document, include_unmarked=gongwen)
        gongwen = gongwen or bool(headings)
    if not headings:
        assessment.unsatisfied.append(
            "heading_numbering: no heading paragraph could be identified; numbering was not applied"
        )
        return
    if scheme == "none":
        for paragraph in headings:
            p_pr = paragraph._p.get_or_add_pPr()
            node = p_pr.find(qn("w:numPr"))
            if node is not None:
                p_pr.remove(node)
        return
    num_id = _ensure_heading_numbering(document, scheme)
    if num_id is None:
        assessment.unsatisfied.append(
            "heading_numbering: the requested numbering could not be installed without changing existing numbering"
        )
        return
    numbered = 0
    for paragraph in headings:
        if gongwen and _GONGWEN_MARK.match(paragraph.text.strip()):
            numbered += 1
            continue
        level = _heading_level(paragraph) or _gongwen_level(paragraph) or 1
        _set_numpr(paragraph, max(level - 1, 0), num_id)
        numbered += 1
    if numbered == 0:
        assessment.unsatisfied.append(
            "heading_numbering: the document has no Word heading styles to number"
        )


def _ensure_heading_numbering(document, scheme: str) -> str | None:
    from engines.docx.engine import _HEADING_NUMBERS, _heading_numbering_xml

    if scheme not in _HEADING_NUMBERS:
        return None
    try:
        numbering = document.part.numbering_part._element
    except Exception:
        return None
    existing = _existing_heading_num_id(numbering, scheme)
    if existing is not None:
        return existing
    abstract_id, num_id = _unused_numbering_ids(numbering)
    latin = "Times New Roman"
    ea = "宋体"
    from docx.oxml import parse_xml

    fragment = parse_xml(
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        + _heading_numbering_xml(latin, ea, scheme)
        + "</w:numbering>"
    )
    for child in list(fragment):
        if child.get(qn("w:abstractNumId")) is not None:
            child.set(qn("w:abstractNumId"), abstract_id)
        if child.get(qn("w:numId")) is not None:
            child.set(qn("w:numId"), num_id)
        abstract_ref = child.find(qn("w:abstractNumId"))
        if abstract_ref is not None:
            abstract_ref.set(qn("w:val"), abstract_id)
        numbering.append(child)
    return num_id


def _existing_heading_num_id(numbering, scheme: str) -> str | None:
    from engines.docx.engine import _HEADING_NUMBERS

    expected = _HEADING_NUMBERS[scheme][0]
    abstracts = {}
    for child in numbering:
        abstract_id = child.get(qn("w:abstractNumId"))
        if abstract_id is None:
            continue
        level = child.find(qn("w:lvl"))
        if level is None:
            continue
        num_fmt = level.find(qn("w:numFmt"))
        lvl_text = level.find(qn("w:lvlText"))
        if num_fmt is None or lvl_text is None:
            continue
        if (num_fmt.get(qn("w:val")), lvl_text.get(qn("w:val"))) == expected:
            abstracts[abstract_id] = True
    for child in numbering:
        num_id = child.get(qn("w:numId"))
        if num_id is None:
            continue
        abstract_ref = child.find(qn("w:abstractNumId"))
        if abstract_ref is not None and abstract_ref.get(qn("w:val")) in abstracts:
            return num_id
    return None


def _unused_numbering_ids(numbering) -> tuple[str, str]:
    abstract_ids = [
        int(child.get(qn("w:abstractNumId")))
        for child in numbering
        if child.get(qn("w:abstractNumId")) and str(child.get(qn("w:abstractNumId"))).isdigit()
    ]
    num_ids = [
        int(child.get(qn("w:numId")))
        for child in numbering
        if child.get(qn("w:numId")) and str(child.get(qn("w:numId"))).isdigit()
    ]
    abstract_id = str(max(abstract_ids, default=0) + 1)
    num_id = str(max(num_ids, default=0) + 1)
    return abstract_id, num_id


def _set_numpr(paragraph, level: int, num_id: str) -> None:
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


def _apply_toc(document, toc: dict, request: dict) -> None:
    include = toc.get("include")
    blob = document.element.xml
    if include is False:
        for paragraph in list(document.paragraphs):
            if "TOC" in paragraph._p.xml:
                parent = paragraph._p.getparent()
                if parent is not None:
                    parent.remove(paragraph._p)
        return
    if include is True and "TOC" not in blob:
        depth = int(toc.get("depth", 2))
        paragraph = (
            document.paragraphs[0].insert_paragraph_before()
            if document.paragraphs
            else document.add_paragraph()
        )
        run = paragraph.add_run()
        fld = OxmlElement("w:fldChar")
        fld.set(qn("w:fldCharType"), "begin")
        run._r.append(fld)
        instr_run = paragraph.add_run()
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f' TOC \\o "1-{depth}" \\h \\z \\u '
        instr_run._r.append(instr)
        end = paragraph.add_run()
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        end._r.append(fld_end)
    _ = request


def _apply_requested_notes(document, assessment) -> None:
    # Restyle keeps existing notes. New note text is content, not formatting.
    if assessment.request.get("footnote_required") and not _has_note(document, "footnote"):
        if not assessment.request.get("footnotes"):
            assessment.unsatisfied.append(
                "footnotes: a footnote was requested but the document has no footnote text"
            )
    if assessment.request.get("endnote_required") and not _has_note(document, "endnote"):
        if not assessment.request.get("endnotes"):
            assessment.unsatisfied.append(
                "endnotes: an endnote was requested but the document has no endnote text"
            )


def _has_note(document, kind: str) -> bool:
    marker = "footnoteReference" if kind == "footnote" else "endnoteReference"
    return marker in document.element.xml


def _gongwen_heading_paragraphs(document, *, include_unmarked: bool = False) -> list:
    found = []
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        if _GONGWEN_MARK.match(text) or (
            include_unmarked and _is_unmarked_gongwen_heading(paragraph)
        ):
            found.append(paragraph)
    return found


def _is_unmarked_gongwen_heading(paragraph) -> bool:
    text = paragraph.text.strip()
    if not text or _GONGWEN_MARK.match(text) or text.endswith(("：", ":")):
        return False
    if text.startswith("附件"):
        return False
    if _paragraph_align(paragraph) in {"center", "right"}:
        return False
    if _has_first_line_indent(paragraph):
        return False
    if _heading_level(paragraph) is not None:
        return True
    return _paragraph_is_bold(paragraph)


def _paragraph_is_bold(paragraph) -> bool:
    runs = [run for run in paragraph.runs if (run.text or "").strip()]
    return bool(runs) and all(run.bold for run in runs)


def _paragraph_align(paragraph) -> str | None:
    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is None:
        return None
    node = p_pr.find(qn("w:jc"))
    if node is None:
        return None
    value = node.get(qn("w:val"))
    if value in {"center", "right", "both", "distribute"}:
        return "justify" if value == "both" else value
    return value


def _has_first_line_indent(paragraph) -> bool:
    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is None:
        return False
    indent = p_pr.find(qn("w:ind"))
    if indent is None:
        return False
    return bool(indent.get(qn("w:firstLine")) or indent.get(qn("w:firstLineChars")))


def _gongwen_level(paragraph) -> int | None:
    text = paragraph.text.strip()
    if re.match(r"^[一二三四五六七八九十百]+、", text):
        return 1
    if re.match(r"^(?:（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\))", text):
        return 2
    if re.match(r"^(?:[0-9]+[\.、．]|（[0-9]+）|\([0-9]+\))", text):
        return 3
    if paragraph.runs and paragraph.runs[0].bold:
        return 1
    if text:
        return 2
    return None


def _heading_level(paragraph) -> int | None:
    name = ""
    try:
        name = paragraph.style.name or ""
    except Exception:
        name = ""
    match = _HEADING.match(name)
    if match:
        return int(match.group(1))
    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is None:
        return None
    outline = p_pr.find(qn("w:outlineLvl"))
    if outline is not None and outline.get(qn("w:val")) in {"0", "1", "2"}:
        return int(outline.get(qn("w:val"))) + 1
    return None


def _is_caption(paragraph) -> bool:
    try:
        name = paragraph.style.name or ""
    except Exception:
        return False
    return name == "Caption" or name == "题注"


def _has_drawing(paragraph) -> bool:
    xml = paragraph._p.xml
    return "<w:drawing" in xml or "<w:pict" in xml or "<w:object" in xml


def _title_text(document) -> str:
    core = (document.core_properties.title or "").strip()
    if core:
        return core
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text:
            return text[:200]
    return "Document"


def _title_paragraph(document):
    title = (document.core_properties.title or "").strip()
    if title:
        for paragraph in document.paragraphs:
            if paragraph.text.strip() == title:
                return paragraph
    for paragraph in document.paragraphs:
        try:
            if (paragraph.style.name or "") in {"Title", "标题"}:
                return paragraph
        except Exception:
            continue
    for paragraph in document.paragraphs:
        if paragraph.text.strip():
            return paragraph
    return None


def _language(prompt: str, document) -> str:
    blob = prompt + " " + " ".join(paragraph.text for paragraph in document.paragraphs[:12])
    return "zh" if re.search(r"[\u4e00-\u9fff]", blob) else "en"
