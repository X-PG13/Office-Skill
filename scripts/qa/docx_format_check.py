"""Compare a docx plan's formatting request with the rendered package."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from docx.oxml.ns import qn
from lxml import etree

from office_skill.docx_format import assess_docx_format

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = {"w": _W}
_ALIGN = {
    "both": "justify",
    "left": "left",
    "center": "center",
    "right": "right",
    "distribute": "distribute",
    "start": "left",
    "end": "right",
}


def check_docx_format(path: Path, plan: dict | None, profile: dict | None) -> list[str]:
    if not plan or profile is None or plan.get("file_type") not in {None, "docx"}:
        return []
    assessment = assess_docx_format(plan, profile)
    issues = list(assessment.unsatisfied)
    if not path.is_file():
        return issues
    from docx import Document

    document = Document(str(path))
    package = _parts(path)
    request = assessment.request
    issues.extend(_page(document, package, request.get("page") or {}))
    issues.extend(_odd_even(document, package, request))
    issues.extend(_run_block(document.styles["Normal"], request.get("body") or {}, "body"))
    for level, spec in (request.get("headings") or {}).items():
        style = document.styles[f"Heading {level}"]
        issues.extend(_run_block(style, spec, f"headings.{level}"))
    if request.get("title"):
        issues.extend(_title(document, plan, request["title"]))
    issues.extend(_story(document, "header", request.get("header") or {}))
    issues.extend(_story(document, "footer", request.get("footer") or {}))
    issues.extend(_page_number(document, request.get("page_number") or {}))
    issues.extend(_toc(document, package, request.get("toc") or {}))
    issues.extend(_notes(package, request.get("footnotes") or [], "footnote"))
    issues.extend(_notes(package, request.get("endnotes") or [], "endnote"))
    issues.extend(_note_style(package, request.get("notes") or {}))
    issues.extend(_xrefs(package, assessment.xrefs))
    issues.extend(_captions(document, package, request.get("captions") or {}))
    issues.extend(_table(document, request.get("table") or {}))
    issues.extend(_heading_numbers(document, package, request.get("heading_numbering"), plan))
    issues.extend(_blocks(document, plan))
    if plan.get("restyle"):
        issues.extend(_restyle_limits(document, request, plan))
        issues.extend(_targets(document, request.get("targets") or []))
    elif request.get("targets"):
        issues.append(
            "targets: named content formatting applies when restyling an existing document"
        )
    return list(dict.fromkeys(issues))


def _parts(path: Path) -> dict[str, str]:
    with zipfile.ZipFile(path) as package:
        return {
            name: package.read(name).decode("utf-8")
            for name in package.namelist()
            if name.endswith(".xml")
        }


def _page(document, package: dict[str, str], page: dict) -> list[str]:
    if not page:
        return []
    issues = []
    section = document.sections[0]
    width = section.page_width.mm
    height = section.page_height.mm
    if "width_mm" in page:
        issues.extend(_near("page.width_mm", width, page["width_mm"], 0.8, "mm"))
    if "height_mm" in page:
        issues.extend(_near("page.height_mm", height, page["height_mm"], 0.8, "mm"))
    if "paper" in page or "orientation" in page:
        if page.get("orientation") == "landscape" and width + 0.8 < height:
            issues.append("page.orientation: requested landscape, document is portrait")
        if page.get("orientation") == "portrait" and height + 0.8 < width:
            issues.append("page.orientation: requested portrait, document is landscape")
        if "paper" in page and "width_mm" not in page and "height_mm" not in page:
            from office_skill.docx_format import PAPER_MM

            short, long = sorted(PAPER_MM[page["paper"]])
            actual = sorted((width, height))
            if abs(actual[0] - short) > 1 or abs(actual[1] - long) > 1:
                issues.append(
                    f"page.paper: requested {page['paper']}, document is {width:.1f} mm by {height:.1f} mm"
                )
    margins = page.get("margins_mm") or {}
    actual_margins = {
        "top": section.top_margin.mm,
        "bottom": section.bottom_margin.mm,
        "left": section.left_margin.mm,
        "right": section.right_margin.mm,
    }
    for side, expected in margins.items():
        issues.extend(_near(f"page.margins_mm.{side}", actual_margins[side], expected, 0.8, "mm"))
    if "header_distance_mm" in page:
        issues.extend(
            _near(
                "page.header_distance_mm",
                section.header_distance.mm,
                page["header_distance_mm"],
                0.8,
                "mm",
            )
        )
    if "footer_distance_mm" in page:
        issues.extend(
            _near(
                "page.footer_distance_mm",
                section.footer_distance.mm,
                page["footer_distance_mm"],
                0.8,
                "mm",
            )
        )
    issues.extend(_page_extras(document, package, page))
    return issues


def _page_extras(document, package: dict[str, str], page: dict) -> list[str]:
    issues = []
    section = document.sections[0]
    sect = section._sectPr
    if "gutter_mm" in page:
        issues.extend(_near("page.gutter_mm", section.gutter.mm, page["gutter_mm"], 0.8, "mm"))
    if page.get("gutter_side") == "right" and sect.find(qn("w:rtlGutter")) is None:
        issues.append("page.gutter_side: requested right, document gutter is not on the right")
    if page.get("gutter_side") == "left" and sect.find(qn("w:rtlGutter")) is not None:
        issues.append("page.gutter_side: requested left, document gutter is on the right")
    if "columns" in page:
        expected = (
            page["columns"]["count"] if isinstance(page["columns"], dict) else page["columns"]
        )
        cols = sect.find(qn("w:cols"))
        actual = int(cols.get(qn("w:num"))) if cols is not None and cols.get(qn("w:num")) else 1
        if actual != int(expected):
            issues.append(f"page.columns: requested {expected}, document has {actual}")
        if isinstance(page["columns"], dict) and "space_mm" in page["columns"]:
            space = None
            if cols is not None and cols.get(qn("w:space")):
                space = int(cols.get(qn("w:space"))) / 56.6929133858
            issues.extend(
                _near("page.columns.space_mm", space, page["columns"]["space_mm"], 0.8, "mm")
            )
    if "line_numbers" in page:
        spec = page["line_numbers"]
        present = spec is True or (isinstance(spec, dict) and spec.get("present", True))
        if spec is False or (isinstance(spec, dict) and spec.get("present") is False):
            present = False
        node = sect.find(qn("w:lnNumType"))
        if present and node is None:
            issues.append("page.line_numbers: requested line numbers, document has none")
        if not present and node is not None:
            issues.append("page.line_numbers: requested none, document still has line numbers")
        if present and node is not None and isinstance(spec, dict):
            if "count_by" in spec and node.get(qn("w:countBy")) != str(spec["count_by"]):
                issues.append(
                    f"page.line_numbers.count_by: requested {spec['count_by']}, document has {node.get(qn('w:countBy'))}"
                )
            if "restart" in spec and (node.get(qn("w:restart")) or "newPage") != spec["restart"]:
                issues.append(
                    f"page.line_numbers.restart: requested {spec['restart']}, document has {node.get(qn('w:restart'))}"
                )
    if "text_direction" in page:
        node = sect.find(qn("w:textDirection"))
        actual = node.get(qn("w:val")) if node is not None else "lrTb"
        expected = {
            "horizontal": "lrTb",
            "vertical": "tbRl",
        }.get(page["text_direction"], page["text_direction"])
        if actual != expected:
            issues.append(
                f"page.text_direction: requested {page['text_direction']}, document has {actual}"
            )
    if "watermark" in page:
        mark = page["watermark"]
        blob = " ".join(value for name, value in package.items() if name.startswith("word/header"))
        wanted = None
        present = True
        if mark is False or (isinstance(mark, dict) and mark.get("present") is False):
            present = False
        elif isinstance(mark, str):
            wanted = mark
        elif isinstance(mark, dict):
            wanted = mark.get("text")
        found = "OfficeSkillWatermark" in blob or "PowerPlusWaterMarkObject" in blob
        picture = "OfficeSkillPictureWatermark" in blob
        kind = mark.get("kind") if isinstance(mark, dict) else None
        if present and kind == "picture":
            if not picture:
                issues.append("page.watermark: requested a picture watermark, document has none")
            return issues
        if present and not found and not picture:
            issues.append("page.watermark: requested a watermark, document has none")
        if present and wanted and wanted not in blob:
            issues.append(f"page.watermark: requested {wanted!r}, watermark text is missing")
        if not present and (found or picture):
            issues.append("page.watermark: requested none, document still has a watermark")
    return issues


def _odd_even(document, package: dict[str, str], request: dict) -> list[str]:
    header = request.get("header") or {}
    footer = request.get("footer") or {}
    wanted = bool(
        header.get("different_odd_and_even")
        or footer.get("different_odd_and_even")
        or header.get("even")
        or footer.get("even")
    )
    if not wanted and "even" not in header and "even" not in footer:
        if not header.get("different_odd_and_even") and not footer.get("different_odd_and_even"):
            return []
    issues = []
    settings = package.get("word/settings.xml", "")
    enabled = "evenAndOddHeaders" in settings
    if wanted and not enabled:
        issues.append(
            "header.different_odd_and_even: requested different odd and even pages, setting is off"
        )
    section = document.sections[0]
    if header.get("even"):
        text = section.even_page_header.paragraphs[0].text
        for slot in ("left", "center", "right"):
            value = header["even"].get(slot)
            if value and value not in text:
                issues.append(f"header.even.{slot}: requested {value!r}, document text is {text!r}")
    if footer.get("even"):
        text = section.even_page_footer.paragraphs[0].text
        for slot in ("left", "center", "right"):
            value = footer["even"].get(slot)
            if value and value not in text:
                issues.append(f"footer.even.{slot}: requested {value!r}, document text is {text!r}")
    return issues


def _run_block(style, spec: dict, label: str) -> list[str]:
    if not spec or style is None:
        return []
    issues = []
    r_pr = style.element.find(qn("w:rPr"))
    p_pr = style.element.find(qn("w:pPr"))
    issues.extend(_run_props(r_pr, spec, label))
    issues.extend(_para_props(p_pr, spec, label))
    return issues


def _run_props(r_pr, spec: dict, label: str) -> list[str]:
    issues = []
    if "latin" in spec and _ascii(r_pr) != spec["latin"]:
        issues.append(
            f"{label}.latin: requested {spec['latin']}, document has {_ascii(r_pr) or 'none'}"
        )
    if "ea" in spec and _ea(r_pr) != spec["ea"]:
        issues.append(f"{label}.ea: requested {spec['ea']}, document has {_ea(r_pr) or 'none'}")
    if "size_pt" in spec:
        issues.extend(_near(f"{label}.size_pt", _size(r_pr), spec["size_pt"], 0.51, "pt"))
    if "color" in spec and (_color(r_pr) or "") != spec["color"]:
        issues.append(
            f"{label}.color: requested {spec['color']}, document has {_color(r_pr) or 'none'}"
        )
    if "bold" in spec and _on(r_pr, "w:b") != spec["bold"]:
        issues.append(f"{label}.bold: requested {spec['bold']}, document has {_on(r_pr, 'w:b')}")
    if "italic" in spec and _on(r_pr, "w:i") != spec["italic"]:
        issues.append(
            f"{label}.italic: requested {spec['italic']}, document has {_on(r_pr, 'w:i')}"
        )
    if "underline" in spec and (_underline(r_pr) or "none") != spec["underline"]:
        issues.append(
            f"{label}.underline: requested {spec['underline']}, document has {_underline(r_pr) or 'none'}"
        )
    if "highlight" in spec and (_highlight(r_pr) or "none") != spec["highlight"]:
        issues.append(
            f"{label}.highlight: requested {spec['highlight']}, document has {_highlight(r_pr) or 'none'}"
        )
    if "strike" in spec and _on(r_pr, "w:strike") != spec["strike"]:
        issues.append(
            f"{label}.strike: requested {spec['strike']}, document has {_on(r_pr, 'w:strike')}"
        )
    if "superscript" in spec and (_vert(r_pr) == "superscript") != spec["superscript"]:
        issues.append(
            f"{label}.superscript: requested {spec['superscript']}, document has {_vert(r_pr) == 'superscript'}"
        )
    if "subscript" in spec and (_vert(r_pr) == "subscript") != spec["subscript"]:
        issues.append(
            f"{label}.subscript: requested {spec['subscript']}, document has {_vert(r_pr) == 'subscript'}"
        )
    return issues


def _para_props(p_pr, spec: dict, label: str) -> list[str]:
    issues = []
    if "align" in spec and _align(p_pr) != spec["align"]:
        issues.append(
            f"{label}.align: requested {spec['align']}, document has {_align(p_pr) or 'left'}"
        )
    spacing = _spacing(p_pr)
    if "line_spacing" in spec:
        expected = (spec["line_spacing"]["rule"], float(spec["line_spacing"]["value"]))
        actual = spacing.get("line")
        tol = 0.05 if expected[0] == "multiple" else 0.6
        if actual is None or actual[0] != expected[0] or abs(actual[1] - expected[1]) > tol:
            issues.append(
                f"{label}.line_spacing: requested {expected[0]} {expected[1]}, document has {actual}"
            )
    if "space_before_pt" in spec:
        issues.extend(
            _near(
                f"{label}.space_before_pt",
                spacing.get("before"),
                spec["space_before_pt"],
                0.6,
                "pt",
            )
        )
    if "space_after_pt" in spec:
        issues.extend(
            _near(
                f"{label}.space_after_pt", spacing.get("after"), spec["space_after_pt"], 0.6, "pt"
            )
        )
    if "space_before_lines" in spec:
        issues.extend(
            _near(
                f"{label}.space_before_lines",
                spacing.get("before_lines"),
                spec["space_before_lines"],
                0.05,
                "lines",
            )
        )
    if "space_after_lines" in spec:
        issues.extend(
            _near(
                f"{label}.space_after_lines",
                spacing.get("after_lines"),
                spec["space_after_lines"],
                0.05,
                "lines",
            )
        )
    indent = _indent(p_pr)
    if "first_line_indent_chars" in spec:
        issues.extend(
            _near(
                f"{label}.first_line_indent_chars",
                indent.get("first_chars"),
                spec["first_line_indent_chars"],
                0.05,
                "chars",
            )
        )
    if "first_line_indent_pt" in spec:
        issues.extend(
            _near(
                f"{label}.first_line_indent_pt",
                indent.get("first_pt"),
                spec["first_line_indent_pt"],
                0.6,
                "pt",
            )
        )
    if "hanging_indent_chars" in spec:
        issues.extend(
            _near(
                f"{label}.hanging_indent_chars",
                indent.get("hanging_chars"),
                spec["hanging_indent_chars"],
                0.05,
                "chars",
            )
        )
    if "hanging_indent_pt" in spec:
        issues.extend(
            _near(
                f"{label}.hanging_indent_pt",
                indent.get("hanging_pt"),
                spec["hanging_indent_pt"],
                0.6,
                "pt",
            )
        )
    if "left_indent_pt" in spec:
        issues.extend(
            _near(
                f"{label}.left_indent_pt", indent.get("left_pt"), spec["left_indent_pt"], 0.6, "pt"
            )
        )
    if "right_indent_pt" in spec:
        issues.extend(
            _near(
                f"{label}.right_indent_pt",
                indent.get("right_pt"),
                spec["right_indent_pt"],
                0.6,
                "pt",
            )
        )
    return issues


def _title(document, plan: dict, spec: dict) -> list[str]:
    target = plan.get("title") or ""
    for paragraph in document.paragraphs:
        if paragraph.text == target:
            issues = _run_props(
                paragraph.runs[0]._r.find(qn("w:rPr")) if paragraph.runs else None, spec, "title"
            )
            issues.extend(_para_props(paragraph._p.find(qn("w:pPr")), spec, "title"))
            return issues
    return ["title: the document title paragraph is missing"]


def _story(document, part: str, spec: dict) -> list[str]:
    if not spec:
        return []
    paragraph = getattr(document.sections[0], part).paragraphs[0]
    issues = []
    text = paragraph.text
    for slot in ("left", "center", "right"):
        if slot in spec and spec[slot] not in text:
            issues.append(f"{part}.{slot}: requested {spec[slot]!r}, document text is {text!r}")
    r_pr = (
        paragraph.runs[0]._r.find(qn("w:rPr")) if paragraph.runs else paragraph._p.find(qn("w:pPr"))
    )
    if paragraph.runs:
        r_pr = paragraph.runs[0]._r.find(qn("w:rPr"))
    issues.extend(_run_props(r_pr, spec, part))
    if any(key in spec for key in ("align", "line_spacing", "space_before_pt", "space_after_pt")):
        issues.extend(_para_props(paragraph._p.find(qn("w:pPr")), spec, part))
    return issues


def _page_number(document, spec: dict) -> list[str]:
    if not spec:
        return []
    issues = []
    section = document.sections[0]
    header = section.header.paragraphs[0]._p.xml
    footer = section.footer.paragraphs[0]._p.xml
    present = "PAGE" in header or "PAGE" in footer
    if "present" in spec and spec["present"] != present:
        issues.append(f"page_number.present: requested {spec['present']}, document has {present}")
    position = "header" if "PAGE" in header else "footer" if "PAGE" in footer else None
    if spec.get("present", True) and "position" in spec and position != spec["position"]:
        issues.append(
            f"page_number.position: requested {spec['position']}, document has {position}"
        )
    host = header if spec.get("position", position) == "header" else footer
    if "align" in spec:
        align = _page_number_align(host)
        if align != spec["align"]:
            issues.append(
                f"page_number.align: requested {spec['align']}, document has {align or 'left'}"
            )
    if "format" in spec:
        node = section._sectPr.find(qn("w:pgNumType"))
        actual = node.get(qn("w:fmt")) if node is not None and node.get(qn("w:fmt")) else "decimal"
        if actual != spec["format"]:
            issues.append(f"page_number.format: requested {spec['format']}, document has {actual}")
    if "start" in spec:
        node = section._sectPr.find(qn("w:pgNumType"))
        actual = node.get(qn("w:start")) if node is not None else None
        if actual != str(spec["start"]):
            issues.append(f"page_number.start: requested {spec['start']}, document has {actual}")
    if spec.get("style") == "dash" and "—" not in host and "–" not in host:
        issues.append("page_number.style: requested dash, the page number has no dashes")
    if spec.get("style") == "page_of" and "NUMPAGES" not in host:
        issues.append("page_number.style: requested page_of, NUMPAGES is missing")
    if spec.get("style") == "plain" and "NUMPAGES" in host:
        issues.append("page_number.style: requested plain, the page number includes a page count")
    return issues


def _toc(document, package: dict[str, str], spec: dict) -> list[str]:
    if not spec:
        return []
    issues = []
    document_xml = package.get("word/document.xml", "")
    included = "TOC" in document_xml
    if "include" in spec and spec["include"] != included:
        issues.append(f"toc.include: requested {spec['include']}, document has {included}")
    if "depth" in spec:
        token = f'\\o "1-{spec["depth"]}"'
        if token not in document_xml:
            issues.append(f"toc.depth: requested {spec['depth']}, TOC field does not use {token}")
    for level, run_spec in (spec.get("levels") or {}).items():
        style = _style_named(document, f"toc {level}")
        if style is None:
            issues.append(f"toc.levels.{level}: TOC style is missing")
            continue
        issues.extend(_run_props(style.element.find(qn("w:rPr")), run_spec, f"toc.levels.{level}"))
    return issues


def _page_number_align(host: str) -> str | None:
    root = etree.fromstring(host)
    paragraph_align = _align(root.find(qn("w:pPr")))
    before, _sep, _after = host.partition("PAGE")
    tab_before = "<w:tab/>" in before or "<w:tab />" in before
    tabs = root.find(f".//{{{_W}}}tabs")
    values = []
    if tabs is not None:
        values = [node.get(qn("w:val")) for node in tabs]
    if paragraph_align == "right" or ("right" in values and tab_before):
        return "right"
    if paragraph_align == "center" or ("center" in values and tab_before):
        return "center"
    if paragraph_align in {"left", None} and not tab_before:
        return "left"
    return paragraph_align or "left"


def _notes(package: dict[str, str], notes: list[dict], kind: str) -> list[str]:
    if not notes:
        return []
    issues = []
    part = "word/footnotes.xml" if kind == "footnote" else "word/endnotes.xml"
    body = package.get("word/document.xml", "")
    blob = package.get(part, "")
    marker = "footnoteReference" if kind == "footnote" else "endnoteReference"
    if marker not in body:
        issues.append(f"{kind}s: the document has no {kind} reference")
    for note in notes:
        if note["text"] not in blob:
            issues.append(f"{kind}s[{note['id']}]: note text is missing from the document")
    return issues


def _note_style(package: dict[str, str], spec: dict) -> list[str]:
    if not spec:
        return []
    blob = package.get("word/footnotes.xml") or package.get("word/endnotes.xml")
    if not blob:
        return ["notes: the document has no note part"]
    root = etree.fromstring(blob.encode())
    for note in root:
        if note.get(qn("w:type")) in {"separator", "continuationSeparator"}:
            continue
        for run in note.findall(f".//{{{_W}}}r"):
            if run.find(qn("w:t")) is not None:
                return _run_props(run.find(qn("w:rPr")), spec, "notes")
    return ["notes: note text run is missing"]


def _xrefs(package: dict[str, str], refs) -> list[str]:
    blob = " ".join(package.get("word/document.xml", "").split())
    issues = []
    for ref in refs:
        for instruction in ref.instructions:
            needle = " ".join(instruction.split())
            if needle not in blob:
                issues.append(
                    f"cross_references[{ref.id}]: field {needle!r} is missing ({ref.kind}, {ref.display})"
                )
    return issues


def _captions(document, package: dict[str, str], spec: dict) -> list[str]:
    if not spec:
        return []
    issues = []
    blob = package.get("word/document.xml", "")
    font = spec.get("font") or {}
    if font:
        style = _style_named(document, "Caption")
        if style is None:
            issues.append("captions.font: Caption style is missing")
        else:
            issues.extend(_run_props(style.element.find(qn("w:rPr")), font, "captions.font"))
    for kind, label in (("table", "Table"), ("figure", "Figure")):
        slot = spec.get(kind) or {}
        numbering = slot.get("numbering")
        if numbering:
            switch = "CHINESENUM3" if numbering == "chinese" else "ARABIC"
            if f"SEQ {label}" not in blob or switch not in blob:
                issues.append(
                    f"captions.{kind}.numbering: requested {numbering}, SEQ {label} {switch} is missing"
                )
        if slot.get("prefix"):
            texts = [paragraph.text for paragraph in document.paragraphs]
            if not any(text.startswith(slot["prefix"]) for text in texts):
                issues.append(
                    f"captions.{kind}.prefix: requested {slot['prefix']!r}, no caption starts with it"
                )
    return issues


def _table(document, spec: dict) -> list[str]:
    if not spec or not document.tables:
        if spec:
            return ["table: the document has no table"]
        return []
    cell = document.tables[0].rows[0].cells[0]
    paragraph = cell.paragraphs[0]
    r_pr = paragraph.runs[0]._r.find(qn("w:rPr")) if paragraph.runs else None
    issues = _run_props(r_pr, spec, "table")
    if "header_bold" in spec and paragraph.runs:
        bold = _on(r_pr, "w:b")
        if bold != spec["header_bold"]:
            issues.append(
                f"table.header_bold: requested {spec['header_bold']}, document has {bold}"
            )
    return issues


def _heading_abstract(root, numbered: list):
    if not numbered:
        return root.find(f"{{{_W}}}abstractNum[@{{{_W}}}abstractNumId='2']")
    num_pr = numbered[0]._p.find(".//" + qn("w:numPr"))
    if num_pr is None:
        return None
    num_id_node = num_pr.find(qn("w:numId"))
    if num_id_node is None:
        return None
    num_id = num_id_node.get(qn("w:val"))
    num = root.find(f"{{{_W}}}num[@{{{_W}}}numId='{num_id}']")
    if num is None:
        return None
    abstract_ref = num.find(qn("w:abstractNumId"))
    if abstract_ref is None:
        return None
    abstract_id = abstract_ref.get(qn("w:val"))
    return root.find(f"{{{_W}}}abstractNum[@{{{_W}}}abstractNumId='{abstract_id}']")


def _heading_numbers(
    document, package: dict[str, str], scheme, plan: dict | None = None
) -> list[str]:
    if scheme is None:
        return []
    issues = []
    headings = [
        paragraph for paragraph in document.paragraphs if paragraph.style.name.startswith("Heading")
    ]
    gongwen_plan = bool(plan and (plan.get("gongwen") or plan.get("doc_kind") == "gongwen"))
    marked = [
        paragraph
        for paragraph in document.paragraphs
        if re.match(
            r"^(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\)|"
            r"[0-9]+[\.、．]|（[0-9]+）|\([0-9]+\))",
            paragraph.text.strip(),
        )
    ]
    unmarked = []
    if gongwen_plan and not headings:
        from office_skill.docx_restyle import _is_unmarked_gongwen_heading

        unmarked = [
            paragraph
            for paragraph in document.paragraphs
            if _is_unmarked_gongwen_heading(paragraph)
        ]
    numbered = [
        paragraph for paragraph in headings if paragraph._p.find(".//" + qn("w:numPr")) is not None
    ]
    if scheme == "none":
        if numbered:
            issues.append("heading_numbering: requested none, headings are numbered")
        return issues
    if not headings and (marked or unmarked):
        missing = [
            paragraph for paragraph in unmarked if paragraph._p.find(".//" + qn("w:numPr")) is None
        ]
        if missing:
            issues.append(f"heading_numbering: requested {scheme}, a 公文 heading has no numbering")
            return issues
        if not unmarked:
            return issues
        numbered = unmarked
    if headings and not numbered:
        issues.append(f"heading_numbering: requested {scheme}, headings have no numbering")
    fallback = f"<w:numbering xmlns:w='{_W}'/>"
    root = etree.fromstring(package.get("word/numbering.xml", fallback).encode())
    abstract = _heading_abstract(root, numbered)
    if abstract is None:
        issues.append(
            f"heading_numbering: requested {scheme}, heading numbering definition is missing"
        )
        return issues
    level = abstract.find(f"{{{_W}}}lvl[@{{{_W}}}ilvl='0']")
    num_fmt = level.find(f"{{{_W}}}numFmt").get(qn("w:val")) if level is not None else ""
    lvl_text = level.find(f"{{{_W}}}lvlText").get(qn("w:val")) if level is not None else ""
    expected = {
        "decimal": ("decimal", "%1"),
        "legal": ("decimal", "%1."),
        "outline": ("upperRoman", "%1"),
        "chinese": ("chineseCounting", "%1、"),
    }[scheme]
    if (num_fmt, lvl_text) != expected:
        issues.append(
            f"heading_numbering: requested {scheme} ({expected[0]} {expected[1]}), document has {num_fmt} {lvl_text}"
        )
    return issues


def _blocks(document, plan: dict) -> list[str]:
    issues = []
    for index, block in enumerate(plan.get("blocks") or [], start=1):
        if not isinstance(block, dict) or not isinstance(block.get("format"), dict):
            continue
        from office_skill.docx_format import clean_block_format

        spec, _messages = clean_block_format(block, f"blocks[{index}].format")
        text = re.sub(
            r"\{(?:xref|fn|en):[A-Za-z][A-Za-z0-9_]*\}",
            "",
            str(block.get("text") or block.get("caption") or ""),
        ).strip()
        paragraph = next(
            (
                item
                for item in document.paragraphs
                if item.text.strip() == text or (text and item.text.strip().startswith(text))
            ),
            None,
        )
        if paragraph is None:
            issues.append(f"blocks[{index}].format: paragraph {text!r} is missing")
            continue
        r_pr = paragraph.runs[0]._r.find(qn("w:rPr")) if paragraph.runs else None
        issues.extend(_run_props(r_pr, spec, f"blocks[{index}].format"))
        issues.extend(_para_props(paragraph._p.find(qn("w:pPr")), spec, f"blocks[{index}].format"))
    return issues


def _targets(document, targets: list) -> list[str]:
    from office_skill.docx_target import resolve_target, target_label

    issues = []
    for index, target in enumerate(targets, start=1):
        spec = target.get("format") or {}
        if not spec:
            continue
        label = target_label(target, index)
        resolution = resolve_target(document, target)
        if resolution.status == "missing":
            issues.append(f"{label}: the named target was not found; formatting was not applied")
            continue
        if resolution.status == "ambiguous":
            detail = resolution.detail or "the named target matches more than one place"
            issues.append(f"{label}: {detail}; formatting was not applied")
            continue
        for match in resolution.matches:
            issues.extend(_target_format(match, spec, label))
    return issues


def _target_format(match, spec: dict, label: str) -> list[str]:
    issues = []
    paragraphs = match.cell_paragraphs or [match.paragraph]
    if match.start is None:
        for paragraph in paragraphs:
            r_pr = paragraph.runs[0]._r.find(qn("w:rPr")) if paragraph.runs else None
            issues.extend(_run_props(r_pr, spec, label))
            issues.extend(_para_props(paragraph._p.find(qn("w:pPr")), spec, label))
        return issues
    paragraph = match.paragraph
    span_para = any(
        key in spec
        for key in (
            "align",
            "line_spacing",
            "space_before_pt",
            "space_after_pt",
            "first_line_indent_pt",
            "first_line_indent_chars",
        )
    )
    covers = (match.start or 0) <= 0 and (match.end or 0) >= len(paragraph.text or "")
    if span_para and covers:
        issues.extend(_para_props(paragraph._p.find(qn("w:pPr")), spec, label))
    elif span_para:
        names = ", ".join(
            key
            for key in (
                "align",
                "line_spacing",
                "space_before_pt",
                "space_after_pt",
                "first_line_indent_pt",
                "first_line_indent_chars",
            )
            if key in spec
        )
        issues.append(
            f"{label}.{names}: paragraph formatting cannot be limited to a sentence or phrase; "
            "formatting was not applied to only that span"
        )
    position = 0
    checked = False
    for run in paragraph.runs:
        text = run.text or ""
        run_end = position + len(text)
        if text and run_end > match.start and position < (match.end or match.start):
            issues.extend(_run_props(run._r.find(qn("w:rPr")), spec, label))
            checked = True
        position = run_end
    if not checked:
        issues.append(f"{label}: the named span has no run to format")
    return issues


def _restyle_limits(document, request: dict, plan: dict | None = None) -> list[str]:
    issues = []
    if request.get("heading_numbering") not in {None, "none"}:
        headings = [
            paragraph
            for paragraph in document.paragraphs
            if (paragraph.style.name or "").startswith("Heading")
        ]
        gongwen = [
            paragraph
            for paragraph in document.paragraphs
            if re.match(
                r"^(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\)|"
                r"[0-9]+[\.、．]|（[0-9]+）|\([0-9]+\))",
                paragraph.text.strip(),
            )
        ]
        if plan and (plan.get("gongwen") or plan.get("doc_kind") == "gongwen"):
            from office_skill.docx_restyle import _is_unmarked_gongwen_heading

            gongwen.extend(
                paragraph
                for paragraph in document.paragraphs
                if _is_unmarked_gongwen_heading(paragraph)
            )
        if not headings and not gongwen:
            issues.append(
                "heading_numbering: no heading paragraph could be identified; numbering was not applied"
            )
    body = document.element.xml
    for note in request.get("footnotes") or []:
        if note["text"] not in body and note["text"] not in _note_blob(document, "footnote"):
            issues.append(
                f"footnotes[{note['id']}]: restyle keeps existing notes and does not insert new footnote text"
            )
    for note in request.get("endnotes") or []:
        if note["text"] not in body and note["text"] not in _note_blob(document, "endnote"):
            issues.append(
                f"endnotes[{note['id']}]: restyle keeps existing notes and does not insert new endnote text"
            )
    if request.get("cross_references") or request.get("cross_reference_kinds"):
        if "REF " not in body and "PAGEREF " not in body and "NOTEREF " not in body:
            issues.append(
                "cross_references: restyle keeps existing fields and does not insert new cross-references"
            )
    return issues


def _note_blob(document, kind: str) -> str:
    rel_token = "footnotes" if kind == "footnote" else "endnotes"
    chunks = []
    for rel in document.part.rels.values():
        if rel_token in rel.reltype:
            part = rel.target_part
            chunks.append(
                part.element.xml if hasattr(part, "element") else part.blob.decode("utf-8")
            )
    return " ".join(chunks)


def _style_named(document, name: str):
    for style in document.styles:
        if style.name == name:
            return style
    return None


def _near(label: str, actual, expected, tolerance: float, unit: str) -> list[str]:
    if actual is None or abs(float(actual) - float(expected)) > tolerance:
        return [f"{label}: requested {_show(expected)} {unit}, document has {_show(actual)}"]
    return []


def _show(value) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _ascii(r_pr) -> str:
    fonts = r_pr.find(qn("w:rFonts")) if r_pr is not None else None
    return fonts.get(qn("w:ascii")) if fonts is not None else ""


def _ea(r_pr) -> str:
    fonts = r_pr.find(qn("w:rFonts")) if r_pr is not None else None
    return fonts.get(qn("w:eastAsia")) if fonts is not None else ""


def _size(r_pr):
    node = r_pr.find(qn("w:sz")) if r_pr is not None else None
    if node is None or not node.get(qn("w:val")):
        return None
    return int(node.get(qn("w:val"))) / 2


def _color(r_pr):
    node = r_pr.find(qn("w:color")) if r_pr is not None else None
    if node is None:
        return None
    return (node.get(qn("w:val")) or "").upper()


def _on(r_pr, tag: str) -> bool:
    node = r_pr.find(qn(tag)) if r_pr is not None else None
    if node is None:
        return False
    value = node.get(qn("w:val"))
    return value not in {"0", "false", "off"}


def _highlight(r_pr):
    node = r_pr.find(qn("w:highlight")) if r_pr is not None else None
    if node is None:
        return None
    return node.get(qn("w:val")) or "yellow"


def _vert(r_pr):
    node = r_pr.find(qn("w:vertAlign")) if r_pr is not None else None
    if node is None:
        return None
    return node.get(qn("w:val"))


def _underline(r_pr):
    node = r_pr.find(qn("w:u")) if r_pr is not None else None
    if node is None:
        return None
    return node.get(qn("w:val")) or "single"


def _align(p_pr):
    node = p_pr.find(qn("w:jc")) if p_pr is not None else None
    if node is None:
        return None
    return _ALIGN.get(node.get(qn("w:val")), node.get(qn("w:val")))


def _spacing(p_pr) -> dict:
    node = p_pr.find(qn("w:spacing")) if p_pr is not None else None
    if node is None:
        return {}
    found = {}
    if node.get(qn("w:before")) is not None:
        found["before"] = int(node.get(qn("w:before"))) / 20
    if node.get(qn("w:after")) is not None:
        found["after"] = int(node.get(qn("w:after"))) / 20
    if node.get(qn("w:beforeLines")) is not None:
        found["before_lines"] = int(node.get(qn("w:beforeLines"))) / 100
    if node.get(qn("w:afterLines")) is not None:
        found["after_lines"] = int(node.get(qn("w:afterLines"))) / 100
    if node.get(qn("w:line")) is not None:
        line = int(node.get(qn("w:line")))
        rule = node.get(qn("w:lineRule")) or "auto"
        if rule == "auto":
            found["line"] = ("multiple", line / 240)
        elif rule == "exact":
            found["line"] = ("exact", line / 20)
        elif rule == "atLeast":
            found["line"] = ("at_least", line / 20)
    return found


def _indent(p_pr) -> dict:
    node = p_pr.find(qn("w:ind")) if p_pr is not None else None
    if node is None:
        return {}
    found = {}
    pairs = (
        ("w:firstLineChars", "first_chars", 100),
        ("w:firstLine", "first_pt", 20),
        ("w:hangingChars", "hanging_chars", 100),
        ("w:hanging", "hanging_pt", 20),
        ("w:left", "left_pt", 20),
        ("w:right", "right_pt", 20),
    )
    for attr, key, scale in pairs:
        if node.get(qn(attr)) is not None:
            found[key] = int(node.get(qn(attr))) / scale
    return found
