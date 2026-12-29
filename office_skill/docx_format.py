"""Resolve DOCX formatting: prompt and plan format over a domain profile.

Prompt text wins over the plan's ``format`` object when both state the same
property and disagree. The plan wins over the profile when the prompt is silent.
Properties nobody stated stay on the profile defaults.
"""

from __future__ import annotations

import copy
import json
import re
from dataclasses import dataclass, field

from office_skill.docx_prompt import CHINESE_SIZES_PT, extract_format

PAPER_MM = {
    "A3": (297.0, 420.0),
    "A4": (210.0, 297.0),
    "A5": (148.0, 210.0),
    "B5": (176.0, 250.0),
    "Letter": (215.9, 279.4),
    "Legal": (215.9, 355.6),
    "Tabloid": (279.4, 431.8),
}

_RUN_KEYS = {
    "latin",
    "ea",
    "size_pt",
    "color",
    "bold",
    "italic",
    "underline",
    "highlight",
    "strike",
    "superscript",
    "subscript",
}
_HIGHLIGHTS = {
    "yellow",
    "green",
    "cyan",
    "magenta",
    "blue",
    "red",
    "darkBlue",
    "darkCyan",
    "darkGreen",
    "darkMagenta",
    "darkRed",
    "darkYellow",
    "darkGray",
    "lightGray",
    "black",
    "white",
    "none",
}
_PARA_KEYS = _RUN_KEYS | {
    "align",
    "line_spacing",
    "space_before_pt",
    "space_after_pt",
    "space_before_lines",
    "space_after_lines",
    "first_line_indent_pt",
    "first_line_indent_chars",
    "hanging_indent_pt",
    "hanging_indent_chars",
    "left_indent_pt",
    "right_indent_pt",
}
_STORY_KEYS = _PARA_KEYS | {"left", "center", "right"}
_UNDERLINES = {"none", "single", "double", "dotted", "dash", "wave", "thick", "words"}
_ALIGNS = {"left", "center", "right", "justify", "distribute"}
_LINE_RULES = {"multiple", "exact", "at_least"}
_NUMBERING = {"none", "decimal", "legal", "outline", "chinese"}
_PAGE_FMTS = {
    "decimal",
    "upperRoman",
    "lowerRoman",
    "upperLetter",
    "lowerLetter",
    "chineseCounting",
    "decimalEnclosedCircle",
}
_XREF_KINDS = {"heading", "table", "figure", "footnote", "endnote"}
_DISPLAYS = {"text", "page", "number", "text_page"}
_LIST_KEYS = {"footnotes", "endnotes", "cross_references"}
_TEXT_DIRECTIONS = {
    "horizontal",
    "vertical",
    "lrTb",
    "tbRl",
    "btLr",
    "tbLr",
    "lrTbV",
    "tbRlV",
}
_LINE_RESTARTS = {"newPage", "newSection", "continuous"}
_GUTTER_SIDES = {"left", "right"}
_COLORS = {
    "黑色": "000000",
    "黑": "000000",
    "black": "000000",
    "白色": "FFFFFF",
    "白": "FFFFFF",
    "white": "FFFFFF",
    "红色": "FF0000",
    "红": "FF0000",
    "red": "FF0000",
    "蓝色": "0000FF",
    "蓝": "0000FF",
    "blue": "0000FF",
    "绿色": "008000",
    "绿": "008000",
    "green": "008000",
}


@dataclass
class RunFmt:
    latin: str
    ea: str
    size_pt: float
    color: str
    bold: bool = False
    italic: bool = False
    underline: str | None = None
    highlight: str | None = None
    strike: bool = False
    superscript: bool = False
    subscript: bool = False


@dataclass
class ParaFmt:
    run: RunFmt
    align: str | None = None
    line_rule: str = "multiple"
    line_value: float = 1.15
    space_before_pt: float = 0
    space_after_pt: float = 8
    space_before_lines: float | None = None
    space_after_lines: float | None = None
    first_line_chars: float | None = None
    first_line_pt: float | None = None
    hanging_chars: float | None = None
    hanging_pt: float | None = None
    left_indent_pt: float | None = None
    right_indent_pt: float | None = None


@dataclass
class StoryFmt:
    left: str
    center: str
    right: str
    run: RunFmt
    align: str | None = None


@dataclass
class PageNumFmt:
    present: bool
    position: str
    align: str
    fmt: str | None
    start: int | None
    style: str


@dataclass
class ResolvedDocx:
    page_width_mm: float
    page_height_mm: float
    orientation: str
    margins_mm: dict
    header_distance_mm: float
    footer_distance_mm: float
    body: ParaFmt
    headings: dict
    heading_numbering: str | None
    title: ParaFmt
    header: StoryFmt
    footer: StoryFmt
    page_number: PageNumFmt
    toc_include: bool
    toc_depth: int
    toc_title: str | None
    toc_levels: dict
    notes: RunFmt
    caption: RunFmt
    table: RunFmt
    table_header_bold: bool
    caption_table_prefix: str | None
    caption_table_numbering: str
    caption_figure_prefix: str | None
    caption_figure_numbering: str
    gongwen: bool
    watermark: str | None
    watermark_mode: str | None
    watermark_image: str | None
    columns: int | None
    column_space_mm: float | None
    line_numbers: dict | None
    gutter_mm: float | None
    gutter_side: str | None
    different_odd_even: bool
    even_header: StoryFmt | None
    even_footer: StoryFmt | None
    text_direction: str | None


@dataclass
class BoundRef:
    id: str
    kind: str
    display: str
    instructions: list[str]
    cached: list[str]
    block: int | None
    position: str


@dataclass
class FormatAssessment:
    request: dict
    unsatisfied: list[str] = field(default_factory=list)
    advisories: list[str] = field(default_factory=list)
    resolved: ResolvedDocx | None = None
    xrefs: list[BoundRef] = field(default_factory=list)
    footnotes: list[dict] = field(default_factory=list)
    endnotes: list[dict] = field(default_factory=list)

    @property
    def requested(self) -> bool:
        return bool(self.request) or bool(self.unsatisfied) or bool(self.advisories)


def assess_docx_format(plan: dict, profile: dict) -> FormatAssessment:
    request, messages = collect_request(plan)
    messages.extend(str(item) for item in plan.get("target_reports") or [] if item)
    messages.extend(_structural_gaps(plan, request))
    messages.extend(_block_format_messages(plan))
    footnotes = list(request.get("footnotes") or [])
    endnotes = list(request.get("endnotes") or [])
    xrefs, xref_messages, advisories = bind_xrefs(plan, request)
    messages.extend(xref_messages)
    messages.extend(_orphan_tokens(plan, footnotes, endnotes, xrefs))
    resolved = build_resolved(plan, profile, request)
    return FormatAssessment(
        request=request,
        unsatisfied=_unique(messages),
        advisories=_unique(advisories),
        resolved=resolved,
        xrefs=xrefs,
        footnotes=footnotes,
        endnotes=endnotes,
    )


def collect_request(plan: dict) -> tuple[dict, list[str]]:
    messages: list[str] = []
    explicit_raw = plan.get("format")
    if explicit_raw is None:
        explicit: dict = {}
    elif not isinstance(explicit_raw, dict):
        messages.append("format: must be an object")
        explicit = {}
    else:
        explicit, msgs = validate_format(explicit_raw, "format")
        messages.extend(msgs)
    prompt = plan.get("prompt")
    extracted: dict = {}
    if prompt not in (None, ""):
        if not isinstance(prompt, str):
            messages.append("prompt: must be a string")
        else:
            raw, notes = extract_format(prompt)
            messages.extend(notes)
            extracted, msgs = validate_format(raw, "prompt")
            messages.extend(msgs)
    merged, conflicts = merge_requests(explicit, extracted)
    messages.extend(conflicts)
    return merged, messages


def toc_included(plan: dict | None) -> bool:
    if not plan:
        return False
    request, _messages = collect_request(plan)
    toc = request.get("toc") or {}
    if "include" in toc:
        return bool(toc["include"])
    if plan.get("restyle"):
        return False
    if plan.get("gongwen") or plan.get("doc_kind") == "gongwen":
        return False
    return bool(plan.get("include_toc", True))


def declared_ea_faces(plan: dict | None) -> set[str]:
    if not plan:
        return set()
    request, _messages = collect_request(plan)
    faces: set[str] = set()
    _collect_faces(request, faces)
    for block in plan.get("blocks") or []:
        if isinstance(block, dict) and isinstance(block.get("format"), dict):
            face = block["format"].get("ea")
            if isinstance(face, str) and face.strip():
                faces.add(face.strip())
    return faces


def validate_format(raw: dict, prefix: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(raw, dict):
        return {}, [f"{prefix}: must be an object"]
    cleaned: dict = {}
    allowed = {
        "page",
        "body",
        "headings",
        "heading_numbering",
        "title",
        "header",
        "footer",
        "page_number",
        "toc",
        "footnotes",
        "endnotes",
        "footnote_required",
        "endnote_required",
        "notes",
        "cross_references",
        "cross_reference_kinds",
        "captions",
        "table",
        "targets",
    }
    for key, value in raw.items():
        path = f"{prefix}.{key}"
        if key not in allowed:
            messages.append(f"{path}: not a supported formatting property")
            continue
        if key in {"body", "title", "notes"}:
            cleaned[key], msgs = _validate_para(value, path, run_only=(key == "notes"))
        elif key in {"header", "footer"}:
            cleaned[key], msgs = _validate_story(value, path)
        elif key == "headings":
            cleaned[key], msgs = _validate_headings(value, path)
        elif key == "page":
            cleaned[key], msgs = _validate_page(value, path)
        elif key == "page_number":
            cleaned[key], msgs = _validate_page_number(value, path)
        elif key == "toc":
            cleaned[key], msgs = _validate_toc(value, path)
        elif key == "heading_numbering":
            scheme = _enum(value, _NUMBERING)
            if scheme is None:
                messages.append(f"{path}: must be one of {sorted(_NUMBERING)}")
                continue
            cleaned[key] = scheme
            continue
        elif key in {"footnote_required", "endnote_required"}:
            flag = _bool(value)
            if flag is None:
                messages.append(f"{path}: must be a boolean")
                continue
            cleaned[key] = flag
            continue
        elif key in {"footnotes", "endnotes"}:
            cleaned[key], msgs = _validate_notes(value, path)
        elif key == "cross_references":
            cleaned[key], msgs = _validate_xrefs(value, path)
        elif key == "cross_reference_kinds":
            cleaned[key], msgs = _validate_kinds(value, path)
        elif key == "captions":
            cleaned[key], msgs = _validate_captions(value, path)
        elif key == "table":
            cleaned[key], msgs = _validate_para(value, path)
            if (
                isinstance(cleaned.get(key), dict)
                and isinstance(value, dict)
                and "header_bold" in value
            ):
                flag = _bool(value.get("header_bold"))
                if flag is None:
                    messages.append(f"{path}.header_bold: must be a boolean")
                else:
                    cleaned[key]["header_bold"] = flag
        elif key == "targets":
            cleaned[key], msgs = _validate_targets(value, path)
        else:
            msgs = []
        messages.extend(msgs)
        if key in cleaned and cleaned[key] in ({}, []):
            cleaned.pop(key)
    return cleaned, messages


def merge_requests(explicit: dict, extracted: dict) -> tuple[dict, list[str]]:
    """Extracted prompt values win on scalar conflicts. Explicit lists of notes win."""
    conflicts: list[str] = []
    merged = copy.deepcopy(explicit)
    _merge(merged, extracted, explicit, "", conflicts)
    return merged, conflicts


def build_resolved(plan: dict, profile: dict, request: dict) -> ResolvedDocx:
    fonts = profile["type"]["docx"]
    latin = fonts["latin"]
    ea = fonts["ea"]
    gongwen = bool(plan.get("gongwen") or plan.get("doc_kind") == "gongwen")
    body_pt = float(fonts.get("body_pt", 16 if gongwen else 12))
    ink = "000000" if gongwen else "111111"
    if gongwen:
        body = _para(
            latin,
            ea,
            body_pt,
            ink,
            line_rule="exact",
            line_value=float(fonts.get("line_pt", 28)),
            space_after=0,
        )
    else:
        body = _para(latin, ea, body_pt, ink, line_rule="multiple", line_value=1.15, space_after=8)
    _overlay_para(body, request.get("body") or {})
    headings = {}
    for level, size, before in ((1, 16.0, 16.0), (2, 13.0, 12.0), (3, 12.0, 10.0)):
        heading = _para(latin, ea, size, "111111", bold=True, space_before=before, space_after=4)
        _overlay_para(heading, (request.get("headings") or {}).get(str(level)) or {})
        headings[level] = heading
    title_size = 22.0 if gongwen else 18.0
    title = _para(
        latin, ea, title_size, ink, bold=True, align="center", space_after=4, space_before=0
    )
    _overlay_para(title, request.get("title") or {})
    header_run = _run(latin, ea, 9, "444444")
    footer_size = 14.0 if gongwen else 9.0
    footer_run = _run(latin, ea, footer_size, ink)
    header_req = request.get("header") or {}
    footer_req = request.get("footer") or {}
    _overlay_run(header_run, header_req)
    _overlay_run(footer_run, footer_req)
    header = StoryFmt(
        left=_story_value(header_req, "left", plan.get("header_left") or ""),
        center=_story_value(header_req, "center", ""),
        right=_story_value(header_req, "right", plan.get("header_right") or ""),
        run=header_run,
        align=header_req.get("align"),
    )
    footer = StoryFmt(
        left=_story_value(footer_req, "left", ""),
        center=_story_value(footer_req, "center", ""),
        right=_story_value(footer_req, "right", ""),
        run=footer_run,
        align=footer_req.get("align"),
    )
    number_req = request.get("page_number") or {}
    page_number = PageNumFmt(
        present=bool(number_req.get("present", True)),
        position=number_req.get("position") or "footer",
        align=number_req.get("align") or "center",
        fmt=number_req.get("format"),
        start=number_req.get("start"),
        style=number_req.get("style") or ("dash" if gongwen else "plain"),
    )
    width, height, orientation = _page_geometry(profile, request.get("page") or {})
    margins = dict(profile["page"]["docx"]["margins_mm"])
    margins.update((request.get("page") or {}).get("margins_mm") or {})
    page_req = request.get("page") or {}
    header_distance = float(page_req.get("header_distance_mm", 15 if gongwen else 12))
    footer_distance = float(page_req.get("footer_distance_mm", 12))
    toc_req = request.get("toc") or {}
    if "include" in toc_req:
        toc_include = bool(toc_req["include"])
    elif plan.get("restyle"):
        toc_include = False
    elif gongwen:
        toc_include = False
    else:
        toc_include = bool(plan.get("include_toc", True))
    toc_levels = {}
    for level, spec in (toc_req.get("levels") or {}).items():
        run = _run(latin, ea, 12, "111111")
        _overlay_run(run, spec or {})
        toc_levels[int(level)] = run
    notes = _run(latin, ea, 10.5, ink)
    _overlay_run(notes, request.get("notes") or {})
    caption = _run(latin, ea, 10.5, "333333")
    _overlay_run(caption, (request.get("captions") or {}).get("font") or {})
    table = _run(latin, ea, 10.5, ink)
    table_req = request.get("table") or {}
    _overlay_run(table, table_req)
    captions = request.get("captions") or {}
    return ResolvedDocx(
        page_width_mm=width,
        page_height_mm=height,
        orientation=orientation,
        margins_mm=margins,
        header_distance_mm=header_distance,
        footer_distance_mm=footer_distance,
        body=body,
        headings=headings,
        heading_numbering=request.get("heading_numbering"),
        title=title,
        header=header,
        footer=footer,
        page_number=page_number,
        toc_include=toc_include,
        toc_depth=int(toc_req.get("depth", 2)),
        toc_title=toc_req.get("title"),
        toc_levels=toc_levels,
        notes=notes,
        caption=caption,
        table=table,
        table_header_bold=bool(table_req.get("header_bold", True)),
        caption_table_prefix=(captions.get("table") or {}).get("prefix"),
        caption_table_numbering=(captions.get("table") or {}).get("numbering", "arabic"),
        caption_figure_prefix=(captions.get("figure") or {}).get("prefix"),
        caption_figure_numbering=(captions.get("figure") or {}).get("numbering", "arabic"),
        gongwen=gongwen,
        watermark=_watermark_text(page_req.get("watermark")),
        watermark_mode=_watermark_mode(page_req.get("watermark")),
        watermark_image=_watermark_image(page_req.get("watermark")),
        columns=_column_count(page_req.get("columns")),
        column_space_mm=_column_space(page_req.get("columns")),
        line_numbers=_line_number_spec(page_req.get("line_numbers")),
        gutter_mm=page_req.get("gutter_mm"),
        gutter_side=page_req.get("gutter_side"),
        different_odd_even=bool(
            header_req.get("different_odd_and_even") or footer_req.get("different_odd_and_even")
        ),
        even_header=_even_story(header_req, header),
        even_footer=_even_story(footer_req, footer),
        text_direction=page_req.get("text_direction"),
    )


def bind_xrefs(plan: dict, request: dict) -> tuple[list[BoundRef], list[str], list[str]]:
    messages: list[str] = []
    advisories: list[str] = []
    headings, tables, figures = index_targets(plan)
    footnote_ids = [note["id"] for note in request.get("footnotes") or []]
    endnote_ids = [note["id"] for note in request.get("endnotes") or []]
    bound: list[BoundRef] = []
    seen: set[str] = set()
    items = list(request.get("cross_references") or [])
    for kind in request.get("cross_reference_kinds") or []:
        if any(item.get("kind") == kind for item in items):
            continue
        items.append({"id": f"xref_{kind}", "kind": kind, "display": _default_display(kind)})
    for item in items:
        ref, problem, advice = _bind_one(
            item, headings, tables, figures, footnote_ids, endnote_ids, plan
        )
        if problem:
            messages.append(problem)
            continue
        if ref is None:
            continue
        bound.append(ref)
        seen.add(ref.kind)
        if advice:
            advisories.append(advice)
    _ = seen
    return bound, messages, advisories


def index_targets(plan: dict) -> tuple[list[dict], list[dict], list[dict]]:
    headings: list[dict] = []
    tables: list[dict] = []
    figures: list[dict] = []
    for block in plan.get("blocks") or []:
        if not isinstance(block, dict):
            continue
        kind = block.get("type")
        if kind == "heading":
            index = len(headings) + 1
            headings.append(
                {"index": index, "text": str(block.get("text") or ""), "bookmark": f"h{index}"}
            )
        elif kind == "table":
            index = len(tables) + 1
            tables.append(
                {
                    "index": index,
                    "text": str(block.get("caption") or ""),
                    "bookmark": f"t{index}",
                    "number_bookmark": f"tnum{index}",
                }
            )
        elif kind == "figure":
            index = len(figures) + 1
            figures.append(
                {
                    "index": index,
                    "text": str(block.get("caption") or ""),
                    "bookmark": f"f{index}",
                    "number_bookmark": f"fnum{index}",
                }
            )
    return headings, tables, figures


def copy_para(para: ParaFmt) -> ParaFmt:
    run = para.run
    return ParaFmt(
        run=RunFmt(
            run.latin,
            run.ea,
            run.size_pt,
            run.color,
            run.bold,
            run.italic,
            run.underline,
            run.highlight,
            run.strike,
            run.superscript,
            run.subscript,
        ),
        align=para.align,
        line_rule=para.line_rule,
        line_value=para.line_value,
        space_before_pt=para.space_before_pt,
        space_after_pt=para.space_after_pt,
        space_before_lines=para.space_before_lines,
        space_after_lines=para.space_after_lines,
        first_line_chars=para.first_line_chars,
        first_line_pt=para.first_line_pt,
        hanging_chars=para.hanging_chars,
        hanging_pt=para.hanging_pt,
        left_indent_pt=para.left_indent_pt,
        right_indent_pt=para.right_indent_pt,
    )


def clean_block_format(block: dict, path: str) -> tuple[dict, list[str]]:
    raw = block.get("format")
    if raw is None:
        return {}, []
    if not isinstance(raw, dict):
        return {}, [f"{path}: must be an object"]
    return _validate_para(raw, path)


def _run(
    latin: str, ea: str, size: float, color: str, *, bold: bool = False, italic: bool = False
) -> RunFmt:
    return RunFmt(latin=latin, ea=ea, size_pt=size, color=color, bold=bold, italic=italic)


def _para(
    latin: str,
    ea: str,
    size: float,
    color: str,
    *,
    bold: bool = False,
    align: str | None = None,
    line_rule: str = "multiple",
    line_value: float = 1.15,
    space_before: float = 0,
    space_after: float = 8,
) -> ParaFmt:
    return ParaFmt(
        run=_run(latin, ea, size, color, bold=bold),
        align=align,
        line_rule=line_rule,
        line_value=line_value,
        space_before_pt=space_before,
        space_after_pt=space_after,
    )


def _overlay_run(run: RunFmt, data: dict) -> None:
    if "latin" in data:
        run.latin = data["latin"]
    if "ea" in data:
        run.ea = data["ea"]
    if "size_pt" in data:
        run.size_pt = float(data["size_pt"])
    if "color" in data:
        run.color = data["color"]
    if "bold" in data:
        run.bold = bool(data["bold"])
    if "italic" in data:
        run.italic = bool(data["italic"])
    if "underline" in data:
        run.underline = data["underline"]
    if "highlight" in data:
        run.highlight = data["highlight"]
    if "strike" in data:
        run.strike = bool(data["strike"])
    if "superscript" in data:
        run.superscript = bool(data["superscript"])
    if "subscript" in data:
        run.subscript = bool(data["subscript"])


def _overlay_para(para: ParaFmt, data: dict) -> None:
    _overlay_run(para.run, data)
    if "align" in data:
        para.align = data["align"]
    if "line_spacing" in data:
        para.line_rule = data["line_spacing"]["rule"]
        para.line_value = float(data["line_spacing"]["value"])
    for key, attr in (
        ("space_before_pt", "space_before_pt"),
        ("space_after_pt", "space_after_pt"),
        ("space_before_lines", "space_before_lines"),
        ("space_after_lines", "space_after_lines"),
        ("first_line_indent_chars", "first_line_chars"),
        ("first_line_indent_pt", "first_line_pt"),
        ("hanging_indent_chars", "hanging_chars"),
        ("hanging_indent_pt", "hanging_pt"),
        ("left_indent_pt", "left_indent_pt"),
        ("right_indent_pt", "right_indent_pt"),
    ):
        if key in data:
            setattr(para, attr, float(data[key]))


def _page_geometry(profile: dict, page: dict) -> tuple[float, float, str]:
    paper = str(page.get("paper") or profile["page"]["docx"].get("paper") or "A4")
    if paper.upper() in {"A3", "A4", "A5", "B5"}:
        paper = paper.upper()
    elif paper.lower() == "letter":
        paper = "Letter"
    elif paper.lower() == "legal":
        paper = "Legal"
    elif paper.lower() == "tabloid":
        paper = "Tabloid"
    base = PAPER_MM.get(paper, PAPER_MM["A4"])
    width = float(page.get("width_mm", base[0]))
    height = float(page.get("height_mm", base[1]))
    orientation = page.get("orientation")
    if orientation == "landscape" and width < height:
        width, height = height, width
    elif orientation == "portrait" and width > height:
        width, height = height, width
    elif orientation is None:
        orientation = "landscape" if width > height else "portrait"
    return width, height, orientation


def _story_value(data: dict, key: str, fallback: str) -> str:
    if key in data:
        return str(data[key])
    return str(fallback or "")


def _watermark_text(value) -> str | None:
    if value in (None, False):
        return None
    if isinstance(value, str):
        return value.strip() or None
    if isinstance(value, dict):
        if value.get("present") is False:
            return None
        if value.get("kind") == "picture":
            return None
        text = value.get("text")
        if isinstance(text, str) and text.strip():
            return text.strip()
    return None


def _watermark_image(value) -> str | None:
    if isinstance(value, dict) and value.get("kind") == "picture":
        path = value.get("path")
        if isinstance(path, str) and path.strip():
            return path.strip()
    return None


def _watermark_mode(value) -> str | None:
    if value is None:
        return None
    if value is False:
        return "clear"
    if isinstance(value, dict) and value.get("present") is False:
        return "clear"
    if isinstance(value, dict) and value.get("kind") == "picture":
        return "picture" if _watermark_image(value) else "missing"
    if _watermark_text(value):
        return "set"
    if value is True or (isinstance(value, dict) and value.get("present")):
        return "missing"
    return None


def _column_count(value) -> int | None:
    if value is None:
        return None
    if isinstance(value, dict):
        count = value.get("count")
        return int(count) if isinstance(count, int) and not isinstance(count, bool) else None
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    return None


def _column_space(value) -> float | None:
    if isinstance(value, dict) and "space_mm" in value:
        return float(value["space_mm"])
    return None


def _line_number_spec(value) -> dict | None:
    if value is None:
        return None
    if value is False:
        return {"present": False}
    if value is True:
        return {"present": True, "count_by": 1, "restart": "newPage"}
    if isinstance(value, dict) and value.get("present", True) is False:
        return {"present": False}
    if isinstance(value, dict):
        return {
            "present": True,
            "count_by": int(value.get("count_by", 1)),
            "restart": value.get("restart") or "newPage",
            "start": value.get("start"),
        }
    return None


def _even_story(request: dict, fallback: StoryFmt) -> StoryFmt | None:
    even_req = request.get("even")
    different = bool(request.get("different_odd_and_even") or even_req)
    if not different:
        return None
    even_req = even_req or {}
    run = RunFmt(fallback.run.latin, fallback.run.ea, fallback.run.size_pt, fallback.run.color)
    _overlay_run(run, even_req)
    return StoryFmt(
        left=_story_value(even_req, "left", fallback.left),
        center=_story_value(even_req, "center", fallback.center),
        right=_story_value(even_req, "right", fallback.right),
        run=run,
        align=even_req.get("align", fallback.align),
    )


def _block_format_messages(plan: dict) -> list[str]:
    messages: list[str] = []
    for index, block in enumerate(plan.get("blocks") or [], start=1):
        if isinstance(block, dict) and block.get("format") is not None:
            _cleaned, msgs = clean_block_format(block, f"blocks[{index}].format")
            messages.extend(msgs)
    return messages


def _structural_gaps(plan: dict, request: dict) -> list[str]:
    messages = []
    gongwen = bool(plan.get("gongwen") or plan.get("doc_kind") == "gongwen")
    if request.get("footnote_required") and not request.get("footnotes"):
        messages.append("footnotes: a footnote was requested but the plan has no footnote text")
    if request.get("endnote_required") and not request.get("endnotes"):
        messages.append("endnotes: an endnote was requested but the plan has no endnote text")
    if (
        gongwen
        and not plan.get("restyle")
        and request.get("heading_numbering") not in {None, "none"}
    ):
        messages.append("heading_numbering: gongwen paragraphs are not Word heading styles")
    watermark = (request.get("page") or {}).get("watermark")
    if (
        isinstance(watermark, dict)
        and watermark.get("present")
        and not watermark.get("text")
        and watermark.get("kind") != "picture"
    ):
        messages.append("page.watermark: watermark text is required")
    if (
        isinstance(watermark, dict)
        and watermark.get("kind") == "picture"
        and not watermark.get("path")
        and not plan.get("restyle")
    ):
        messages.append("page.watermark: picture watermark image path is required")
    if watermark is True:
        messages.append("page.watermark: watermark text is required")
    return messages


def _default_display(kind: str) -> str:
    if kind in {"table", "figure", "footnote", "endnote"}:
        return "number"
    return "text"


def _bind_one(
    item: dict,
    headings: list[dict],
    tables: list[dict],
    figures: list[dict],
    footnote_ids: list[str],
    endnote_ids: list[str],
    plan: dict,
) -> tuple[BoundRef | None, str | None, str | None]:
    ident = str(item.get("id") or "xref")
    kind = item.get("kind")
    target = str(item.get("target") or "")
    display = item.get("display") or _default_display(str(kind))
    bookmark = ""
    number_bookmark = None
    cached_text = "1"
    if kind == "heading":
        chosen = _pick(headings, target)
        if chosen is None:
            return None, f"cross_references[{ident}]: no heading to reference", None
        bookmark = chosen["bookmark"]
        cached_text = chosen["text"] or "1"
    elif kind == "table":
        chosen = _pick(tables, target)
        if chosen is None:
            return None, f"cross_references[{ident}]: no table to reference", None
        bookmark = chosen["bookmark"]
        number_bookmark = chosen["number_bookmark"]
        cached_text = chosen["text"] or "1"
    elif kind == "figure":
        chosen = _pick(figures, target)
        if chosen is None:
            return None, f"cross_references[{ident}]: no figure to reference", None
        bookmark = chosen["bookmark"]
        number_bookmark = chosen["number_bookmark"]
        cached_text = chosen["text"] or "1"
    elif kind == "footnote":
        if not footnote_ids or (target and target not in footnote_ids):
            return None, f"cross_references[{ident}]: no footnote to reference", None
        bookmark = f"fn_{target or footnote_ids[0]}"
    elif kind == "endnote":
        if not endnote_ids or (target and target not in endnote_ids):
            return None, f"cross_references[{ident}]: no endnote to reference", None
        bookmark = f"en_{target or endnote_ids[0]}"
    else:
        return None, f"cross_references[{ident}]: kind {kind!r} is not supported", None
    instructions = _instructions(str(kind), display, bookmark, number_bookmark)
    cached = []
    for instruction in instructions:
        if "PAGEREF" in instruction or "NOTEREF" in instruction or display == "number":
            cached.append("1")
        else:
            cached.append(cached_text)
    block = item.get("block")
    if isinstance(block, bool) or not isinstance(block, int):
        block = None
    advice = None
    if block is None and not _token_present(plan, ident):
        advice = f"cross_references[{ident}]: no insertion point; the field was appended at the end"
    return (
        BoundRef(
            id=ident,
            kind=str(kind),
            display=display,
            instructions=instructions,
            cached=cached,
            block=block,
            position=item.get("position") or "end",
        ),
        None,
        advice,
    )


def _pick(items: list[dict], target: str) -> dict | None:
    if not items:
        return None
    if not target:
        return items[0]
    if target.isdigit():
        index = int(target)
        for item in items:
            if item["index"] == index:
                return item
        return None
    for item in items:
        if item["text"] == target or item["bookmark"] == target:
            return item
    for item in items:
        if item["text"] and target and item["text"].startswith(target):
            return item
    return None


def _instructions(kind: str, display: str, bookmark: str, number_bookmark: str | None) -> list[str]:
    if kind in {"footnote", "endnote"}:
        if display == "page":
            return [f" PAGEREF {bookmark} \\h "]
        if display == "text_page":
            return [f" NOTEREF {bookmark} \\h ", f" PAGEREF {bookmark} \\h "]
        return [f" NOTEREF {bookmark} \\h "]
    if display == "number" and number_bookmark and kind in {"table", "figure"}:
        return [f" REF {number_bookmark} \\h "]
    if display == "number":
        return [f" REF {bookmark} \\n \\h "]
    if display == "page":
        return [f" PAGEREF {bookmark} \\h "]
    if display == "text_page":
        return [f" REF {bookmark} \\h ", f" PAGEREF {bookmark} \\h "]
    return [f" REF {bookmark} \\h "]


def _token_present(plan: dict, ident: str) -> bool:
    return f"{{xref:{ident}}}" in json.dumps(plan.get("blocks") or [], ensure_ascii=False)


def _orphan_tokens(
    plan: dict, footnotes: list[dict], endnotes: list[dict], xrefs: list[BoundRef]
) -> list[str]:
    fn_ids = {note["id"] for note in footnotes}
    en_ids = {note["id"] for note in endnotes}
    xr_ids = {ref.id for ref in xrefs}
    messages = []
    for index, block in enumerate(plan.get("blocks") or [], start=1):
        if not isinstance(block, dict):
            continue
        blob = " ".join(str(block.get(key) or "") for key in ("text", "term", "caption", "cite"))
        for kind, ident in re.findall(r"\{(xref|fn|en):([A-Za-z][A-Za-z0-9_]*)\}", blob):
            if kind == "fn" and ident not in fn_ids:
                messages.append(f"blocks[{index}]: footnote token {ident} has no footnote entry")
            elif kind == "en" and ident not in en_ids:
                messages.append(f"blocks[{index}]: endnote token {ident} has no endnote entry")
            elif kind == "xref" and ident not in xr_ids:
                messages.append(
                    f"blocks[{index}]: cross-reference token {ident} has no cross_references entry"
                )
    return messages


def _merge(merged: dict, extracted: dict, explicit: dict, path: str, conflicts: list[str]) -> None:
    for key, ev in extracted.items():
        here = f"{path}.{key}" if path else key
        if key not in explicit:
            merged[key] = copy.deepcopy(ev)
            continue
        xv = explicit[key]
        if key in _LIST_KEYS:
            merged[key] = copy.deepcopy(xv) if xv else copy.deepcopy(ev)
            continue
        if key == "cross_reference_kinds":
            merged[key] = list(dict.fromkeys([*xv, *ev]))
            continue
        if key in {"footnote_required", "endnote_required"}:
            merged[key] = bool(xv or ev)
            continue
        if isinstance(ev, dict) and isinstance(xv, dict):
            child = merged.setdefault(key, {})
            _merge(child, ev, xv, here, conflicts)
            continue
        if not _same(xv, ev):
            conflicts.append(
                f"{here}: prompt requires {_show(ev)} but the plan format has {_show(xv)}"
            )
            merged[key] = copy.deepcopy(ev)


def _same(left, right) -> bool:
    if isinstance(left, bool) or isinstance(right, bool):
        return left is right
    if isinstance(left, (int, float)) and isinstance(right, (int, float)):
        return abs(float(left) - float(right)) < 1e-6
    if isinstance(left, dict) and isinstance(right, dict):
        return set(left) == set(right) and all(_same(left[key], right[key]) for key in left)
    return left == right


def _show(value) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, sort_keys=True)
    return str(value)


def _unique(items: list[str]) -> list[str]:
    seen: set[str] = set()
    ordered: list[str] = []
    for item in items:
        if item not in seen:
            seen.add(item)
            ordered.append(item)
    return ordered


def _collect_faces(value, faces: set[str]) -> None:
    if isinstance(value, dict):
        face = value.get("ea")
        if isinstance(face, str) and face.strip():
            faces.add(face.strip())
        for item in value.values():
            _collect_faces(item, faces)
    elif isinstance(value, list):
        for item in value:
            _collect_faces(item, faces)


def _validate_para(value, path: str, *, run_only: bool = False) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    allowed = _RUN_KEYS if run_only else _PARA_KEYS
    if path.endswith(".table") or path.endswith("].format"):
        allowed = set(allowed)
    cleaned: dict = {}
    for key, item in value.items():
        if key == "header_bold" and path.endswith(".table"):
            continue
        if key not in allowed and key != "size":
            messages.append(f"{path}.{key}: not a supported formatting property")
            continue
        if key == "size":
            points = _size_token(item)
            if points is None:
                messages.append(f"{path}.size: must be a point size or a Chinese size name")
            else:
                cleaned["size_pt"] = points
            continue
        parsed, problem = _parse_run_or_para(key, item, f"{path}.{key}")
        if problem:
            messages.append(problem)
        elif parsed is not None:
            cleaned[key] = parsed
    if "size_pt" in value and "size" in value and "size_pt" in cleaned:
        named = _size_token(value.get("size"))
        numeric = _number(value.get("size_pt"))
        if named is not None and numeric is not None and abs(named - numeric) > 1e-6:
            messages.append(f"{path}.size_pt: {_show(numeric)} disagrees with size {_show(named)}")
            cleaned["size_pt"] = named
    return cleaned, messages


def _validate_story(value, path: str, *, nested: bool = False) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    reserved = {"left", "center", "right"}
    if not nested:
        reserved.update({"different_odd_and_even", "even"})
    rest = {key: item for key, item in value.items() if key not in reserved}
    cleaned, msgs = _validate_para(rest, path)
    messages.extend(msgs)
    for key in ("left", "center", "right"):
        if key not in value:
            continue
        if not isinstance(value[key], str):
            messages.append(f"{path}.{key}: must be a string")
            continue
        cleaned[key] = value[key]
    if not nested and "different_odd_and_even" in value:
        flag = _bool(value.get("different_odd_and_even"))
        if flag is None:
            messages.append(f"{path}.different_odd_and_even: must be a boolean")
        else:
            cleaned["different_odd_and_even"] = flag
    if not nested and "even" in value:
        cleaned["even"], msgs = _validate_story(value.get("even"), f"{path}.even", nested=True)
        messages.extend(msgs)
    return cleaned, messages


_TARGET_KINDS = {"paragraph", "sentence", "phrase", "heading", "cell"}
_TARGET_KEYS = {
    "kind",
    "index",
    "last",
    "text",
    "match",
    "occurrence",
    "table",
    "row",
    "column",
    "paragraph",
    "paragraph_last",
    "paragraph_text",
    "paragraph_match",
    "end_index",
    "story",
    "caption",
    "format",
}


def _validate_targets(value, path: str) -> tuple[list[dict], list[str]]:
    messages: list[str] = []
    if not isinstance(value, list):
        return [], [f"{path}: must be a list"]
    cleaned: list[dict] = []
    for index, item in enumerate(value, start=1):
        here = f"{path}[{index}]"
        if not isinstance(item, dict):
            messages.append(f"{here}: must be an object")
            continue
        kind = item.get("kind")
        if kind not in _TARGET_KINDS:
            messages.append(f"{here}.kind: must be one of {sorted(_TARGET_KINDS)}")
            continue
        target: dict = {"kind": kind}
        for key, raw in item.items():
            if key in {"kind", "format"}:
                continue
            if key not in _TARGET_KEYS:
                messages.append(f"{here}.{key}: not a supported target property")
                continue
            if key in {"last", "paragraph_last"}:
                flag = _bool(raw)
                if flag is None:
                    messages.append(f"{here}.{key}: must be a boolean")
                elif flag:
                    target[key] = True
                continue
            if key in {"index", "end_index", "table", "row", "column", "paragraph"}:
                number = _number(raw)
                if number is None or int(number) != number or int(number) < 1:
                    messages.append(f"{here}.{key}: must be a positive integer")
                else:
                    target[key] = int(number)
                continue
            if key == "occurrence":
                if raw == "all":
                    target[key] = "all"
                    continue
                number = _number(raw)
                if number is None or int(number) != number or int(number) < 1:
                    messages.append(f"{here}.occurrence: must be a positive integer or all")
                else:
                    target[key] = int(number)
                continue
            if key == "story":
                if raw not in {"header", "footer", "footnote", "endnote"}:
                    messages.append(f"{here}.story: must be header, footer, footnote, or endnote")
                else:
                    target[key] = raw
                continue
            if key in {"text", "paragraph_text", "caption"}:
                if not isinstance(raw, str) or not raw.strip():
                    messages.append(f"{here}.{key}: must be a non-empty string")
                else:
                    target[key] = raw
                continue
            if key in {"match", "paragraph_match"}:
                if raw not in {"contains", "equals"}:
                    messages.append(f"{here}.{key}: must be contains or equals")
                else:
                    target[key] = raw
        spec, msgs = _validate_para(item.get("format") or {}, f"{here}.format")
        messages.extend(msgs)
        if spec:
            target["format"] = spec
            cleaned.append(target)
        elif not msgs:
            messages.append(f"{here}.format: named target has no formatting to apply")
    return cleaned, messages


def _validate_headings(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    for key, item in value.items():
        level = str(key)
        if level not in {"1", "2", "3"}:
            messages.append(f"{path}.{key}: heading level must be 1, 2, or 3")
            continue
        cleaned[level], msgs = _validate_para(item, f"{path}.{level}")
        messages.extend(msgs)
    return cleaned, messages


def _validate_page(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    for key, item in value.items():
        here = f"{path}.{key}"
        if key == "paper":
            paper = _paper(item)
            if paper is None:
                messages.append(f"{here}: must be a known paper size")
            else:
                cleaned[key] = paper
        elif key == "orientation":
            if item not in {"portrait", "landscape"}:
                messages.append(f"{here}: must be portrait or landscape")
            else:
                cleaned[key] = item
        elif key in {"width_mm", "height_mm", "header_distance_mm", "footer_distance_mm"}:
            number = _positive(item, zero=True)
            if number is None:
                messages.append(f"{here}: must be a length in millimetres")
            else:
                cleaned[key] = number
        elif key == "margins_mm":
            margins, msgs = _validate_margins(item, here)
            messages.extend(msgs)
            if margins:
                cleaned[key] = margins
        elif key == "watermark":
            mark, msgs = _validate_watermark(item, here)
            messages.extend(msgs)
            if mark is not None:
                cleaned[key] = mark
        elif key == "columns":
            columns, msgs = _validate_columns(item, here)
            messages.extend(msgs)
            if columns is not None:
                cleaned[key] = columns
        elif key == "line_numbers":
            numbers, msgs = _validate_line_numbers(item, here)
            messages.extend(msgs)
            if numbers is not None:
                cleaned[key] = numbers
        elif key == "gutter_mm":
            number = _positive(item, zero=True)
            if number is None:
                messages.append(f"{here}: must be a length in millimetres")
            else:
                cleaned[key] = number
        elif key == "gutter_side":
            if item not in _GUTTER_SIDES:
                messages.append(f"{here}: must be left or right")
            else:
                cleaned[key] = item
        elif key == "text_direction":
            if item not in _TEXT_DIRECTIONS:
                messages.append(f"{here}: must be one of {sorted(_TEXT_DIRECTIONS)}")
            else:
                cleaned[key] = item
        else:
            messages.append(f"{here}: not a supported formatting property")
    return cleaned, messages


def _validate_watermark(value, path: str):
    if value is False:
        return {"present": False}, []
    if value is True:
        return {"present": True}, []
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None, [f"{path}: watermark text is required"]
        return {"present": True, "text": text}, []
    if not isinstance(value, dict):
        return None, [f"{path}: must be a string or an object"]
    cleaned: dict = {}
    messages: list[str] = []
    if "present" in value:
        flag = _bool(value.get("present"))
        if flag is None:
            messages.append(f"{path}.present: must be a boolean")
        else:
            cleaned["present"] = flag
    if "text" in value:
        if not isinstance(value["text"], str) or not value["text"].strip():
            messages.append(f"{path}.text: must be a non-empty string")
        else:
            cleaned["text"] = value["text"].strip()
            cleaned.setdefault("present", True)
    if "kind" in value:
        if value["kind"] not in {"text", "picture"}:
            messages.append(f"{path}.kind: must be text or picture")
        else:
            cleaned["kind"] = value["kind"]
    if "path" in value:
        if not isinstance(value["path"], str) or not value["path"].strip():
            messages.append(f"{path}.path: must be an image path")
        else:
            cleaned["path"] = value["path"].strip()
            cleaned["kind"] = "picture"
            cleaned.setdefault("present", True)
    for key in value:
        if key not in {"present", "text", "kind", "path"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
    return cleaned, messages


def _validate_columns(value, path: str):
    if isinstance(value, int) and not isinstance(value, bool):
        if 1 <= value <= 11:
            return value, []
        return None, [f"{path}: must be an integer from 1 to 11"]
    if not isinstance(value, dict):
        return None, [f"{path}: must be a column count or an object"]
    cleaned: dict = {}
    messages: list[str] = []
    count = value.get("count")
    if not isinstance(count, int) or isinstance(count, bool) or not 1 <= count <= 11:
        messages.append(f"{path}.count: must be an integer from 1 to 11")
    else:
        cleaned["count"] = count
    if "space_mm" in value:
        number = _positive(value.get("space_mm"), zero=True)
        if number is None:
            messages.append(f"{path}.space_mm: must be a length in millimetres")
        else:
            cleaned["space_mm"] = number
    for key in value:
        if key not in {"count", "space_mm"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
    return cleaned, messages


def _validate_line_numbers(value, path: str):
    if isinstance(value, bool):
        return value, []
    if not isinstance(value, dict):
        return None, [f"{path}: must be a boolean or an object"]
    cleaned: dict = {}
    messages: list[str] = []
    if "present" in value:
        flag = _bool(value.get("present"))
        if flag is None:
            messages.append(f"{path}.present: must be a boolean")
        else:
            cleaned["present"] = flag
    else:
        cleaned["present"] = True
    if "count_by" in value:
        number = _int_in(value.get("count_by"), 1, 100)
        if number is None:
            messages.append(f"{path}.count_by: must be an integer from 1 to 100")
        else:
            cleaned["count_by"] = number
    if "restart" in value:
        if value["restart"] not in _LINE_RESTARTS:
            messages.append(f"{path}.restart: must be one of {sorted(_LINE_RESTARTS)}")
        else:
            cleaned["restart"] = value["restart"]
    if "start" in value:
        number = _int_in(value.get("start"), 1, 32767)
        if number is None:
            messages.append(f"{path}.start: must be an integer from 1 to 32767")
        else:
            cleaned["start"] = number
    for key in value:
        if key not in {"present", "count_by", "restart", "start"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
    return cleaned, messages


def _validate_margins(value, path: str) -> tuple[dict, list[str]]:
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    messages: list[str] = []
    for key, item in value.items():
        if key not in {"top", "bottom", "left", "right"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
            continue
        number = _positive(item, zero=True)
        if number is None:
            messages.append(f"{path}.{key}: must be a length in millimetres")
        else:
            cleaned[key] = number
    return cleaned, messages


def _validate_page_number(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    for key, item in value.items():
        here = f"{path}.{key}"
        if key == "present":
            flag = _bool(item)
            if flag is None:
                messages.append(f"{here}: must be a boolean")
            else:
                cleaned[key] = flag
        elif key == "position":
            if item not in {"header", "footer"}:
                messages.append(f"{here}: must be header or footer")
            else:
                cleaned[key] = item
        elif key == "align":
            if item not in {"left", "center", "right"}:
                messages.append(f"{here}: must be left, center, or right")
            else:
                cleaned[key] = item
        elif key == "format":
            if item not in _PAGE_FMTS:
                messages.append(f"{here}: must be one of {sorted(_PAGE_FMTS)}")
            else:
                cleaned[key] = item
        elif key == "style":
            if item not in {"plain", "dash", "page_of"}:
                messages.append(f"{here}: must be plain, dash, or page_of")
            else:
                cleaned[key] = item
        elif key == "start":
            number = _int_in(item, 0, 9999)
            if number is None:
                messages.append(f"{here}: must be an integer from 0 to 9999")
            else:
                cleaned[key] = number
        else:
            messages.append(f"{here}: not a supported formatting property")
    return cleaned, messages


def _validate_toc(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    for key, item in value.items():
        here = f"{path}.{key}"
        if key == "include":
            flag = _bool(item)
            if flag is None:
                messages.append(f"{here}: must be a boolean")
            else:
                cleaned[key] = flag
        elif key == "depth":
            number = _int_in(item, 1, 9)
            if number is None:
                messages.append(f"{here}: must be an integer from 1 to 9")
            else:
                cleaned[key] = number
        elif key == "title":
            if not isinstance(item, str) or not item.strip():
                messages.append(f"{here}: must be a non-empty string")
            else:
                cleaned[key] = item
        elif key == "levels":
            levels, msgs = _validate_toc_levels(item, here)
            messages.extend(msgs)
            if levels:
                cleaned[key] = levels
        else:
            messages.append(f"{here}: not a supported formatting property")
    return cleaned, messages


def _validate_toc_levels(value, path: str) -> tuple[dict, list[str]]:
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    messages: list[str] = []
    for key, item in value.items():
        level = str(key)
        if level not in {str(number) for number in range(1, 10)}:
            messages.append(f"{path}.{key}: TOC level must be 1 to 9")
            continue
        cleaned[level], msgs = _validate_para(item, f"{path}.{level}", run_only=True)
        messages.extend(msgs)
    return cleaned, messages


def _validate_notes(value, path: str) -> tuple[list, list[str]]:
    if not isinstance(value, list):
        return [], [f"{path}: must be a list"]
    cleaned = []
    messages: list[str] = []
    for index, item in enumerate(value, start=1):
        here = f"{path}[{index}]"
        if not isinstance(item, dict):
            messages.append(f"{here}: must be an object")
            continue
        note, msgs = _validate_note(item, here)
        messages.extend(msgs)
        if note:
            cleaned.append(note)
    return cleaned, messages


def _validate_note(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    cleaned: dict = {}
    for key, item in value.items():
        if key not in {"id", "text", "block", "position"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
    ident = value.get("id")
    if not isinstance(ident, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,40}", ident or ""):
        messages.append(f"{path}.id: must be an ASCII bookmark name")
        return {}, messages
    text = value.get("text")
    if not isinstance(text, str) or not text.strip():
        messages.append(f"{path}.text: footnote or endnote text is required")
        return {}, messages
    cleaned["id"] = ident
    cleaned["text"] = text.strip()
    if "block" in value:
        block = _int_in(value.get("block"), 1, 999)
        if block is None:
            messages.append(f"{path}.block: must be a 1-based block index")
        else:
            cleaned["block"] = block
    if "position" in value:
        if value["position"] not in {"start", "end"}:
            messages.append(f"{path}.position: must be start or end")
        else:
            cleaned["position"] = value["position"]
    return cleaned, messages


def _validate_xrefs(value, path: str) -> tuple[list, list[str]]:
    if not isinstance(value, list):
        return [], [f"{path}: must be a list"]
    cleaned = []
    messages: list[str] = []
    for index, item in enumerate(value, start=1):
        here = f"{path}[{index}]"
        if not isinstance(item, dict):
            messages.append(f"{here}: must be an object")
            continue
        ref, msgs = _validate_xref(item, here)
        messages.extend(msgs)
        if ref:
            cleaned.append(ref)
    return cleaned, messages


def _validate_xref(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    for key in value:
        if key not in {"id", "kind", "target", "display", "block", "position"}:
            messages.append(f"{path}.{key}: not a supported formatting property")
    ident = value.get("id")
    if not isinstance(ident, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,40}", ident or ""):
        messages.append(f"{path}.id: must be an ASCII bookmark name")
        return {}, messages
    kind = value.get("kind")
    if kind not in _XREF_KINDS:
        messages.append(f"{path}.kind: must be one of {sorted(_XREF_KINDS)}")
        return {}, messages
    cleaned = {"id": ident, "kind": kind}
    if "target" in value:
        if not isinstance(value["target"], str):
            messages.append(f"{path}.target: must be a string")
        else:
            cleaned["target"] = value["target"]
    if "display" in value:
        if value["display"] not in _DISPLAYS:
            messages.append(f"{path}.display: must be one of {sorted(_DISPLAYS)}")
        else:
            cleaned["display"] = value["display"]
    if "block" in value:
        block = _int_in(value.get("block"), 1, 999)
        if block is None:
            messages.append(f"{path}.block: must be a 1-based block index")
        else:
            cleaned["block"] = block
    if "position" in value:
        if value["position"] not in {"start", "end"}:
            messages.append(f"{path}.position: must be start or end")
        else:
            cleaned["position"] = value["position"]
    return cleaned, messages


def _validate_kinds(value, path: str) -> tuple[list, list[str]]:
    if not isinstance(value, list):
        return [], [f"{path}: must be a list"]
    cleaned = []
    messages: list[str] = []
    for item in value:
        if item not in _XREF_KINDS:
            messages.append(f"{path}: {item!r} is not a cross-reference kind")
            continue
        if item not in cleaned:
            cleaned.append(item)
    return cleaned, messages


def _validate_captions(value, path: str) -> tuple[dict, list[str]]:
    messages: list[str] = []
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    for key, item in value.items():
        here = f"{path}.{key}"
        if key == "font":
            cleaned[key], msgs = _validate_para(item, here, run_only=True)
            messages.extend(msgs)
        elif key in {"table", "figure"}:
            slot, msgs = _validate_caption_slot(item, here)
            messages.extend(msgs)
            if slot:
                cleaned[key] = slot
        else:
            messages.append(f"{here}: not a supported formatting property")
    return cleaned, messages


def _validate_caption_slot(value, path: str) -> tuple[dict, list[str]]:
    if not isinstance(value, dict):
        return {}, [f"{path}: must be an object"]
    cleaned: dict = {}
    messages: list[str] = []
    for key, item in value.items():
        if key == "prefix":
            if not isinstance(item, str) or not item.strip():
                messages.append(f"{path}.prefix: must be a non-empty string")
            else:
                cleaned[key] = item.strip()
        elif key == "numbering":
            if item not in {"arabic", "chinese"}:
                messages.append(f"{path}.numbering: must be arabic or chinese")
            else:
                cleaned[key] = item
        elif key == "start":
            number = _int_in(item, 1, 9999)
            if number is None:
                messages.append(f"{path}.start: must be an integer from 1 to 9999")
            else:
                cleaned[key] = number
        else:
            messages.append(f"{path}.{key}: not a supported formatting property")
    return cleaned, messages


def _parse_run_or_para(key: str, item, path: str):
    if key in {"latin", "ea"}:
        if not isinstance(item, str) or not item.strip():
            return None, f"{path}: must be a font name"
        return item.strip(), None
    if key == "size_pt":
        number = _number(item)
        if number is None or not 1 <= number <= 1638:
            return None, f"{path}: must be a point size"
        return number, None
    if key == "color":
        color = _color(item)
        if color is None:
            return None, f"{path}: must be an RRGGBB color"
        return color, None
    if key in {"bold", "italic"}:
        flag = _bool(item)
        if flag is None:
            return None, f"{path}: must be a boolean"
        return flag, None
    if key == "underline":
        if item is True:
            return "single", None
        if item is False:
            return "none", None
        if item not in _UNDERLINES:
            return None, f"{path}: must be one of {sorted(_UNDERLINES)}"
        return item, None
    if key == "highlight":
        if item is True:
            return "yellow", None
        if item in {False, "none"}:
            return "none", None
        if item not in _HIGHLIGHTS:
            return None, f"{path}: must be a Word highlight color"
        return item, None
    if key in {"strike", "superscript", "subscript"}:
        flag = _bool(item)
        if flag is None:
            return None, f"{path}: must be a boolean"
        return flag, None
    if key == "align":
        if item not in _ALIGNS:
            return None, f"{path}: must be one of {sorted(_ALIGNS)}"
        return item, None
    if key == "line_spacing":
        spacing = _line_spacing(item)
        if spacing is None:
            return None, f"{path}: must be a multiple, exact, or at_least spacing"
        return spacing, None
    if key in {
        "space_before_pt",
        "space_after_pt",
        "first_line_indent_pt",
        "hanging_indent_pt",
        "left_indent_pt",
        "right_indent_pt",
    }:
        number = _positive(item, zero=True)
        if number is None or number > 1584:
            return None, f"{path}: must be a length in points"
        return number, None
    if key in {
        "space_before_lines",
        "space_after_lines",
        "first_line_indent_chars",
        "hanging_indent_chars",
    }:
        number = _positive(item, zero=True)
        if number is None or number > 100:
            return None, f"{path}: must be a character or line count"
        return number, None
    return None, f"{path}: not a supported formatting property"


def _line_spacing(item) -> dict | None:
    if isinstance(item, (int, float)) and not isinstance(item, bool):
        value = float(item)
        if 0.5 <= value <= 10:
            return {"rule": "multiple", "value": value}
        return None
    if not isinstance(item, dict):
        return None
    rule = item.get("rule")
    if rule == "atLeast":
        rule = "at_least"
    if rule == "auto":
        rule = "multiple"
    if rule not in _LINE_RULES:
        return None
    value = _number(item.get("value"))
    if value is None:
        return None
    if rule == "multiple" and not 0.5 <= value <= 10:
        return None
    if rule != "multiple" and not 1 <= value <= 1584:
        return None
    return {"rule": rule, "value": value}


def _size_token(item) -> float | None:
    if isinstance(item, (int, float)) and not isinstance(item, bool):
        number = float(item)
        return number if 1 <= number <= 1638 else None
    if not isinstance(item, str):
        return None
    text = item.strip()
    if text in CHINESE_SIZES_PT:
        return CHINESE_SIZES_PT[text]
    match = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)\s*(?:pt|磅|points?)?", text, re.I)
    if not match:
        return None
    number = float(match.group(1))
    return number if 1 <= number <= 1638 else None


def _color(item) -> str | None:
    if not isinstance(item, str):
        return None
    text = item.strip()
    named = _COLORS.get(text, _COLORS.get(text.lower()))
    if named:
        return named
    if text.startswith("#"):
        text = text[1:]
    if re.fullmatch(r"[0-9A-Fa-f]{6}", text):
        return text.upper()
    return None


def _paper(item) -> str | None:
    if not isinstance(item, str):
        return None
    key = item.strip()
    for name in PAPER_MM:
        if key.lower() == name.lower():
            return name
    return None


def _bool(item) -> bool | None:
    if isinstance(item, bool):
        return item
    return None


def _number(item) -> float | None:
    if isinstance(item, bool) or not isinstance(item, (int, float)):
        return None
    return float(item)


def _positive(item, *, zero: bool) -> float | None:
    number = _number(item)
    if number is None:
        return None
    if zero and number < 0:
        return None
    if not zero and number <= 0:
        return None
    if not zero and number < 0:
        return None
    if number < 0:
        return None
    return number


def _int_in(item, low: int, high: int) -> int | None:
    if isinstance(item, bool) or not isinstance(item, int):
        return None
    if low <= item <= high:
        return item
    return None


def _enum(item, allowed: set[str]) -> str | None:
    if isinstance(item, str) and item in allowed:
        return item
    return None
