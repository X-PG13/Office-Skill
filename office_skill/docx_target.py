"""Find a prompt-named part of an existing Word document and restyle only that part.

A target is a paragraph, sentence, phrase, heading, or table cell identified by
position, quoted text, or other wording in the prompt. Category-wide restyle is
left to the caller when the prompt names no such part.
"""

from __future__ import annotations

import re
from copy import deepcopy
from dataclasses import dataclass, field

from docx.oxml.ns import qn
from docx.text.run import Run

_QUOTE_OPEN = {
    '"': '"',
    "'": "'",
    "“": "”",
    "‘": "’",
    "「": "」",
    "『": "』",
}
_CN_DIGIT = {
    "零": 0,
    "一": 1,
    "二": 2,
    "两": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
}
_EN_ORDINAL = {
    "first": 1,
    "second": 2,
    "third": 3,
    "fourth": 4,
    "fifth": 5,
    "sixth": 6,
    "seventh": 7,
    "eighth": 8,
    "ninth": 9,
    "tenth": 10,
    "eleventh": 11,
    "twelfth": 12,
}
_INDEX = r"([0-9]+|[一二三四五六七八九十两]+)"
_EN_INDEX = (
    r"([0-9]+|first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth|eleventh|twelfth)"
)
_FORMAT_INTENT = re.compile(
    r"加粗|粗体|斜体|下划线|字体|字号|颜色|改成|改为|设为|设置为|使用|换成|"
    r"居中|对齐|行距|缩进|格式|"
    r"\bbold\b|\bitalic\b|underline|font|size|color|format|center|align|"
    r"make|change|set|restyle",
    re.I,
)
_CATEGORY_HEADING = re.compile(
    r"一级标题|二级标题|三级标题|标题\s*[123]|各级标题|所有标题|"
    r"heading\s*[123]|heading level\s*[123]|\bheadings\b",
    re.I,
)
_CATEGORY_ROLE = re.compile(
    r"页码|page\s*numbers?|页眉|\bheaders?\b|页脚|\bfooters?\b|"
    r"目录|table of contents|\btoc\b|"
    r"一级标题|标题\s*1|heading\s*1|heading level\s*1|"
    r"二级标题|标题\s*2|heading\s*2|heading level\s*2|"
    r"三级标题|标题\s*3|heading\s*3|heading level\s*3|"
    r"各级标题|所有标题|\bheadings\b|"
    r"文档标题|题目|document title|正文|主体|\bbody\b|"
    r"标题|\bheading\b",
    re.I,
)
_STRUCTURAL = re.compile(
    r"页边距|纸张|页面|页眉|页脚|页码|目录|水印|分栏|行号|装订线|"
    r"margins?|paper|page size|headers?|footers?|page\s*numbers?|"
    r"table of contents|\btoc\b|watermark|columns?|gutter|line numbers?",
    re.I,
)
_SENTENCE_END = re.compile(r"[。！？!?]+|(?<!\d)\.(?:\s+|$)")
_RUN_KEYS = {"latin", "ea", "size_pt", "color", "bold", "italic", "underline"}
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


@dataclass
class TargetMatch:
    paragraph: object
    start: int | None = None
    end: int | None = None
    cell_paragraphs: list = field(default_factory=list)


@dataclass
class Resolution:
    status: str
    matches: list[TargetMatch] = field(default_factory=list)


def extract_targets(text: str, typography) -> tuple[list[dict], str]:
    """Return named targets and the prompt with those clauses blanked."""
    if not text or not str(text).strip():
        return [], text
    pieces = _split_clauses(str(text))
    targets: list[dict] = []
    current: dict | None = None
    kept: list[str] = []
    for clause, separator in pieces:
        stripped = clause.strip()
        parsed = parse_target(stripped) if stripped else None
        if parsed:
            current = {**parsed, "format": {}}
            typography(stripped, current["format"])
            targets.append(current)
            kept.append(separator)
            continue
        if (
            current is not None
            and stripped
            and _role_free(stripped)
            and not _STRUCTURAL.search(stripped)
        ):
            typography(stripped, current["format"])
            kept.append(separator)
            continue
        current = None
        kept.append(clause + separator)
    cleaned = [item for item in targets if item.get("format")]
    return cleaned, "".join(kept)


def parse_target(clause: str) -> dict | None:
    """Return a target descriptor when ``clause`` names one document part."""
    if not clause or not clause.strip():
        return None
    text = clause.strip()
    quoted = _quoted_strings(text)
    occurrence = _occurrence(text)
    cell = _parse_cell(text, quoted, occurrence)
    if cell:
        return cell
    heading = _parse_heading(text, quoted, occurrence)
    if heading:
        return heading
    sentence = _parse_sentence(text, quoted, occurrence)
    paragraph = _parse_paragraph(text, quoted, occurrence)
    phrase = _parse_phrase(text, quoted, occurrence)
    if sentence and paragraph:
        sentence["paragraph"] = paragraph.get("index") or paragraph.get("text")
        if paragraph.get("last"):
            sentence["paragraph_last"] = True
        if paragraph.get("text"):
            sentence["paragraph_text"] = paragraph["text"]
            sentence["paragraph_match"] = paragraph.get("match", "contains")
        return sentence
    if phrase and paragraph:
        phrase["paragraph"] = paragraph.get("index")
        if paragraph.get("last"):
            phrase["paragraph_last"] = True
        if paragraph.get("text"):
            phrase["paragraph_text"] = paragraph["text"]
        return phrase
    if sentence:
        return sentence
    if paragraph:
        return paragraph
    if phrase:
        return phrase
    return None


def resolve_target(document, target: dict) -> Resolution:
    kind = target.get("kind")
    if kind == "cell":
        return _resolve_cell(document, target)
    if kind == "heading":
        return _resolve_heading(document, target)
    if kind == "paragraph":
        return _resolve_paragraph(document, target)
    if kind == "sentence":
        return _resolve_sentence(document, target)
    if kind == "phrase":
        return _resolve_phrase(document, target)
    return Resolution("missing")


def apply_target(match: TargetMatch, spec: dict) -> None:
    from engines.docx.ooxml import apply_paragraph_spec

    paragraphs = match.cell_paragraphs or [match.paragraph]
    run_spec = {key: value for key, value in spec.items() if key in _RUN_KEYS}
    para_spec = {key: value for key, value in spec.items() if key in _PARA_KEYS}
    if match.start is None:
        for paragraph in paragraphs:
            if para_spec:
                apply_paragraph_spec(paragraph, para_spec)
            if run_spec:
                _apply_runs(paragraph, run_spec)
        return
    paragraph = match.paragraph
    if para_spec and any(key not in _RUN_KEYS for key in para_spec):
        apply_paragraph_spec(paragraph, para_spec)
    if run_spec:
        _apply_span(paragraph, match.start, match.end or match.start, run_spec)


def target_label(target: dict, index: int) -> str:
    kind = target.get("kind") or "part"
    return f"targets[{index}].{kind}"


def _split_clauses(text: str) -> list[tuple[str, str]]:
    pieces: list[tuple[str, str]] = []
    buf: list[str] = []
    quote: str | None = None
    index = 0
    while index < len(text):
        char = text[index]
        if quote:
            buf.append(char)
            if char == quote:
                quote = None
            index += 1
            continue
        if char in _QUOTE_OPEN:
            quote = _QUOTE_OPEN[char]
            buf.append(char)
            index += 1
            continue
        separator = _separator_at(text, index)
        if separator:
            pieces.append(("".join(buf), separator))
            buf = []
            index += len(separator)
            continue
        buf.append(char)
        index += 1
    pieces.append(("".join(buf), ""))
    return pieces


def _separator_at(text: str, index: int) -> str:
    char = text[index]
    if char in "。；;\n，,":
        return char
    if char == "." and (index + 1 == len(text) or text[index + 1].isspace()):
        if (
            index > 0
            and text[index - 1].isdigit()
            and index + 1 < len(text)
            and text[index + 1].isdigit()
        ):
            return ""
        return char
    return ""


def _role_free(clause: str) -> bool:
    return _CATEGORY_ROLE.search(clause) is None and parse_target(clause) is None


def _unquoted_named_text(text: str) -> str | None:
    match = re.search(
        r"(?:包含|含有|写有|内容为|内容是)\s*[「『“\"']?(.+?)[」』”\"']?\s*的",
        text,
    )
    if match:
        value = match.group(1).strip(" 「」『』“”\"'")
        return value or None
    match = re.search(
        r"(?:containing|contains|that reads|with the text)\s+[\"“']?(.+?)[\"”']?(?:\s+paragraph|\s+sentence|$)",
        text,
        re.I,
    )
    if match:
        value = match.group(1).strip(" \"'“”")
        return value or None
    return None


def _quoted_strings(text: str) -> list[str]:
    found: list[str] = []
    quote = None
    buf: list[str] = []
    for char in text:
        if quote:
            if char == quote:
                value = "".join(buf).strip()
                if value:
                    found.append(value)
                quote = None
                buf = []
            else:
                buf.append(char)
            continue
        if char in _QUOTE_OPEN:
            quote = _QUOTE_OPEN[char]
    return found


def _occurrence(text: str) -> int | str | None:
    if re.search(r"所有|全部|每一处|各处|\ball\b|every|each occurrence|everywhere", text, re.I):
        return "all"
    match = re.search(rf"第\s*{_INDEX}\s*处", text)
    if match:
        return _to_index(match.group(1))
    match = re.search(
        rf"(?:the\s+)?{_EN_INDEX}(?:st|nd|rd|th)?\s+occurrence",
        text,
        re.I,
    )
    if match:
        return _to_index(match.group(1))
    return None


def _parse_cell(text: str, quoted: list[str], occurrence) -> dict | None:
    table = _table_index(text)
    row_col = _row_col(text)
    cell_word = bool(re.search(r"单元格|\bcell\b", text, re.I))
    if row_col:
        target = {"kind": "cell", "row": row_col[0], "column": row_col[1]}
        if table:
            target["table"] = table
        if occurrence:
            target["occurrence"] = occurrence
        return target
    if quoted and (cell_word or (table and re.search(r"表|table", text, re.I))):
        target = {"kind": "cell", "text": quoted[0], "match": "contains"}
        if table:
            target["table"] = table
        if occurrence:
            target["occurrence"] = occurrence
        return target
    if quoted and cell_word:
        target = {"kind": "cell", "text": quoted[0], "match": "contains"}
        if occurrence:
            target["occurrence"] = occurrence
        return target
    return None


def _table_index(text: str) -> int | None:
    match = re.search(rf"第\s*{_INDEX}\s*个?\s*表(?:格)?", text)
    if match:
        return _to_index(match.group(1))
    match = re.search(rf"表(?:格)?\s*{_INDEX}", text)
    if match:
        return _to_index(match.group(1))
    match = re.search(rf"table\s*{_EN_INDEX}", text, re.I)
    if match:
        return _to_index(match.group(1))
    match = re.search(rf"{_EN_INDEX}(?:st|nd|rd|th)?\s+table", text, re.I)
    if match:
        return _to_index(match.group(1))
    return None


def _row_col(text: str) -> tuple[int, int] | None:
    match = re.search(rf"第\s*{_INDEX}\s*行\s*第\s*{_INDEX}\s*列", text)
    if match:
        row, col = _to_index(match.group(1)), _to_index(match.group(2))
        if row and col:
            return row, col
    match = re.search(
        rf"row\s*{_EN_INDEX}\s*(?:,|and)?\s*col(?:umn)?\s*{_EN_INDEX}",
        text,
        re.I,
    )
    if match:
        row, col = _to_index(match.group(1)), _to_index(match.group(2))
        if row and col:
            return row, col
    return None


def _parse_heading(text: str, quoted: list[str], occurrence) -> dict | None:
    if not re.search(r"标题|heading", text, re.I):
        return None
    if _CATEGORY_HEADING.search(text) and not quoted:
        return None
    index = _heading_index(text)
    if quoted:
        target = {"kind": "heading", "text": quoted[0], "match": "contains"}
        if occurrence:
            target["occurrence"] = occurrence
        return target
    if index:
        target = {"kind": "heading", "index": index}
        if index == "last":
            target = {"kind": "heading", "last": True}
        if occurrence:
            target["occurrence"] = occurrence
        return target
    named = re.search(
        r"(?:标题|heading)\s*(?:为|是|名为|titled|named|called)?\s*[「『“\"']?(.+?)(?=改|设|用|换|加|的格式|居中|对齐|$)",
        text,
        re.I,
    )
    if named:
        value = named.group(1).strip("「」『』“”\"'")
        if value and not re.fullmatch(r"[123]|一|二|三|level", value, re.I):
            if not _CATEGORY_HEADING.search(text):
                target = {"kind": "heading", "text": value, "match": "contains"}
                if occurrence:
                    target["occurrence"] = occurrence
                return target
    return None


def _heading_index(text: str):
    if re.search(r"最后一个标题|末标题|last heading", text, re.I):
        return "last"
    match = re.search(rf"第\s*{_INDEX}\s*个?\s*标题", text)
    if match:
        return _to_index(match.group(1))
    match = re.search(rf"(?:the\s+)?{_EN_INDEX}(?:st|nd|rd|th)?\s+heading", text, re.I)
    if match and not re.search(r"heading\s*[123]\b|heading level", text, re.I):
        return _to_index(match.group(1))
    if re.search(r"last heading", text, re.I):
        return "last"
    return None


def _parse_sentence(text: str, quoted: list[str], occurrence) -> dict | None:
    if not re.search(r"句|sentence", text, re.I):
        return None
    target: dict = {"kind": "sentence"}
    if re.search(r"最后一?句|末句|last sentence", text, re.I):
        target["last"] = True
    else:
        match = re.search(rf"第\s*{_INDEX}\s*句", text)
        if not match:
            match = re.search(rf"(?:the\s+)?{_EN_INDEX}(?:st|nd|rd|th)?\s+sentence", text, re.I)
        if not match:
            match = re.search(
                rf"sentence\s*{_EN_INDEX}(?!\s*(?:pt|points?|磅))",
                text,
                re.I,
            )
        if match:
            value = _to_index(match.group(1))
            if value == "last":
                target["last"] = True
            elif value:
                target["index"] = value
    if quoted and re.search(r"包含|含有|containing|contains|with", text, re.I):
        target["text"] = quoted[0]
        target["match"] = "contains"
    elif quoted and "index" not in target and "last" not in target:
        target["text"] = quoted[0]
        target["match"] = "contains"
    if occurrence:
        target["occurrence"] = occurrence
    if any(key in target for key in ("index", "last", "text")):
        return target
    return None


def _parse_paragraph(text: str, quoted: list[str], occurrence) -> dict | None:
    if not re.search(r"段|paragraph", text, re.I):
        return None
    target: dict = {"kind": "paragraph"}
    if re.search(r"最后一?段|末段|last paragraph", text, re.I):
        target["last"] = True
    elif re.search(r"首段|first paragraph", text, re.I) and not re.search(
        r"第\s*2|second", text, re.I
    ):
        target["index"] = 1
    else:
        match = re.search(rf"第\s*{_INDEX}\s*(?:个)?(?:自然)?段", text)
        if not match:
            match = re.search(rf"(?:the\s+)?{_EN_INDEX}(?:st|nd|rd|th)?\s+paragraph", text, re.I)
        if not match:
            match = re.search(
                rf"paragraph\s*{_EN_INDEX}(?!\s*(?:pt|points?|磅))",
                text,
                re.I,
            )
        if match:
            value = _to_index(match.group(1))
            if value == "last":
                target["last"] = True
            elif value:
                target["index"] = value
    contains = bool(
        re.search(r"包含|含有|写有|内容为|内容是|containing|contains|that reads", text, re.I)
    )
    named = quoted[0] if quoted else _unquoted_named_text(text)
    if named and (contains or ("index" not in target and "last" not in target and quoted)):
        target["text"] = named
        target["match"] = (
            "equals" if re.search(r"内容为|内容是|that reads|equals", text, re.I) else "contains"
        )
    if occurrence:
        target["occurrence"] = occurrence
    if any(key in target for key in ("index", "last", "text")):
        return target
    return None


def _parse_phrase(text: str, quoted: list[str], occurrence) -> dict | None:
    if not quoted or not _FORMAT_INTENT.search(text):
        return None
    if re.search(r"页眉|页脚|水印|header|footer|watermark", text, re.I):
        return None
    target = {"kind": "phrase", "text": quoted[0], "match": "equals"}
    if occurrence:
        target["occurrence"] = occurrence
    return target


def _to_index(token: str):
    raw = str(token).strip().lower()
    if raw == "last":
        return "last"
    if raw.isdigit():
        return int(raw)
    if raw in _EN_ORDINAL:
        return _EN_ORDINAL[raw]
    if raw in _CN_DIGIT:
        return _CN_DIGIT[raw]
    if raw == "十":
        return 10
    if raw.startswith("十") and raw[1:] in _CN_DIGIT:
        return 10 + _CN_DIGIT[raw[1:]]
    if "十" in raw:
        left, _, right = raw.partition("十")
        tens = _CN_DIGIT.get(left, 1 if left == "" else None)
        ones = _CN_DIGIT.get(right, 0 if right == "" else None)
        if tens is None or ones is None:
            return None
        return tens * 10 + ones
    return None


def _body_paragraphs(document) -> list:
    return [paragraph for paragraph in document.paragraphs if paragraph.text.strip()]


def _heading_paragraphs(document) -> list:
    found = []
    for paragraph in document.paragraphs:
        if _is_heading(paragraph) and paragraph.text.strip():
            found.append(paragraph)
    return found


def _is_heading(paragraph) -> bool:
    try:
        name = paragraph.style.name or ""
    except Exception:
        name = ""
    if re.match(r"^(?:Heading|标题)\s*[1-3]$", name, re.I):
        return True
    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is None:
        return False
    outline = p_pr.find(qn("w:outlineLvl"))
    return outline is not None and outline.get(qn("w:val")) in {"0", "1", "2"}


def _resolve_paragraph(document, target: dict) -> Resolution:
    paragraphs = _body_paragraphs(document)
    chosen = _pick_paragraphs(paragraphs, target)
    return _paragraph_resolution(chosen, target)


def _resolve_heading(document, target: dict) -> Resolution:
    headings = _heading_paragraphs(document)
    if target.get("text"):
        matched = _match_text(headings, target["text"], target.get("match") or "contains")
        return _occurrence_resolution(matched, target, span=False)
    chosen = _pick_by_index(headings, target)
    return _paragraph_resolution(chosen, target)


def _resolve_sentence(document, target: dict) -> Resolution:
    paragraphs = _scoped_paragraphs(document, target)
    sentences: list[TargetMatch] = []
    for paragraph in paragraphs:
        for start, end in _sentence_spans(paragraph.text):
            sentences.append(TargetMatch(paragraph, start, end))
    if target.get("text"):
        needle = target["text"]
        matched = [
            item for item in sentences if needle in item.paragraph.text[item.start : item.end]
        ]
        return _occurrence_resolution(matched, target, span=True)
    chosen = _pick_by_index(sentences, target)
    if chosen is None:
        return Resolution("missing")
    if chosen == "ambiguous":
        return Resolution("ambiguous")
    return Resolution("ok", [chosen])


def _resolve_phrase(document, target: dict) -> Resolution:
    needle = target.get("text") or ""
    if not needle:
        return Resolution("missing")
    scoped = bool(
        target.get("paragraph") or target.get("paragraph_last") or target.get("paragraph_text")
    )
    paragraphs = _scoped_paragraphs(document, target)
    found: list[TargetMatch] = []
    search = paragraphs if scoped else _all_content_paragraphs(document, paragraphs)
    for paragraph in search:
        start = 0
        haystack = paragraph.text
        while True:
            pos = haystack.find(needle, start)
            if pos < 0:
                break
            found.append(TargetMatch(paragraph, pos, pos + len(needle)))
            start = pos + max(len(needle), 1)
    return _occurrence_resolution(found, target, span=True)


def _resolve_cell(document, target: dict) -> Resolution:
    tables = list(document.tables)
    if not tables:
        return Resolution("missing")
    table_index = target.get("table")
    if table_index:
        if table_index < 1 or table_index > len(tables):
            return Resolution("missing")
        tables = [tables[table_index - 1]]
    elif "row" in target and "column" in target and len(document.tables) > 1:
        return Resolution("ambiguous")
    cells = []
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                cells.append(cell)
    if target.get("text"):
        matched = []
        seen = set()
        for cell in cells:
            key = id(cell._tc)
            if key in seen:
                continue
            seen.add(key)
            blob = "\n".join(paragraph.text for paragraph in cell.paragraphs)
            if target["text"] in blob:
                matched.append(cell)
        picked = _apply_occurrence(matched, target)
        if picked is None:
            return Resolution("missing")
        if picked == "ambiguous":
            return Resolution("ambiguous")
        matches = [
            TargetMatch(cell.paragraphs[0], cell_paragraphs=list(cell.paragraphs))
            for cell in (picked if isinstance(picked, list) else [picked])
        ]
        return Resolution("ok", matches)
    row = int(target.get("row") or 0)
    column = int(target.get("column") or 0)
    found = []
    for table in tables:
        if row < 1 or column < 1 or row > len(table.rows) or column > len(table.columns):
            continue
        found.append(table.cell(row - 1, column - 1))
    if not found:
        return Resolution("missing")
    if len(found) > 1 and target.get("occurrence") != "all":
        return Resolution("ambiguous")
    matches = [
        TargetMatch(cell.paragraphs[0], cell_paragraphs=list(cell.paragraphs)) for cell in found
    ]
    return Resolution("ok", matches)


def _scoped_paragraphs(document, target: dict) -> list:
    paragraphs = _body_paragraphs(document)
    if target.get("paragraph_last"):
        return paragraphs[-1:] if paragraphs else []
    if target.get("paragraph"):
        index = target["paragraph"]
        if isinstance(index, int):
            if 1 <= index <= len(paragraphs):
                return [paragraphs[index - 1]]
            return []
    if target.get("paragraph_text"):
        return _match_text(
            paragraphs, target["paragraph_text"], target.get("paragraph_match") or "contains"
        )
    return paragraphs


def _all_content_paragraphs(document, body: list) -> list:
    found = list(body)
    for table in document.tables:
        for row in table.rows:
            seen = set()
            for cell in row.cells:
                key = id(cell._tc)
                if key in seen:
                    continue
                seen.add(key)
                for paragraph in cell.paragraphs:
                    if paragraph.text:
                        found.append(paragraph)
    return found


def _pick_paragraphs(paragraphs: list, target: dict):
    if target.get("text"):
        return _match_text(paragraphs, target["text"], target.get("match") or "contains")
    return _pick_by_index(paragraphs, target)


def _pick_by_index(items: list, target: dict):
    if not items:
        return None
    if target.get("last"):
        return items[-1]
    index = target.get("index")
    if not isinstance(index, int):
        return None
    if index < 1 or index > len(items):
        return None
    return items[index - 1]


def _paragraph_resolution(chosen, target: dict) -> Resolution:
    if chosen is None:
        return Resolution("missing")
    if isinstance(chosen, list):
        return _occurrence_resolution(
            [TargetMatch(paragraph) for paragraph in chosen], target, span=False
        )
    return Resolution("ok", [TargetMatch(chosen)])


def _match_text(paragraphs: list, needle: str, mode: str) -> list:
    matched = []
    for paragraph in paragraphs:
        text = paragraph.text.strip()
        if mode == "equals" and text == needle:
            matched.append(paragraph)
        elif mode != "equals" and needle in paragraph.text:
            matched.append(paragraph)
    return matched


def _occurrence_resolution(matched: list, target: dict, *, span: bool) -> Resolution:
    if not matched:
        return Resolution("missing")
    picked = _apply_occurrence(matched, target)
    if picked is None:
        return Resolution("missing")
    if picked == "ambiguous":
        return Resolution("ambiguous")
    items = picked if isinstance(picked, list) else [picked]
    matches = []
    for item in items:
        if isinstance(item, TargetMatch):
            matches.append(item)
        else:
            matches.append(TargetMatch(item))
    _ = span
    return Resolution("ok", matches)


def _apply_occurrence(matched: list, target: dict):
    occurrence = target.get("occurrence")
    if occurrence == "all":
        return matched
    if isinstance(occurrence, int):
        if occurrence < 1 or occurrence > len(matched):
            return None
        return matched[occurrence - 1]
    if len(matched) > 1:
        return "ambiguous"
    return matched[0]


def _sentence_spans(text: str) -> list[tuple[int, int]]:
    spans = []
    start = 0
    for match in _SENTENCE_END.finditer(text):
        end = match.end()
        chunk = text[start:end]
        if chunk.strip():
            spans.append((start, end))
        start = end
    if start < len(text) and text[start:].strip():
        spans.append((start, len(text)))
    return spans


def _apply_runs(paragraph, spec: dict) -> None:
    from engines.docx.ooxml import apply_run_spec

    for run in paragraph.runs:
        apply_run_spec(run, spec)
    if not paragraph.runs and spec:
        run = paragraph.add_run("")
        apply_run_spec(run, spec)


def _apply_span(paragraph, start: int, end: int, spec: dict) -> None:
    from engines.docx.ooxml import apply_run_spec

    if start >= end:
        return
    _ensure_boundary(paragraph, start)
    _ensure_boundary(paragraph, end)
    position = 0
    for run in paragraph.runs:
        run_end = position + len(run.text or "")
        if run_end > start and position < end and (run.text or ""):
            apply_run_spec(run, spec)
        position = run_end


def _ensure_boundary(paragraph, index: int) -> None:
    position = 0
    for run in list(paragraph.runs):
        text = run.text or ""
        next_position = position + len(text)
        if position < index < next_position:
            _split_run(run, index - position)
            return
        position = next_position


def _split_run(run, offset: int) -> None:
    text = run.text or ""
    if offset <= 0 or offset >= len(text):
        return
    clone = deepcopy(run._r)
    run._r.addnext(clone)
    run.text = text[:offset]
    Run(clone, run._parent).text = text[offset:]
