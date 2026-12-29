"""Pull DOCX formatting requirements out of a Chinese or English prompt.

The result is a ``format`` object. Only properties the prompt actually states are
present. Units are normalized: sizes in points, distances that the schema stores
as millimetres are millimetres, line-spacing factors stay unitless.
"""

from __future__ import annotations

import re

from office_skill.docx_target import extract_targets

CHINESE_SIZES_PT = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

# (surface form, stored face, "ea" or "latin"). Longer forms are matched first.
_FONTS: tuple[tuple[str, str, str], ...] = (
    ("Times New Roman", "Times New Roman", "latin"),
    ("Liberation Serif", "Liberation Serif", "latin"),
    ("Liberation Sans", "Liberation Sans", "latin"),
    ("Liberation Mono", "Liberation Mono", "latin"),
    ("Courier New", "Courier New", "latin"),
    ("Trebuchet MS", "Trebuchet MS", "latin"),
    ("Comic Sans MS", "Comic Sans MS", "latin"),
    ("Microsoft YaHei", "Microsoft YaHei", "ea"),
    ("Noto Serif CJK SC", "Noto Serif CJK SC", "ea"),
    ("Noto Sans CJK SC", "Noto Sans CJK SC", "ea"),
    ("微软雅黑", "微软雅黑", "ea"),
    ("思源宋体", "Noto Serif CJK SC", "ea"),
    ("思源黑体", "Noto Sans CJK SC", "ea"),
    ("华文仿宋", "华文仿宋", "ea"),
    ("华文楷体", "华文楷体", "ea"),
    ("华文黑体", "华文黑体", "ea"),
    ("华文宋体", "华文宋体", "ea"),
    ("仿宋_GB2312", "仿宋_GB2312", "ea"),
    ("仿宋", "仿宋", "ea"),
    ("宋体", "宋体", "ea"),
    ("黑体", "黑体", "ea"),
    ("楷体", "楷体", "ea"),
    ("等线", "等线", "ea"),
    ("SimSun", "SimSun", "ea"),
    ("NSimSun", "NSimSun", "ea"),
    ("SimHei", "SimHei", "ea"),
    ("KaiTi", "KaiTi", "ea"),
    ("FangSong", "FangSong", "ea"),
    ("DengXian", "DengXian", "ea"),
    ("STSong", "STSong", "ea"),
    ("STHeiti", "STHeiti", "ea"),
    ("STKaiti", "STKaiti", "ea"),
    ("Cambria", "Cambria", "latin"),
    ("Calibri", "Calibri", "latin"),
    ("Georgia", "Georgia", "latin"),
    ("Garamond", "Garamond", "latin"),
    ("Consolas", "Consolas", "latin"),
    ("Verdana", "Verdana", "latin"),
    ("Tahoma", "Tahoma", "latin"),
    ("Arial", "Arial", "latin"),
    ("Times", "Times New Roman", "latin"),
)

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
    "灰色": "808080",
    "灰": "808080",
    "gray": "808080",
    "grey": "808080",
}

_CN_DIGIT = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}

_LENGTH = r"(厘米|毫米|英寸|inches|inch|cm|mm|in|pt|points|point|磅)"
_NUM = r"([0-9]+(?:\.[0-9]+)?)"


def extract_format(prompt: str) -> tuple[dict, list[str]]:
    """Return ``(format_object, unsatisfied_messages)`` for one prompt."""
    if not prompt or not str(prompt).strip():
        return {}, []
    text = str(prompt).replace("\u3000", " ")
    data: dict = {}
    notes: list[str] = []
    targets, remainder = extract_targets(text, _typography)
    _structural(text, data)
    _page_layout(text, data, notes)
    role = "body"
    for clause in _clauses(remainder):
        role = _clause(clause, data, role)
    if targets:
        data["targets"] = targets
    return _prune(data), notes


def _prune(value):
    if isinstance(value, dict):
        pruned = {key: _prune(item) for key, item in value.items()}
        return {key: item for key, item in pruned.items() if item not in ({}, [], None, "")}
    if isinstance(value, list):
        return [_prune(item) for item in value if item not in ({}, [], None, "")]
    return value


def _clauses(text: str) -> list[str]:
    parts = re.split(r"[。；;\n]|，|,|(?<!\d)\.(?!\d)\s+", text)
    return [part.strip() for part in parts if part.strip()]


def _structural(text: str, data: dict) -> None:
    _margins(text, data)
    _distances(text, data)
    _paper(text, data)
    _toc(text, data)
    _page_number(text, data)
    _numbering(text, data)
    _captions(text, data)
    _notes(text, data)
    _cross_references(text, data)


def _even_story_text(clause: str, data: dict, story: str) -> None:
    even = data.setdefault(story, {}).setdefault("even", {})
    data.setdefault(story, {})["different_odd_and_even"] = True
    zh = "偶数页页眉" if story == "header" else "偶数页页脚"
    patterns = (
        (
            "left",
            rf"(?:{zh}(?:的)?(?:左侧|左边)|even[- ]page {story}\s+left)\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        (
            "right",
            rf"(?:{zh}(?:的)?(?:右侧|右边)|even[- ]page {story}\s+right)\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        (
            "center",
            rf"(?:{zh}(?:的)?(?:居中|中间)|even[- ]page {story}\s+cent(?:er|re))\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        ("left", rf"(?:{zh}|even[- ]page {story})\s*(?:写|为|是|:|：)\s*[\"“']?(.+)"),
    )
    for slot, pattern in patterns:
        match = re.search(pattern, clause, re.I)
        if not match:
            continue
        value = match.group(1).strip().strip("\"'“”").strip(" 。.;；")
        if not value or re.match(r"距边界|距离|插入页码|页码", value):
            continue
        even[slot] = value
        return


def _story_text(clause: str, data: dict, story: str) -> None:
    zh = "页眉" if story == "header" else "页脚"
    target = data.setdefault(story, {})
    patterns = (
        (
            "left",
            rf"(?:{zh}(?:的)?(?:左侧|左边)|{story}\s+left)\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        (
            "right",
            rf"(?:{zh}(?:的)?(?:右侧|右边)|{story}\s+right)\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        (
            "center",
            rf"(?:{zh}(?:的)?(?:居中|中间)|{story}\s+cent(?:er|re))\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
        ("left", rf"(?:{zh}|{story})\s*(?:写|为|是|:|：)\s*[\"“']?(.+)"),
        (
            "left",
            rf"(?:奇数页(?:的)?{zh}|odd[- ]page {story})\s*(?:写|为|是|内容为|:|：)\s*[\"“']?(.+)",
        ),
    )
    for slot, pattern in patterns:
        match = re.search(pattern, clause, re.I)
        if not match:
            continue
        value = match.group(1).strip().strip("\"'“”").strip(" 。.;；")
        if not value or re.match(r"距边界|距离|插入页码|页码", value):
            continue
        target[slot] = value
        return


def _bucket(data: dict, role: str | None) -> dict:
    if role in {None, "body"}:
        return data.setdefault("body", {})
    if role == "title":
        return data.setdefault("title", {})
    if role == "headings":
        shared: dict = {}
        headings = data.setdefault("headings", {})
        for level in ("1", "2", "3"):
            headings.setdefault(level, {}).update(shared)
        return headings.setdefault("1", {})
    if role in {"h1", "h2", "h3"}:
        level = {"h1": "1", "h2": "2", "h3": "3"}[role]
        return data.setdefault("headings", {}).setdefault(level, {})
    if role == "header":
        return data.setdefault("header", {})
    if role == "footer":
        return data.setdefault("footer", {})
    if role == "page_number":
        return data.setdefault("page_number", {})
    return data.setdefault("body", {})


def _role(clause: str) -> str | None:
    if re.search(r"页码|page\s*numbers?", clause, re.I):
        return "page_number"
    if re.search(r"偶数页(?:的)?页眉|even[- ]page headers?", clause, re.I):
        return "even_header"
    if re.search(r"奇数页(?:的)?页眉|odd[- ]page headers?", clause, re.I):
        return "header"
    if re.search(r"偶数页(?:的)?页脚|even[- ]page footers?", clause, re.I):
        return "even_footer"
    if re.search(r"奇数页(?:的)?页脚|odd[- ]page footers?", clause, re.I):
        return "footer"
    if re.search(r"页眉|\bheaders?\b", clause, re.I):
        return "header"
    if re.search(r"页脚|\bfooters?\b", clause, re.I):
        return "footer"
    if re.search(r"目录|table of contents|\btoc\b", clause, re.I):
        return "toc"
    if re.search(r"一级标题|标题\s*1|heading\s*1|heading level\s*1", clause, re.I):
        return "h1"
    if re.search(r"二级标题|标题\s*2|heading\s*2|heading level\s*2", clause, re.I):
        return "h2"
    if re.search(r"三级标题|标题\s*3|heading\s*3|heading level\s*3", clause, re.I):
        return "h3"
    if re.search(r"各级标题|所有标题|\bheadings\b", clause, re.I):
        return "headings"
    if re.search(r"文档标题|题目|document title", clause, re.I):
        return "title"
    if re.search(r"正文|主体|\bbody\b", clause, re.I):
        return "body"
    if re.search(r"标题|\bheading\b", clause, re.I):
        return "h1"
    return None


def _clause(clause: str, data: dict, previous: str) -> str:
    role = _role(clause) or previous
    if role == "toc":
        _toc_level_style(clause, data)
    if role == "header":
        _story_text(clause, data, "header")
    if role == "even_header":
        _even_story_text(clause, data, "header")
        target = data.setdefault("header", {}).setdefault("even", {})
        _typography(clause, target)
        return role
    if role == "footer" and not re.search(r"页码|page\s*numbers?", clause, re.I):
        _story_text(clause, data, "footer")
    if role == "even_footer" and not re.search(r"页码|page\s*numbers?", clause, re.I):
        _even_story_text(clause, data, "footer")
        target = data.setdefault("footer", {}).setdefault("even", {})
        _typography(clause, target)
        return role
    if role == "page_number":
        _page_number_clause(clause, data)
        target = (
            data.setdefault("footer", {})
            if _page_position(clause) != "header"
            else data.setdefault("header", {})
        )
        _typography(clause, target)
        return role
    if role == "headings":
        headings = data.setdefault("headings", {})
        for level in ("1", "2", "3"):
            _typography(clause, headings.setdefault(level, {}))
        return role
    target = _bucket(data, role if role != "toc" else "body")
    if role == "toc":
        # Level styles are stored on toc.levels. A toc clause with no level
        # still describes the body only when it has no toc keyword styling.
        if re.search(r"目录\s*[一二三123]\s*级|toc\s*level\s*[1-9]", clause, re.I):
            return role
        target = _bucket(data, "body")
    _typography(clause, target)
    return role


def _typography(clause: str, target: dict) -> None:
    for face, slot in _faces(clause):
        target[slot] = face
    _named_face(clause, target)
    size = _font_size(clause)
    if size is not None:
        target["size_pt"] = size
    color = _color(clause)
    if color is not None:
        target["color"] = color
    _emphasis(clause, target)
    spacing = _line_spacing(clause)
    if spacing is not None:
        target["line_spacing"] = spacing
    _paragraph_spacing(clause, target)
    _indents(clause, target)
    align = _align(clause)
    if align is not None:
        target["align"] = align


def _faces(clause: str) -> list[tuple[str, str]]:
    masked = clause
    found: list[tuple[str, str]] = []
    order = sorted(_FONTS, key=lambda item: len(item[0]), reverse=True)
    for surface, canon, slot in order:
        pattern = re.compile(re.escape(surface), re.I)
        if pattern.search(masked):
            found.append((canon, slot))
            masked = pattern.sub(" ", masked)
    return found


def _named_face(clause: str, target: dict) -> None:
    patterns = (
        (
            r"(?:东亚字体|中文字体|east asian(?: font)?|cjk font)\s*(?:为|是|用|使用|:|：)?\s*[\"“']?([^\"”'，。；,\n]+)",
            "ea",
        ),
        (
            r"(?:西文字体|英文字体|latin(?: font)?|western font)\s*(?:为|是|用|使用|:|：)?\s*[\"“']?([^\"”'，。；,\n]+)",
            "latin",
        ),
    )
    for pattern, slot in patterns:
        match = re.search(pattern, clause, re.I)
        if not match:
            continue
        name = match.group(1).strip().strip("\"'“”")
        if not name or _faces(name):
            continue
        target[slot] = name


def _font_size(clause: str) -> float | None:
    scrub = re.sub(
        r"(?:段前|段后|行距|固定值|固定行距|精确行距|最小值|至少|"
        r"首行缩进|悬挂缩进|左缩进|右缩进|"
        r"spacing before|space before|spacing after|space after|"
        r"line spacing|exactly|exact|at least|"
        r"first[- ]line indent|hanging indent|left indent|right indent)"
        r"\s*[0-9]+(?:\.[0-9]+)?\s*(?:磅|pt|points?|厘米|毫米|cm|mm|字符|字|lines?)?",
        " ",
        clause,
        flags=re.I,
    )
    scrub = re.sub(
        r"[0-9]+(?:\.[0-9]+)?\s*(?:磅|pt|points?|厘米|毫米|cm|mm)\s*(?:before|after|前|后)",
        " ",
        scrub,
        flags=re.I,
    )
    for name in sorted(CHINESE_SIZES_PT, key=len, reverse=True):
        if name in scrub:
            return CHINESE_SIZES_PT[name]
    match = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*(?:磅|pt|points?)\b", scrub, re.I)
    if match:
        return float(match.group(1))
    return None


def _color(clause: str) -> str | None:
    match = re.search(
        r"(?:字体颜色|颜色|color)\s*(?:为|是|:|：)?\s*(#[0-9A-Fa-f]{6}|[0-9A-Fa-f]{6}|"
        + "|".join(sorted(_COLORS, key=len, reverse=True))
        + r")",
        clause,
        re.I,
    )
    if not match:
        return None
    raw = match.group(1)
    if raw.startswith("#"):
        return raw[1:].upper()
    if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
        return raw.upper()
    return _COLORS.get(raw, _COLORS.get(raw.lower()))


def _highlight_color(clause: str) -> str:
    mapping = (
        ("yellow", r"黄|yellow"),
        ("green", r"绿|green"),
        ("cyan", r"青|cyan"),
        ("magenta", r"品红|洋红|magenta"),
        ("blue", r"蓝|blue"),
        ("red", r"红|red"),
        ("darkGray", r"深灰|dark gray|dark grey"),
        ("lightGray", r"浅灰|light gray|light grey"),
    )
    for name, pattern in mapping:
        if re.search(pattern, clause, re.I):
            return name
    return "yellow"


def _emphasis(clause: str, target: dict) -> None:
    if re.search(r"不加粗|不要加粗|不要粗体|not bold|no bold", clause, re.I):
        target["bold"] = False
    elif re.search(r"加粗|粗体|\bbold\b", clause, re.I):
        target["bold"] = True
    if re.search(r"不斜体|不要斜体|not italic|no italic", clause, re.I):
        target["italic"] = False
    elif re.search(r"斜体|\bitalic(?:ize|ise)?\b", clause, re.I):
        target["italic"] = True
    if re.search(r"无下划线|不要下划线|no underline", clause, re.I):
        target["underline"] = "none"
    elif re.search(r"双下划线|double underline", clause, re.I):
        target["underline"] = "double"
    elif re.search(r"点状下划线|点下划线|dotted underline", clause, re.I):
        target["underline"] = "dotted"
    elif re.search(r"波浪下划线|波浪线|wave underline", clause, re.I):
        target["underline"] = "wave"
    elif re.search(r"下划线|\bunderline\b", clause, re.I):
        target["underline"] = "single"
    if re.search(r"取消高亮|不要高亮|无高亮|no highlight|remove highlight", clause, re.I):
        target["highlight"] = "none"
    elif re.search(r"高亮|突出显示|\bhighlight", clause, re.I):
        target["highlight"] = _highlight_color(clause)
    if re.search(r"无删除线|不要删除线|取消删除线|no strikethrough", clause, re.I):
        target["strike"] = False
    elif re.search(r"删除线|strike(?:through)?", clause, re.I):
        target["strike"] = True
    if re.search(r"不上标|取消上标|no superscript", clause, re.I):
        target["superscript"] = False
    elif re.search(r"上标|\bsuperscript\b", clause, re.I):
        target["superscript"] = True
        target["subscript"] = False
    if re.search(r"不下标|取消下标|no subscript", clause, re.I):
        target["subscript"] = False
    elif re.search(r"下标|\bsubscript\b", clause, re.I):
        target["subscript"] = True
        target["superscript"] = False


def _line_spacing(clause: str) -> dict | None:
    if re.search(r"单倍行距|single(?: line)? spacing", clause, re.I):
        return {"rule": "multiple", "value": 1.0}
    if re.search(r"双倍行距|2\s*倍行距|double(?: line)? spacing", clause, re.I):
        return {"rule": "multiple", "value": 2.0}
    match = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*倍行距", clause)
    if match:
        return {"rule": "multiple", "value": float(match.group(1))}
    match = re.search(r"行距\s*([0-9]+(?:\.[0-9]+)?)\s*倍", clause)
    if match:
        return {"rule": "multiple", "value": float(match.group(1))}
    match = re.search(
        r"(?:固定值|固定行距|精确行距|exactly|exact)\s*([0-9]+(?:\.[0-9]+)?)\s*(?:磅|pt|points?)",
        clause,
        re.I,
    )
    if match:
        return {"rule": "exact", "value": float(match.group(1))}
    match = re.search(r"行距\s*([0-9]+(?:\.[0-9]+)?)\s*(?:磅|pt|points?)", clause, re.I)
    if match:
        return {"rule": "exact", "value": float(match.group(1))}
    match = re.search(
        r"(?:最小值|至少|at least)\s*([0-9]+(?:\.[0-9]+)?)\s*(?:磅|pt|points?)",
        clause,
        re.I,
    )
    if match:
        return {"rule": "at_least", "value": float(match.group(1))}
    match = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*line spacing", clause, re.I)
    if match:
        return {"rule": "multiple", "value": float(match.group(1))}
    match = re.search(r"line spacing\s*(?:of\s*)?([0-9]+(?:\.[0-9]+)?)", clause, re.I)
    if match:
        return {"rule": "multiple", "value": float(match.group(1))}
    return None


def _paragraph_spacing(clause: str, target: dict) -> None:
    _space_side(clause, target, "before", r"段前")
    _space_side(clause, target, "after", r"段后")
    match = re.search(
        r"([0-9]+(?:\.[0-9]+)?)\s*(pt|points?)\s*before\s+and\s+([0-9]+(?:\.[0-9]+)?)\s*(pt|points?)\s*after",
        clause,
        re.I,
    )
    if match:
        target["space_before_pt"] = float(match.group(1))
        target["space_after_pt"] = float(match.group(3))
        return
    for side, pattern in (
        ("before", r"(?:spacing|space) before\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|points?|lines?)"),
        ("after", r"(?:spacing|space) after\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|points?|lines?)"),
        ("before", r"([0-9]+(?:\.[0-9]+)?)\s*(pt|points?|lines?)\s*before"),
        ("after", r"([0-9]+(?:\.[0-9]+)?)\s*(pt|points?|lines?)\s*after"),
    ):
        found = re.search(pattern, clause, re.I)
        if not found:
            continue
        amount = float(found.group(1))
        unit = found.group(2).lower()
        if unit.startswith("line"):
            target[f"space_{side}_lines"] = amount
        else:
            target[f"space_{side}_pt"] = amount


def _space_side(clause: str, target: dict, side: str, label: str) -> None:
    match = re.search(label + r"\s*([0-9]+(?:\.[0-9]+)?)\s*(磅|pt|points?|行)", clause, re.I)
    if not match:
        return
    amount = float(match.group(1))
    unit = match.group(2)
    if unit == "行":
        target[f"space_{side}_lines"] = amount
    else:
        target[f"space_{side}_pt"] = amount


def _indents(clause: str, target: dict) -> None:
    _one_indent(clause, target, r"首行缩进", r"first[- ]line indent(?: of)?", "first_line_indent")
    _one_indent(clause, target, r"悬挂缩进", r"hanging indent(?: of)?", "hanging_indent")
    _one_indent(clause, target, r"左缩进", r"left indent(?: of)?", "left_indent", chars=False)
    _one_indent(clause, target, r"右缩进", r"right indent(?: of)?", "right_indent", chars=False)


def _one_indent(
    clause: str, target: dict, zh: str, en: str, key: str, *, chars: bool = True
) -> None:
    match = re.search(
        zh + r"\s*([0-9]+(?:\.[0-9]+)?)\s*(字符|字|厘米|毫米|cm|mm|磅|pt|points?)", clause, re.I
    )
    if not match:
        match = re.search(
            en + r"\s*([0-9]+(?:\.[0-9]+)?)\s*(characters?|chars?|cm|mm|pt|points?)",
            clause,
            re.I,
        )
    if not match:
        return
    amount = float(match.group(1))
    unit = match.group(2).lower()
    if chars and unit in {"字符", "字", "character", "characters", "char", "chars"}:
        target[f"{key}_chars"] = amount
        return
    if key in {"left_indent", "right_indent"}:
        target[f"{key}_pt"] = _to_pt(amount, unit)
        return
    target[f"{key}_pt"] = _to_pt(amount, unit)


def _align(clause: str) -> str | None:
    if re.search(r"两端对齐|完全对齐|\bjustif(?:y|ied)\b", clause, re.I):
        return "justify"
    if re.search(r"分散对齐|\bdistribute\b", clause, re.I):
        return "distribute"
    if re.search(r"居中对齐|居中|\bcent(?:er|re)(?:ed)?\b", clause, re.I):
        return "center"
    if re.search(r"左对齐|align left|left[- ]aligned", clause, re.I):
        return "left"
    if re.search(r"右对齐|align right|right[- ]aligned", clause, re.I):
        return "right"
    return None


def _margins(text: str, data: dict) -> None:
    page = data.setdefault("page", {})
    margins = page.setdefault("margins_mm", {})
    pair = re.search(
        r"页边距\s*上下\s*"
        + _NUM
        + r"\s*"
        + _LENGTH
        + r"\s*[、,，和及]?\s*左右\s*"
        + _NUM
        + r"\s*"
        + _LENGTH,
        text,
        re.I,
    )
    if pair:
        vertical = _to_mm(float(pair.group(1)), pair.group(2))
        horizontal = _to_mm(float(pair.group(3)), pair.group(4))
        margins.update(top=vertical, bottom=vertical, left=horizontal, right=horizontal)
    english = re.search(
        r"margins?\s*(?:are|of|:)?\s*"
        + _NUM
        + r"\s*"
        + _LENGTH
        + r"\s*top and bottom(?:\s*and)?\s*"
        + _NUM
        + r"\s*"
        + _LENGTH
        + r"\s*left and right",
        text,
        re.I,
    )
    if english:
        vertical = _to_mm(float(english.group(1)), english.group(2))
        horizontal = _to_mm(float(english.group(3)), english.group(4))
        margins.update(top=vertical, bottom=vertical, left=horizontal, right=horizontal)
    for side, label in (
        ("top", r"(?:上边距|页边距上|上页边距|top margin)"),
        ("bottom", r"(?:下边距|页边距下|下页边距|bottom margin)"),
        ("left", r"(?:左边距|页边距左|左页边距|left margin)"),
        ("right", r"(?:右边距|页边距右|右页边距|right margin)"),
    ):
        match = re.search(label + r"\s*(?:为|是|:|：)?\s*" + _NUM + r"\s*" + _LENGTH, text, re.I)
        if match:
            margins[side] = _to_mm(float(match.group(1)), match.group(2))
    uniform = re.search(
        r"(?:页边距|margins?)\s*(?:为|是|are|of|:|：)\s*"
        + _NUM
        + r"\s*"
        + _LENGTH
        + r"(?!\s*(?:top|上))",
        text,
        re.I,
    )
    if uniform and not margins:
        value = _to_mm(float(uniform.group(1)), uniform.group(2))
        margins.update(top=value, bottom=value, left=value, right=value)
    if not margins:
        page.pop("margins_mm", None)
    if not page:
        data.pop("page", None)


def _distances(text: str, data: dict) -> None:
    page = data.setdefault("page", {})
    header = re.search(
        r"(?:页眉距边界|页眉距离|header distance)\s*(?:为|是|:|：)?\s*" + _NUM + r"\s*" + _LENGTH,
        text,
        re.I,
    )
    footer = re.search(
        r"(?:页脚距边界|页脚距离|footer distance)\s*(?:为|是|:|：)?\s*" + _NUM + r"\s*" + _LENGTH,
        text,
        re.I,
    )
    if header:
        page["header_distance_mm"] = _to_mm(float(header.group(1)), header.group(2))
    if footer:
        page["footer_distance_mm"] = _to_mm(float(footer.group(1)), footer.group(2))
    if not page:
        data.pop("page", None)


def _paper(text: str, data: dict) -> None:
    page = data.setdefault("page", {})
    match = re.search(
        r"(?<![A-Za-z0-9])(A3|A4|A5|B5|Letter|Legal|Tabloid)(?![A-Za-z0-9])", text, re.I
    )
    if match:
        page["paper"] = (
            match.group(1).upper()
            if match.group(1).upper() in {"A3", "A4", "A5", "B5"}
            else match.group(1).capitalize()
        )
    if re.search(r"横向|landscape", text, re.I):
        page["orientation"] = "landscape"
    elif re.search(r"纵向|portrait", text, re.I):
        page["orientation"] = "portrait"
    custom = re.search(
        r"(?:纸张|页面|page size)\s*"
        + _NUM
        + r"\s*"
        + _LENGTH
        + r"\s*[×xX]\s*"
        + _NUM
        + r"\s*"
        + _LENGTH,
        text,
        re.I,
    )
    if custom:
        page["width_mm"] = _to_mm(float(custom.group(1)), custom.group(2))
        page["height_mm"] = _to_mm(float(custom.group(3)), custom.group(4))
    if not page:
        data.pop("page", None)


def _toc(text: str, data: dict) -> None:
    toc = data.setdefault("toc", {})
    if re.search(
        r"不要目录|不设目录|不含目录|无需目录|omit the (?:table of contents|toc)|without a (?:table of contents|toc)|no table of contents",
        text,
        re.I,
    ):
        toc["include"] = False
    depth = re.search(r"目录到\s*([一二三四五六七八九1-9])\s*级", text)
    if not depth:
        depth = re.search(r"目录显示到\s*([一二三四五六七八九1-9])", text)
    if not depth:
        depth = re.search(
            r"(?:table of contents|toc)\s*(?:to|depth|levels?)\s*(?:level\s*)?([1-9])",
            text,
            re.I,
        )
    if depth:
        toc["include"] = True
        toc["depth"] = _cn_level(depth.group(1))
    elif re.search(
        r"需要目录|包含目录|插入目录|include a table of contents|add a (?:table of contents|toc)",
        text,
        re.I,
    ):
        toc["include"] = True
    if not toc:
        data.pop("toc", None)


def _toc_level_style(clause: str, data: dict) -> None:
    match = re.search(r"目录\s*([一二三123])\s*级", clause)
    if not match:
        match = re.search(r"toc\s*level\s*([1-9])", clause, re.I)
    if not match:
        return
    level = str(_cn_level(match.group(1)))
    style: dict = {}
    _typography(clause, style)
    style.pop("align", None)
    if not style:
        return
    data.setdefault("toc", {}).setdefault("levels", {})[level] = style
    data["toc"]["include"] = True


def _page_position(clause: str) -> str:
    if re.search(r"页眉|header|顶端|顶部", clause, re.I):
        return "header"
    if re.search(r"页脚|footer|底端|底部", clause, re.I):
        return "footer"
    return "footer"


def _page_number(text: str, data: dict) -> None:
    if not re.search(r"页码|page\s*numbers?", text, re.I):
        return
    number = data.setdefault("page_number", {})
    if re.search(r"无页码|不要页码|不插页码|without page numbers|no page numbers", text, re.I):
        number["present"] = False
        return
    number["present"] = True
    clauses = _clauses(text)
    for index, clause in enumerate(clauses):
        if not re.search(r"页码|page\s*numbers?", clause, re.I):
            continue
        window = clause
        if index + 1 < len(clauses):
            window = f"{clause} {clauses[index + 1]}"
        _page_number_clause(window, data)


def _page_number_clause(clause: str, data: dict) -> None:
    number = data.setdefault("page_number", {})
    if re.search(r"无页码|不要页码|不插页码|without page numbers|no page numbers", clause, re.I):
        number["present"] = False
        return
    number.setdefault("present", True)
    if re.search(r"页眉|header|顶端|顶部", clause, re.I):
        number["position"] = "header"
    if re.search(r"页脚|footer|底端|底部", clause, re.I):
        number["position"] = "footer"
    align = None
    if re.search(r"居中|\bcent(?:er|re)(?:ed)?\b", clause, re.I):
        align = "center"
    elif re.search(r"居左|靠左|左对齐|\bleft\b", clause, re.I):
        align = "left"
    elif re.search(r"居右|靠右|右对齐|\bright\b", clause, re.I):
        align = "right"
    if align:
        number["align"] = align
    fmt = _page_fmt(clause)
    if fmt:
        number["format"] = fmt
    if re.search(r"破折号|两侧加破折号|dash", clause, re.I):
        number["style"] = "dash"
    if re.search(r"总页数|共\s*页|page of|第\s*页\s*共", clause, re.I):
        number["style"] = "page_of"
    start = re.search(
        r"(?:起始页码|页码从|页码起始|start(?:ing)? (?:at|from)(?: page)?)\s*([0-9]+)", clause, re.I
    )
    if start:
        number["start"] = int(start.group(1))


def _page_fmt(clause: str) -> str | None:
    if re.search(r"大写罗马|upper[- ]?roman", clause, re.I):
        return "upperRoman"
    if re.search(r"小写罗马|lower[- ]?roman", clause, re.I):
        return "lowerRoman"
    if re.search(r"罗马", clause):
        return "upperRoman"
    if re.search(r"大写字母|upper[- ]?letter", clause, re.I):
        return "upperLetter"
    if re.search(r"小写字母|lower[- ]?letter", clause, re.I):
        return "lowerLetter"
    if re.search(r"带圈|circled", clause, re.I):
        return "decimalEnclosedCircle"
    if re.search(r"中文页码|汉字页码|chinese counting", clause, re.I):
        return "chineseCounting"
    if re.search(r"阿拉伯", clause) and re.search(r"页码", clause):
        return "decimal"
    if re.search(r"\barabic\b|\bdecimal\b", clause, re.I) and re.search(
        r"page\s*numbers?", clause, re.I
    ):
        return "decimal"
    return None


def _numbering(text: str, data: dict) -> None:
    scheme = None
    if re.search(r"标题不编号|不要标题编号|no heading numbers", text, re.I):
        scheme = "none"
    if re.search(r"中文编号|汉字编号|编号用汉字|chinese numbering", text, re.I):
        scheme = "chinese"
    if re.search(r"大纲编号|outline numbering", text, re.I):
        scheme = "outline"
    if re.search(r"法律编号|legal heading numbers", text, re.I):
        scheme = "legal"
    if re.search(
        r"多级编号|层级编号|decimal numbering|multilevel numbering|heading numbering decimal",
        text,
        re.I,
    ):
        scheme = "decimal"
    if scheme is not None:
        data["heading_numbering"] = scheme


def _captions(text: str, data: dict) -> None:
    for clause in _clauses(text):
        table = bool(re.search(r"表题|表格编号|表编号|table captions?", clause, re.I))
        figure = bool(re.search(r"图题|图编号|figure captions?", clause, re.I))
        if not table and not figure:
            continue
        numbering = "arabic"
        if re.search(r"中文数字|汉字|chinese numerals", clause, re.I):
            numbering = "chinese"
        elif re.search(r"阿拉伯|arabic", clause, re.I):
            numbering = "arabic"
        captions = data.setdefault("captions", {})
        if table:
            captions.setdefault("table", {})["numbering"] = numbering
        if figure:
            captions.setdefault("figure", {})["numbering"] = numbering
        style: dict = {}
        _typography(clause, style)
        for key in ("align", "line_spacing", "bold", "italic", "underline"):
            style.pop(key, None)
        if "size_pt" in style or "latin" in style or "ea" in style or "color" in style:
            font = captions.setdefault("font", {})
            for key in ("latin", "ea", "size_pt", "color"):
                if key in style:
                    font[key] = style[key]


def _notes(text: str, data: dict) -> None:
    _one_note(text, data, "footnote", "footnotes", r"脚注", r"footnotes?")
    _one_note(text, data, "endnote", "endnotes", r"尾注", r"endnotes?")


def _one_note(text: str, data: dict, flag: str, key: str, zh: str, en: str) -> None:
    required = bool(
        re.search(
            rf"(?:需要|增加|添加|插入|含有|包含|使用|有){zh}|(?:和|、|及)\s*{zh}|include (?:an? )?{en}|add (?:an? )?{en}|with {en}|use {en}",
            text,
            re.I,
        )
    )
    match = re.search(rf"{zh}\s*[：:]\s*([^\n。；]+)", text)
    if not match:
        match = re.search(rf"{en}\s*[：:]\s*([^\n.;]+)", text, re.I)
    if match:
        note_id = "fn1" if key == "footnotes" else "en1"
        data.setdefault(key, []).append({"id": note_id, "text": match.group(1).strip()})
        required = True
    if required:
        data[f"{flag}_required"] = True


def _sentence_window(text: str, match: re.Match[str]) -> str:
    starts = [
        pos for token in ("。", "；", "\n") if (pos := text.rfind(token, 0, match.start())) != -1
    ]
    starts.extend(item.start() for item in re.finditer(r"\.(?!\d)", text[: match.start()]))
    start = max(starts) + 1 if starts else 0
    end = len(text)
    for token in ("。", "；", "\n"):
        pos = text.find(token, match.end())
        if pos != -1:
            end = min(end, pos)
    trailing = re.search(r"\.(?!\d)", text[match.end() :])
    if trailing:
        end = min(end, match.end() + trailing.start())
    return text[start:end]


def _cross_references(text: str, data: dict) -> None:
    match = re.search(r"交叉引用|cross[- ]references?", text, re.I)
    if not match:
        return
    window = _sentence_window(text, match)
    mapping = (
        ("heading", r"标题|headings?"),
        ("figure", r"(?<!首)图|figures?"),
        ("table", r"表|tables?"),
        ("footnote", r"脚注|footnotes?"),
        ("endnote", r"尾注|endnotes?"),
    )
    found = [kind for kind, pattern in mapping if re.search(pattern, window, re.I)]
    data["cross_reference_kinds"] = found or ["heading"]


def _page_layout(text: str, data: dict, notes: list[str]) -> None:
    page = data.setdefault("page", {})
    _watermark(text, page, notes)
    _columns(text, page)
    _line_numbers(text, page)
    _gutter(text, page, notes)
    _text_direction(text, page)
    if re.search(
        r"奇偶页不同|奇偶页眉不同|奇偶页脚不同|different odd and even|odd and even pages differ",
        text,
        re.I,
    ):
        data.setdefault("header", {})["different_odd_and_even"] = True
        data.setdefault("footer", {})["different_odd_and_even"] = True
    if not page:
        data.pop("page", None)


def _watermark_image_path(text: str) -> str | None:
    match = re.search(
        r"([^\s\"'“”]+\.(?:png|jpe?g|gif|bmp|tif{1,2}|webp))",
        text,
        re.I,
    )
    if match:
        return match.group(1).strip(" 。.;；,，")
    return None


def _watermark(text: str, page: dict, notes: list[str]) -> None:
    if re.search(r"图片水印|picture watermark|image watermark", text, re.I):
        path = _watermark_image_path(text)
        page["watermark"] = {"present": True, "kind": "picture"}
        if path:
            page["watermark"]["path"] = path
        else:
            notes.append("page.watermark: picture watermark image path is required")
        return
    if re.search(r"不要水印|无水印|去掉水印|remove (?:the )?watermark|no watermark", text, re.I):
        page["watermark"] = {"present": False}
        return
    patterns = (
        r"(?:添加水印|页面水印|水印(?:文字|内容)?)\s*(?:为|是|写|内容为|:|：)\s*[\"“']?([^\"”'\n。；]+)",
        r"(?:insert|add)\s+a\s+watermark(?:\s+(?:that\s+)?(?:says|reading|with(?:\s+text)?))?\s*[:：]?\s*[\"“']?([^\"”'\n.;]+)",
        r"watermark(?:\s+text)?\s*(?:is|:|：)\s*[\"“']?([^\"”'\n.;]+)",
    )
    for pattern in patterns:
        match = re.search(pattern, text, re.I)
        if not match:
            continue
        value = match.group(1).strip().strip("\"'“”").strip(" 。.;；")
        if value and not re.fullmatch(r"水印|watermark", value, re.I):
            page["watermark"] = {"present": True, "text": value}
            return
    if re.search(
        r"添加水印|页面水印|插入水印|insert a watermark|add a watermark|\bwatermark\b", text, re.I
    ):
        notes.append("page.watermark: watermark text is required")


def _columns(text: str, page: dict) -> None:
    if re.search(r"不要分栏|取消分栏|单栏|one[- ]column|single[- ]column", text, re.I):
        page["columns"] = 1
        return
    count = None
    match = re.search(r"分成\s*([一二三四五六七八九两2-9])\s*栏", text)
    if not match:
        match = re.search(r"([一二三四五六七八九两2-9])\s*栏(?:排版|布局)?", text)
    if not match:
        match = re.search(r"([2-9])[- ]columns?", text, re.I)
    if match:
        token = match.group(1)
        count = 2 if token == "两" else _cn_level(token) if token in _CN_DIGIT else int(token)
    elif re.search(
        r"页面分栏|双栏排版|双栏|newspaper columns|two-column layout|two columns",
        text,
        re.I,
    ):
        count = 2
    if count is None:
        return
    space = re.search(
        r"(?:栏间距|栏距|column (?:spacing|gap|space))\s*(?:为|是|:|：)?\s*"
        + _NUM
        + r"\s*"
        + _LENGTH,
        text,
        re.I,
    )
    if space:
        page["columns"] = {
            "count": count,
            "space_mm": _to_mm(float(space.group(1)), space.group(2)),
        }
    else:
        page["columns"] = count


def _line_numbers(text: str, page: dict) -> None:
    if re.search(r"不要行号|无行号|去掉行号|no line numbers|without line numbers", text, re.I):
        page["line_numbers"] = False
        return
    if not re.search(r"添加行号|显示行号|插入行号|line numbering|line numbers", text, re.I):
        return
    spec: dict = {"present": True}
    count = re.search(r"(?:每\s*([0-9]+)\s*行|count by\s*([0-9]+))", text, re.I)
    if count:
        spec["count_by"] = int(count.group(1) or count.group(2))
    if re.search(r"连续编号|连续行号|continuous", text, re.I):
        spec["restart"] = "continuous"
    elif re.search(r"每节重新|restart each section", text, re.I):
        spec["restart"] = "newSection"
    elif re.search(r"每页重新|restart each page", text, re.I):
        spec["restart"] = "newPage"
    start = re.search(r"(?:起始行号|line numbers? start(?:ing)?(?: at)?)\s*([0-9]+)", text, re.I)
    if start:
        spec["start"] = int(start.group(1))
    page["line_numbers"] = spec if len(spec) > 1 else True


def _gutter(text: str, page: dict, notes: list[str]) -> None:
    match = re.search(
        r"(?:装订线(?:宽度|宽)?|gutter(?: margin)?)\s*(?:为|是|:|：)?\s*" + _NUM + r"\s*" + _LENGTH,
        text,
        re.I,
    )
    if match:
        page["gutter_mm"] = _to_mm(float(match.group(1)), match.group(2))
    elif re.search(r"装订线|gutter margin|\bgutter\b", text, re.I):
        notes.append("page.gutter: gutter width is required")
        return
    if re.search(r"装订线(?:在|位于)?右|right gutter|gutter on the right", text, re.I):
        page["gutter_side"] = "right"
    elif re.search(r"装订线(?:在|位于)?左|left gutter|gutter on the left", text, re.I):
        page["gutter_side"] = "left"


def _text_direction(text: str, page: dict) -> None:
    if re.search(r"竖排文字|文字竖排|竖排|vertical text(?: direction)?", text, re.I):
        page["text_direction"] = "vertical"
    elif re.search(r"横排文字|文字横排|horizontal text(?: direction)?", text, re.I):
        page["text_direction"] = "horizontal"
    if re.search(r"从右向左竖排|竖排从右|top to bottom right to left|\btbRl\b", text, re.I):
        page["text_direction"] = "tbRl"
    if re.search(r"从左向右竖排|\bbtLr\b", text, re.I):
        page["text_direction"] = "btLr"


def _cn_level(token: str) -> int:
    if token in _CN_DIGIT:
        return _CN_DIGIT[token]
    return int(token)


def _to_mm(value: float, unit: str) -> float:
    key = unit.lower()
    if key in {"mm", "毫米"}:
        return value
    if key in {"cm", "厘米"}:
        return value * 10
    if key in {"in", "inch", "inches", "英寸"}:
        return value * 25.4
    if key in {"pt", "point", "points", "磅"}:
        return value * 25.4 / 72
    return value


def _to_pt(value: float, unit: str) -> float:
    key = unit.lower()
    if key in {"pt", "point", "points", "磅"}:
        return value
    if key in {"cm", "厘米"}:
        return value * 72 / 2.54
    if key in {"mm", "毫米"}:
        return value * 72 / 25.4
    if key in {"in", "inch", "inches", "英寸"}:
        return value * 72
    return value
