import json
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from office_skill.cli import main
from office_skill.deliver import write_delivery_note
from office_skill.docx_format import assess_docx_format
from office_skill.docx_prompt import CHINESE_SIZES_PT, extract_format
from office_skill.profiles import load_profile
from office_skill.render import render_plan
from scripts.qa.checks import check_docx, check_ooxml
from scripts.qa.docx_format_check import check_docx_format
from scripts.qa.gate import run_gate

ZH_PROMPT = (
    "正文使用宋体小四，西文和数字使用 Times New Roman，字体颜色为黑色，字形加粗并使用斜体和单下划线，"
    "1.5倍行距，段前6磅，段后6磅，首行缩进2字符，两端对齐。"
    "页边距上下2.54厘米、左右3.17厘米。纸张A4横向。页眉左侧写事项名称，页眉距边界1.5厘米。"
    "页脚居中插入页码，页码格式为大写罗马数字，页码两侧加破折号。"
    "目录到三级，目录一级使用黑体小四。"
    "需要脚注：见附录。需要尾注：补充说明。"
    "对标题、图、表和脚注插入交叉引用。"
    "标题使用多级编号。表题使用阿拉伯数字编号。一级标题使用黑体三号居中。"
)

EN_PROMPT = (
    "Body text in SimSun 12 pt, Latin face Times New Roman, color black, bold, italic, and underline, "
    "1.5 line spacing, 6 pt before and 6 pt after, first line indent 2 characters, justified. "
    "Margins 2.54 cm top and bottom and 3.17 cm left and right. A4 landscape. "
    "Header left: Matter name. Header distance 1.5 cm. "
    "Footer page numbers centered, upper roman, with a dash. "
    "Table of contents to level 3. TOC level 1 in SimHei 12 pt. "
    "Include a footnote: Noted. Include an endnote: Ended. "
    "Cross-references to headings, figures, tables, and footnotes. "
    "Heading numbering decimal. Table captions numbered with arabic digits. "
    "Heading 1 in SimHei 16 pt, centered."
)


def _blocks():
    return [
        {"type": "heading", "level": 1, "text": "Section 1"},
        {"type": "heading", "level": 2, "text": "Section 2"},
        {"type": "paragraph", "text": "Section body"},
        {"type": "table", "caption": "Rows", "columns": ["A"], "rows": [["1"]]},
        {"type": "figure", "caption": "Plot"},
    ]


def _plan(**extra):
    plan = {
        "file_type": "docx",
        "domain": "legal",
        "language": "en",
        "title": "Title",
        "blocks": _blocks(),
    }
    plan.update(extra)
    return plan


def test_chinese_size_names_map_to_points():
    assert CHINESE_SIZES_PT["三号"] == 16
    assert CHINESE_SIZES_PT["小四"] == 12
    assert CHINESE_SIZES_PT["五号"] == 10.5
    data, notes = extract_format("正文小四")
    assert notes == []
    assert data["body"]["size_pt"] == 12


def test_chinese_and_english_prompts_extract_the_same_requirements():
    zh, zh_notes = extract_format(ZH_PROMPT)
    en, en_notes = extract_format(EN_PROMPT)
    assert zh_notes == []
    assert en_notes == []
    assert zh["body"]["ea"] == "宋体"
    assert en["body"]["ea"] == "SimSun"
    assert zh["body"]["latin"] == en["body"]["latin"] == "Times New Roman"
    assert zh["body"]["size_pt"] == en["body"]["size_pt"] == 12
    assert zh["body"]["line_spacing"] == {"rule": "multiple", "value": 1.5}
    assert zh["body"]["first_line_indent_chars"] == 2
    assert zh["body"]["align"] == "justify"
    assert zh["page"]["orientation"] == "landscape"
    assert zh["page"]["margins_mm"]["top"] == 25.4
    assert zh["page"]["margins_mm"]["left"] == 31.7
    assert zh["toc"]["depth"] == en["toc"]["depth"] == 3
    assert zh["page_number"]["format"] == en["page_number"]["format"] == "upperRoman"
    assert zh["page_number"]["style"] == "dash"
    assert zh["heading_numbering"] == "decimal"
    assert set(zh["cross_reference_kinds"]) == {"heading", "figure", "table", "footnote"}
    assert zh["footnotes"][0]["text"] == "见附录"
    assert en["footnotes"][0]["text"] == "Noted"
    assert zh["headings"]["1"]["size_pt"] == 16
    assert zh["header"]["left"] == "事项名称"


def test_chinese_prompt_is_applied_and_passes_the_format_gate(tmp_path: Path):
    plan = _plan(language="zh", prompt=ZH_PROMPT)
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    assert check_ooxml(target) is None
    assert check_docx(target, profile, plan) == []
    assert check_docx_format(target, plan, profile) == []
    styles = Document(str(target)).styles["Normal"].element.xml
    assert "宋体" in styles
    assert "Times New Roman" in styles


def test_english_prompt_is_applied_and_passes_the_format_gate(tmp_path: Path):
    plan = _plan(prompt=EN_PROMPT)
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    assert check_docx_format(target, plan, profile) == []


def test_explicit_format_overrides_profile_and_leaves_unstated_margins(tmp_path: Path):
    plan = _plan(format={"body": {"ea": "黑体", "size_pt": 14}})
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    assert check_docx_format(target, plan, profile) == []
    document = Document(str(target))
    assert document.styles["Normal"].font.size.pt == 14
    assert "黑体" in document.styles["Normal"].element.xml
    assert (
        abs(document.sections[0].top_margin.mm - profile["page"]["docx"]["margins_mm"]["top"]) < 0.8
    )
    assert "Liberation Serif" in document.styles["Normal"].element.xml


def test_prompt_wins_when_the_plan_format_disagrees(tmp_path: Path):
    plan = _plan(
        language="zh",
        prompt="正文使用小四。",
        format={"body": {"size_pt": 16}},
        blocks=[{"type": "paragraph", "text": "Section body"}],
    )
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    issues = check_docx_format(target, plan, profile)
    assert any("prompt requires 12" in item and "16" in item for item in issues)
    assert Document(str(target)).styles["Normal"].font.size.pt == 12
    note = write_delivery_note(plan, profile, target).read_text(encoding="utf-8")
    assert "prompt requires 12" in note


def test_unknown_and_unsupported_requirements_are_named(tmp_path: Path):
    plan = _plan(
        language="zh",
        prompt="添加水印。",
        format={"body": {"glow": True}},
        blocks=[{"type": "paragraph", "text": "Section body"}],
    )
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    issues = check_docx_format(target, plan, profile)
    assert any("glow" in item for item in issues)
    assert any("watermark" in item and "text is required" in item for item in issues)
    note = write_delivery_note(plan, profile, target).read_text(encoding="utf-8")
    assert "glow" in note
    assert "watermark" in note
    gate = run_gate(target, plan_path=_write(tmp_path, plan), skip_render=True)
    assert gate["passed"] is False
    names = {item["name"] for item in gate["checks"]}
    assert "docx_format" in names


def test_full_format_object_matches_the_package(tmp_path: Path):
    plan = _plan(
        format={
            "page": {
                "paper": "Letter",
                "orientation": "landscape",
                "margins_mm": {"top": 20, "bottom": 18, "left": 25, "right": 22},
                "header_distance_mm": 12,
                "footer_distance_mm": 10,
            },
            "body": {
                "latin": "Calibri",
                "ea": "微软雅黑",
                "size_pt": 14,
                "color": "112233",
                "bold": True,
                "italic": True,
                "underline": "double",
                "align": "justify",
                "line_spacing": {"rule": "exact", "value": 22},
                "space_before_pt": 3,
                "space_after_pt": 4,
                "first_line_indent_chars": 2,
            },
            "headings": {
                "1": {
                    "ea": "黑体",
                    "size_pt": 18,
                    "align": "center",
                    "bold": False,
                    "italic": True,
                },
                "2": {"size_pt": 15, "underline": "dotted"},
            },
            "heading_numbering": "outline",
            "title": {"size_pt": 20, "color": "000000", "italic": True},
            "header": {"left": "Matter", "right": "Open", "size_pt": 9, "color": "444444"},
            "footer": {"center": "Draft", "size_pt": 10},
            "page_number": {
                "present": True,
                "position": "header",
                "align": "right",
                "format": "lowerRoman",
                "start": 3,
                "style": "page_of",
            },
            "toc": {
                "include": True,
                "depth": 1,
                "title": "Outline",
                "levels": {"1": {"size_pt": 11, "ea": "黑体"}},
            },
            "footnotes": [{"id": "n1", "text": "Note text", "block": 3}],
            "endnotes": [{"id": "e1", "text": "End text"}],
            "notes": {"size_pt": 9, "ea": "宋体"},
            "cross_references": [
                {
                    "id": "h",
                    "kind": "heading",
                    "target": "Section 1",
                    "display": "text_page",
                    "block": 3,
                },
                {"id": "t", "kind": "table", "display": "number", "block": 3},
                {"id": "f", "kind": "figure", "display": "page", "block": 3},
                {"id": "fn", "kind": "footnote", "target": "n1", "display": "number", "block": 3},
                {"id": "en", "kind": "endnote", "target": "e1", "display": "text_page"},
            ],
            "captions": {
                "table": {"numbering": "chinese", "prefix": "表格"},
                "figure": {"numbering": "arabic", "prefix": "图"},
                "font": {"size_pt": 9, "color": "333333"},
            },
            "table": {"size_pt": 8, "ea": "宋体", "header_bold": False},
        }
    )
    plan["blocks"][2]["format"] = {"align": "left", "size_pt": 13}
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    assert check_docx_format(target, plan, profile) == []
    import zipfile

    xml = zipfile.ZipFile(target).read("word/document.xml").decode("utf-8")
    assert "REF h1" in xml and "PAGEREF h1" in xml
    assert "NOTEREF fn_n1" in xml
    assert "SEQ Table" in xml and "CHINESENUM3" in xml
    sect = zipfile.ZipFile(target).read("word/document.xml").decode("utf-8")
    assert "lowerRoman" in sect


def test_line_spacing_rules_indents_and_absent_page_number(tmp_path: Path):
    plan = _plan(
        format={
            "body": {
                "line_spacing": {"rule": "at_least", "value": 18},
                "space_before_lines": 0.5,
                "hanging_indent_chars": 1,
                "align": "distribute",
            },
            "page_number": {"present": False},
            "toc": {"include": False},
            "heading_numbering": "none",
        },
        blocks=[
            {"type": "heading", "level": 1, "text": "Section 1"},
            {"type": "paragraph", "text": "Section body"},
        ],
    )
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    assert check_docx_format(target, plan, load_profile("legal")) == []
    document = Document(str(target))
    assert "PAGE" not in document.sections[0].footer.paragraphs[0]._p.xml
    assert "TOC" not in document.element.xml


def test_chinese_heading_numbers_and_exact_spacing(tmp_path: Path):
    plan = _plan(
        format={
            "heading_numbering": "chinese",
            "body": {"line_spacing": {"rule": "exact", "value": 28}, "first_line_indent_pt": 24},
        }
    )
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    assert check_docx_format(target, plan, load_profile("legal")) == []


def test_gongwen_margin_override_keeps_red_and_unstated_body(tmp_path: Path):
    plan = {
        "file_type": "docx",
        "domain": "government",
        "language": "zh",
        "doc_kind": "gongwen",
        "title": "Title",
        "format": {"page": {"margins_mm": {"top": 20, "bottom": 20, "left": 20, "right": 20}}},
        "gongwen": {
            "org": "Org",
            "doc_number": "No. 1",
            "recipients": "To",
            "signoff": "Org",
            "date": "Date",
        },
        "blocks": [{"type": "paragraph", "level": 0, "text": "Section body"}],
    }
    target = tmp_path / "notice.docx"
    render_plan(plan, target)
    profile = load_profile("government")
    assert check_docx(target, profile, plan) == []
    assert check_docx_format(target, plan, profile) == []
    document = Document(str(target))
    assert abs(document.sections[0].top_margin.mm - 20) < 0.8
    assert document.styles["Normal"].font.size.pt == 16
    spacing = document.styles["Normal"].element.find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:lineRule")) == "exact"
    assert profile["palette"]["header_red"] in document.element.xml


def test_gate_names_a_mismatch(tmp_path: Path):
    plan = _plan(blocks=[{"type": "paragraph", "text": "Section body"}])
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    other = _plan(
        blocks=[{"type": "paragraph", "text": "Section body"}],
        format={"body": {"size_pt": 18}},
    )
    issues = check_docx_format(target, other, load_profile("legal"))
    assert any("body.size_pt" in item and "18" in item and "12" in item for item in issues)


def test_extract_format_command(tmp_path: Path, capsys):
    prompt = tmp_path / "prompt.txt"
    prompt.write_text("正文宋体小四，1.5倍行距。\n", encoding="utf-8")
    assert main(["extract-format", str(prompt)]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["format"]["body"]["ea"] == "宋体"
    assert payload["format"]["body"]["size_pt"] == 12
    assert payload["unsatisfied"] == []


def test_no_format_request_adds_no_unsatisfied_note(tmp_path: Path):
    plan = _plan(blocks=[{"type": "paragraph", "text": "Section body"}])
    profile = load_profile("legal")
    assessment = assess_docx_format(plan, profile)
    assert assessment.unsatisfied == []
    assert assessment.request == {}
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    note = write_delivery_note(plan, profile, target).read_text(encoding="utf-8")
    assert "未能满足" not in note
    assert "Could not be satisfied" not in note


def test_page_layout_properties_are_extracted_and_applied(tmp_path: Path):
    prompt = (
        "添加水印：Mark。"
        "分成两栏，栏间距1厘米。"
        "添加行号。"
        "装订线1厘米。"
        "奇偶页不同，奇数页页眉左侧写OddHead，偶数页页眉左侧写EvenHead。"
        "竖排文字。"
    )
    data, notes = extract_format(prompt)
    assert notes == []
    assert data["page"]["watermark"]["text"] == "Mark"
    assert data["page"]["columns"]["count"] == 2
    assert data["page"]["line_numbers"] is True
    assert data["page"]["gutter_mm"] == 10
    assert data["page"]["text_direction"] == "vertical"
    assert data["header"]["different_odd_and_even"] is True
    assert data["header"]["left"] == "OddHead"
    assert data["header"]["even"]["left"] == "EvenHead"
    plan = _plan(
        language="zh",
        prompt=prompt,
        blocks=[{"type": "paragraph", "text": "Section body"}],
    )
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    profile = load_profile("legal")
    assert check_docx_format(target, plan, profile) == []
    document = Document(str(target))
    sect = document.sections[0]._sectPr
    assert sect.find(qn("w:cols")).get(qn("w:num")) == "2"
    assert sect.find(qn("w:lnNumType")) is not None
    assert sect.find(qn("w:textDirection")).get(qn("w:val")) == "tbRl"
    assert abs(document.sections[0].gutter.mm - 10) < 0.8
    assert "evenAndOddHeaders" in document.settings.element.xml
    assert "Mark" in document.sections[0].header.paragraphs[0]._p.xml
    assert "EvenHead" in document.sections[0].even_page_header.paragraphs[0].text


def test_english_page_layout_properties_are_applied(tmp_path: Path):
    prompt = (
        "Add a watermark: Mark. Two-column layout. Line numbering. "
        "Gutter margin 1 cm. Different odd and even pages. "
        "Odd page header left: OddHead. Even page header left: EvenHead. "
        "Vertical text direction."
    )
    data, notes = extract_format(prompt)
    assert notes == []
    assert data["page"]["watermark"]["text"] == "Mark"
    plan = _plan(prompt=prompt, blocks=[{"type": "paragraph", "text": "Section body"}])
    target = tmp_path / "note.docx"
    render_plan(plan, target)
    assert check_docx_format(target, plan, load_profile("legal")) == []


def test_gongwen_heading_numbering_stays_reported(tmp_path: Path):
    plan = {
        "file_type": "docx",
        "domain": "government",
        "language": "zh",
        "doc_kind": "gongwen",
        "title": "Title",
        "format": {"heading_numbering": "chinese"},
        "gongwen": {
            "org": "Org",
            "doc_number": "No. 1",
            "recipients": "To",
            "signoff": "Org",
            "date": "Date",
        },
        "blocks": [{"type": "paragraph", "level": 0, "text": "Section body"}],
    }
    target = tmp_path / "notice.docx"
    render_plan(plan, target)
    issues = check_docx_format(target, plan, load_profile("government"))
    assert any("heading_numbering" in item and "gongwen" in item for item in issues)


def _write(tmp_path: Path, plan: dict) -> Path:
    path = tmp_path / "plan.json"
    path.write_text(json.dumps(plan), encoding="utf-8")
    return path
