import json
import struct
import zipfile
import zlib
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from lxml import etree

from office_skill.cli import main
from office_skill.docx_restyle import restyle_docx
from office_skill.profiles import load_profile
from office_skill.render import render_plan
from scripts.qa.docx_format_check import check_docx_format
from scripts.qa.gate import run_gate


def _source(path: Path) -> Path:
    document = Document()
    document.core_properties.title = "KeepTitle"
    header = document.sections[0].header
    header.paragraphs[0].text = "KeepHeader"
    document.add_heading("KeepTitle", level=1)
    body = document.add_paragraph("KeepBody")
    body.runs[0].font.size = Pt(11)
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "KeepCell"
    table.cell(1, 1).text = "KeepValue"
    png = path.with_suffix(".png")
    png.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
        b"\x00\x00\x00\x03\x00\x01\x18\xdd\x8d\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    document.add_picture(str(png), width=Inches(0.4))
    document.save(path)
    return path


def test_restyle_changes_formatting_and_keeps_content(tmp_path: Path):
    source = _source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    prompt = "正文使用黑体小四，西文使用 Times New Roman。页边距上2厘米。添加水印：Mark。竖排文字。"
    plan = restyle_docx(source, output, prompt, domain="legal", language="zh")
    document = Document(str(output))
    texts = [paragraph.text for paragraph in document.paragraphs]
    assert "KeepBody" in texts
    assert "KeepTitle" in texts
    assert document.tables[0].cell(0, 0).text == "KeepCell"
    assert document.tables[0].cell(1, 1).text == "KeepValue"
    assert document.sections[0].header.paragraphs[0].text.startswith("KeepHeader")
    assert document.inline_shapes
    assert "黑体" in document.styles["Normal"].element.xml
    assert document.styles["Normal"].font.size.pt == 12
    assert abs(document.sections[0].top_margin.mm - 20) < 0.8
    xml = zipfile.ZipFile(output).read("word/document.xml").decode("utf-8")
    assert "a:blip" in xml or "pic:pic" in xml
    assert document.sections[0]._sectPr.find(qn("w:textDirection")).get(qn("w:val")) == "tbRl"
    assert "Mark" in document.sections[0].header._element.xml
    assert check_docx_format(output, plan, load_profile("legal")) == []
    gate = run_gate(output, plan_path=output.with_suffix(".plan.json"), skip_render=True)
    assert gate["passed"] is True


def test_restyle_command_writes_plan_and_keeps_header(tmp_path: Path, capsys):
    source = _source(tmp_path / "source.docx")
    prompt = tmp_path / "prompt.txt"
    prompt.write_text("正文小四。页面水印：Mark。\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    assert (
        main(
            [
                "restyle",
                str(source),
                "--prompt-file",
                str(prompt),
                "-o",
                str(output),
                "--domain",
                "legal",
                "--language",
                "zh",
            ]
        )
        == 0
    )
    assert capsys.readouterr().out.strip() == str(output)
    plan = json.loads(output.with_suffix(".plan.json").read_text(encoding="utf-8"))
    assert plan["restyle"] is True
    document = Document(str(output))
    assert "KeepBody" in [paragraph.text for paragraph in document.paragraphs]
    assert "KeepHeader" in document.sections[0].header.paragraphs[0].text
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_reports_a_property_it_cannot_apply(tmp_path: Path):
    source = _source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "添加水印。正文小四。", domain="legal", language="zh")
    issues = check_docx_format(output, plan, load_profile("legal"))
    assert any("watermark" in item and "text is required" in item for item in issues)
    document = Document(str(output))
    assert "KeepBody" in [paragraph.text for paragraph in document.paragraphs]


def _targeted_source(path: Path) -> Path:
    document = Document()
    first = document.add_paragraph("Lead stays.")
    first.runs[0].bold = False
    first.runs[0].font.size = Pt(11)
    second = document.add_paragraph("KeepBody and Token here.")
    second.runs[0].bold = False
    second.runs[0].font.size = Pt(11)
    third = document.add_paragraph("Tail stays.")
    third.runs[0].bold = False
    third.runs[0].font.size = Pt(11)
    document.save(path)
    return path


def test_restyle_targets_one_paragraph_and_leaves_the_rest(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "把第二段加粗，字号改为14磅。", domain="legal", language="zh"
    )
    document = Document(str(output))
    texts = [paragraph.text for paragraph in document.paragraphs]
    assert texts == ["Lead stays.", "KeepBody and Token here.", "Tail stays."]
    assert document.paragraphs[1].runs[0].bold is True
    assert document.paragraphs[1].runs[0].font.size.pt == 14
    assert document.paragraphs[0].runs[0].bold is False
    assert document.paragraphs[0].runs[0].font.size.pt == 11
    assert document.paragraphs[2].runs[0].bold is False
    assert document.paragraphs[2].runs[0].font.size.pt == 11
    assert document.styles["Normal"].font.bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_targets_one_phrase_and_leaves_the_rest(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, 'Bold the phrase "Token".', domain="legal", language="en")
    document = Document(str(output))
    assert [paragraph.text for paragraph in document.paragraphs] == [
        "Lead stays.",
        "KeepBody and Token here.",
        "Tail stays.",
    ]
    runs = [(run.text, run.bold) for run in document.paragraphs[1].runs]
    assert ("Token", True) in runs
    assert any(text == "KeepBody and " and bold is False for text, bold in runs)
    assert document.paragraphs[0].runs[0].bold is False
    assert document.paragraphs[2].runs[0].bold is False
    assert document.styles["Normal"].font.bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_reports_a_missing_target_and_does_not_restyle_the_document(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, 'Bold the phrase "MissingToken".', domain="legal", language="en"
    )
    document = Document(str(output))
    assert [paragraph.text for paragraph in document.paragraphs] == [
        "Lead stays.",
        "KeepBody and Token here.",
        "Tail stays.",
    ]
    assert document.paragraphs[0].runs[0].bold is False
    assert document.paragraphs[1].runs[0].bold is False
    assert document.paragraphs[2].runs[0].bold is False
    assert document.styles["Normal"].font.bold is not True
    issues = check_docx_format(output, plan, load_profile("legal"))
    assert any("not found" in item and "not applied" in item for item in issues)
    assert any("not applied" in item for item in plan.get("target_reports") or [])
    gate = run_gate(output, plan_path=output.with_suffix(".plan.json"), skip_render=True)
    assert gate["passed"] is False


def test_restyle_targets_an_unquoted_phrase(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "把 Token 加粗。", domain="legal", language="zh")
    document = Document(str(output))
    runs = [(run.text, run.bold) for run in document.paragraphs[1].runs]
    assert ("Token", True) in runs
    assert document.paragraphs[0].runs[0].bold is False
    assert document.styles["Normal"].font.bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_paragraph_count_skips_headings(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    document.add_heading("KeepTitle", level=1)
    first = document.add_paragraph("Lead stays.")
    first.runs[0].bold = False
    second = document.add_paragraph("KeepBody")
    second.runs[0].bold = False
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "把第二段加粗。", domain="legal", language="zh")
    restyled = Document(str(output))
    assert restyled.paragraphs[0].runs[0].bold is not True
    assert restyled.paragraphs[1].runs[0].bold is False
    assert restyled.paragraphs[2].runs[0].bold is True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_targets_a_paragraph_range(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "把第1段到第2段加粗。", domain="legal", language="zh")
    document = Document(str(output))
    assert document.paragraphs[0].runs[0].bold is True
    assert document.paragraphs[1].runs[0].bold is True
    assert document.paragraphs[2].runs[0].bold is False
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_targets_named_header_text(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    document.sections[0].header.paragraphs[0].text = "KeepHeader"
    body = document.add_paragraph("KeepBody")
    body.runs[0].bold = False
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "把页眉中的 KeepHeader 加粗。", domain="legal", language="zh"
    )
    restyled = Document(str(output))
    assert restyled.sections[0].header.paragraphs[0].runs[0].bold is True
    assert restyled.paragraphs[0].runs[0].bold is False
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_targets_named_footnote_text(tmp_path: Path):
    source = tmp_path / "source.docx"
    render_plan(
        {
            "file_type": "docx",
            "domain": "legal",
            "language": "en",
            "title": "KeepTitle",
            "blocks": [{"type": "paragraph", "text": "KeepBody"}],
            "format": {"footnotes": [{"id": "fn1", "text": "NoteText stays"}]},
        },
        source,
    )
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "Bold NoteText in the footnote.", domain="legal", language="en"
    )
    restyled = Document(str(output))
    blob = zipfile.ZipFile(output).read("word/footnotes.xml").decode("utf-8")
    assert "NoteText" in blob
    assert "w:b" in blob
    body = next(paragraph for paragraph in restyled.paragraphs if paragraph.text == "KeepBody")
    assert body.runs[0].bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_does_not_widen_sentence_alignment(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    paragraph = document.add_paragraph("Lead stays. Tail stays.")
    paragraph.runs[0].italic = False
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "第二句居中。", domain="legal", language="zh")
    restyled = Document(str(output))
    assert restyled.paragraphs[0].alignment is None
    issues = check_docx_format(output, plan, load_profile("legal"))
    assert any("cannot be limited" in item and "not applied" in item for item in issues)


def _two_tables(path: Path, caption: str | None = None) -> Path:
    document = Document()
    if caption:
        document.add_paragraph(caption)
    first = document.add_table(rows=1, cols=1)
    first.cell(0, 0).text = "KeepCell"
    document.add_paragraph("OtherCaption")
    second = document.add_table(rows=1, cols=1)
    second.cell(0, 0).text = "KeepOther"
    document.save(path)
    return path


def test_restyle_uses_table_occurrence_when_several_tables_match(tmp_path: Path):
    source = _two_tables(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "第一处第1行第1列加粗。", domain="legal", language="zh")
    restyled = Document(str(output))
    assert restyled.tables[0].cell(0, 0).paragraphs[0].runs[0].bold is True
    assert restyled.tables[1].cell(0, 0).paragraphs[0].runs[0].bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_uses_table_caption_to_identify_a_cell(tmp_path: Path):
    source = _two_tables(tmp_path / "source.docx", caption="KeepCaption")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "表题为KeepCaption的表格第1行第1列加粗。", domain="legal", language="zh"
    )
    restyled = Document(str(output))
    assert restyled.tables[0].cell(0, 0).paragraphs[0].runs[0].bold is True
    assert restyled.tables[1].cell(0, 0).paragraphs[0].runs[0].bold is not True
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_reports_an_unnamed_table_when_several_tables_match(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    first = document.add_table(rows=1, cols=1)
    first.cell(0, 0).text = "KeepCell"
    second = document.add_table(rows=1, cols=1)
    second.cell(0, 0).text = "KeepOther"
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "第1行第1列加粗。", domain="legal", language="zh")
    restyled = Document(str(output))
    assert restyled.tables[0].cell(0, 0).paragraphs[0].runs[0].bold is not True
    assert restyled.tables[1].cell(0, 0).paragraphs[0].runs[0].bold is not True
    issues = check_docx_format(output, plan, load_profile("legal"))
    assert any("which table" in item and "not applied" in item for item in issues)


def test_restyle_applies_highlight_strike_and_superscript(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "正文使用删除线、高亮和上标。", domain="legal", language="zh"
    )
    document = Document(str(output))
    r_pr = document.paragraphs[0].runs[0]._r.find(qn("w:rPr"))
    assert r_pr.find(qn("w:strike")) is not None
    assert r_pr.find(qn("w:highlight")).get(qn("w:val")) == "yellow"
    assert r_pr.find(qn("w:vertAlign")).get(qn("w:val")) == "superscript"
    assert check_docx_format(output, plan, load_profile("legal")) == []


def _png(path: Path, rgb: tuple[int, int, int] = (255, 0, 0)) -> Path:
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    raw = b"\x00" + bytes(rgb)
    path.write_bytes(
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )
    return path


def test_restyle_applies_a_picture_watermark_from_the_document_image(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    document.add_paragraph("KeepBody")
    image = _png(tmp_path / "mark.png")
    document.add_picture(str(image))
    document.save(source)
    output = tmp_path / "restyled.docx"
    leftover = source.with_suffix(".watermark.png")
    leftover.write_bytes(b"keep-me")
    plan = restyle_docx(source, output, "添加图片水印。", domain="legal", language="zh")
    document = Document(str(output))
    assert "OfficeSkillPictureWatermark" in document.sections[0].header._element.xml
    assert leftover.read_bytes() == b"keep-me"
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_does_not_leave_a_watermark_file_beside_the_source(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    document.add_paragraph("KeepBody")
    image = _png(tmp_path / "mark.png")
    document.add_picture(str(image))
    document.save(source)
    output = tmp_path / "restyled.docx"
    restyle_docx(source, output, "添加图片水印。", domain="legal", language="zh")
    assert not source.with_suffix(".watermark.png").exists()
    assert list(tmp_path.glob("*.watermark.png")) == []


def _document_with_images(path: Path, images: list[Path]) -> Path:
    document = Document()
    document.add_paragraph("KeepBody")
    for image in images:
        document.add_picture(str(image))
    document.save(path)
    return path


def test_restyle_prefers_a_supplied_source_image_over_one_document_image(tmp_path: Path):
    document_image = _png(tmp_path / "inside.png")
    source_image = _png(tmp_path / "supplied.png")
    source = _document_with_images(tmp_path / "source.docx", [document_image])
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "添加图片水印。", domain="legal", language="zh", sources=[source_image]
    )
    assert plan["format"]["page"]["watermark"]["path"] == str(source_image)
    document = Document(str(output))
    assert "OfficeSkillPictureWatermark" in document.sections[0].header._element.xml
    assert not source.with_suffix(".watermark.png").exists()
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_prefers_a_supplied_source_image_over_several_document_images(tmp_path: Path):
    first = _png(tmp_path / "inside-a.png", (255, 0, 0))
    second = _png(tmp_path / "inside-b.png", (0, 255, 0))
    source_image = _png(tmp_path / "supplied.png", (0, 0, 255))
    source = _document_with_images(tmp_path / "source.docx", [first, second])
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "添加图片水印。", domain="legal", language="zh", sources=[source_image]
    )
    assert plan["format"]["page"]["watermark"]["path"] == str(source_image)
    document = Document(str(output))
    assert "OfficeSkillPictureWatermark" in document.sections[0].header._element.xml
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_applies_a_picture_watermark_from_a_source_image(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    image = _png(tmp_path / "mark.png")
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(
        source, output, "添加图片水印。", domain="legal", language="zh", sources=[image]
    )
    document = Document(str(output))
    assert "OfficeSkillPictureWatermark" in document.sections[0].header._element.xml
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_applies_a_picture_watermark(tmp_path: Path):
    source = _targeted_source(tmp_path / "source.docx")
    image = tmp_path / "mark.png"
    image.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
        b"\x00\x00\x00\x03\x00\x01\x18\xdd\x8d\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, f"添加图片水印 {image}", domain="legal", language="zh")
    document = Document(str(output))
    assert "OfficeSkillPictureWatermark" in document.sections[0].header._element.xml
    assert check_docx_format(output, plan, load_profile("legal")) == []


def test_restyle_keeps_gongwen_numbering_already_in_the_text(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    document.add_paragraph("一、KeepHead")
    body = document.add_paragraph("KeepBody")
    body.paragraph_format.first_line_indent = Pt(32)
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "标题使用中文编号。", domain="government", language="zh")
    restyled = Document(str(output))
    assert restyled.paragraphs[0].text == "一、KeepHead"
    assert restyled.paragraphs[0]._p.find(".//" + qn("w:numPr")) is None
    assert check_docx_format(output, plan, load_profile("government")) == []


def test_restyle_numbers_an_unmarked_gongwen_heading(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    heading = document.add_paragraph("KeepHead")
    heading.runs[0].bold = True
    body = document.add_paragraph("KeepBody")
    body.paragraph_format.first_line_indent = Pt(32)
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "标题使用中文编号。", domain="government", language="zh")
    restyled = Document(str(output))
    assert restyled.paragraphs[0].text == "KeepHead"
    assert restyled.paragraphs[1].text == "KeepBody"
    assert restyled.paragraphs[0]._p.find(".//" + qn("w:numPr")) is not None
    assert restyled.paragraphs[1]._p.find(".//" + qn("w:numPr")) is None
    assert check_docx_format(output, plan, load_profile("government")) == []


def test_restyle_does_not_number_an_unindented_non_heading(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    heading = document.add_paragraph("KeepHead")
    heading.runs[0].bold = True
    other = document.add_paragraph("KeepNote")
    other.runs[0].bold = False
    document.save(source)
    output = tmp_path / "restyled.docx"
    plan = restyle_docx(source, output, "标题使用中文编号。", domain="government", language="zh")
    restyled = Document(str(output))
    assert restyled.paragraphs[0].text == "KeepHead"
    assert restyled.paragraphs[1].text == "KeepNote"
    assert restyled.paragraphs[0]._p.find(".//" + qn("w:numPr")) is not None
    assert restyled.paragraphs[1]._p.find(".//" + qn("w:numPr")) is None
    assert check_docx_format(output, plan, load_profile("government")) == []


def test_restyle_keeps_an_existing_numbering_definition(tmp_path: Path):
    source = tmp_path / "source.docx"
    document = Document()
    heading = document.add_paragraph("KeepHead")
    heading.runs[0].bold = True
    listed = document.add_paragraph("KeepItem")
    listed.paragraph_format.first_line_indent = Pt(32)
    document.save(source)
    before = Document(str(source)).part.numbering_part._element.xml
    output = tmp_path / "restyled.docx"
    restyle_docx(source, output, "标题使用中文编号。", domain="government", language="zh")
    after = Document(str(output)).part.numbering_part._element
    original = Document(str(source)).part.numbering_part._element
    for child in original:
        match = None
        for candidate in after:
            if child.get(qn("w:abstractNumId")) and child.get(
                qn("w:abstractNumId")
            ) == candidate.get(qn("w:abstractNumId")):
                match = candidate
            if child.get(qn("w:numId")) and child.get(qn("w:numId")) == candidate.get(
                qn("w:numId")
            ):
                match = candidate
        assert match is not None
        assert etree.tostring(match) == etree.tostring(child)
    _ = before
    restyled = Document(str(output))
    heading_num = restyled.paragraphs[0]._p.find(".//" + qn("w:numId"))
    assert heading_num is not None
    assert heading_num.get(qn("w:val")) != "2"
