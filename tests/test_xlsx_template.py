"""엑셀 양식 채우기(sizing/output/xlsx_template.py) — 시험 안에서 만든 작은 양식으로 규칙을 하나씩 본다."""

import re
from collections.abc import Callable
from datetime import date
from io import BytesIO
from urllib.parse import quote
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.data_source import StrRef
from openpyxl.chart.series import SeriesLabel
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import CellIsRule, FormulaRule, Rule
from openpyxl.packaging.custom import StringProperty
from openpyxl.styles import Border, Font, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.table import Table, TableColumn
from PIL import Image as PILImage

from sizing.output.xlsx_template import TemplateError, fill, open_form

THIN = Side(style="thin")
FIELDS = {"customer": "ACME", "date": date(2026, 12, 5), "models": "MA01, MA02", "revision": None, "count": 3.0}
LINES = [{"tag": "V-1", "qty": 2, "price": 100, "remark": None},
         {"tag": "V-2", "qty": 1, "price": 250.5, "remark": "No match"},
         {"tag": "V-3", "qty": 4, "price": None, "remark": "Price not available"}]
OPTIONS = [{"no": 1, "name": "PCU", "qty": 4, "price": 250000}, {"no": 2, "name": "EXP", "qty": 2, "price": None}]


def form(more: Callable[[Workbook], None] | None = None, **cells: str) -> bytes:
    """Detail: 1행 머리말, 3행 줄 틀(E:F 병합, 높이 30), 4행 합계(E:F 병합, 높이 40), 6행 아래 줄.
    Quotation: Detail을 가리키는 수식, 7–9행 옵션 자리(같은 이름이 세 행에), 10행 그 합계. 칸 = "A6"(Detail) · "Quotation!G7".
    more = 저장하기 전에 양식에 더 넣는 것(자동 필터 · 이름 정의 …)."""
    wb = Workbook()
    wb.properties.creator, wb.properties.lastModifiedBy = "Form Editor", "form.editor@example.com"
    d = wb.active
    d.title = "Detail"
    d["A1"], d["C1"] = "Customer : {{customer}} / Rev. {{revision}} / {{count}} lines", "{{date}}"
    d["A3"], d["B3"], d["C3"], d["D3"], d["E3"] = "{{line.tag}}", "{{line.qty}}", "{{line.price}}", "=B3*C3", "{{ line.remark }}"
    d["A3"].font = Font(bold=True)
    d.merge_cells("E3:F3")
    d["E3"].border = Border(right=THIN)                    # 병합 안쪽 선 — 엑셀은 그리지 않는다
    d["F3"].border = Border(bottom=THIN)                   # 엑셀은 병합 범위의 선을 칸마다 저장한다
    d.row_dimensions[3].height = 30
    d["A4"], d["B4"], d["D4"] = "Total", "=SUM(B3:B3)", "=SUM(D$3:D$3)"
    d.merge_cells("E4:F4")
    d.row_dimensions[4].height = 40
    d["A6"], d["D6"] = "VAT", "=D4*0.1"
    d.print_area = "A1:F6"
    q = wb.create_sheet("Quotation")
    q["A1"], q["A2"], q["A3"], q["A4"], q["A5"] = "=Detail!D4", "=SUM(Detail!B3:B3)", "Model : {{models}}", "='Detail'!$D$4", "=A1*2"
    for r in (7, 8, 9):
        q[f"A{r}"], q[f"B{r}"], q[f"C{r}"], q[f"D{r}"] = "{{option.no}}", "{{option.name}} x {{option.qty}}", "{{option.price}}", f"=A{r}*C{r}"
    q["A10"] = "=SUM(D7:D9)"
    for coord, value in cells.items():
        sheet, _, cell = coord.rpartition("!")
        wb[sheet or "Detail"][cell] = value
    if more:
        more(wb)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def line(cell, side: str) -> str | None:
    """칸의 한쪽 선 — 없으면 None."""
    found = getattr(cell.border, side)
    return found.style if found else None


def filled(lines: list[dict] = LINES, options: list[dict] = OPTIONS, **cells: str):
    return open_form(fill(form(**cells), FIELDS, {"line": lines, "option": options}))


def test_a_cell_that_is_one_name_gets_the_value_and_a_name_in_text_gets_the_words() -> None:
    wb = filled()
    d, q = wb["Detail"], wb["Quotation"]
    assert d["C1"].value.date() == date(2026, 12, 5)                                     # 칸 전체 = 값 그대로(날짜)
    assert d["A1"].value == "Customer : ACME / Rev.  / 3 lines"                          # 글 안: 없는 값은 빈 글, 3.0은 3
    assert q["A3"].value == "Model : MA01, MA02"
    assert [d[f"A{r}"].value for r in (3, 4, 5)] == ["V-1", "V-2", "V-3"]
    assert [d[f"C{r}"].value for r in (3, 4, 5)] == [100, 250.5, None]                   # 숫자는 숫자, 없는 값은 빈 칸
    assert [d[f"E{r}"].value for r in (3, 4, 5)] == [None, "No match", "Price not available"]
    assert not [c.value for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and "{{" in c.value]


def test_the_line_row_repeats_with_its_format() -> None:
    d = filled()["Detail"]
    for r in (3, 4, 5):
        assert d[f"A{r}"].font.b and d.row_dimensions[r].height == 30
        assert (line(d[f"F{r}"], "bottom"), line(d[f"F{r}"], "right")) == ("thin", None)     # 병합 칸의 서식도 줄마다
    assert sorted(m.coord for m in d.merged_cells.ranges) == ["E3:F3", "E4:F4", "E5:F5", "E6:F6"]


def test_what_is_below_moves_down() -> None:
    d = filled()["Detail"]
    assert (d["A6"].value, d["A8"].value) == ("Total", "VAT")
    assert d.row_dimensions[6].height == 40 and d.row_dimensions[4].height == 30
    assert "E6:F6" in [m.coord for m in d.merged_cells.ranges]                           # 합계 줄의 병합이 따라 내려갔다
    assert d.print_area.replace("$", "").endswith("A1:F8")


def test_formulas_follow_the_lines() -> None:
    wb = filled()
    d, q = wb["Detail"], wb["Quotation"]
    assert [d[f"D{r}"].value for r in (3, 4, 5)] == ["=B3*C3", "=B4*C4", "=B5*C5"]       # 줄 안 수식 = 아래로 끌어 채운 것
    assert (d["B6"].value, d["D6"].value) == ("=SUM(B3:B5)", "=SUM(D$3:D$5)")            # 줄 틀에서 끝나는 범위는 마지막 줄까지
    assert d["D8"].value == "=D6*0.1"                                                    # 아래 행을 가리키면 같이 내려간다
    assert (q["A1"].value, q["A2"].value, q["A4"].value) == ("=Detail!D6", "=SUM(Detail!B3:B5)", "='Detail'!$D$6")
    assert q["A5"].value == "=A1*2"                                                      # 다른 시트의 제 칸 참조는 그대로


def test_sheet_names_ignore_case_but_keep_the_formulas_spelling() -> None:
    q = filled(**{"Quotation!A1": "=detail!D4", "Quotation!A2": "=SUM('DETAIL'!$B$3:$B$3)"})["Quotation"]
    assert (q["A1"].value, q["A2"].value) == ("=detail!D6", "=SUM('DETAIL'!$B$3:$B$5)")


def test_one_line_or_no_line_keeps_the_layout() -> None:
    one = filled(LINES[:1])["Detail"]
    assert (one["A3"].value, one["A4"].value, one["B4"].value) == ("V-1", "Total", "=SUM(B3:B3)")
    none = filled([])["Detail"]
    assert (none["A3"].value, none["C3"].value, none["A4"].value) == (None, None, "Total")  # 줄이 없으면 줄 틀은 빈 줄


def test_an_unknown_name_is_reported_with_its_cell() -> None:
    with pytest.raises(TemplateError) as err:
        filled(B1="{{custmer}}", G3="{{line.prise}}")
    text = str(err.value)
    assert "Detail!B1: {{custmer}} (비슷한 이름: customer)" in text and "Detail!G3: {{line.prise}} (비슷한 이름: line.price)" in text


@pytest.mark.parametrize(("cell", "text"), [
    ("B1", "{{quote-number}}"),                                                          # 이름에 쓸 수 없는 글자
    ("B1", "No. {{ line tag }}"),                                                        # 이름 안의 빈 칸
    ("Quotation!G1", "{{customer}"),                                                     # 닫는 중괄호가 하나
    ("Quotation!G1", "{{customer}} / {revision}}"),                                      # 여는 중괄호가 하나 — 옆의 바른 이름은 그대로 본다
])
def test_a_malformed_name_is_refused_with_its_cell(cell: str, text: str) -> None:
    """`{{이름}}` 꼴이 아닌 중괄호는 채우지도 막지도 않으면 고객 파일에 그대로 남는다 — 양식에서 멈춘다."""
    where = cell if "!" in cell else f"Detail!{cell}"
    with pytest.raises(TemplateError, match=f"형식 오류 .*: {where}$"):
        filled(**{cell: text})


def test_braces_in_a_value_are_not_a_form_error() -> None:
    """양식의 글을 본다 — 채운 값(밸브 태그 …)에 중괄호가 있어도 그 값 그대로 나간다. 중괄호 하나는 이름이 아니다."""
    d = filled([{**LINES[0], "tag": "{{V-1}}", "remark": "see {{note"}], B1="{{{customer}}} {optional}")["Detail"]
    assert (d["A3"].value, d["E3"].value, d["B1"].value) == ("{{V-1}}", "see {{note", "{ACME} {optional}")


def test_names_on_several_rows_are_slots_filled_in_order() -> None:
    """목록 이름이 여러 행에 똑같이 적혀 있으면 그 행들이 자리다 — 행을 끼워 넣지 않는다(쪽 모양이 그대로다)."""
    q = filled()["Quotation"]
    assert [[q[f"{c}{r}"].value for c in "ABC"] for r in (7, 8, 9)] == \
        [[1, "PCU x 4", 250000], [2, "EXP x 2", None], [None, None, None]]               # 남는 자리는 글 칸까지 빈 칸
    assert [q[f"D{r}"].value for r in (7, 8, 9, 10)] == ["=A7*C7", "=A8*C8", "=A9*C9", None]
    assert (q["A10"].value, q.max_row) == ("=SUM(D7:D9)", 10)
    none = filled(options=[])["Quotation"]
    assert [none[f"{c}{r}"].value for r in (7, 8, 9) for c in "ABC"] == [None] * 9


def test_more_items_than_slot_rows_is_an_error() -> None:
    with pytest.raises(TemplateError, match=r"Quotation: \{\{option.…\}\} 항목은 4개, 자리는 3행\(7–9행\) — 양식에 행 추가 필요"):
        filled(options=[{**OPTIONS[0], "no": n} for n in (1, 2, 3, 4)])


def test_list_rows_that_differ_are_refused() -> None:
    """엉뚱한 곳에 남은 이름 하나가 조용히 자리가 되지 않는다. 한 행은 한 목록의 것이다."""
    with pytest.raises(TemplateError, match=r"Detail: \{\{line.…\}\}은 한 행에만 입력하거나.* — 3행과 다른 행: A6"):
        filled(A6="{{line.tag}}")
    with pytest.raises(TemplateError, match=r"Quotation: \{\{option.…\}\}.* — 7행과 다른 행: A9, B9, C9"):
        filled(**{"Quotation!C9": "{{option.qty}}"})
    with pytest.raises(TemplateError, match=r"Quotation: 7행에 두 목록\(.+\)의 이름이 함께 있음"):
        filled(**{"Quotation!G7": "{{line.tag}}"})


def test_a_list_with_no_items_is_not_checked_but_other_names_are() -> None:
    wb = filled(options=[], **{"Quotation!B8": "{{option.nmae}} x {{option.qty}}", "Quotation!B7": "{{option.nmae}} x {{option.qty}}",
                               "Quotation!B9": "{{option.nmae}} x {{option.qty}}"})
    assert wb["Quotation"]["B7"].value is None                                           # 항목이 없으면 이름을 비교할 것이 없다
    with pytest.raises(TemplateError, match=r"Quotation!G1: \{\{opton.name\}\} \(비슷한 이름: option.name\)"):
        filled(**{"Quotation!G1": "{{opton.name}}"})


def test_the_output_does_not_carry_the_form_author() -> None:
    """양식은 사람이 엑셀에서 저장한다 — 그 사람의 이름이 결과 파일의 문서 속성으로 따라가지 않는다."""
    assert load_workbook(BytesIO(form())).properties.lastModifiedBy == "form.editor@example.com"
    props = filled().properties
    assert (props.creator, props.lastModifiedBy) == ("openpyxl", None)


def test_a_vertical_merge_across_the_line_row_is_refused() -> None:
    wb = load_workbook(BytesIO(form()))
    wb["Detail"].merge_cells("H2:H3")
    buf = BytesIO()
    wb.save(buf)
    with pytest.raises(TemplateError, match="세로 병합은 반복 불가 — H2:H3"):
        fill(buf.getvalue(), FIELDS, {"line": LINES, "option": OPTIONS})


def test_merged_cells_keep_the_format_excel_saved() -> None:
    """openpyxl은 병합 범위의 선을 첫 칸 기준으로 다시 그린다(안쪽 선이 가장자리에 생긴다) — 양식을 열 때는 칸마다 그대로 둔다."""
    plain, kept = load_workbook(BytesIO(form()))["Detail"], open_form(form())["Detail"]
    assert line(plain["F3"], "right") == "thin"                                          # 그냥 읽으면 없던 오른쪽 선이 생긴다
    assert (line(kept["F3"], "right"), line(kept["F3"], "bottom")) == (None, "thin")
    assert (line(kept["E3"], "right"), line(kept["E3"], "bottom")) == ("thin", None)     # 첫 칸도 그대로
    assert line(load_workbook(BytesIO(form()))["Detail"]["F3"], "right") == "thin"       # 양식을 연 뒤에도 openpyxl은 원래대로다


# ── 양식의 그림 ──
PIC = ('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{n}" name="Picture {n}"/><xdr:cNvPicPr/></xdr:nvPicPr>'
       '<xdr:blipFill><a:blip r:embed="rId{n}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
       '<xdr:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="400000" cy="400000"/></a:xfrm>'
       '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>')
GROUP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
         ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
         ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor>'
         '<xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
         '<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
         '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>'
         '<a:off x="0" y="0"/><a:ext cx="1000000" cy="400000"/><a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="400000"/>'
         '</a:xfrm></xdr:grpSpPr>' + PIC.format(n=1, x=0) + PIC.format(n=2, x=600000) +
         '</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>').encode()
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo.jpeg"/>'
        '</Relationships>').encode()


def picture(kind: str, colour: str) -> bytes:
    buf = BytesIO()
    PILImage.new("RGB", (2, 2), colour).save(buf, kind)
    return buf.getvalue()


def parts(xlsx: bytes, *prefixes: str) -> dict[str, bytes]:
    with ZipFile(BytesIO(xlsx)) as z:
        return {name: z.read(name) for name in z.namelist() if name.startswith(prefixes)}


def zipped(files: dict[str, bytes]) -> bytes:
    out = BytesIO()
    with ZipFile(out, "w", ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return out.getvalue()


DRAWING, DRAWING_RELS, CHART = "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels", "xl/charts/chart1.xml"


def replaced(xlsx: bytes, part: str, old: str, new: str, **more: str) -> bytes:
    """xlsx의 한 부분에서 글 old를 new로 바꾼 것 — old가 없으면 시험이 틀린 것이다. more = 더 넣는 부분(경로 = 내용)."""
    files = parts(xlsx, "")
    assert old.encode() in files[part], old
    files[part] = files[part].replace(old.encode(), new.encode())
    return zipped(files | {name: content.encode() for name, content in more.items()})


def form_with_grouped_pictures() -> bytes:
    """Detail 시트에 그림 둘(PNG · JPEG)을 묶어 넣은 양식 — 엑셀에서 그림을 묶어 저장한 파일과 같은 꼴이다."""
    wb = load_workbook(BytesIO(form()))
    wb["Detail"].add_image(Image(BytesIO(picture("PNG", "red"))), "H1")              # 그림 부분의 자리 (drawing1 · image1.png)
    buf = BytesIO()
    wb.save(buf)
    files = parts(buf.getvalue(), "")
    files["xl/drawings/drawing1.xml"], files["xl/drawings/_rels/drawing1.xml.rels"] = GROUP, RELS
    files["xl/media/photo.jpeg"] = picture("JPEG", "blue")
    files["[Content_Types].xml"] = files["[Content_Types].xml"].replace(
        b"</Types>", b'<Default Extension="jpeg" ContentType="image/jpeg"/></Types>')
    return zipped(files)


def test_the_pictures_of_the_form_come_out_as_they_are() -> None:
    """양식의 그림 부분은 파일째 그대로 옮긴다 — openpyxl은 묶은 그림에서 하나만 읽고 나머지를 버린다."""
    pictured = form_with_grouped_pictures()
    assert len(open_form(pictured)["Detail"]._images) == 1                              # 그림 둘 가운데 하나만 읽힌다
    out = fill(pictured, FIELDS, {"line": LINES, "option": OPTIONS})
    assert parts(out, "xl/drawings/", "xl/media/") == parts(pictured, "xl/drawings/", "xl/media/")   # 묶음 · 그림 둘 · 다른 것은 없다
    assert b'Extension="jpeg" ContentType="image/jpeg"' in parts(out, "[Content_Types]")["[Content_Types].xml"]
    wb = load_workbook(BytesIO(out))                                                     # 값은 그대로 채워졌다
    assert [wb["Detail"][f"A{r}"].value for r in (3, 4, 5)] == ["V-1", "V-2", "V-3"]
    assert not parts(fill(form(), FIELDS, {"line": LINES, "option": OPTIONS}), "xl/drawings/", "xl/media/")   # 그림이 없는 양식


TEXT_BOX = ('<xdr:twoCellAnchor>'
            '<xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{top}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            '<xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{bottom}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="10" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>'
            '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="400000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
            '<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p>{runs}</a:p></xdr:txBody></xdr:sp>'
            '<xdr:clientData/></xdr:twoCellAnchor>')


ALTERNATE = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
             '<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{box}</mc:Choice>'
             '<mc:Fallback>{box}</mc:Fallback></mc:AlternateContent>')


def form_with_text_box(*runs: str, row: int = 1, wrapped: bool = False) -> bytes:
    """묶은 그림 옆(J열 row행)에 글 상자가 있는 양식. runs = 글 상자의 글 조각 — 엑셀은 서식이 바뀌는 곳에서 글을 나눠 저장한다.
    wrapped = 엑셀이 새 기능을 쓴 도형을 저장하는 꼴 — mc:AlternateContent 안에 같은 자리가 둘이다(새 엑셀용 · 옛 엑셀용)."""
    files = parts(form_with_grouped_pictures(), "")
    box = TEXT_BOX.format(runs="".join(f'<a:r><a:rPr lang="en-US"/><a:t>{run}</a:t></a:r>' for run in runs), top=row - 1, bottom=row + 1)
    box = ALTERNATE.format(box=box) if wrapped else box
    files["xl/drawings/drawing1.xml"] = GROUP.replace(b"</xdr:wsDr>", box.encode() + b"</xdr:wsDr>")
    return zipped(files)


def test_a_name_in_a_text_box_is_refused() -> None:
    """그림 부분은 파일째 옮긴다 — 글 상자 안의 이름은 채우지 않으므로 결과에 중괄호째 남지 않게 멈춘다. 잘못 적은 이름도 같다."""
    for runs in (("To : {{customer}}",), ("To : {{", "customer}}"), ("No. {{quote-number}}",)):   # 한 조각 · 서식 때문에 둘로 나뉜 조각
        with pytest.raises(TemplateError, match="값 칸에만 입력 .*: Detail!J1 도형"):
            fill(form_with_text_box(*runs), FIELDS, {"line": LINES, "option": OPTIONS})
    plain = form_with_text_box("Thank you")                                              # 이름이 없는 글 상자는 그대로 나간다
    assert parts(fill(plain, FIELDS, {"line": LINES, "option": OPTIONS}), "xl/drawings/") == parts(plain, "xl/drawings/")


def test_a_shape_saved_inside_alternate_content_is_seen() -> None:
    """엑셀이 mc:AlternateContent로 감싸 저장한 도형도 본다 — 줄 틀 아래의 자리 · 그 안의 이름."""
    lists = {"line": LINES, "option": OPTIONS}
    with pytest.raises(TemplateError, match=r"Detail: 줄 틀\(3행\) 아래에 그림 있음\(7행\)"):
        fill(form_with_text_box("Thank you", row=7, wrapped=True), FIELDS, lists)
    with pytest.raises(TemplateError, match="값 칸에만 입력 .*: Detail!J1 도형$"):           # 같은 자리 둘을 한 번만 알린다
        fill(form_with_text_box("{{customer}}", wrapped=True), FIELDS, lists)
    plain = form_with_text_box("Thank you", wrapped=True)                                # 줄 틀 위의 것은 그대로 나간다
    assert parts(fill(plain, FIELDS, lists), "xl/drawings/") == parts(plain, "xl/drawings/")


def form_with_chart(title: str | None = None, axis: str | None = None, series: str | None = None, values: str | None = None,
                    on: str = "Detail") -> bytes:
    """on 시트 H1에 막대 차트가 있는 양식. title · axis = 차트 제목 · 축 제목에 적은 글, series = 직접 적은 계열 이름(없으면 계열 이름은
    A1 칸을 가리킨다 — 엑셀이 저장한 꼴로 그 칸의 글을 차트 부분에 함께 적는다), values = 계열 값의 참조(없으면 줄 틀 위의 'Detail'!$B$1:$B$2)."""
    def more(wb: Workbook) -> None:
        chart, bars = BarChart(), Series(Reference(wb["Detail"], min_col=2, min_row=1, max_row=2), title=series)
        chart.title, chart.x_axis.title = title, axis
        if series is None:
            bars.tx = SeriesLabel(strRef=StrRef("'Detail'!$A$1"))
        chart.series.append(bars)
        wb[on].add_chart(chart, "H1")
    made, name = form(more), "<f>'Detail'!$A$1</f>"
    if series is None:
        made = replaced(made, CHART, name, name + '<strCache><ptCount val="1" /><pt idx="0"><v>Customer : {{customer}}</v></pt></strCache>')
    return replaced(made, CHART, "<f>'Detail'!$B$1:$B$2</f>", f"<f>{values}</f>") if values else made


def test_a_name_in_a_chart_is_refused() -> None:
    """차트 부분도 파일째 옮긴다 — 차트에 직접 적은 글(제목 · 축 제목 · 계열 이름)의 이름은 채우지 않으므로 멈춘다. 잘못 적은 이름도 같다."""
    lists = {"line": LINES, "option": OPTIONS}
    for texts in ({"title": "Quotation for {{customer}}"}, {"axis": "No. {{quote-number}}"}, {"series": "{{customer}"}):
        with pytest.raises(TemplateError, match="값 칸에만 입력 .*: Detail!H1 차트$"):
            fill(form_with_chart(**texts), FIELDS, lists)
    plain = form_with_chart(title="Quantity")                                            # 칸을 가리키는 계열 이름은 그 칸의 것이다 — 그대로 나간다
    assert b"<v>Customer : {{customer}}</v>" in parts(plain, "xl/charts/")[CHART]
    assert parts(fill(plain, FIELDS, lists), "xl/charts/") == parts(plain, "xl/charts/")


# 그림 부분이 가리키는 부분들 — 엑셀이 저장한 꼴을 줄인 것이다
FRAME = ('<xdr:twoCellAnchor>'
         '<xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
         '<xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
         '{graphic}<xdr:clientData/></xdr:twoCellAnchor>')
GRAPHIC = ('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="11" name="Frame 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
           '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{uri}">{shown}</a:graphicData></a:graphic>'
           '</xdr:graphicFrame>')
NEWER = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'      # 새 차트는 그림 자리 안에서 감싼다
         '<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">{graphic}</mc:Choice>'
         '<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/>'
         "<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>This chart isn't available in your version of Excel.</a:t></a:r></a:p></xdr:txBody>"
         '</xdr:sp></mc:Fallback></mc:AlternateContent>')
RELATION = '<Relationship Id="rId8" Type="{kind}" Target="{target}"{mode}/></Relationships>'
CHART_EX_NS, DIAGRAM_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex", "http://schemas.openxmlformats.org/drawingml/2006/diagram"
CHART_EX = (f'<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:cx="{CHART_EX_NS}">'
            '<cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>_xlchart.v1.1</cx:f></cx:numDim></cx:data></cx:chartData>'
            '<cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>{text}</cx:v></cx:txData></cx:tx></cx:title>'
            '<cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall">'      # 계열 이름은 칸을 가리킨다 — 그 칸의 글이 함께 적혀 있다
            '<cx:tx><cx:txData><cx:f>_xlchart.v1.0</cx:f><cx:v>Customer : {{{{customer}}}}</cx:v></cx:txData></cx:tx><cx:dataId val="0"/>'
            '</cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>')
SMART_ART = (f'<dgm:dataModel xmlns:dgm="{DIAGRAM_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>'
             '<dgm:pt modelId="1"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dgm:t>'
             '</dgm:pt></dgm:ptLst></dgm:dataModel>')
USER_SHAPES = ('<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
               ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
               '<cdr:relSizeAnchor xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing">'
               '<cdr:from><cdr:x>0.05</cdr:x><cdr:y>0.07</cdr:y></cdr:from><cdr:to><cdr:x>0.38</cdr:x><cdr:y>0.17</cdr:y></cdr:to>'
               '<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr/>'
               '<cdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>')
USER_SHAPES_RELS = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1"'
                    ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/drawing2.xml"/>'
                    '</Relationships>')
USER_SHAPES_USED = '<userShapes xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" /></chartSpace>'


def related(xlsx: bytes, kind: str, target: str, mode: str = "", **more: str) -> bytes:
    """그림 부분의 관계에 rId8을 더한 것 — kind = 관계 종류의 끝말, target = 가리키는 부분(파일 밖이면 주소), more = 그 부분(경로 = 내용)."""
    family = "http://schemas.microsoft.com/office/2014" if kind == "chartEx" else "http://schemas.openxmlformats.org/officeDocument/2006"
    return replaced(xlsx, DRAWING_RELS, "</Relationships>", RELATION.format(kind=f"{family}/relationships/{kind}", target=target, mode=mode), **more)


def form_with_frame(uri: str, shown: str, kind: str, target: str, content: str) -> bytes:
    """묶은 그림 옆(J1)에 그림 틀(새 차트 · SmartArt의 자리)이 있는 양식 — 틀이 관계 rId8로 부분 target을 가리킨다."""
    graphic = GRAPHIC.format(uri=uri, shown=shown)
    graphic = NEWER.format(graphic=graphic) if kind == "chartEx" else graphic
    made = replaced(form_with_grouped_pictures(), DRAWING, "</xdr:wsDr>", FRAME.format(graphic=graphic) + "</xdr:wsDr>")
    return related(made, kind, "../" + target, **{"xl/" + target: content})


def form_with_chart_box(text: str, cell: str = "") -> bytes:
    """차트(H1) 안에 그린 글 상자가 있는 양식 — text = 그 글, cell = 글 상자를 연결한 칸(엑셀은 그 칸의 글을 글 자리에 함께 적는다)."""
    shapes = USER_SHAPES.format(text=text).replace('textlink=""', f'textlink="{cell}"')
    return replaced(form_with_chart(), CHART, "</chartSpace>", USER_SHAPES_USED,
                    **{"xl/charts/_rels/chart1.xml.rels": USER_SHAPES_RELS, "xl/drawings/drawing2.xml": shapes})


def form_with_linked_box(address: str = "https://example.com", tooltip: str = "Open") -> bytes:
    """하이퍼링크가 걸린 글 상자(J1)가 있는 양식 — 설명(tooltip)은 그림 부분에, 주소는 그림 부분의 관계에 있다.
    파일 안의 자리로 가는 링크는 주소가 `#Detail!A4` 꼴이고 파일 밖(External) 표시가 없다."""
    link = f'<xdr:cNvPr id="10" name="TextBox 1"><a:hlinkClick r:id="rId8" tooltip="{tooltip}"/></xdr:cNvPr>'
    return related(replaced(form_with_text_box("Thank you"), DRAWING, '<xdr:cNvPr id="10" name="TextBox 1"/>', link),
                   "hyperlink", address, "" if address.startswith("#") else ' TargetMode="External"')


def box_with(old: str, new: str) -> bytes:
    """글 상자(J1)의 속성 글 old를 new로 바꾼 양식."""
    return replaced(form_with_text_box("Thank you"), DRAWING, old, new)


def form_with_box_linked_to(cell: str, text: str) -> bytes:
    """칸에 연결한 글 상자(J1)가 있는 양식 — 엑셀이 저장한 꼴: 도형에 칸 참조(textlink)가 있고, 글 자리에는 그 칸의 글 text가 함께 적혀 있다."""
    made = replaced(form_with_text_box(text), DRAWING, 'textlink=""', f'textlink="{cell}"')
    made = replaced(made, DRAWING, '<a:r><a:rPr lang="en-US"/><a:t>', '<a:fld id="{28C071FC-2AB7-40B7-BAE3-37E94BA2AE52}" type="TxLink"><a:t>')
    return replaced(made, DRAWING, "</a:t></a:r>", "</a:t></a:fld>")


@pytest.mark.parametrize(("made", "where"), [
    (lambda text: box_with('name="TextBox 1"', f'name="TextBox 1" descr="{text}"'), "Detail!J1 대체 텍스트"),        # 대체 텍스트의 설명 · 제목
    (lambda text: box_with('name="TextBox 1"', f'name="TextBox 1" title="{text}"'), "Detail!J1 대체 텍스트"),
    (lambda text: box_with('name="TextBox 1"', f'name="{text}"'), "Detail!J1 개체 이름"),
    (lambda text: form_with_linked_box(tooltip=text), "Detail!J1 하이퍼링크"),
    (lambda text: form_with_linked_box("https://example.com/" + quote(text)), "Detail!J1 하이퍼링크"),               # 엑셀은 주소의 중괄호를 %7B로 적는다
    (lambda text: replaced(form_with_chart(), CHART, "<val>",                                                         # 직접 적은 항목 이름
                           f'<cat><strLit><ptCount val="1" /><pt idx="0"><v>{text}</v></pt></strLit></cat><val>'), "Detail!H1 차트"),
    (form_with_chart_box, "Detail!H1 차트"),                                                                          # 차트 안에 그린 글 상자
    (lambda text: form_with_frame(CHART_EX_NS, f'<cx:chart xmlns:cx="{CHART_EX_NS}" r:id="rId8"/>', "chartEx",        # 새 차트(폭포 …)의 제목
                                  "charts/chartEx1.xml", CHART_EX.format(text=text)), "Detail!J1 차트"),
    (lambda text: form_with_frame(DIAGRAM_NS, f'<dgm:relIds xmlns:dgm="{DIAGRAM_NS}" r:dm="rId8"/>', "diagramData",
                                  "diagrams/data1.xml", SMART_ART.format(text=text)), "Detail!J1 SmartArt"),
])
def test_a_name_in_what_a_drawing_carries_is_refused(made: Callable[[str], bytes], where: str) -> None:
    """그림 부분과 그것이 가리키는 부분(차트 · 차트 안의 글 상자 · SmartArt)은 파일째 옮긴다 — 사람이 적은 글의 이름은 채우지 않으므로 멈춘다.
    잘못 적은 이름도 같다. 이름이 없으면 그대로 나간다 — 칸을 가리키는 글에 함께 적힌 칸의 글은 그 칸의 것이다."""
    lists, carried = {"line": LINES, "option": OPTIONS}, ("xl/drawings/", "xl/charts/", "xl/diagrams/")
    for text in ("To {{customer}}", "No. {{quote-number}"):
        with pytest.raises(TemplateError, match=f"값 칸에만 입력 .*: {re.escape(where)}$"):
            fill(made(text), FIELDS, lists)
    plain = made("Thank you")
    assert parts(fill(plain, FIELDS, lists), *carried) == parts(plain, *carried)


# ── 줄 틀 둘레의 것들 — 줄이 늘면 같이 움직인다 ──

def repeated(more: Callable[[Workbook], None], lines: list[dict] = LINES):
    """more로 더 넣은 것이 있는 양식을 채운 결과."""
    return open_form(fill(form(more), FIELDS, {"line": lines, "option": OPTIONS}))


def test_the_filter_print_titles_panes_and_page_breaks_follow_the_lines() -> None:
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d.auto_filter.ref = "A2:F3"                                                      # 머리 행 + 줄 틀
        d.print_title_rows = "1:2"
        d.freeze_panes = "A3"
        d.row_breaks.append(Break(id=4))                                                 # 합계 줄 뒤에서 쪽을 나눈다
    d = repeated(more)["Detail"]
    assert d.auto_filter.ref == "A2:F5"                                                  # 줄 틀을 품은 범위는 마지막 줄까지
    assert (d.print_title_rows, d.freeze_panes) == ("$1:$2", "A3")                       # 줄 틀 위는 그대로
    assert [b.id for b in d.row_breaks.brk] == [6]
    many = repeated(more, [{"tag": f"V-{i}", "qty": 1, "price": 10, "remark": None} for i in range(60)])["Detail"]
    assert many.auto_filter.ref == "A2:F62" and many.print_area.replace("$", "").endswith("A1:F65")
    assert (many["A62"].value, many["A63"].value, many["B63"].value) == ("V-59", "Total", "=SUM(B3:B62)")
    assert repeated(lambda wb: setattr(wb["Detail"], "freeze_panes", "B6"))["Detail"].freeze_panes == "B8"   # 줄 틀 아래를 고정했으면 내려간다


def test_a_one_row_print_title_follows_the_lines() -> None:
    def titled(rows: str) -> str:
        return repeated(lambda wb: setattr(wb["Detail"], "print_title_rows", rows))["Detail"].print_title_rows
    assert (titled("1:1"), titled("4:4")) == ("$1:$1", "$6:$6")                           # 줄 틀 위는 그대로, 아래는 내려간다


def test_a_comma_in_the_sheet_title_does_not_split_the_print_area() -> None:
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d.title = "Detail's, rev A"                                                      # 인쇄 영역에는 'Detail''s, rev A'!… 로 적힌다
        d.print_area = ["A1:F6", "H1:I2"]
    d = repeated(more)["Detail's, rev A"]
    assert d.print_area.replace("$", "") == "'Detail''s, rev A'!A1:F8,'Detail''s, rev A'!H1:I2"


def test_whole_row_references_follow_the_lines() -> None:
    wb = filled(H1="=SUM(4:4)", H2="=SUM($4:$4)+SUM(3:3)", I1="=SUM($1:$3)", I2="=SUM(1:2)+SUM(A:A)",
                **{"Quotation!F1": "=SUM(Detail!6:6)", "Quotation!F2": "=SUM(6:6)"})
    d, q = wb["Detail"], wb["Quotation"]
    assert (d["H1"].value, d["H2"].value) == ("=SUM(6:6)", "=SUM($6:$6)+SUM(3:5)")       # 아래 행은 내려가고, 줄 틀 행은 마지막 줄까지
    assert (d["I1"].value, d["I2"].value) == ("=SUM($1:$5)", "=SUM(1:2)+SUM(A:A)")       # 줄 틀 위 · 열 전체는 그대로
    assert (q["F1"].value, q["F2"].value) == ("=SUM(Detail!8:8)", "=SUM(6:6)")           # 다른 시트의 제 행은 그대로


def test_a_text_cell_in_the_line_row_stays_text_in_every_line() -> None:
    """ "="로 시작하는 글 칸(엑셀에서 '=… 로 넣은 글)이 되풀이한 줄에서 수식이 되지 않는다 — 이름도 줄마다 채워진다."""
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d["G3"], d["H3"], d["I3"] = "=> {{line.tag}}", "=N/A", "#N/A"
        d["G3"].data_type = d["H3"].data_type = "s"
    d = repeated(more)["Detail"]
    assert [(d[f"G{r}"].value, d[f"G{r}"].data_type) for r in (3, 4, 5)] == [("=> V-1", "s"), ("=> V-2", "s"), ("=> V-3", "s")]
    assert [(d[f"H{r}"].value, d[f"H{r}"].data_type) for r in (3, 4, 5)] == [("=N/A", "s")] * 3
    assert [(d[f"I{r}"].value, d[f"I{r}"].data_type) for r in (3, 4, 5)] == [("#N/A", "e")] * 3   # 오류 값 칸은 오류 값 그대로


def test_rules_on_the_line_row_keep_their_own_row() -> None:
    """줄 틀에 건 조건부 서식 · 데이터 유효성의 식은 줄 틀의 수식과 같다 — 제 행을 가리키는 범위를 아래로 늘리지 않는다."""
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d.conditional_formatting.add("A3:F3", FormulaRule(formula=["COUNTA($A3:$D3)=0"], font=Font(bold=True)))
        whole = DataValidation(type="custom", formula1="COUNTA($A3:$D3)>0")
        whole.add("B3")
        d.add_data_validation(whole)
    d = repeated(more)["Detail"]
    assert {str(cf.sqref): [rule.formula for rule in cf.rules] for cf in d.conditional_formatting} == {
        "A3:F5": [["COUNTA($A3:$D3)=0"]]}                                                # 범위는 늘고, 식은 줄마다 제 행이다
    assert {str(dv.sqref): dv.formula1 for dv in d.data_validations.dataValidation} == {"B3:B5": "COUNTA($A3:$D3)>0"}


def test_conditional_formats_and_validations_follow_the_lines() -> None:
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d.conditional_formatting.add("C3", CellIsRule(operator="greaterThan", formula=["$C$4"], font=Font(color="FF0000")))
        d.conditional_formatting.add("A6:D6", FormulaRule(formula=["$D6>SUM($D$3:$D$3)"], font=Font(bold=True)))
        d.conditional_formatting.add("G1:G1048576", CellIsRule(operator="lessThan", formula=["0"], font=Font(bold=True)))
        pick, limit = DataValidation(type="list", formula1="$H$6:$H$7"), DataValidation(type="whole", operator="between", formula1="1", formula2="$B$4")
        pick.add("E3")
        limit.add("B6")
        d.add_data_validation(pick)
        d.add_data_validation(limit)
    d = repeated(more)["Detail"]
    assert {str(cf.sqref): [rule.formula for rule in cf.rules] for cf in d.conditional_formatting} == {
        "C3:C5": [["$C$6"]], "A8:D8": [["$D8>SUM($D$3:$D$5)"]], "G1:G1048576": [["0"]]}  # 시트 끝까지 잡은 범위는 그대로
    assert {str(dv.sqref): (dv.formula1, dv.formula2) for dv in d.data_validations.dataValidation} == {
        "E3:E5": ("$H$8:$H$9", None), "B8": ("1", "$B$6")}


def test_defined_names_follow_the_lines() -> None:
    def more(wb: Workbook) -> None:
        for name, cells in (("Total", "Detail!$D$4"), ("Lines", "'Detail'!$A$3:$F$3"), ("Title", "Detail!$A$1")):
            wb.defined_names[name] = DefinedName(name, attr_text=cells)
        wb["Quotation"].defined_names["Vat"] = DefinedName("Vat", attr_text="Detail!$D$6")   # 시트에 딸린 이름
    wb = repeated(more)
    assert {name: defined.attr_text for name, defined in wb.defined_names.items()} == {
        "Total": "Detail!$D$6", "Lines": "'Detail'!$A$3:$F$5", "Title": "Detail!$A$1"}
    assert wb["Quotation"].defined_names["Vat"].attr_text == "Detail!$D$8"


def test_hyperlinks_follow_their_cells() -> None:
    def more(wb: Workbook) -> None:
        d, q = wb["Detail"], wb["Quotation"]
        d["A3"].hyperlink = "https://example.com/valve"                                  # 줄 틀의 링크 — 줄마다 붙는다
        d["A6"].hyperlink = "https://example.com/vat"                                    # 줄 틀 아래 칸의 링크
        q["A5"].hyperlink = Hyperlink(ref="A5", location="Detail!A6")                    # 파일 안의 자리를 가리키는 링크
    wb = repeated(more)
    d = wb["Detail"]
    assert [d[f"A{r}"].hyperlink.target for r in (3, 4, 5)] == ["https://example.com/valve"] * 3
    assert d["A8"].hyperlink.target == "https://example.com/vat" and d["A6"].hyperlink is None
    assert wb["Quotation"]["A5"].hyperlink.location == "Detail!A8"


# ── 옮기지 못하는 것 · 채우지 않는 자리 — 조용히 틀린 파일을 내지 않는다 ──

def test_an_array_formula_that_the_lines_would_move_is_refused() -> None:
    def below(wb: Workbook) -> None:
        wb["Detail"]["H6"] = ArrayFormula("H6", "=SUM(B1:B2*C1:C2)")                     # 줄 틀 아래 — 칸이 내려간다
    with pytest.raises(TemplateError, match="Detail!H6: 배열 수식은 줄을 반복할 때 맞춰 옮길 수 없음"):
        repeated(below)
    with pytest.raises(TemplateError, match="Quotation!F1: 배열 수식"):                     # 다른 시트에서 줄을 가리킨다
        repeated(lambda wb: wb["Quotation"].__setitem__("F1", ArrayFormula("F1", "=SUM(Detail!B3:B3*Detail!C3:C3)")))

    def apart(wb: Workbook) -> None:
        wb["Detail"]["H1"], wb["Quotation"]["F1"] = ArrayFormula("H1", "=SUM(B1:B2*2)"), ArrayFormula("F1", "=SUM(A1:A2*2)")
    wb = repeated(apart)                                                                 # 줄이 닿지 않는 배열 수식은 그대로 나간다
    assert (wb["Detail"]["H1"].value.text, wb["Quotation"]["F1"].value.text) == ("=SUM(B1:B2*2)", "=SUM(A1:A2*2)")
    assert repeated(below, LINES[:1])["Detail"]["H6"].value.text == "=SUM(B1:B2*C1:C2)"  # 줄이 하나면 옮길 것이 없다


def test_a_whole_column_print_area_is_refused() -> None:
    """openpyxl은 열 전체 인쇄 영역을 읽다가 버린다 — 결과 파일에서 인쇄 영역이 말없이 사라지지 않게 멈춘다."""
    files = parts(form(), "")
    assert b"$A$1:$F$6" in files["xl/workbook.xml"]
    files["xl/workbook.xml"] = files["xl/workbook.xml"].replace(b"$A$1:$F$6", b"$A:$F")
    with pytest.raises(TemplateError, match=r"인쇄 영역을 읽을 수 없음 .*'Detail'!\$A:\$F"):
        fill(zipped(files), FIELDS, {"line": LINES, "option": OPTIONS})


def validation(**texts: str) -> Callable:
    """B1 · E3에 목록 데이터 유효성을 거는 것. texts = 설명 메시지(promptTitle · prompt) · 오류 메시지(errorTitle · error) · 목록(formula1)."""
    def put(d) -> None:
        pick = DataValidation(type="list", **{"formula1": '"Yes,No"', **texts})
        pick.add("B1")
        pick.add("E3")
        d.add_data_validation(pick)
    return put


def table(sheet, header: str, value: str = "A", total: str | None = None) -> None:
    """sheet의 H1부터 한 열짜리 엑셀 표(Codes) — Detail에서는 줄 틀 위다. header = 머리글 칸, value = 그 아래 값 칸, total = 요약 행의 글(H3)."""
    sheet["H1"], sheet["H2"] = header, value
    if total is None:
        sheet.add_table(Table(displayName="Codes", ref="H1:H2"))
    else:
        sheet["H3"] = total
        sheet.add_table(Table(displayName="Codes", ref="H1:H3", totalsRowCount=1,
                              tableColumns=[TableColumn(id=1, name=header, totalsRowLabel=total)]))


@pytest.mark.parametrize(("put", "where"), [
    (lambda d: d.__setitem__("H1", '="Rev. "&"{{revision}}"'), "Detail!H1 수식"),
    (lambda d: setattr(d["A1"], "comment", Comment("{{customer}}", "form")), "Detail!A1 메모"),
    (lambda d: setattr(d.oddFooter.center, "text", "{{customer}}"), "Detail 머리글/바닥글"),
    (validation(promptTitle="{{customer}}"), "Detail!B1 E3 데이터 유효성"),               # 설명 메시지의 제목 · 글
    (validation(prompt="Quotation for {{customer}}"), "Detail!B1 E3 데이터 유효성"),
    (validation(errorTitle="{{customer}}"), "Detail!B1 E3 데이터 유효성"),                # 오류 메시지의 제목 · 글
    (validation(error="Not for {{customer}}"), "Detail!B1 E3 데이터 유효성"),
    (validation(formula1='"{{customer}},Other"'), "Detail!B1 E3 데이터 유효성"),          # 목록에 직접 적은 항목
    (lambda d: setattr(d, "title", "For {{customer}}"), "For {{customer}} 시트 이름"),
    (lambda d: d.parent.defined_names.__setitem__("Who", DefinedName("Who", attr_text='"{{customer}}"')), "Who 이름 정의"),
    (lambda d: d.defined_names.__setitem__("Who", DefinedName("Who", attr_text="Detail!$A$1", comment="For {{customer}}")),
     "Detail!Who 이름 정의"),                                                             # 시트에 딸린 이름 · 이름에 단 설명
    (lambda d: setattr(d["A6"], "hyperlink", "https://example.com/{{customer}}"), "Detail!A6 하이퍼링크"),
    (lambda d: setattr(d["A6"], "hyperlink", "mailto:sales@example.com?subject=Quotation%20%7b%7bcustomer%7d%7d"),
     "Detail!A6 하이퍼링크"),                                                             # 엑셀은 주소의 중괄호를 %7b · %7d로 저장한다
    (lambda d: setattr(d["A6"], "hyperlink", Hyperlink(ref="A6", target="https://example.com", tooltip="For {{customer}}")),
     "Detail!A6 하이퍼링크"),
    (lambda d: setattr(d["A6"], "number_format", '0 "{{customer}}"'), "Detail!A6 표시 형식"),
    (lambda d: d.conditional_formatting.add("A6:B6", Rule(type="containsText", operator="containsText", text="{{customer}}",
                                                          formula=['NOT(ISERROR(SEARCH("ACME",A6)))'])), "Detail!A6:B6 조건부 서식"),
    (lambda d: d.conditional_formatting.add("A6:B6", FormulaRule(formula=['$A6="{{customer}}"'], font=Font(bold=True))),
     "Detail!A6:B6 조건부 서식"),
    (lambda d: table(d, "{{customer}}"), "Detail!H1 표 머리글"),                          # 칸은 채우지만 표 부분의 열 이름은 그대로라 둘이 달라진다
    (lambda d: table(d.parent["Quotation"], "Code", total="{{count}} in all"), "Quotation!H3 표 요약 행"),
    (lambda d: d.__setitem__("H1", '="No. "&"{{quote-number}}"'), "Detail!H1 수식"),      # 잘못 적은 이름 — 바르게 적어도 채우지 않는 자리다
    (lambda d: setattr(d["A1"], "comment", Comment("{{ line tag }}", "form")), "Detail!A1 메모"),
    (lambda d: setattr(d.oddFooter.center, "text", "{{customer}"), "Detail 머리글/바닥글"),
    (validation(prompt="{{customer}"), "Detail!B1 E3 데이터 유효성"),
    (lambda d: setattr(d, "title", "Detail}}"), "Detail}} 시트 이름"),
    (lambda d: setattr(d["A6"], "hyperlink", "https://example.com/{{quote-number}}"), "Detail!A6 하이퍼링크"),
])
def test_a_name_outside_a_value_cell_is_refused(put: Callable, where: str) -> None:
    """값 칸이 아닌 자리(시트 이름 · 이름 정의 · 수식 · 메모 · 하이퍼링크 · 표시 형식 · 머리글/바닥글 · 데이터 유효성 · 조건부 서식 · 표의 머리글과
    요약 행)의 이름은 채우지 않는다 — 결과에 중괄호째 남지 않게 멈추고 그 자리를 알린다."""
    with pytest.raises(TemplateError, match=f"값 칸에만 입력 .*: {re.escape(where)}$"):
        repeated(lambda wb: put(wb["Detail"]))


def test_misplaced_names_are_listed_place_by_place() -> None:
    """문장은 하나고, 자리마다 그 자리가 무엇인지 붙여 알린다."""
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d["A1"].comment, d.oddFooter.center.text = Comment("{{customer}}", "form"), "{{customer}}"
        validation(prompt="{{customer}}")(d)
    with pytest.raises(TemplateError) as err:
        repeated(more)
    assert str(err.value) == ("{{이름}}은 값 칸에만 입력 — 다음 자리의 이름은 값으로 바뀌지 않음: "
                              "Detail!A1 메모 · Detail 머리글/바닥글 · Detail!B1 E3 데이터 유효성")


def test_a_link_on_a_filled_cell_and_a_value_cell_in_a_table_are_filled() -> None:
    """링크가 걸린 칸 · 표 안의 값 칸은 값 칸이다 — 채우고, 링크와 표는 그대로다. 엑셀이 링크에 함께 적어 둔 칸의 옛 글(display)은 결과에 싣지 않는다."""
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d["A1"].hyperlink = Hyperlink(ref="A1", target="https://example.com/quotation", tooltip="Open")
        d["C1"].hyperlink = Hyperlink(ref="C1", location="Quotation!A3", display="{{date}}")
        d["A6"].hyperlink = Hyperlink(ref="A6", location="Quotation!A1", display="VAT")
        table(d, "Code", "{{customer}}")
    made = form(more)
    assert b'display="{{date}}"' in parts(made, "xl/worksheets/")["xl/worksheets/sheet1.xml"]
    out = fill(made, FIELDS, {"line": LINES, "option": OPTIONS})
    d = open_form(out)["Detail"]
    assert (d["A1"].value, d["A1"].hyperlink.target, d["A1"].hyperlink.tooltip) == ("Customer : ACME / Rev.  / 3 lines", "https://example.com/quotation", "Open")
    assert (d["C1"].value.date(), d["C1"].hyperlink.location, d["C1"].hyperlink.display) == (date(2026, 12, 5), "Quotation!A3", None)
    assert (d["A8"].hyperlink.location, d["A8"].hyperlink.display) == ("Quotation!A1", "VAT")       # 채우지 않은 칸의 링크는 그대로
    assert (d["H2"].value, [(t.ref, [column.name for column in t.tableColumns]) for t in d.tables.values()]) == ("ACME", [("H1:H2", ["Code"])])
    assert b"{{" not in parts(out, "xl/worksheets/")["xl/worksheets/sheet1.xml"]


def test_a_data_validation_without_names_keeps_its_texts() -> None:
    """이름이 없는 설명 메시지 · 오류 메시지 · 목록은 그대로 나간다."""
    d = repeated(lambda wb: validation(prompt="Pick one", error="Yes or No")(wb["Detail"]))["Detail"]
    assert [(str(dv.sqref), dv.prompt, dv.error, dv.formula1) for dv in d.data_validations.dataValidation] == [
        ("B1 E3:E5", "Pick one", "Yes or No", '"Yes,No"')]


def test_a_picture_below_the_line_row_is_refused_when_the_row_repeats() -> None:
    def more(wb: Workbook) -> None:
        wb["Detail"].add_image(Image(BytesIO(picture("PNG", "red"))), "H6")
    with pytest.raises(TemplateError, match=r"Detail: 줄 틀\(3행\) 아래에 그림 있음\(6행\)"):
        repeated(more)
    assert repeated(more, LINES[:1])["Detail"]["A4"].value == "Total"                    # 줄이 하나면 그림 자리가 맞다


@pytest.mark.parametrize(("made", "refused"), [
    (lambda: form_with_chart(values="Detail!$B$3:$B$3"), "Detail!H1 차트 Detail!$B$3:$B$3"),                       # 줄 틀
    (lambda: form_with_chart(values="'Detail'!$D$4"), "Detail!H1 차트 'Detail'!$D$4"),                             # 줄 틀 아래
    (lambda: form_with_chart(values="'detail'!$D$4"), "Detail!H1 차트 'detail'!$D$4"),
    (lambda: form_with_chart(values="Detail!$B$1:$B$4"), "Detail!H1 차트 Detail!$B$1:$B$4"),                       # 줄 틀 위에서 아래까지
    (lambda: form_with_chart(values="(Detail!$B$1:$B$2,Detail!$D$6)"), "Detail!H1 차트 Detail!$D$6"),              # 여러 범위 가운데 하나
    (lambda: form_with_chart(values="Detail!$3:$4"), "Detail!H1 차트 Detail!$3:$4"),                               # 행 전체
    (lambda: form_with_chart(values="Detail!$B$3:$B$3", on="Quotation"), "Quotation!H1 차트 Detail!$B$3:$B$3"),    # 다른 시트에 있는 차트
    (lambda: form_with_box_linked_to("Detail!$D$4", "1,200"), "Detail!J1 도형 Detail!$D$4"),                       # 칸에 연결한 글 상자
    (lambda: form_with_chart_box("Total", "Detail!$A$4"), "Detail!H1 차트 Detail!$A$4"),                           # 차트 안의 글 상자를 칸에 연결
    (lambda: form_with_linked_box("#Detail!A4"), "Detail!J1 하이퍼링크 Detail!A4"),                                 # 파일 안의 자리로 가는 그림 링크
    (lambda: form_with_chart(), None),                                                                             # 줄 틀 위('Detail'!$B$1:$B$2)
    (lambda: form_with_chart(values="Detail!$1:$2"), None),
    (lambda: form_with_chart(values="Detail!$B:$B"), None),                                                        # 열 전체 — 줄이 늘어도 같은 칸들이다
    (lambda: form_with_chart(values="Quotation!$A$7:$A$10"), None),                                                # 줄 틀이 없는 시트(옵션은 자리 행이다)
    (lambda: form_with_box_linked_to("Detail!$A$1", "Customer : {{customer}}"), None),                             # 함께 적힌 칸의 글은 그 칸의 것이다
    (lambda: form_with_chart_box("Customer : {{customer}}", "Detail!$A$1"), None),
    (lambda: form_with_linked_box("#Detail!A1"), None),
])
def test_a_drawn_reference_to_the_line_row_or_below_is_refused_when_the_row_repeats(made: Callable[[], bytes], refused: str | None) -> None:
    """그림 부분과 차트는 파일째 옮긴다 — 그 안의 칸 참조(차트의 식 · 글 상자의 칸 연결 · 그림 링크의 자리)는 줄이 늘어도 따라가지 않는다.
    줄 틀이나 그 아래를 가리키면 틀린 칸을 보이지 않게 멈춘다. 줄 틀 위 · 열 전체 · 줄 틀이 없는 시트를 가리키면 그대로 나간다."""
    lists, carried = {"line": LINES, "option": OPTIONS}, ("xl/drawings/", "xl/charts/")
    if refused:
        with pytest.raises(TemplateError, match=rf"^Detail: 줄 틀\(3행\)이나 그 아래 칸을 가리키는 참조 있음 .*: {re.escape(refused)}$"):
            fill(made(), FIELDS, lists)
        lists = {**lists, "line": LINES[:1]}                                             # 줄이 하나면 옮길 것이 없다
    assert parts(fill(made(), FIELDS, lists), *carried) == parts(made(), *carried)


def test_a_table_at_or_below_the_line_row_is_refused() -> None:
    def more(wb: Workbook) -> None:
        d = wb["Detail"]
        d["H5"], d["H6"] = "Code", "A"
        d.add_table(Table(displayName="Codes", ref="H5:H6"))
    with pytest.raises(TemplateError, match=r"Detail: 엑셀 표는 줄을 반복할 때 옮길 수 없음 .*Codes\(H5:H6\)"):
        repeated(more)


def test_the_output_drops_custom_properties_and_recalculates_on_open() -> None:
    def more(wb: Workbook) -> None:
        wb.custom_doc_props.append(StringProperty(name="Owner", value="form.editor@example.com"))
    made = form(more)
    assert b"form.editor@example.com" in parts(made, "docProps/custom")["docProps/custom.xml"]
    out = fill(made, FIELDS, {"line": LINES, "option": OPTIONS})
    assert not parts(out, "docProps/custom")                                             # 사용자 정의 속성 부분이 없다
    assert load_workbook(BytesIO(out)).calculation.fullCalcOnLoad is True
