"""엑셀 양식 채우기(sizing/output/xlsx_template.py) — 시험 안에서 만든 작은 양식으로 규칙을 하나씩 본다."""

from datetime import date
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side

from sizing.output.xlsx_template import TemplateError, fill, open_form

THIN = Side(style="thin")
FIELDS = {"customer": "ACME", "date": date(2026, 12, 5), "models": "MA01, MA02", "revision": None, "count": 3.0}
LINES = [{"tag": "V-1", "qty": 2, "price": 100, "remark": None},
         {"tag": "V-2", "qty": 1, "price": 250.5, "remark": "No match"},
         {"tag": "V-3", "qty": 4, "price": None, "remark": "Price not available"}]


def form(**cells: str) -> bytes:
    """Detail: 1행 머리말, 3행 줄 틀(E:F 병합, 높이 30), 4행 합계(E:F 병합, 높이 40), 6행 아래 줄. Quotation: Detail을 가리키는 수식."""
    wb = Workbook()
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
    for coord, value in cells.items():
        d[coord] = value
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def line(cell, side: str) -> str | None:
    """칸의 한쪽 선 — 없으면 None."""
    found = getattr(cell.border, side)
    return found.style if found else None


def filled(lines: list[dict] = LINES, **cells: str):
    return open_form(fill(form(**cells), FIELDS, lines))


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


def test_line_names_on_two_rows_are_refused() -> None:
    with pytest.raises(TemplateError, match=r"한 행에만 적는다 — 3행 말고도 A6에 있다"):
        filled(A6="{{line.tag}}")


def test_a_vertical_merge_across_the_line_row_is_refused() -> None:
    wb = load_workbook(BytesIO(form()))
    wb["Detail"].merge_cells("H2:H3")
    buf = BytesIO()
    wb.save(buf)
    with pytest.raises(TemplateError, match="세로 병합은 되풀이할 수 없다 — H2:H3"):
        fill(buf.getvalue(), FIELDS, LINES)


def test_merged_cells_keep_the_format_excel_saved() -> None:
    """openpyxl은 병합 범위의 선을 첫 칸 기준으로 다시 그린다(안쪽 선이 가장자리에 생긴다) — 양식을 열 때는 칸마다 그대로 둔다."""
    plain, kept = load_workbook(BytesIO(form()))["Detail"], open_form(form())["Detail"]
    assert line(plain["F3"], "right") == "thin"                                          # 그냥 읽으면 없던 오른쪽 선이 생긴다
    assert (line(kept["F3"], "right"), line(kept["F3"], "bottom")) == (None, "thin")
    assert (line(kept["E3"], "right"), line(kept["E3"], "bottom")) == ("thin", None)     # 첫 칸도 그대로
    assert line(load_workbook(BytesIO(form()))["Detail"]["F3"], "right") == "thin"       # 양식을 연 뒤에도 openpyxl은 원래대로다
