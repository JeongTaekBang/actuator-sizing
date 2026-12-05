"""견적서 — 양식(templates/quotation.xlsx)에 사이징 결과와 제안가를 채운 파일. 시험 원본(tests/fixtures/master)으로 돈다.

줄 셋: 직결(게이트) · 웜 기어(버터플라이) · 맞는 것이 없는 줄. 양식은 저장소의 실제 양식을 쓴다 — 양식을 고쳐
`{{이름}}`이 틀리면 여기서 드러난다. 채우는 규칙 자체는 tests/test_xlsx_template.py가 작은 양식으로 본다.
"""

from datetime import date
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.requirement import Units
from sizing.output.xlsx_template import TemplateError
from sizing.service import ENV_TEMPLATES, TEMPLATES_DIR, SizingSession
from tests.conftest import GATE, batch_bytes
from tests.test_examples import TIME_10_120

WORM = {"A": 2, "B": "BV-201", "C": 1, "D": "Butterfly", "E": "DN300", "F": "150#", "I": 540, "Q": 120, "S": 0,
        "BH": "Part", "BK": 440, "BT": "SBWG", "BQ": TIME_10_120, "BR": 0}
TOO_BIG = {**GATE, "A": 3, "B": "GV-103", "I": 50000}
TODAY = date(2026, 12, 5)


@pytest.fixture
def sized() -> SizingSession:
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"),
                     {"quote_number": "Q-1", "customer": "고객A", "description": "Pump station", "assignee": "담당자"})
    assert s.import_batch(batch_bytes([GATE, WORM, TOO_BIG]), "three.xlsx") == []
    assert s.match()
    return s


def book(s: SizingSession):
    return load_workbook(BytesIO(s.quotation(TODAY)))


def values(wb) -> list:
    return [v for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for v in row if v is not None]


def test_the_quotation_is_the_one_page_quote_and_the_detail_sheet(sized: SizingSession) -> None:
    wb = book(sized)
    q, d = wb["Quotation"], wb["Detail"]
    assert wb.sheetnames == ["Quotation", "Detail"]                                       # 고객용 시트만 — 내부 시트가 없다
    assert not [v for v in values(wb) if isinstance(v, str) and "{{" in v]
    assert (q["F8"].value.date(), q["W8"].value, q["F9"].value, q["F13"].value, q["W10"].value) == \
        (TODAY, "Q-1", "고객A", "Pump station", "담당자")
    assert q["C19"].value == "Model : MA01, MA03"                                         # 실린 액추에이터 크기
    assert (d["A5"].value, d["P5"].value, d["A6"].value, d["P6"].value) == \
        ("PROJECT : Pump station", "CUSTOMER : 고객A", "QUOTATION NO. : Q-1", "DATE : 2026-12-05")
    assert (len(q._images), len(d._images)) == (2, 1)                                     # 로고가 남아 있다


def test_each_line_carries_the_chosen_combination_and_the_proposal_price(sized: SizingSession) -> None:
    d = book(sized)["Detail"]
    direct, worm = sized.quote("1"), sized.quote("2")
    # 직결: 액추에이터 칸만. 작동시간 30 turns ÷ 43 rpm × 60 = 41.86 s
    assert [d[f"{c}15"].value for c in ("A", "B", "C", "O", "S", "T", "U", "V", "W", "X", "Y")] == \
        [1, "GV-101", "Gate", 500, "Isolating", "MA03", 2.2, 43, 30, 41.86, 616]
    assert [d[f"{c}15"].value for c in ("AB", "AC", "AD", "AE", "AJ")] == [None] * 5       # 기어박스 칸은 빈 칸
    assert (d["AK15"].value, d["AL15"].value, d["AM15"].value) == (2, direct.unit_price, "=AL15*AK15")
    assert direct.unit_price == round(3147000 * 1.25)                                     # 제안가 = 원가 × 고객 배수
    # 웜 기어: 작동시간 · 최종 토크는 기어박스 쪽 칸. Turns to close 9 ÷ 19 rpm × 60 = 28.421 s
    assert [d[f"{c}16"].value for c in ("T", "X", "AB", "AC", "AD", "AE", "AG")] == ["MA01", None, "Worm", "SBWG-0M", 36, 28.421, 9]
    assert d["AJ16"].value == pytest.approx(sized.chosen("2").values["CbRatedTorque"], abs=0.001)
    assert (d["AL16"].value, d["AM16"].value) == (worm.unit_price, "=AL16*AK16")
    assert d["AR15"].value is None and d["AR16"].value is None


def test_totals_stay_formulas_so_a_hand_edit_carries_through(sized: SizingSession) -> None:
    wb = book(sized)
    q, d = wb["Quotation"], wb["Detail"]
    assert (d["AF19"].value, d["AK19"].value, d["AM19"].value) == ("Base", "=SUM(AK15:AK17)", "=SUM(AM15:AM17)")
    assert (q["R18"].value, q["Y18"].value, q["T35"].value) == ("=Detail!AK19", "=Detail!AM19", "=SUM(Y15:AD33)")
    assert d.print_area.replace("$", "").endswith("A1:AR19")


def test_a_line_without_a_match_or_a_price_is_listed_and_reported(sized: SizingSession) -> None:
    d = book(sized)["Detail"]
    assert (d["B17"].value, d["T17"].value, d["AL17"].value, d["AR17"].value) == ("GV-103", None, None, "No match")
    assert sized.quotation_notes() == ["Line 3 GV-103: No match — 단가 없이 실린다"]
    sized.apply_settings(sized.settings.with_(voltage_v=500.0))                           # 500 V → HV600 옵션, 가격 행이 없다
    sized.match()
    d = book(sized)["Detail"]
    assert (d["T15"].value, d["AL15"].value, d["AR15"].value) == ("MA03", None, "Price not available")
    assert "Line 1 GV-101: 가격이 없다 (HV600) — 단가 빈 칸으로 실린다" in sized.quotation_notes()


def test_cost_and_multiplier_are_not_in_the_file(sized: SizingSession) -> None:
    """고객에게 보내는 파일이다 — 원가 · 고객 배수는 데이터시트의 Item & price에만 있다."""
    found = values(book(sized))
    cost, multiplier = sized.final("1").cost.total, sized.quote("1").multiplier
    assert (cost, multiplier) == (3147000, 1.25) and cost not in found and multiplier not in found
    assert not [v for v in found if isinstance(v, str) and ("Internal" in v or "Multiplier" in v)]


def test_values_are_in_batch_units(sized: SizingSession) -> None:
    sized.apply_settings(sized.settings.with_(units=Units(torque="kgf.m", force="kgf")))
    sized.match()
    d = book(sized)["Detail"]
    assert (d["O13"].value, d["N13"].value) == ("Torque\n(kgf·m)", "Thrust\n(kgf)")
    assert (d["O15"].value, d["N15"].value, d["Y15"].value) == (51.02, 10204.082, 62.857)   # 500 N·m · 100 kN · 616 N·m


def test_no_quotation_before_match_or_without_the_form(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert s.quotation_blocked() == "사이징된 줄이 없다 — [Match]를 먼저 한다"
    with pytest.raises(ValueError, match="사이징된 줄이 없다"):
        s.quotation()
    s.match()
    assert s.quotation_blocked() is None
    monkeypatch.setenv(ENV_TEMPLATES, str(tmp_path))
    assert s.quotation_blocked() == f"견적서 양식이 없다: {tmp_path / 'quotation.xlsx'}"


def edited_form(folder: Path, **cells: str) -> None:
    """저장소의 양식에서 칸 몇 개를 고친 양식을 folder에 둔다 (칸 = "시트!주소")."""
    form = load_workbook(TEMPLATES_DIR / "quotation.xlsx")
    for where, text in cells.items():
        sheet, coord = where.split("!")
        form[sheet][coord] = text
    form.save(folder / "quotation.xlsx")


def test_the_form_is_edited_in_excel_not_in_code(sized: SizingSession, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """양식의 글을 고치면 견적서에 그대로 나온다. 모르는 이름을 적으면 칸 주소와 함께 알린다."""
    monkeypatch.setenv(ENV_TEMPLATES, str(tmp_path))
    edited_form(tmp_path, **{"Detail!AR15": "{{line.remarks}}"})
    with pytest.raises(TemplateError, match=r"Detail!AR15: \{\{line.remarks\}\} \(비슷한 이름: line.remark\)"):
        sized.quotation()
    edited_form(tmp_path, **{"Quotation!G58": "EXPORT PACKING", "Detail!AR15": "{{line.item_name}}"})
    wb = book(sized)
    assert wb["Quotation"]["G58"].value == "EXPORT PACKING"
    assert wb["Detail"]["AR15"].value == sized.final("1").name
