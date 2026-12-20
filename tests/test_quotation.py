"""견적서 — 양식(templates/quotation.xlsx)에 사이징 결과와 제안가를 채운 파일. 시험 원본(tests/fixtures/master)으로 돈다.

줄 셋: 직결(게이트) · 웜 기어(버터플라이) · 맞는 것이 없는 줄. 옵션은 모듈레이팅 줄(PCU)과 500 V(HV600, 가격 없음)로 본다.
양식은 저장소의 실제 양식을 쓴다 — 양식을 고쳐 `{{이름}}`이 틀리면 여기서 드러난다. 채우는 규칙 자체는
tests/test_xlsx_template.py가 작은 양식으로 본다.
"""

import shutil
from collections.abc import Callable
from dataclasses import replace
from datetime import date
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import load_workbook

from sizing.batch import FIRST_ROW
from sizing.domain.evaluation import CheckName
from sizing.domain.requirement import Units
from sizing.output.xlsx_template import TemplateError
from sizing.service import ENV_TEMPLATES, TEMPLATES_DIR, SizingSession
from tests.conftest import EXAMPLE_MASTER, GATE, batch_bytes
from tests.test_examples import TIME_10_120

WORM = {"A": 2, "B": "BV-201", "C": 1, "D": "Butterfly", "E": "DN300", "F": "150#", "I": 540, "Q": 120, "S": 0,
        "BH": "Part", "BK": 440, "BT": "SBWG", "BQ": TIME_10_120, "BR": 0}
TOO_BIG = {**GATE, "A": 3, "B": "GV-103", "I": 50000}
MODULATING = {**GATE, "A": 2, "B": "CV-102", "C": 3, "I": 200, "BI": "Modulating"}       # Modulating → PCU 옵션 (원가 200,000)
OPTION_CELLS = ("A", "C", "R", "T")                                                      # 1쪽 옵션 줄: No. · Description · Q'ty · Price
TODAY = date(2026, 12, 5)


def session(lines: list[dict], master: Path | None = None) -> SizingSession:
    s = SizingSession(master_dir=master)
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"),
                     {"quote_number": "Q-1", "customer": "고객A", "description": "Pump station", "assignee": "담당자"})
    assert s.import_batch(batch_bytes(lines), "lines.xlsx") == []
    assert s.match()
    return s


@pytest.fixture
def sized() -> SizingSession:
    return session([GATE, WORM, TOO_BIG])


def edited_prices(folder: Path, edit: Callable) -> Path:
    """시험 원본을 folder에 복사하고 prices.xlsx를 edit(workbook)으로 고친 원본 폴더."""
    master = Path(shutil.copytree(EXAMPLE_MASTER, folder / "master"))
    prices = load_workbook(master / "prices.xlsx")
    edit(prices)
    prices.save(master / "prices.xlsx")
    return master


def book(s: SizingSession):
    return load_workbook(BytesIO(s.quotation(TODAY)))


def pictures(xlsx: bytes) -> list[bytes]:
    """파일의 그림 부분 — 그림 배치(drawing)와 그림 파일들의 내용."""
    with ZipFile(BytesIO(xlsx)) as z:
        return sorted(z.read(name) for name in z.namelist() if name.startswith(("xl/drawings/", "xl/media/")))


def values(wb) -> list:
    return [v for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for v in row if v is not None]


def test_the_quotation_is_the_one_page_quote_and_the_detail_sheet(sized: SizingSession) -> None:
    wb = book(sized)
    q, d = wb["Quotation"], wb["Detail"]
    assert wb.sheetnames == ["Quotation", "Detail"]                                       # 고객용 시트만 — 내부 시트 없음
    assert not [v for v in values(wb) if isinstance(v, str) and "{{" in v]
    assert (q["F8"].value.date(), q["W8"].value, q["F9"].value, q["F13"].value, q["W10"].value) == \
        (TODAY, "Q-1", "고객A", "Pump station", "담당자")
    assert q["C19"].value == "Model : MA01, MA03"                                         # 실린 액추에이터 크기
    assert (d["A5"].value, d["P5"].value, d["A6"].value, d["P6"].value) == \
        ("PROJECT : Pump station", "CUSTOMER : 고객A", "QUOTATION NO. : Q-1", "DATE : 2026-12-05")
    form = pictures((TEMPLATES_DIR / "quotation.xlsx").read_bytes())
    assert form and pictures(sized.quotation(TODAY)) == form                              # 양식의 그림(로고 · 묶은 마크)이 그대로다


def test_print_layout_and_references_follow_the_actual_number_of_lines() -> None:
    s = session([{**GATE, "A": i, "B": f"V-{i:03d}"} for i in range(1, 37)])
    s.project.header["revision"] = "03"
    wb = book(s)
    q, d = wb["Quotation"], wb["Detail"]
    assert q["W9"].value == "03" and d["AE5"].value.endswith("03")
    assert q["A23"].value == 36 and q["U23"].value == 36
    assert q.print_area.replace("$", "").endswith("A1:AD61")
    assert d.print_area.replace("$", "").endswith("A1:AR52")
    assert q.sheet_properties.pageSetUpPr.fitToPage and d.sheet_properties.pageSetUpPr.fitToPage
    for sheet, size, orientation, height in ((q, "9", "portrait", 1), (d, "8", "landscape", 0)):
        setup = sheet.page_setup
        assert (str(setup.paperSize), setup.orientation, setup.fitToWidth, setup.fitToHeight) == (size, orientation, 1, height)
    assert d.print_title_rows == "$1:$14" and d.freeze_panes == "C15"
    assert d.auto_filter.ref == "A14:AW50" and d["B50"].value == "V-036"
    assert "AL50*AK50" in d["AM50"].value and "COUNT(AM15:AM50)" in d["AM52"].value
    assert q["Y18"].value == "=Detail!AM52" and q["R18"].value == "=Detail!AK52"
    assert not any("2 of 2" in str(v) for v in values(wb))


def test_the_technical_review_is_the_verdict_of_the_engine(sized: SizingSession) -> None:
    """Technical review는 엔진의 판정 그대로다 — 견적서만의 판정을 따로 두지 않는다(화면 · 데이터시트 · 견적서가 같은 말을 한다).
    한도를 모르는 플랜지(F20)는 엔진이 Flange rating ⚠로 알리므로 견적서에도 Review로 나온다(2026-12-19)."""
    matches = sized.results["1"].matches
    first = matches[0]
    matches[0] = replace(first, checks=tuple(c for c in first.checks if c.status.english == "OK"))
    assert sized.chosen("1").status.english == "OK"
    wb = book(sized)
    assert wb["Detail"]["AQ15"].value == "OK"                                              # 경고가 없는 줄 — 덧붙이는 말이 없다
    assert wb["Detail"]["AQ17"].value == "No match"
    assert wb["Quotation"]["U23"].value == 2

    f20 = session([{**GATE, "Q": 120, "BP": "F20", "BU": "Yes"}])                         # 밸브 플랜지 F20 — `Flanges`에 행이 없다
    m = f20.chosen("1")
    assert m.name.endswith("SB-V2M F20") and m.status.english == "Check"
    assert [c.message for c in m.checks if c.name == CheckName.FLANGE_RATING] == [
        "F20: 규격 한도 미확인 (ISO 5210) — 플랜지 한도 확인 필요"]
    detail = book(f20)["Detail"]
    assert detail["AQ15"].value == "Review\nAdaption\nFlange rating"
    assert "Flange rating = limit exceeded or flange data missing" in detail["A10"].value
    assert "Flange data =" not in detail["A10"].value


def test_adapter_keeps_the_valve_check_and_shows_the_selected_gear_warning() -> None:
    s = session([{**GATE, "Q": 120, "BP": "F25", "BU": "Yes"}])
    s.set_input("1", "allow_adaption", True)
    assert s.match()
    s.select("1", "MA01 0.75kW 56rpm / SB-V2M")
    assert s.chosen("1").output_flange == "F16"
    assert not any(c.name == CheckName.FLANGE_RATING for c in s.chosen("1").warnings)
    s.set_flange("1", "F20")
    [rating] = [c for c in s.chosen("1").warnings if c.name == CheckName.FLANGE_RATING]
    assert "밸브 F25" in rating.message and "출력 F20: 규격 한도 미확인" in rating.message
    assert "F16" not in rating.message
    wb = book(s)
    assert wb["Detail"]["AN15"].value == "F20"
    assert wb["Detail"]["AQ15"].value == "Review\nAdaption\nFlange rating"
    assert wb["Quotation"]["U23"].value == 1
    s.set_flange("1", None)
    assert "Flange rating" not in book(s)["Detail"]["AQ15"].value


def test_blank_gear_output_name_is_reported_even_without_a_requested_flange(tmp_path: Path) -> None:
    folder = shutil.copytree(EXAMPLE_MASTER, tmp_path / "master")
    wb = load_workbook(folder / "sizing.xlsx")
    gear = wb["Gearboxes"]
    row = next(r for r in gear.iter_rows(min_row=3) if r[0].value == "SBWG-0M")
    row[[c.value for c in gear[1]].index("output_flanges")].value = None
    wb.save(folder / "sizing.xlsx")
    s = session([{**WORM, "A": 1}], folder)
    s.select("1", "MA01 0.2kW 19rpm / SBWG-0M")
    assert any(c.message == "SBWG-0M 출력 플랜지 미확인" for c in s.chosen("1").warnings)
    detail = book(s)["Detail"]
    assert detail["AN15"].value is None
    assert detail["AQ15"].value == "Review\nGearbox\nFlange rating +1"


def test_review_flags_configuration_and_distinguishes_the_actuator_mount(sized: SizingSession) -> None:
    matches = sized.results["1"].matches
    first = matches[0]
    matches[0] = replace(first, combo=replace(first.combo, flange_note="F16"),
                         checks=tuple(c for c in first.checks if c.status.english == "OK"))
    sized.set_options("1", {"UNKNOWN"})
    d = book(sized)["Detail"]
    assert d["T15"].value == "MA03 F16" and d["AN15"].value == "F16"
    assert d["AQ15"].value == "Review\nConfiguration"


def test_each_line_carries_the_chosen_combination_and_the_proposal_price(sized: SizingSession) -> None:
    d = book(sized)["Detail"]
    direct, worm = sized.quote("1"), sized.quote("2")
    # 직결도 밸브 쪽 출력 열(AE · AJ)에 작동시간과 토크를 표시한다. 작동시간은 화면과 같은 자리(소수 첫째): 30 ÷ 43 × 60 = 41.860 → 41.9
    assert [d[f"{c}15"].value for c in ("A", "B", "C", "O", "S", "T", "U", "V", "W", "X", "Y")] == \
        [1, "GV-101", "Gate", 500, "Isolating", "MA03", 2.2, 43, 30, 41.9, 616]
    assert [d[f"{c}15"].value for c in ("AB", "AC", "AD", "AS")] == [None] * 4
    assert [d[f"{c}15"].value for c in ("AE", "AF", "AJ", "AN")] == [41.9, 160, 616, "F16"]
    assert [d[f"{c}15"].value for c in ("P", "Q", "R", "AO")] == [600, 120, 60, "380 V\n3 ph / 60 Hz"]
    assert (d["AK15"].value, d["AL15"].value) == (2, direct.base_price)
    assert direct.base_price == direct.unit_price == round(3147000 * 1.25)                # 물건 값 = 원가 × 고객 배수 (옵션이 없으면 제안가와 같다)
    # 웜 기어: 작동시간 · 최종 토크는 기어박스 쪽 칸. Turns to close(비 36 ÷ 4 = 9) ÷ 19 rpm × 60 = 28.421 → 28.4 s
    assert [d[f"{c}16"].value for c in ("T", "X", "AB", "AC", "AD", "AE", "AG")] == ["MA01", None, "Worm", "SBWG-0M", 36, 28.4, 9]
    assert load_workbook(BytesIO(sized.datasheet()))["Table"][f"AS{FIRST_ROW + 1}"].value == 28.421   # 데이터시트는 다른 값처럼 소수 셋째 자리까지
    assert d["AJ16"].value == pytest.approx(sized.chosen("2").values["CbRatedTorque"], abs=0.001)
    assert (d["AL16"].value, d["AS16"].value) == (worm.base_price, sized.chosen("2").gearbox.ma)
    assert d["AR15"].value is None and d["AR16"].value is None


def test_totals_stay_formulas_so_a_hand_edit_carries_through(sized: SizingSession) -> None:
    wb = book(sized)
    q, d = wb["Quotation"], wb["Detail"]
    for r in (15, 16, 17):
        assert d[f"AM{r}"].value == f'=IF(AND(T{r}<>"",COUNT(AK{r},AL{r})=2),ROUND(AL{r}*AK{r},0),"")'
    assert (d["AF19"].value, d["AK19"].value) == ("Base", "=SUM(AK15:AK17)")
    assert d["AM19"].value == '=IF(COUNT(AM15:AM17)=ROWS(AM15:AM17),SUM(AM15:AM17),"PENDING")'
    assert (q["R18"].value, q["Y18"].value, q["T35"].value) == ("=Detail!AK19", "=Detail!AM19", "=Y18")
    assert d.print_area.replace("$", "").endswith("A1:AR19")
    for r in range(37, 50):
        assert q[f"Y{r}"].value == (
            f'=IF(COUNTA(A{r},C{r},R{r},T{r})=0,"",'
            f'IF(AND(C{r}<>"",COUNT(R{r},T{r})=2),ROUND(R{r}*T{r},0),"PENDING"))'
        )
    assert q["T50"].value == (
        '=IF(OR(COUNTIF(Y37:Y49,"PENDING")>0,COUNT(Y37:Y49)<>COUNTA(C37:C49)),'
        '"PENDING",SUM(Y37:Y49))'
    )
    assert q["T52"].value == '=IF(COUNT(T35,T50)=2,SUM(T35,T50),"PENDING")'
    assert [q[f"{c}{r}"].value for r in range(37, 50) for c in OPTION_CELLS] == [None] * 52   # 옵션이 없으면 옵션 줄은 빈 칸


def test_options_are_listed_on_the_one_page_quote_apart_from_the_base_price() -> None:
    """상세의 Base unit price는 물건 값(액추에이터 + 기어)이고, 옵션은 1쪽의 OPTIONS에 한 줄씩 표시한다."""
    s = session([GATE, MODULATING, {**MODULATING, "A": 3, "B": "CV-103", "C": 1, "I": 100}])
    wb = book(s)
    q, d = wb["Quotation"], wb["Detail"]
    quotes = [s.quote(i) for i in "123"]
    assert [s.final(i).name for i in "23"] == ["MA02/F14/2.2kW/43RPM/MODULATING", "MA02/F14/1.5kW/43RPM/MODULATING"]
    assert [d[f"AL{r}"].value for r in (15, 16, 17)] == [3933750, round(2397000 * 1.25), round(2282000 * 1.25)]
    assert quotes[1].unit_price == round(2397000 * 1.25) + 250000                         # 제안가 = 물건 값 + 옵션 값
    option_price = quotes[1].unit_price - quotes[1].base_price
    assert [q[f"{c}37"].value for c in OPTION_CELLS] == [1, "PCU — 비례제어 (PCU)", 4, option_price]   # 수량 3 + 1
    assert d["AP16"].value == d["AP17"].value == "PCU"
    assert [q[f"{c}{r}"].value for r in range(38, 50) for c in OPTION_CELLS] == [None] * 48  # 남는 옵션 줄은 빈 칸
    assert q.max_row == 61 and "SUM(Y37:Y49)" in q["T50"].value
    assert sum(x.base_price * x.quantity for x in quotes) + 250000 * 4 == sum(x.amount for x in quotes)   # 두 표의 합 = 금액의 합
    assert s.quotation_notes() == []


def test_an_option_priced_by_size_gets_a_row_per_price(tmp_path: Path) -> None:
    master = edited_prices(tmp_path, lambda wb: wb["OptionPrices"].append(["PCU", "MA03", 120000]))
    s = session([MODULATING, {**MODULATING, "A": 3, "B": "CV-103", "C": 1, "I": 300}], master)
    q = book(s)["Quotation"]
    assert [s.chosen(i).speed.size for i in "23"] == ["MA02", "MA03"]
    assert [[q[f"{c}{r}"].value for c in OPTION_CELLS] for r in (37, 38, 39)] == \
        [[1, "PCU — 비례제어 (PCU) · MA02", 3, 250000], [2, "PCU — 비례제어 (PCU) · MA03", 1, 150000], [None] * 4]


def test_a_line_without_a_match_or_a_price_is_listed_and_reported(sized: SizingSession) -> None:
    d = book(sized)["Detail"]
    assert (d["B17"].value, d["T17"].value, d["AL17"].value, d["AR17"].value) == ("GV-103", None, None, "No match")
    assert sized.quotation_notes() == ["Line 3 GV-103: No match — 단가 없이 포함됨"]
    sized.apply_settings(sized.settings.with_(voltage_v=500.0))                           # 500 V → HV600 옵션, 가격 행 없음
    sized.match()
    wb = book(sized)
    q, d = wb["Quotation"], wb["Detail"]
    assert (d["T15"].value, d["AL15"].value, d["AR15"].value) == ("MA03", 3933750, None)  # 옵션 값을 몰라도 물건 값은 실린다
    assert [q[f"{c}37"].value for c in OPTION_CELLS] == [1, "HV600 — 고전압 500–600 VAC · Price not available", 2, None]
    assert sized.quote("1").unit_price is None                                            # 제안가(화면 · 데이터시트)는 미확인 그대로다
    assert sized.quotation_notes() == ["Line 3 GV-103: No match — 단가 없이 포함됨",
                                       "Option HV600: 가격 없음 — OPTION PRICE에 단가 빈 칸으로 포함됨 (Line 1)"]


def test_a_line_without_the_base_price_says_so(tmp_path: Path) -> None:
    """물건 값(액추에이터 · 기어)을 모르는 줄은 단가가 빈 칸이고 Remark에 적힌다. 아는 옵션 값은 그대로 실린다."""
    def blank(prices) -> None:
        for row in prices["ActuatorPrices"].iter_rows(min_row=3):
            row[2].value = None

    s = session([MODULATING], edited_prices(tmp_path, blank))
    wb = book(s)
    q, d = wb["Quotation"], wb["Detail"]
    assert (d["T15"].value, d["AL15"].value, d["AR15"].value) == (s.chosen("2").speed.size, None, "Price not available")
    assert [q[f"{c}37"].value for c in OPTION_CELLS] == [1, "PCU — 비례제어 (PCU)", 3, 250000]
    assert s.quotation_notes() == [f"Line 2 CV-102: 가격 없음 ({s.final('2').cost.lines[0].item}) — 단가 빈 칸으로 포함됨"]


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


def test_edited_prices_require_reload_and_match_before_quoting(tmp_path: Path) -> None:
    master = shutil.copytree(EXAMPLE_MASTER, tmp_path / "master")
    s = session([GATE], master)
    before = book(s)["Detail"]["AL15"].value
    prices = load_workbook(master / "prices.xlsx")
    for row in prices["Customers"].iter_rows(min_row=3):
        if row[1].value:
            row[1].value *= 2
    prices.save(master / "prices.xlsx")
    assert "prices.xlsx" in s.quotation_blocked()
    with pytest.raises(ValueError, match="Reload"):
        s.quotation()
    s.reload_master()
    assert "Match" in s.quotation_blocked()
    assert s.match() and book(s)["Detail"]["AL15"].value == before * 2


def test_no_quotation_before_match_or_without_the_form(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert s.quotation_blocked() == "사이징된 줄 없음 — [Match] 먼저 실행"
    with pytest.raises(ValueError, match="사이징된 줄 없음"):
        s.quotation()
    s.match()
    assert s.quotation_blocked() is None
    monkeypatch.setenv(ENV_TEMPLATES, str(tmp_path))
    assert s.quotation_blocked() == f"견적서 양식 없음: {tmp_path / 'quotation.xlsx'}"


def test_no_quotation_when_every_line_is_no_match_and_no_placeholder_name_in_the_subject() -> None:
    """Match는 돌았는데 맞는 조합이 하나도 없으면 "[Match] 먼저 실행"가 아니라 그 까닭을 말한다.
    이름을 주지 않은 배치의 자리 표시(New batch)는 견적서 SUBJECT에 싣지 않는다 — 이름을 준 배치는 그 이름이 실린다."""
    s = SizingSession()
    s.import_batch(batch_bytes([{**GATE, "I": 50000}]), "big.xlsx")
    s.match()
    assert s.line_status("1") == "No match"
    assert s.quotation_blocked() == "조건에 맞는 조합이 있는 줄 없음 (모든 줄이 No match) — 견적서에 포함할 줄 없음"

    def subject(session: SizingSession) -> list:
        return [v for v in values(load_workbook(BytesIO(session.quotation(TODAY)))) if v in ("New batch", "펌프장 밸브")]

    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    s.match()
    assert s.project.name == "New batch" and subject(s) == []
    s.project.name = "펌프장 밸브"
    assert subject(s) != []


def test_a_line_that_was_not_matched_blocks_the_quotation_and_is_blank_in_the_datasheet(sized: SizingSession) -> None:
    """[Match]를 돌리지 않은 줄은 "No match"가 아니다(SST의 Capture 상태) — 데이터시트는 Output 칸이 비고 알리며, 견적서는 막는다."""
    assert sized.datasheet_notes() == [] and sized.quotation_blocked() is None
    sized.edit_cell("2", "seating_torque_nm", 600)                                        # 줄을 고치면 그 줄은 Not sized다
    assert sized.quotation_blocked() == "Match를 실행하지 않은 줄 있음 (Line 2) — [Match] 먼저 실행"
    with pytest.raises(ValueError, match="Match를 실행하지 않은 줄"):
        sized.quotation(TODAY)
    assert sized.datasheet_notes() == ["Match를 실행하지 않은 줄(Line 2)은 Output 칸이 빈 채로 출력됨 — [Match] 먼저 실행"]
    wb = load_workbook(BytesIO(sized.datasheet()))
    table, internal = wb["Table"], wb["Item & price"]
    assert [table[f"W{FIRST_ROW + i}"].value for i in range(3)] == [sized.chosen("1").name, None, "No match"]
    assert not [c.value for c in table[FIRST_ROW + 1][22:55] if c.value is not None]      # W–BC가 모두 빈 칸
    assert [internal[f"C{4 + i}"].value for i in range(3)] == [sized.chosen("1").status.text, "Not sized", "No match"]
    sized.match()
    assert sized.quotation_blocked() is None and sized.datasheet_notes() == []


def test_a_blank_quantity_blocks_the_quotation_and_gives_no_amount() -> None:
    """빈 칸 = 미확인 — 수량 1로 금액을 내지 않는다. 화면 금액은 빈 칸이고 견적서는 그 줄을 알리며 막는다."""
    s = session([GATE, MODULATING])
    s.edit_cell("2", "quantity", "")                                                      # 수량은 사이징에 들지 않는다 — 결과는 그대로다
    assert s.project.lines[1].quantity is None and s.chosen("2") is not None
    assert s.quotation_blocked() == "Quantity가 빈 줄 있음 (Line 2) — 수량 입력 필요"
    with pytest.raises(ValueError, match="Quantity가 빈 줄"):
        s.quotation(TODAY)
    item = s.proposal("2")
    assert item["proposal"] is not None and (item["quantity"], item["amount"]) == (None, None)
    assert load_workbook(BytesIO(s.datasheet()))["Item & price"]["L5"].value is None      # 데이터시트는 나온다 — 금액 칸이 빈다
    s.edit_cell("2", "quantity", 3)
    assert s.quotation_blocked() is None and s.proposal("2")["amount"] == item["proposal"] * 3
    s.edit_cell("1", "quantity", "")                                                      # 격자에서 지워도 같다
    assert s.quotation_blocked() == "Quantity가 빈 줄 있음 (Line 1) — 수량 입력 필요" and s.chosen("1") is not None


def test_text_that_starts_with_an_equals_sign_stays_text_and_control_characters_are_dropped() -> None:
    """"="로 시작하는 태그 · 머리말이 수식이 되면 엑셀이 파일을 못 연다 — 글로 쓴다. 엑셀이 못 받는 제어 문자는 뺀다."""
    s = session([GATE])
    s.edit_cell("1", "valve_tag", "=1+")
    s.edit_cell("1", "valve_class", "15\x0b0#")
    s.apply_settings(s.settings, {"description": "=cmd|x"})
    s.match()
    for content, sheet, tag, description in ((s.datasheet(), "Table", f"B{FIRST_ROW}", "I3"), (s.quotation(TODAY), "Detail", "B15", None)):
        wb = load_workbook(BytesIO(content))
        cell = wb[sheet][tag]
        assert (cell.value, cell.data_type) == ("=1+", "s")
        if description:
            assert (wb[sheet][description].value, wb[sheet][description].data_type) == ("=cmd|x", "s")
        assert "150#" in values(wb) and not [v for v in values(wb) if isinstance(v, str) and "\x0b" in v]
    q = load_workbook(BytesIO(s.quotation(TODAY)))["Quotation"]
    assert (q["F13"].value, q["F13"].data_type) == ("=cmd|x", "s")
    with ZipFile(BytesIO(s.quotation(TODAY))) as z:                                       # 양식의 수식은 그대로 수식이다
        assert "<f>" in z.read("xl/worksheets/sheet2.xml").decode("utf-8")


def test_a_line_id_is_written_as_it_was_typed() -> None:
    """Line ID "007"이 7이 되지 않고, 숫자처럼 보이는 글자("²")에서 멈추지 않는다."""
    s = session([{**GATE, "A": "007"}, {**GATE, "A": "²", "B": "GV-102"}, {**GATE, "A": 12, "B": "GV-103"}])
    d = book(s)["Detail"]
    assert [d[f"A{15 + i}"].value for i in range(3)] == ["007", "²", 12]
    assert s.add_line() == "13"


def test_long_line_ids_stay_distinct_past_excels_15_digits() -> None:
    ids = ["123456789012345", "1234567890123456", "12345678901234567", "12345678901234568"]
    detail = book(session([{**GATE, "A": i} for i in ids]))["Detail"]
    assert [detail[f"A{15 + i}"].value for i in range(len(ids))] == [int(ids[0]), *ids[1:]]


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


def test_the_output_setting_torque_cells_take_the_torque_switch_setting(sized: SizingSession, tmp_path: Path,
                                                                        monkeypatch: pytest.MonkeyPatch) -> None:
    """양식의 OUTPUT SETTING TORQUE 두 칸(Z · AA)에 이름을 적으면 필요 설정(% · 토크)이 찍힌다. 상한도 이름이 있다.
    직결 = 요구 600 ÷ 모터 최대 616, 웜 = 요구 540 ÷ MA 13.4 ÷ 모터 최대 75. 맞는 것이 없는 줄은 빈 칸이다."""
    monkeypatch.setenv(ENV_TEMPLATES, str(tmp_path))
    edited_form(tmp_path, **{"Detail!Z15": "{{line.setting_torque_pct}}", "Detail!AA15": "{{line.setting_torque}}",
                             "Detail!AN15": "{{line.setting_torque_max_pct}}", "Detail!AO15": "{{line.setting_torque_max}}"})
    d = book(sized)["Detail"]
    assert [d[f"{c}15"].value for c in ("Z", "AA", "AN", "AO")] == [97.4, 600, 100, 616]
    assert [d[f"{c}16"].value for c in ("Z", "AA", "AN", "AO")] == [53.7, 40.3, 77.5, 58.1]
    assert [d[f"{c}17"].value for c in ("Z", "AA", "AN", "AO")] == [None] * 4
    assert [book(sized)["Detail"][f"{c}15"].value for c in ("Z", "AA")] != [None, None]
    monkeypatch.delenv(ENV_TEMPLATES)
    assert [book(sized)["Detail"][f"{c}16"].value for c in ("Z", "AA")] == [None, None]   # 저장소의 양식에는 아직 이름이 없다 — 빈 칸


def test_the_quotation_takes_the_turns_that_were_sized_and_the_stem_values(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """견적서의 `number_of_turns`는 사이징에 쓴 Turns다 — 적지 않았으면 Stroke length ÷ (Stem pitch × Stem starts).
    스템 값도 이름이 있다(`stem_pitch`는 Batch 길이 단위 · `stem_starts`)."""
    monkeypatch.setenv(ENV_TEMPLATES, str(tmp_path))
    edited_form(tmp_path, **{"Detail!AN15": "{{line.number_of_turns}}", "Detail!AO15": "{{line.stem_pitch}}",
                             "Detail!AP15": "{{line.stem_starts}}", "Detail!AQ15": "{{line.stroke_length}}"})
    s = session([{**GATE, "O": None, "P": 420, "BX": 7, "BY": 2}, {**GATE, "A": 2, "B": "GV-102"}])
    d = book(s)["Detail"]
    assert [d[f"{c}15"].value for c in ("AN", "AO", "AP", "AQ")] == [30, 7, 2, 420]
    assert [d[f"{c}16"].value for c in ("AN", "AO", "AP", "AQ")] == [30, None, None, None]     # Turns를 적은 줄
