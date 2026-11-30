"""SizingSession — 화면과 명령줄의 유일한 입구 (docs/DESIGN.md 화면, 2026-11-30 '사본에서 작업').

- 원본은 읽기만 하고 자동 저장 폴더의 사본에서 작업한다. 원본은 save_to_source()에서만 바뀐다.
- choose는 그 태그만 다시 고르고 독립 검증·가격을 다시 낸다. set_price는 사이징을 다시 돌리지 않는다.
- 저장하면 바꾼 칸(결정 열·편집한 입력·상수)만 다르고 나머지 입력 칸은 원본과 같다.
"""
import shutil

import openpyxl
import pytest

from size import main
from sizing import workbook_schema as W
from sizing.output import catalog_status
from sizing.service import (NoWorkbook, SessionError, SizingSession, SourceChanged, StaleResults, WorkbookLocked,
                            price_value, typed_value)
from tests.helpers import FIX

INPUT_SHEETS = (W.SHEET_PROJECT, W.SHEET_MT, W.SHEET_PT)


def _values(path, sheets=INPUT_SHEETS):
    wb = openpyxl.load_workbook(path)
    return {s: [[c.value for c in row] for row in wb[s].iter_rows()] for s in sheets}


def _diff(a, b) -> list[tuple]:
    out = []
    for s in a:
        for r, (ra, rb) in enumerate(zip(a[s], b[s]), 1):
            for c, (va, vb) in enumerate(zip(ra, rb), 1):
                if va != vb:
                    out.append((s, r, c, va, vb))
        if len(a[s]) != len(b[s]):
            out.append((s, "행 수", len(a[s]), len(b[s])))
    return out


def _copy(tmp_path, name="part_turn_project.xlsx"):
    d = tmp_path / "바탕 화면" / "업무 폴더"           # 한글·공백 경로
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"프로젝트 #1 {name}"
    shutil.copy(FIX / name, p)
    return p


@pytest.fixture
def pt(tmp_path):
    src = _copy(tmp_path)
    s = SizingSession.for_screen(tmp_path / "autosave")
    s.open(f'"{src}"')                                 # 탐색기 '경로로 복사'의 따옴표
    s.run()
    return s, src


def _tid(s, model):
    return next(r["tag_id"] for r in s.result_rows() if r["Model"] == model)


# ---------------------------------------------------------------- 워크북 없이
def test_session_without_workbook(tmp_path, repo):
    s = SizingSession.for_screen(tmp_path / "a", repo=repo)
    st = s.data_status()
    assert st.blanks == catalog_status.collect(repo).stats["requests"]
    assert "NOAH ICO 2026" in st.price_book and "보충표 42키" in st.supplement and "1.25" in st.terms
    assert "sales.db so_domestic" in st.history                       # conftest의 시험용 DB
    view = s.catalog_view("actuator_na")
    assert len(view.values) == view.total_rows == 16
    only = s.catalog_view("actuator_na", ["NOAH 기술"])
    assert 0 < len(only.values) < 16 and any(f for row in only.fills for f in row)
    wb = openpyxl.load_workbook(__import__("io").BytesIO(s.request_workbook()))
    assert "NOAH 영업 요청" in wb.sheetnames
    assert s.blank_template()[:2] == b"PK"
    with pytest.raises(NoWorkbook):
        s.input_table(W.SHEET_PT)


@pytest.mark.parametrize("name, why", [("x.xlsm", ".xlsx 워크북만"), ("없는 파일.xlsx", "파일이 없다"),
                                       ("~$잠금.xlsx", "잠금 파일"), ("", "비었다")])
def test_open_rejects(tmp_path, name, why):
    s = SizingSession.for_screen(tmp_path / "a")
    with pytest.raises(SessionError, match=why):
        s.open(str(tmp_path / name) if name else "")


def test_open_works_on_a_copy(pt, tmp_path):
    s, src = pt
    before = src.read_bytes()
    assert s.source == src and s.path.parent == tmp_path / "autosave" and s.path.read_bytes() == before
    s.choose(_tid(s, "NA038"), "NA050")
    assert src.read_bytes() == before                                  # 원본은 그대로
    assert openpyxl.load_workbook(s.path)[W.SHEET_PT].cell(3, 22).value == "NA050"   # 사본에 자동 저장
    assert not set(W.RESULT_SHEETS) & set(openpyxl.load_workbook(s.path).sheetnames)
    recent = s.recent_autosaves()
    assert recent[0]["path"] == s.path and recent[0]["source"] == str(src)


# ---------------------------------------------------------------- choose
def test_choose_alternative_then_back(pt, tmp_path):
    s, src = pt
    tid = _tid(s, "NA038")
    i = s._index[tid]
    others = {j: sel for j, sel in enumerate(s.selections) if j != i}
    alt = s.selections[i].alternatives[0].label
    sel = s.choose(tid, alt)
    assert sel.best.label == alt and sel.chosen_by_user and s.verifications[i].selection == alt
    assert all(s.selections[j] is sel_ for j, sel_ in others.items())   # 다른 태그는 그대로
    assert s.detail(tid).model == alt and s.changed_cells == 1
    s.choose(tid, None)
    assert s.selections[i].best.label == "NA038" and s.changed_cells == 0
    out = s.save(tmp_path / "out.xlsx")
    assert _diff(_values(src), _values(out)) == []                     # 되돌리면 입력 시트가 원본과 같다


def test_choose_failing_model_fails_the_verifier(pt):
    s, _ = pt
    tid = _tid(s, "NA038")
    i = s._index[tid]
    weak = next(c.label for c in s.selections[i].rejected if c.label.startswith("NA0"))
    sel = s.choose(tid, weak)
    assert str(sel.status) == "❌ 불가" and not s.verifications[i].passed
    assert s.detail(tid).verify_text == "불충족"


def test_choose_rejects_unknown_label_and_stale_results(pt):
    s, _ = pt
    tid = _tid(s, "NA038")
    with pytest.raises(SessionError, match="후보가 아니다"):
        s.choose(tid, "NA999")
    t = s.input_table(W.SHEET_PT)
    s.apply_edits(W.SHEET_PT, t.revision, {0: {"Q'ty": "3"}})
    assert s.stale
    with pytest.raises(StaleResults):
        s.choose(tid, None)
    s.run()
    assert not s.stale and s.selections[0].tag.qty == 3


# ---------------------------------------------------------------- 단가
@pytest.mark.parametrize("v, want", [(1500000, 1500000), (1500000.0, 1500000), ("1,500,000", 1500000), ("", None),
                                     (None, None), (0, 0)])
def test_price_value(v, want):
    assert price_value(v) == want


@pytest.mark.parametrize("v", [-1, 1.5, float("nan"), float("inf"), "abc", True])
def test_price_value_rejects(v):
    with pytest.raises(SessionError):
        price_value(v)


def test_set_price_and_proposals(pt):
    s, _ = pt
    tid = _tid(s, "NA038")
    p = s.set_price(tid, "480,000")
    assert p.final_unit == 480000 and p.amount == 480000 * p.qty
    assert p.proposed_unit is not None and p.terms.multiplier == 1.25
    assert s.selections[s._index[tid]].tag.decision.final_unit_price == 480000
    with pytest.raises(SessionError):
        s.set_prices({tid: 1, _tid(s, "NA015"): -5})           # 하나라도 잘못이면 아무것도 바꾸지 않는다
    assert s.proposals()[s._index[tid]].final_unit == 480000
    n = s.accept_proposals()
    assert n > 0 and all(p.final_unit == p.proposed_unit for p in s.proposals()
                         if p.model and p.proposed_unit is not None and p.tag_id != tid)


def test_history_and_price_rows(pt):
    s, _ = pt
    na028 = next(p for p in s.proposals() if p.model == "NA028")
    assert [x.so_id for x in na028.history][:2] == ["SOD-2026-0003", "SOD-2026-0002"]   # 시험용 DB, 최근 순
    assert na028.last_sale.unit_price == 455000                 # 밸브 포함(맨 위)은 요약에서 뺀다
    rows = s.price_rows()
    assert len(rows) == 10 and rows[0]["tag_id"] == "pt-2"
    assert any("sales.db so_domestic" in line for line in s.price_header())
    hist = s.sales_history(na028.tag_id)
    assert hist[0]["단품"] == "밸브·부속 포함" and hist[0]["같은 구성"] == ""
    assert [(h["같은 구성"], h["구성"]) for h in hist[1:]] == [("✓", "기본"), ("✓", "기본")]    # 같은 모델·같은 구성
    assert na028.config == frozenset() and na028.history_counts == (2, 0, 0, 1)


# ---------------------------------------------------------------- 저장 범위
def test_save_writes_only_changed_cells(pt, tmp_path):
    s, src = pt
    tid = _tid(s, "NA038")
    s.choose(tid, "NA050")
    s.set_price(tid, 1_234_000)
    out = s.save(tmp_path / "out.xlsx")
    line = s.selections[s._index[tid]].tag.line
    diff = _diff(_values(src), _values(out))
    assert sorted((d[0], d[1], d[2]) for d in diff) == [(W.SHEET_PT, line, 22), (W.SHEET_PT, line, 23)]
    wb_src, wb_out = openpyxl.load_workbook(src), openpyxl.load_workbook(out)
    assert len(wb_out[W.SHEET_PT].data_validations.dataValidation) == len(wb_src[W.SHEET_PT].data_validations.dataValidation)
    assert [n for n in wb_out.sheetnames if n in W.RESULT_SHEETS] == list(W.RESULT_SHEETS)
    again = SizingSession(out)                                   # 명령줄처럼 다시 열어 돌린다
    again.load()
    again.run()
    sel = again.selections[again._index[tid]]
    assert sel.best.label == "NA050" and sel.chosen_by_user and sel.tag.decision.final_unit_price == 1_234_000


def test_save_to_source(pt):
    s, src = pt
    s.choose(_tid(s, "NA038"), "NA050")
    assert s.save_to_source() == src
    assert "가격" in openpyxl.load_workbook(src).sheetnames
    s.set_price(_tid(s, "NA050"), 500000)
    s.save_to_source()                                           # 우리가 쓴 원본에는 다시 쓸 수 있다


def test_source_changed_is_not_overwritten(pt):
    s, src = pt
    wb = openpyxl.load_workbook(src)
    wb[W.SHEET_PT].cell(2, 21).value = "엑셀에서 고쳤다"             # 연 뒤에 원본이 바뀌었다
    wb.save(src)
    before = src.read_bytes()
    with pytest.raises(SourceChanged):
        s.save_to_source()
    assert src.read_bytes() == before


def test_locked_target_keeps_the_original(pt, monkeypatch):
    s, src = pt
    before = src.read_bytes()

    def locked(a, b):
        raise PermissionError(32, "다른 프로세스가 사용 중")
    monkeypatch.setattr("sizing.repository.os.replace", locked)
    monkeypatch.setattr("sizing.repository.time.sleep", lambda _s: None)
    with pytest.raises(WorkbookLocked) as e:
        s.save_to_source()
    assert isinstance(e.value, PermissionError) and "열려 있거나" in str(e.value)
    assert src.read_bytes() == before and [p.name for p in src.parent.iterdir()] == [src.name]   # 임시 파일도 없다


# ---------------------------------------------------------------- 입력 편집
def test_typed_value():
    assert typed_value("op_time", "< 15") == "< 15" and typed_value("op_time", "30") == 30
    assert typed_value("torque_nm", "250") == 250 and typed_value("torque_nm", "1,250.5") == 1250.5
    assert typed_value("tag", "007") == "007" and typed_value("ser", "3", original=2) == 3
    assert typed_value("torque_nm", "abc") == "abc"                    # 해석기가 [오류]로 알린다
    assert typed_value("remark", "") is None and typed_value("remark", float("nan")) is None
    assert typed_value("remark", "  ") is None and typed_value("type", "<NA>") is None


def test_apply_edits(pt):
    s, _ = pt
    t = s.input_table(W.SHEET_PT)
    assert len(t.rows) == 10 and "[결정] Selected Model" not in t.columns and t.rows[0].motion == "part-turn"
    first, second = t.rows[0].line, t.rows[1].line
    n = s.apply_edits(W.SHEET_PT, t.revision,
                      edited_rows={0: {"Required Operating time (sec)": "< 15", "Torque (N.m)": "250"}},
                      added_rows=[{"Tag No": "NEW-1", "Type": "GATE", "Torque (N.m)": "100"}, {"Tag No": ""}],
                      deleted_rows=[1])
    assert n > 0 and s.stale
    g = s._grid
    col = {h: g.column(W.SHEET_PT, h) for h, _k in W.PT_COLUMNS}
    assert g.value(W.SHEET_PT, first, col["Required Operating time (sec)"]) == "< 15"
    assert g.value(W.SHEET_PT, first, col["Torque (N.m)"]) == 250
    assert all(g.value(W.SHEET_PT, second, c) is None for c in col.values())        # 지운 줄은 칸만 비운다
    t2 = s.input_table(W.SHEET_PT)
    new = next(r for r in t2.rows if r.values["Tag No"] == "NEW-1")
    assert new.line == max(r.line for r in t.rows) + 1 and new.wrong_sheet and new.motion == "multi-turn"
    assert any("multi-turn 밸브인데" in e for e in new.issues)
    assert len(t2.rows) == 10                                         # 하나 지우고 하나 더했다
    with pytest.raises(SessionError, match="낡았다"):
        s.apply_edits(W.SHEET_PT, t.revision, {0: {"Q'ty": "2"}})
    assert s.apply_edits(W.SHEET_PT, t2.revision, {0: {"Required Operating time (sec)": "< 15"}}) == 0   # 같은 값


def test_set_project_values_on_an_old_workbook(tmp_path):
    src = _copy(tmp_path, "ma72_project.xlsx")
    s = SizingSession.for_screen(tmp_path / "autosave")
    s.open(src)
    with pytest.raises(SessionError, match="밖이다"):
        s.set_project_values({"mt_shortfall_tol": 10})
    with pytest.raises(SessionError, match="숫자가 아니다"):
        s.set_project_values({"mt_sf": "abc"})
    assert s.changed_cells == 0
    labels = [r[0].value for r in openpyxl.load_workbook(src)[W.SHEET_PROJECT].iter_rows()]
    assert "Part-turn 부족 허용오차 (%)" not in labels                   # 칸이 생기기 전의 옛 워크북
    assert s.set_project_values({"pt_shortfall_tol": 1, "time_tol": 20}) == 3     # 라벨·값·설명 줄 하나
    assert s.loaded.project.policy_part.shortfall_tol == pytest.approx(0.01) and s.stale
    out = s.save(tmp_path / "ma72_out.xlsx")
    assert SizingSession(out).load().project.policy_part.shortfall_tol == pytest.approx(0.01)
    labels = [r[0].value for r in openpyxl.load_workbook(out)[W.SHEET_PROJECT].iter_rows()]
    assert "Part-turn 부족 허용오차 (%)" in labels                       # 옛 워크북에는 줄을 덧붙인다


def test_reopen_autosave_keeps_decisions(pt, tmp_path):
    s, src = pt
    tid = _tid(s, "NA038")
    s.choose(tid, "NA050")
    again = SizingSession.for_screen(tmp_path / "autosave")
    again.open_autosave(s.path)
    assert again.source == src and again.source_name == src.name
    tag = next(t for t in again.loaded.project.tags if t.line == s.selections[s._index[tid]].tag.line)
    assert tag.decision.selected == "NA050"


# ---------------------------------------------------------------- 명령줄과 같다
@pytest.mark.parametrize("name", ["part_turn_project.xlsx", "ma72_project.xlsx"])
def test_session_matches_cli(tmp_path, capsys, name):
    src = _copy(tmp_path, name)
    out = tmp_path / "cli.xlsx"
    assert main([str(src), "--out", str(out)]) == 0
    ws = openpyxl.load_workbook(out)["선정"]
    header = [c.value for c in ws[4]]
    cli = {(r[0], r[1]): (r[header.index("Model")], r[header.index("판정")])
           for r in ws.iter_rows(min_row=5, values_only=True) if r[0]}
    s = SizingSession.for_screen(tmp_path / "autosave")
    s.open(src)
    s.run()
    screen = {(r["시트"], r["행"]): (r["Model"], r["판정"]) for r in s.result_rows()}
    assert screen == cli
