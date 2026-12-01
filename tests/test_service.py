"""SizingSession — 화면과 명령줄의 유일한 입구 (docs/DESIGN.md 화면, 2026-12-01 '엑셀은 밸브 데이터 입력에만').

- 엑셀은 가져오기만 한다. 프로젝트(일반 설정·밸브 줄·고른 모델·최종 단가)는 프로젝트 파일(JSON)에 자동 저장된다.
- choose는 그 태그만 다시 고르고 독립 검증·가격을 다시 낸다. set_price는 사이징을 다시 돌리지 않는다.
- 프로젝트를 다시 열면 결과를 다시 돌리고, 고른 모델·단가·설정·줄 편집이 그대로 남는다.
"""
import io
import json
import shutil

import openpyxl
import pytest

from size import main
from sizing.output import catalog_status
from sizing.output.result_sheets import BANNER
from sizing.service import (NoProject, SessionError, SizingSession, StaleResults, price_value, setting_value,
                            typed_value)
from tests.helpers import FIX, fixture_settings


def _copy(tmp_path, name="part_turn_project.xlsx"):
    d = tmp_path / "바탕 화면" / "업무 폴더"           # 한글·공백 경로
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"프로젝트 #1 {name}"
    shutil.copy(FIX / name, p)
    return p


def _session(tmp_path) -> SizingSession:
    return SizingSession.for_screen(tmp_path / "home")


@pytest.fixture
def pt(tmp_path):
    src = _copy(tmp_path)
    s = _session(tmp_path)
    s.import_path(f'"{src}"')                         # 탐색기 '경로로 복사'의 따옴표
    s.set_settings(fixture_settings("part_turn_project.xlsx"))
    s.run()
    return s, src


def _tid(s, model):
    return next(r["tag_id"] for r in s.result_rows() if r["Model"] == model)


# ---------------------------------------------------------------- 프로젝트 없이
def test_session_without_project(tmp_path, repo):
    s = SizingSession.for_screen(tmp_path / "a", repo=repo)
    st = s.data_status()
    assert st.blanks == catalog_status.collect(repo).stats["requests"]
    assert "NOAH ICO 2026" in st.price_book and "보충표 42키" in st.supplement and "1.25" in st.terms
    assert "sales.db so_domestic" in st.history                       # conftest의 시험용 DB
    view = s.catalog_view("actuator_na")
    assert len(view.values) == view.total_rows == 16
    only = s.catalog_view("actuator_na", ["NOAH 기술"])
    assert 0 < len(only.values) < 16 and any(f for row in only.fills for f in row)
    wb = openpyxl.load_workbook(io.BytesIO(s.request_workbook()))
    assert "NOAH 영업 요청" in wb.sheetnames
    tpl = openpyxl.load_workbook(io.BytesIO(s.blank_template()))
    assert tpl.sheetnames == ["Part-turn", "Multi-turn", "설명"]
    assert not s.has_project and s.recent_projects() == []
    with pytest.raises(NoProject):
        s.lines_table("PT")


@pytest.mark.parametrize("name, why", [("x.xlsm", ".xlsx 엑셀만"), ("없는 파일.xlsx", "파일이 없다"),
                                       ("~$잠금.xlsx", "잠금 파일"), ("", "비었다")])
def test_import_rejects(tmp_path, name, why):
    s = _session(tmp_path)
    with pytest.raises(SessionError, match=why):
        s.import_path(str(tmp_path / name) if name else "")
    assert not s.has_project


# ---------------------------------------------------------------- 가져오기 = 새 프로젝트, 엑셀은 읽기만
def test_import_creates_a_project_and_never_writes_the_excel(pt, tmp_path):
    s, src = pt
    before = (FIX / "part_turn_project.xlsx").read_bytes()
    assert src.read_bytes() == before
    info = s.project_info()
    assert info["path"].parent == tmp_path / "home" / "projects" and info["path"].exists()
    assert info["counts"] == {"PT": 10, "MT": 0} and info["source"] == src.name
    saved = json.loads(info["path"].read_text(encoding="utf-8"))
    assert saved["settings"]["pt_sf"] == 1.3 and len(saved["lines"]) == 10 and saved["source"]["sha256"]
    s.choose(_tid(s, "NA038"), "NA050")
    assert src.read_bytes() == before                                  # 엑셀은 그대로
    assert s.recent_projects()[0]["path"] == info["path"]


def test_legacy_workbook_seeds_the_settings(tmp_path):
    s = _session(tmp_path)
    msg = s.import_path(_copy(tmp_path, "ma72_project.xlsx"))
    assert "Multi-turn 72줄" in msg and "옛 Project 시트" in msg
    v = s.settings_values()
    assert v["mt_preset"] == "NOAH MOV 관행" and v["power"] == "380V 3상 60Hz"
    assert s.loaded.project.policy_multi.sf == 1.5


def test_import_into_an_open_project_keeps_its_settings(pt, tmp_path):
    s, _src = pt
    path = s.path
    msg = s.import_path(_copy(tmp_path, "ma72_project.xlsx"))          # 옛 워크북이지만 설정은 이 프로젝트 것
    assert "Project 시트는 읽지 않았다" in msg and s.path == path
    assert s.settings_values()["pt_sf"] == 1.3 and s.settings_values()["mt_preset"] == "미지정"
    assert s.project_info()["counts"] == {"PT": 0, "MT": 72} and s.stale


# ---------------------------------------------------------------- choose
def test_choose_alternative_then_back(pt):
    s, _ = pt
    tid = _tid(s, "NA038")
    i = s._index[tid]
    others = {j: sel for j, sel in enumerate(s.selections) if j != i}
    alt = s.selections[i].alternatives[0].label
    sel = s.choose(tid, alt)
    assert sel.best.label == alt and sel.chosen_by_user and s.verifications[i].selection == alt
    assert all(s.selections[j] is sel_ for j, sel_ in others.items())   # 다른 태그는 그대로
    assert s.detail(tid).model == alt and s.state["decisions"][tid] == {"selected": alt}
    s.choose(tid, None)
    assert s.selections[i].best.label == "NA038" and tid not in s.state["decisions"]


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
    t = s.lines_table("PT")
    s.apply_line_edits("PT", t.revision, {0: {"Q'ty": "3"}})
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
    assert s.state["decisions"][tid] == {"final_price": 480000}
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


# ---------------------------------------------------------------- 프로젝트 파일: 다시 열면 그대로
def test_reopen_keeps_settings_lines_and_decisions(pt, tmp_path):
    s, _ = pt
    tid = _tid(s, "NA038")
    s.choose(tid, "NA050")
    s.set_price(tid, 1_234_000)
    t = s.lines_table("PT")
    s.apply_line_edits("PT", t.revision, {1: {"Remark": "화면에서 고쳤다"}})
    s.set_settings({"customer": "에스제이브이"})
    again = _session(tmp_path)
    again.open_project(s.path)                                   # 결과는 저장하지 않으니 열 때 다시 돈다
    assert not again.stale and again.settings_values()["customer"] == "에스제이브이"
    sel = again.selections[again._index[tid]]
    assert sel.best.label == "NA050" and sel.chosen_by_user and sel.tag.decision.final_unit_price == 1_234_000
    assert again.lines_table("PT").rows[1].values["Remark"] == "화면에서 고쳤다"


def test_download_and_upload_a_project(pt, tmp_path):
    s, _ = pt
    s.choose(_tid(s, "NA038"), "NA050")
    other = SizingSession.for_screen(tmp_path / "다른 PC")
    path = other.open_project_bytes(s.project_file_name(), s.project_bytes())
    assert path.parent == tmp_path / "다른 PC" / "projects" and path.exists()      # 올린 파일의 사본에서 작업
    assert [r["Model"] for r in other.result_rows()] == [r["Model"] for r in s.result_rows()]
    with pytest.raises(SessionError, match="프로젝트 파일이 아니다"):
        other.open_project_bytes("x.json", b'{"format": "x"}')


def test_autosave_failure_is_reported_not_raised(pt, monkeypatch):
    s, _ = pt

    def locked(a, b):
        raise PermissionError(32, "다른 프로세스가 사용 중")
    monkeypatch.setattr("sizing.repository.os.replace", locked)
    monkeypatch.setattr("sizing.repository.time.sleep", lambda _s: None)
    s.choose(_tid(s, "NA038"), "NA050")
    assert "열려 있거나" in s.project_info()["error"]


def test_export_results_is_a_new_workbook(pt):
    s, src = pt
    wb = openpyxl.load_workbook(io.BytesIO(s.export_results_bytes()))
    assert wb.sheetnames == ["선정", "검증", "대안", "빈 칸", "가격"]
    assert wb["선정"]["A1"].value == BANNER
    assert s.result_file_name().endswith(".xlsx") and src.read_bytes() == (FIX / "part_turn_project.xlsx").read_bytes()


# ---------------------------------------------------------------- 일반 설정
def test_settings_fields_and_set_settings(pt):
    s, _ = pt
    assert [f["key"] for f in s.settings_fields("pt")][0] == "pt_families"
    fam = s.settings_fields("pt")[0]
    assert fam["kind"] == "families" and fam["labels"]["NA"] == "NA 직결"
    with pytest.raises(SessionError, match="숫자가 아니다"):
        s.set_settings({"pt_sf": "abc"})
    with pytest.raises(SessionError, match="밖이다"):
        s.set_settings({"pt_shortfall_tol": 10})
    with pytest.raises(SessionError, match="하나 이상"):
        s.set_settings({"pt_families": []})
    with pytest.raises(SessionError, match="전원"):
        s.set_settings({"power": "440V"})                     # 상이 없다
    assert not s.stale                                          # 실패하면 아무것도 바꾸지 않는다
    assert s.set_settings({"pt_families": ["SA"], "power": "440V 3상 60Hz"}) == 2 and s.stale
    assert s.loaded.project.pt_families == {"SA"} and s.settings_values()["pt_families"] == "SA"
    summary = "\n".join(s.settings_summary())
    assert "440V 3상 60Hz" in summary and "Part-turn 계열: SA 직결" in summary and "SF 1.3" in summary
    s.run()
    assert all(r["Model"] is None or r["Model"].startswith("SA") for r in s.result_rows())   # NA는 후보가 아니다


@pytest.mark.parametrize("key, v, want", [("pt_sf", "1.3", 1.3), ("pt_sf", "", None), ("hz", 50, 50),
                                          ("pt_families", "na, ma+worm", "NA, MA+WORM"), ("customer", "  A  B ", "A B")])
def test_setting_value(key, v, want):
    assert setting_value(key, v) == want


# ---------------------------------------------------------------- 밸브 줄 편집
def test_typed_value():
    assert typed_value("op_time", "< 15") == "< 15" and typed_value("op_time", "30") == 30
    assert typed_value("torque_nm", "250") == 250 and typed_value("torque_nm", "1,250.5") == 1250.5
    assert typed_value("tag", "007") == "007" and typed_value("ser", "3", original=2) == 3
    assert typed_value("torque_nm", "abc") == "abc"                    # 해석기가 [오류]로 알린다
    assert typed_value("remark", "") is None and typed_value("remark", float("nan")) is None
    assert typed_value("remark", "  ") is None and typed_value("type", "<NA>") is None


def test_apply_line_edits(pt):
    s, _ = pt
    t = s.lines_table("PT")
    assert len(t.rows) == 10 and "전원 (공통과 다를 때)" in t.columns and "[결정] Selected Model" not in t.columns
    first, second = t.rows[0].line, t.rows[1].line
    n = s.apply_line_edits("PT", t.revision,
                           edited_rows={0: {"Required Operating time (sec)": "< 15", "Torque (N.m)": "250"}},
                           added_rows=[{"Tag No": "NEW-1", "Type": "GATE", "Torque (N.m)": "100"}, {"Tag No": ""}],
                           deleted_rows=[1])
    assert n > 0 and s.stale
    lines = {l["row"]: l["values"] for l in s.state["lines"] if l["kind"] == "PT"}
    assert lines[first]["op_time"] == "< 15" and lines[first]["torque_nm"] == 250
    assert second not in lines                                          # 지운 줄
    t2 = s.lines_table("PT")
    new = next(r for r in t2.rows if r.values["Tag No"] == "NEW-1")
    assert new.line == max(r.line for r in t.rows) + 1
    assert any("multi-turn 밸브다" in e and "Part-turn 시트대로" in e for e in new.issues)   # 시트가 분류한다
    assert len(t2.rows) == 10                                           # 하나 지우고 하나 더했다
    with pytest.raises(SessionError, match="낡았다"):
        s.apply_line_edits("PT", t.revision, {0: {"Q'ty": "2"}})
    assert s.apply_line_edits("PT", t2.revision, {0: {"Required Operating time (sec)": "< 15"}}) == 0   # 같은 값


# ---------------------------------------------------------------- 명령줄과 같다
@pytest.mark.parametrize("name", ["part_turn_project.xlsx", "ma72_project.xlsx"])
def test_session_matches_cli(tmp_path, capsys, name):
    src = _copy(tmp_path, name)
    out = tmp_path / "cli.xlsx"
    args = [str(src), "--out", str(out)]
    settings = fixture_settings(name)
    if settings:
        sp = tmp_path / "settings.json"
        sp.write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
        args += ["--settings", str(sp)]
    assert main(args) == 0
    ws = openpyxl.load_workbook(out)["선정"]
    header = [c.value for c in ws[4]]
    cli = {(r[0], r[1]): (r[header.index("Model")], r[header.index("판정")])
           for r in ws.iter_rows(min_row=5, values_only=True) if r[0]}
    s = _session(tmp_path)
    s.import_path(src)
    s.set_settings(settings)
    s.run()
    screen = {(r["시트"], r["행"]): (r["Model"], r["판정"]) for r in s.result_rows()}
    assert screen == cli
