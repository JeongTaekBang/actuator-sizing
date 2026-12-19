"""선정 검토 — 미리보기와 필터는 읽기 전용이고, 확인한 뒤에만 한 줄의 구성까지 함께 저장한다."""

from copy import deepcopy
from dataclasses import replace
from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.domain.requirement import Units
from sizing.project import Project
from sizing.service import SizingSession
from tests.conftest import GATE, batch_bytes


def saved_values(s: SizingSession) -> dict:
    """to_json을 부를 때마다 새로 찍히는 시각은 비교에서 뺀다."""
    return deepcopy({k: v for k, v in s.project.to_json().items() if k != "updated"})


@pytest.fixture
def batch() -> SizingSession:
    s = SizingSession()
    assert s.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "I": 2000, "K": 300, "Q": 120},
                                      {**GATE, "A": 3, "I": 300}]), "review.xlsx") == []
    s.set_input("2", "requires_gearbox", "Yes")
    s.match()
    return s


def test_compare_another_candidate_in_batch_units_without_changing_the_selection(batch: SizingSession) -> None:
    s = batch
    units = Units(torque="kgf.m", force="kgf")
    s.apply_settings(s.settings.with_(units=units))
    s.match(["1"])
    before = saved_values(s)
    revision = s.batch_revision
    matches = s.results["1"].matches
    original = [m.label for m in matches]
    shown = s.review_line("1", original[-1])
    current, second, compared = shown["candidates"]
    assert shown["preview"] == compared["key"] == original[-1]
    assert [current["key"], second["key"]] == original[:2]
    assert shown["target"] == 60 and shown["window"] == (30, 90)
    assert shown["thrust"] == units.rounded("force", 120, 3)
    assert current["margin"] == units.rounded("torque", 16)
    assert current["torque"] == units.rounded("torque", 616)
    assert compared["time_delta"] == pytest.approx(compared["stroke_time"] - current["stroke_time"])
    assert s.review_lines()[0]["need"] == units.rounded("torque", 600)
    assert current["checks"] and "Coupling dimension" in current["warnings"]
    assert [r["key"] for r in s.review_candidates("1")] == original[1:]
    assert s.review_line("1", original[0])["preview"] == original[0]
    assert [m.label for m in matches] == original and saved_values(s) == before and s.batch_revision == revision


def test_search_filters_and_target_distance_do_not_rerank_the_original_candidates(batch: SizingSession) -> None:
    s = batch
    matches = s.results["2"].matches
    same = s.review_candidates("2", "ma03 72.5RPM", same_gear=True)
    assert same and all("SB-V4M" in m["name"] and "72.5rpm" in m["name"] for m in same)
    expected = sorted(matches[1:], key=lambda m: abs(m.performance.stroke_time - 120))
    assert [m["key"] for m in s.review_candidates("2", nearest=True)] == [m.label for m in expected]
    assert s.review_candidates("2")[0]["key"] == matches[1].label
    assert s.review_candidates("3", tied=True, ok=True) == []
    assert [r["key"] for r in s.review_candidates("3", tied=True)] == ["MA02 1.5kW 56rpm"]


def test_tied_ok_is_visible_without_moving_it_ahead_of_the_engine_selection(batch: SizingSession) -> None:
    s = batch
    matches = s.results["1"].matches
    last = matches[-1]
    matches[-1] = replace(last, checks=(), rank=matches[0].rank)
    shown = s.review_line("1")
    assert shown["preview"] == last.label and shown["candidates"][-1]["key"] == last.label
    assert [m["key"] for m in s.review_candidates("1", tied=True, ok=True)] == [last.label]
    assert s.chosen("1") is matches[0] and not s.project.choices


def test_review_keeps_an_ok_line_with_unpriced_options_in_the_checklist(batch: SizingSession) -> None:
    s = batch
    matches = s.results["1"].matches
    matches[0] = replace(matches[0], checks=())
    assert not s.review_lines()[0]["attention"]
    s.set_options("1", {"EXP"})
    row = s.review_lines()[0]
    assert row["attention"] and row["price_missing"] and not row["technical"]
    assert "EXP" in row["notes"][0]
    assert [r["id"] for r in s.review_lines() if "Flange rating" in r["warnings"]] == ["3"]


def test_missing_multiplier_is_visible_before_and_after_apply(batch: SizingSession, monkeypatch: pytest.MonkeyPatch) -> None:
    s = batch
    monkeypatch.setattr(s.prices, "multiplier", lambda _: (None, "고객 배수 미확인"))
    key = s.review_line("1")["preview"]
    assert "고객 배수 미확인" in s.selection_preview("1", key)["missing"]
    s.apply_selection("1", key, s.batch_revision)
    assert "고객 배수 미확인" in s.review_lines()[0]["notes"][0]


def test_datasheet_and_quotation_follow_only_committed_changes_and_undo(batch: SizingSession) -> None:
    s = batch

    def exported() -> tuple[str, float]:
        data = load_workbook(BytesIO(s.datasheet()))["Table"]
        quote = load_workbook(BytesIO(s.quotation()))["Detail"]
        return data["W7"].value, quote["U15"].value

    before = ("MA03 F16 2.2kW 43rpm", 2.2)
    key = s.review_line("1")["preview"]
    plan = s.selection_preview("1", key)
    assert exported() == before
    s.apply_selection("1", key, s.batch_revision)
    assert exported() == (plan["new"], 3.7)
    s.undo_selection("1", s.batch_revision)
    assert exported() == before


@pytest.mark.parametrize("keep", [True, False])
def test_options_are_rechecked_before_applying_and_the_previous_configuration_can_be_restored(batch: SizingSession, keep: bool) -> None:
    s = batch
    s.set_input("1", "duty", "Modulating")
    s.match(["1"])
    s.set_options("1", {"EXP", "UNKNOWN"})
    s.set_handwheel("1", "top")
    before = saved_values(s)
    revision = s.batch_revision
    key = s.review_line("1")["preview"]
    plan = s.selection_preview("1", key, keep_options=keep)
    assert plan["handwheel"] == "top" and plan["unavailable"] == ["UNKNOWN"]
    assert plan["removed"] == ["PCU"] and plan["added"] == ["EXP", "UNKNOWN"]
    assert plan["after"] == (["EXP"] if keep else ["PCU"])
    assert bool([p for p in plan["problems"] if "PCU" in p]) is keep
    assert ("EXP" in plan["missing"]) is keep
    assert saved_values(s) == before and s.batch_revision == revision
    s.apply_selection("1", key, revision, keep_options=keep, reason="납기 확인")
    assert s.chosen("1").label == key and s.selected_options("1") == set(plan["after"])
    assert not s.project.handwheels and "납기 확인" in s.review_line("1")["change"]
    persisted = Project.load(s.project.path)
    assert persisted.choices["1"] == key and persisted.options == s.project.options
    assert "납기 확인" not in s.project.path.read_text(encoding="utf-8")
    s.undo_selection("1", s.batch_revision)
    assert saved_values(s) == before and not s.review_line("1")["change"]
    assert Project.load(s.project.path).handwheels == {"1": "top"}


def test_undo_restores_the_exact_flange_and_previous_choice_per_line(batch: SizingSession) -> None:
    s = batch
    s.set_flange("2", "F30")
    initial = s.chosen("2").name
    assert initial.endswith("F30") and "Flange rating" in s.review_lines()[1]["warnings"]
    key = s.review_line("2")["preview"]
    assert s.selection_preview("2", key)["flange"] == "F30"
    s.apply_selection("2", key, s.batch_revision)
    assert not s.project.flanges
    s.apply_selection("1", s.review_line("1")["preview"], s.batch_revision)
    s.apply_selection("2", s.review_line("2")["preview"], s.batch_revision)
    s.undo_selection("2", s.batch_revision)
    assert s.chosen("2").label == key
    s.undo_selection("2", s.batch_revision)
    assert s.chosen("2").name == initial and s.project.flanges == {"2": "F30"}
    assert s.project.inputs["2"]["requires_gearbox"] == "Yes"
    assert "2" not in s.project.choices and s.is_alternative("1")


def test_changed_lines_and_invented_candidates_cannot_be_applied(batch: SizingSession) -> None:
    s = batch
    revision = s.batch_revision
    key = s.review_line("1")["preview"]
    with pytest.raises(ValueError, match="Matched 결과에 없음"):
        s.apply_selection("1", "unknown", revision)
    with pytest.raises(ValueError, match="다른 후보"):
        s.apply_selection("1", s.chosen("1").label, revision)
    s.update_line("1", "seating_torque_nm", 400)
    with pytest.raises(ValueError, match="배치 변경"):
        s.apply_selection("1", key, revision)
    assert not s.project.choices and s.review_candidates("1") == []
    assert s.review_lines()[0]["attention"] and s.review_line("1")["candidates"] == []


def test_save_failure_does_not_discard_previous_choices_or_leave_a_false_undo(batch: SizingSession, monkeypatch: pytest.MonkeyPatch) -> None:
    s = batch
    s.set_flange("2", "F30")
    s.set_options("2", {"EXP"})
    before = saved_values(s)
    revision, key = s.batch_revision, s.review_line("2")["preview"]

    def fail() -> None:
        raise PermissionError("배치 파일이 열려 있음")

    with monkeypatch.context() as broken:
        broken.setattr(s.project, "save", fail)
        with pytest.raises(PermissionError):
            s.apply_selection("2", key, revision)
    assert saved_values(s) == before and not s.review_line("2")["change"]
    assert s.batch_revision == revision           # 되돌렸으니 변경 번호도 그대로다 — 화면이 다른 창의 변경으로 읽지 않는다
    s.apply_selection("2", key, revision)         # 저장이 다시 되면 열어 둔 검토 창에서 그대로 적용된다
    assert s.chosen("2").label == key and s.batch_revision != revision
    with monkeypatch.context() as broken:
        broken.setattr(s.project, "save", fail)
        with pytest.raises(PermissionError):
            s.undo_selection("2", s.batch_revision)
    assert s.chosen("2").label == key and s.review_line("2")["change"]   # 취소도 같다 — 실패하면 취소 전 그대로
    s.undo_selection("2", s.batch_revision)
    assert saved_values(s) == before


@pytest.mark.parametrize("edit", ["options", "match", "input"])
def test_new_configuration_or_calculation_ends_undo_only_for_the_affected_line(batch: SizingSession, edit: str) -> None:
    s = batch
    for i in ("1", "2"):
        s.apply_selection(i, s.review_line(i)["preview"], s.batch_revision)
    if edit == "options":
        s.set_options("1", {"EXP"})
    elif edit == "match":
        s.match(["1"])
    else:
        s.set_input("1", "duty", "Modulating")
    with pytest.raises(ValueError, match="취소할 선정 변경 없음"):
        s.undo_selection("1", s.batch_revision)
    s.undo_selection("2", s.batch_revision)
    assert set(s.project.choices) == {"1"}


def test_no_match_single_match_and_missing_inputs_have_no_phantom_comparison(batch: SizingSession) -> None:
    s = batch
    s.results["1"].matches = s.results["1"].matches[:1]
    assert len(s.review_line("1")["candidates"]) == 1 and not s.review_candidates("1")
    s.update_line("2", "seating_torque_nm", 9000000)
    s.update_line("3", "number_of_turns", None)
    s.match(["2", "3"])
    assert not s.review_line("2")["candidates"] and s.review_lines()[1]["attention"]
    assert s.review_line("3")["candidates"][1]["time_delta"] is None
    assert s.review_candidates("3", nearest=True)[0]["time"] is None
