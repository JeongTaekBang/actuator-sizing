"""세션 조각 4 — [Match], 대안 고르기, 줄 상태.

[Match]는 고른 줄을(없으면 모든 줄을) 사이징한다. 계산하는 사이 무엇이든 바뀌면 섞인 결과를 들여놓지 않는다(세대).
줄마다 Matched(대안)에서 조합을 고를 수 있다(`select`) — 1순위가 아니면 Alt.가 켜진다.
고른 조합의 출력 플랜지는 구성(Product options)에서 바꿀 수 있다 — 바꾸면 그 조합을 그 플랜지로 다시 평가한 것이 Matching result다.
"""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import replace
from typing import Any

from sizing.domain.evaluation import Evaluation
from sizing.domain.matching import Matcher
from sizing.domain.pricing import Bom
from sizing.service import views
from sizing.service.session_import import SessionImport


class SessionMatch(SessionImport):
    """엔진(Matcher)을 돌리고 결과 · 고른 조합 · 줄 상태를 낸다."""

    # ── Match ──
    def match_blocked(self) -> str | None:
        """[Match]를 막는 이유 — 없으면 None. 원본을 읽지 못했거나, 점검 오류가 있거나, 읽은 뒤 원본 파일이 바뀌었거나
        (옛 값으로 계산하지 않게 — 다시 읽는다), 가져온 Batch 파일에 고칠 것이 있다(그대로 두면 값이 말없이 '요구 없음'이 된다)."""
        if not self.catalog:
            return "사이징 마스터 데이터를 읽지 못함 — Data Admin에서 확인 필요"
        if not self.data_ready:
            return "마스터 데이터에 점검 오류 있음 — Data Admin에서 확인 필요"
        if changed := self._master_changed():
            return changed
        if self.project.batch_errors:
            return "가져온 Batch 파일에 수정할 항목 있음 — 엑셀을 수정한 뒤 다시 가져오기"
        return None

    def _price_of(self, m: Any) -> float | None:
        """순위 가격 = 액추에이터(크기 × kW) + 기어박스(원가 × 배율) — 사이징 물건만이다(사용자 결정 2026-12-02).
        옵션은 Product options에서 붙는다. 하나라도 미확인이면 미확인 — 순위는 정격 토크 → kW로 세운다."""
        if not self.prices:
            return None
        return self.prices.cost(Bom(m.speed.size, m.speed.motor_kw, m.gearbox.name if m.gearbox else None)).total

    @property
    def matching(self) -> bool:
        """[Match]가 돌고 있다 — 화면을 떠났다 돌아와도 안다(끝나기를 기다렸다가 결과를 그린다)."""
        return self._matching.locked()

    def match(self, line_ids: Iterable[str] | None = None, *, wait: bool = False) -> bool:
        """[Match] — 고른 줄을(없으면 모든 줄을) 사이징한다. 화면은 스레드에서 부른다.

        시작할 때의 원본 · 설정 · 줄로 계산하고, 그사이 무엇이든 바뀌었으면(세대가 다르면) 섞인 결과를 들여놓지 않고 False를
        돌려준다 — 버릴 계산은 줄마다 세대를 보고 일찍 멈춘다. 막는 것(match_blocked)이 있거나 이미 돌고 있으면(한 번에 하나만 돈다)
        RuntimeError. wait면 도는 계산이 끝나기를 기다렸다 돈다(배치를 열 때의 다시 계산 — 화면의 [Match]가 아직 돌 수 있다).
        다시 계산한 줄의 고른 대안 · 플랜지 · 핸들이 새 결과에 없으면 1순위 · 기본 플랜지 · 표준 핸들로 돌리고 알린다.
        """
        blocked = self.match_blocked()
        if blocked:
            raise RuntimeError(blocked)
        if not self._matching.acquire(blocking=wait):
            raise RuntimeError("Match 실행 중 — 끝난 뒤 다시 클릭")
        try:
            generation = self._generation
            requirements = {i: self.requirement(i) for i in self._ids(line_ids)}
            matcher = Matcher(self.catalog, self._price_of)
            results = {}
            for i, req in requirements.items():
                if generation != self._generation:
                    return False
                results[i] = matcher.match(req)
            if generation != self._generation:
                return False
            self.results.update(results)
            self._reconcile(list(results))
            return True
        finally:
            self._matching.release()

    def _reconcile(self, line_ids: list[str]) -> None:
        """다시 계산한 줄에 저장해 둔 고르기를 새 결과에 맞춘다 — 말없이 다른 조합 · 없는 핸들이 되지 않게 알린다.
        고른 대안이 새 Matched에 없으면 1순위로 돌린다(그 대안의 Product options · 핸들 · 플랜지도 지운다). 핸들은 고른 모델의 것이다:
        1순위 모델이 바뀌어 새 모델에 그 핸들이 없으면 지운다(표준 핸들이 된다). 플랜지도 같다: 그 조합이 그 플랜지를 내지 않거나
        줄의 Flange로 정해졌으면 지운다(기본 플랜지가 된다)."""
        changed = False
        for i in line_ids:
            self._selection_undo.pop(i, None)
            label = self.project.choices.get(i)
            if label and not any(m.label == label for m in self.results[i].matches):
                self.project.forget([i], keep=("inputs",))
                changed = True
                self.notices.append(f"Line {i}: 선택한 대안({label})이 새 결과에 없어 1순위로 되돌림")
            flange, base = self.project.flanges.get(i), self._picked(i)
            if flange and not (base and any(o.name == flange for o in base.flange_choices)):
                del self.project.flanges[i]
                changed = True
                why = ("조건에 맞는 조합 없음" if not base else "줄의 Flange가 플랜지를 결정" if base.flange_fixed
                       else f"{base.combo.flange_owner}에 없는 플랜지")
                self.notices.append(f"Line {i}: 선택한 플랜지({flange})를 기본으로 되돌림 — {why}")
            handwheel, m = self.project.handwheels.get(i), self.chosen(i)
            if handwheel and not (m and any(h.hw_type == handwheel for h in m.model.handwheels)):
                del self.project.handwheels[i]
                changed = True
                where = f"{m.model.size}에 없어" if m else "조건에 맞는 조합이 없어"
                self.notices.append(f"Line {i}: 선택한 핸드휠({handwheel})은 {where} 표준 핸드휠로 되돌림")
        if changed:
            self._changed(from_match=True)

    # ── 고른 조합 · 줄 상태 ──
    def _picked(self, line_id: str) -> Evaluation | None:
        """Matched에서 고른 대안, 없으면 1순위 — 출력 플랜지는 엔진이 정한 기본이다."""
        res = self.results.get(line_id)
        if not res:
            return None
        label = self.project.choices.get(line_id)
        return next((m for m in res.matches if m.label == label), res.best) if label else res.best

    def chosen(self, line_id: str) -> Evaluation | None:
        """그 줄의 Matching result — 고른 대안, 없으면 1순위. 구성에서 출력 플랜지를 골랐으면 그 조합을 그 플랜지로 다시 평가한
        것이다 — 이름 · Flange 값 · Flange rating · 판정이 그 플랜지의 것이 된다. 순위는 그대로다(플랜지는 순위 가격을 바꾸지 않는다)."""
        m = self._picked(line_id)
        flange = self.project.flanges.get(line_id)
        if m is None or not flange or not any(o.name == flange for o in m.flange_choices):
            return m
        cached = self._variants.get(line_id)
        if cached and cached[0] is m and cached[1] == flange:  # 같은 조합 · 같은 플랜지는 한 번만 계산한다
            return cached[2]
        again = Matcher(self.catalog, self._price_of).evaluate(replace(m.combo, output_flange=flange), self.requirement(line_id))
        again = replace(again, rank=m.rank)
        self._variants[line_id] = (m, flange, again)
        return again

    def _candidate(self, line_id: str, label: str) -> Evaluation:
        """화면이 보낸 키는 현재 줄의 Matched 목록에서 다시 찾는다."""
        res = self.results.get(line_id)
        if res:
            for m in res.matches:
                if m.label == label:
                    return m
        raise ValueError(f"Line {line_id}: {label} — 이 줄의 Matched 결과에 없음. [Match] 먼저 실행")

    def select(self, line_id: str, label: str) -> None:
        """Matched에서 대안을 고른다 — 그 줄의 Matching result가 된다(1순위가 아니면 Alt.). 그 줄의 Matched에 없는 이름은
        ValueError. 조합이 바뀌면 그 줄의 Product options · 핸들 · 플랜지는 기본으로 돌아간다."""
        self._candidate(line_id, label)
        current = self.chosen(line_id)
        if current is not None and current.label == label:
            return
        self.project.forget([line_id], keep=("inputs",))
        self.project.choices[line_id] = label
        self._selection_undo.pop(line_id, None)
        self._changed()

    def is_alternative(self, line_id: str) -> bool:
        """Alt. — 고른 Matching result가 1순위가 아니다."""
        res, m = self.results.get(line_id), self.chosen(line_id)
        return bool(res and m and res.best and m.label != res.best.label)

    def line_status(self, line_id: str) -> str:
        """Batch 격자의 줄 상태 — Not sized(Match 전이거나 줄 · Batch settings · 원본이 바뀌었다) · No match ·
        고른 Matching result의 판정(OK · Check · Input missing)."""
        self._line(line_id)
        if line_id not in self.results:
            return views.NOT_SIZED
        m = self.chosen(line_id)
        return views.status_text(m.status) if m else views.NO_MATCH

    def result_lines(self) -> list[dict[str, Any]]:
        """줄마다 결과 한 줄 — Line ID · Valve tag · Status · Matching result · Warnings (명령줄이 찍는다).
        Warnings = 입력에서 빠진 것 + 고른 조합의 충족이 아닌 판정. 맞는 것이 없으면 가까운 탈락 조합 몇 개와 이유."""
        out = []
        for ln in self.project.lines:
            i = ln.line_id
            res, m = self.results.get(i), self.chosen(i)
            warnings = list(res.input_issues) if res else []
            if m:
                warnings += [f"{c.name}: {c.message}" for c in m.warnings]
            elif res:
                warnings += [f"{r['matching_result']} — {r['reasons']}" for r in views.rejected_rows(res, 3)]
            out.append({"line_id": i, "valve_tag": ln.valve_tag or "", "status": self.line_status(i),
                        "matching_result": m.name if m else "", "warnings": warnings})
        return out
