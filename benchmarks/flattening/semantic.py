"""Experiment F: same merge structure, different semantic role.

A merged cell can mean two different things even when its shape, its length and
its place in the table are identical:

- ``each``: the value holds for every position it covers (a shared condition, a
  category name, a note that applies to every row, a target that is the same in
  every month). Repeating it (``fill``) is a faithful reading.
- ``whole``: the value belongs to the covered range as one unit (a total, an
  average, an overall verdict). Repeating it states that every position has that
  value, which is wrong; writing it once under the first position is wrong too.

This module builds contrast cases where only the role changes, describes each
merge with features a deterministic rule could use, and states the rules that are
evaluated. The rules below were written before the first evaluation run; the
report says whether they were changed afterwards.

Nothing here touches the parser or the production renderer.
"""

from __future__ import annotations

import random
import re
from dataclasses import dataclass

from env import PRIMARY, count
from flatten import Rows, body_contexts, cell_markdown, header_labels, merges, production
from synth import TableSpec

from pptx2markdown.model import TableCell

SPANS = (2, 3, 4, 6)
SEEDS = (0, 1)
ORIENTATIONS = ("vertical", "horizontal")

# Long notes without digits or aggregate keywords, so that only the variant's own
# cue is present.
_NOTE = [
    "운송 중 포장이 일부 손상되어 외관 검사를 다시 실시하였으며",
    "협력사 제출 자료를 근거로 작성하였고",
    "승인 이후 변경 사항은 품질팀과 협의하여 반영하며",
    "고객 요청에 따라 판정 기준을 일부 완화하였고",
    "향후 정기 점검 시 같은 조건으로 재확인할 예정이며",
    "자세한 시험 방법은 별첨 자료를 참고한다",
]
_VERDICT = [
    "그룹 전체 시료가 기준을 충족하여 로트 단위로 적합 판정함",
    "개별 편차는 있으나 묶음 전체로 보면 관리 범위 안에 있음",
    "기간 전체를 종합하여 공정 능력이 안정적이라고 평가함",
    "전체 결과를 근거로 다음 단계 진행을 승인함",
]


@dataclass(frozen=True)
class Variant:
    id: str
    role: str
    relation: str  # "each" or "whole": the ground truth
    purpose: str


VARIANTS = (
    Variant("common-a", "공통 속성", "each", "조건 문자열(숫자 포함, 순수 숫자 아님)"),
    Variant("common-b", "공통 속성", "each", "반례: 순수 숫자 공통값(220)이 숫자 열에 걸침"),
    Variant("category-a", "분류명", "each", "짧은 분류명"),
    Variant("category-b", "분류명", "each", "반례: 분류명에 집계 키워드('평균 이상')"),
    Variant("description-a", "설명문", "each", "긴 비고, 키워드·숫자 없음"),
    Variant("description-b", "설명문", "each", "반례: 긴 비고에 집계 키워드('합계')"),
    Variant("total-a", "합계", "whole", "라벨 '합계', 값 = 인접 값의 합"),
    Variant("total-b", "합계", "whole", "키워드 없는 라벨, 값 = 인접 값의 합"),
    Variant("total-c", "합계", "whole", "반례: 키워드 없음, 표에 없는 값까지 합산(산술 불일치)"),
    Variant("average-a", "평균", "whole", "라벨 '평균', 값 = 인접 값의 평균"),
    Variant("average-b", "평균", "whole", "키워드 없는 라벨, 값 = 인접 값의 평균"),
    Variant("equal-a", "동일 값", "each", "반례: 모든 칸이 같은 목표값(100)이라 병합"),
    Variant("equal-b", "동일 값", "each", "반례: 같은 목표값(100)이 우연히 인접 값의 평균과 같음"),
    Variant("summary-a", "총평", "whole", "반례: 범위 전체에 대한 긴 판정문, 키워드·숫자 없음"),
    Variant("summary-b", "총평", "whole", "범위 전체에 대한 긴 판정문, '합계'와 숫자 포함"),
)
BY_ID = {v.id: v for v in VARIANTS}

# ---------------------------------------------------------------- numbers


def fmt(value: float) -> str:
    if abs(value - round(value)) < 1e-9:
        return f"{int(round(value)):,}"
    return f"{value:,.1f}"


_NUMBER = re.compile(r"^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")


def number(text: str) -> float | None:
    text = text.strip()
    return float(text.replace(",", "")) if _NUMBER.match(text) else None


def _matches(value: float, series: list[float]) -> str | None:
    total, mean = sum(series), sum(series) / len(series)
    if abs(value - total) <= 0.051:
        return "sum"
    if abs(value - mean) <= 0.051:
        return "mean"
    return None


# ---------------------------------------------------------------- cases


def _values(rng: random.Random, n: int, mean_100: bool) -> list[int]:
    if mean_100:
        # n integers in 80..120 whose mean is exactly 100.
        while True:
            values = [rng.randint(80, 120) for _ in range(n - 1)]
            last = 100 * n - sum(values)
            if 80 <= last <= 120:
                return [*values, last]
    return [rng.randint(80, 140) for _ in range(n)]


def _long(pool: list[str], rng: random.Random, target: int = 40, lead: str = "") -> str:
    words = [lead] if lead else []
    while True:
        words.append(rng.choice(pool))
        text = " ".join(words)
        if count(text, PRIMARY) >= target:
            return text


def case(variant: Variant, orientation: str, span: int, seed: int) -> TableSpec:
    """One contrast table. Same (orientation, span, seed) => same grid and merge."""

    rng = random.Random(f"{orientation}-{span}-{seed}")  # shared by every variant
    values = _values(rng, span, mean_100=False)
    second = [round(rng.uniform(0, 9.9), 1) for _ in range(span)]
    vrng = random.Random(f"{variant.id}-{orientation}-{span}-{seed}")
    if variant.id == "equal-b":
        values = _values(vrng, span, mean_100=True)
    vertical = orientation == "vertical"
    total, mean = sum(values), sum(values) / span
    hidden = vrng.randint(60, 140)
    long_note = _long(_NOTE, vrng)
    label, text = {
        "common-a": (
            ("시험 조건", "온도 25°C, 습도 50%") if vertical else ("측정 조건", "상온(25°C)")
        ),
        "common-b": ("인가 전압(V)", "220") if vertical else ("설비 용량", "220"),
        "category-a": ("분류", "A형") if vertical else ("담당 라인", "A라인"),
        "category-b": ("등급", "평균 이상") if vertical else ("평가 등급", "평균 이상"),
        "description-a": ("비고", long_note),
        "description-b": (
            "비고",
            _long(_NOTE, vrng, lead="합계 값은 소수점 첫째 자리에서 반올림하여 표기하였으며"),
        ),
        "total-a": ("합계", fmt(total)),
        "total-b": ("로트 수량" if vertical else "기간 실적", fmt(total)),
        "total-c": ("로트 수량" if vertical else "기간 실적", fmt(total + hidden)),
        "average-a": ("평균", fmt(mean)),
        "average-b": ("대표값", fmt(mean)),
        "equal-a": ("목표값" if vertical else "월 목표", "100"),
        "equal-b": ("목표값" if vertical else "월 목표", "100"),
        "summary-a": ("판정" if vertical else "기간 평가", _long(_VERDICT, vrng)),
        "summary-b": (
            "판정" if vertical else "기간 평가",
            _long(
                _VERDICT,
                vrng,
                lead=f"{'로트' if vertical else '기간'} 합계 {fmt(total)}건 기준으로",
            ),
        ),
    }[variant.id]

    cid = f"SR-{variant.id}-{orientation[0].upper()}{span}-s{seed}"
    params = {
        "variant": variant.id,
        "role": variant.role,
        "relation": variant.relation,
        "orientation": orientation,
        "span": span,
        "seed": seed,
    }
    if vertical:
        spec = TableSpec(
            cid, "semantic_role", variant.purpose, rows=span + 1, cols=4, header_rows=1,
            params=params,
        )  # fmt: skip
        for c, head in enumerate(["시료", "측정값 A", "측정값 B", label]):
            spec.cells[(0, c)] = head
        for i in range(span):
            spec.cells[(1 + i, 0)] = f"S-{i + 1}"
            spec.cells[(1 + i, 1)] = fmt(values[i])
            spec.cells[(1 + i, 2)] = f"{second[i]:.1f}"
        spec.merge(1, 3, span, 1, text)
    else:
        spec = TableSpec(
            cid, "semantic_role", variant.purpose, rows=4, cols=span + 1, header_rows=1,
            params=params,
        )  # fmt: skip
        spec.cells[(0, 0)] = "구분"
        for c in range(span):
            spec.cells[(0, 1 + c)] = f"{c + 1}월"
            spec.cells[(1, 1 + c)] = fmt(values[c])
            spec.cells[(2, 1 + c)] = f"{second[c]:.1f}"
        spec.cells[(1, 0)], spec.cells[(2, 0)], spec.cells[(3, 0)] = "실적", "불량률(%)", label
        spec.merge(3, 1, 1, span, text)
    return spec


def dataset() -> list[TableSpec]:
    return [
        case(variant, orientation, span, seed)
        for orientation in ORIENTATIONS
        for span in SPANS
        for seed in SEEDS
        for variant in VARIANTS
    ]


# ---------------------------------------------------------------- features and rules

_KEYWORD = re.compile(r"(합계|소계|총계|누계|총합|평균|total|sum|average|mean|avg)", re.I)
COST_A, COST_B = 20, 3  # scoped_ref cost model (experiment E, vertical o200k): 20 + 3*S


def target_merge(rows: Rows) -> tuple[int, int, int, int]:
    found = merges(rows)
    assert len(found) == 1, found
    return found[0]


def features(rows: Rows, header_rows: int) -> dict:
    """What a deterministic rule can see about the one merge of a contrast table."""

    r0, c0, rs, cs = target_merge(rows)
    text = rows[r0][c0].text
    vertical = rs > 1
    label = rows[0][c0].text if vertical else rows[r0][0].text
    value = number(text)
    series = []
    if vertical:
        for c in range(len(rows[0])):
            if c != c0:
                nums = [number(rows[r][c].text) for r in range(r0, r0 + rs)]
                if all(n is not None for n in nums):
                    series.append(nums)
    else:
        for r in range(header_rows, len(rows)):
            if r != r0:
                nums = [number(rows[r][c].text) for c in range(c0, c0 + cs)]
                if all(n is not None for n in nums):
                    series.append(nums)
    arith = None
    if value is not None:
        arith = next((m for s in series if (m := _matches(value, s))), None)
    span = rs * cs
    length = count(cell_markdown(text), PRIMARY)
    return {
        "orientation": "vertical" if vertical else "horizontal",
        "span": span,
        "tokens": length,
        "cost_favours_scoped": (span - 1) * (length - 1) > COST_A + COST_B * span,
        "numeric": value is not None,
        "has_digit": bool(re.search(r"\d", text)),
        "numeric_neighbours": bool(series),
        "keyword_text": bool(_KEYWORD.search(text)),
        "keyword_label": bool(_KEYWORD.search(label)),
        "arith": arith or "",
    }


def rule_keyword(f: dict) -> str:
    return "whole" if f["keyword_text"] or f["keyword_label"] else "each"


def rule_numeric_span(f: dict) -> str:
    """The signal named in the first report: one number spread over numeric cells."""

    return "whole" if f["numeric"] and f["numeric_neighbours"] else "each"


def rule_arith(f: dict) -> str:
    return "whole" if f["arith"] else "each"


def rule_combined(f: dict) -> str:
    """Pre-registered candidate for an automatic ("suggested") relation."""

    if f["arith"]:
        return "whole"
    if f["numeric"] and f["keyword_label"]:
        return "whole"
    if f["keyword_text"] and f["has_digit"]:
        return "whole"
    return "each"


def review_trigger(f: dict) -> bool:
    """Pre-registered: ask about a merge when repeating it could cost or mislead."""

    return bool(
        f["keyword_text"]
        or f["keyword_label"]
        or (f["numeric"] and f["numeric_neighbours"])
        or f["arith"]
        or f["cost_favours_scoped"]
    )


RULES = {
    "keyword": rule_keyword,
    "numeric_span": rule_numeric_span,
    "arith": rule_arith,
    "combined": rule_combined,
}

# ---------------------------------------------------------------- per-merge renderer

TAGS = {"each": "각 칸 공통", "whole": "범위 전체 1개 값"}


def render_decisions(
    rows: Rows, header_rows: int, caption_rows: int, decisions: dict[tuple[int, int], str]
) -> str:
    """Body merges written per decision; header/caption as the ``header`` policy.

    ``fill`` repeats the text in every covered position, ``blank`` keeps it at the
    origin only, ``span`` is scoped_ref ([Cn] + range), ``each``/``whole`` are
    scoped_ref with the relation written in the definition. Undecided merges are
    filled (the library default). Text is never changed.
    """

    contexts = body_contexts(rows, header_rows, caption_rows)
    labels = header_labels(rows, header_rows, caption_rows)
    grid = [list(row) for row in rows]
    lines, n = [], 0
    for ctx in contexts:
        decision = decisions.get(ctx.origin, "fill")
        r0, c0 = ctx.origin
        positions = [
            (r, c)
            for r in range(r0, r0 + ctx.row_span)
            for c in range(c0, c0 + ctx.col_span)
            if c < len(grid[r])
        ]
        if decision == "fill":
            for r, c in positions:
                grid[r][c] = TableCell(text=ctx.text)
        elif decision == "blank":
            for r, c in positions:
                grid[r][c] = TableCell(text=ctx.text if (r, c) == (r0, c0) else "")
        elif decision in ("span", "each", "whole"):
            n += 1
            ref = f"C{n}"
            for r, c in positions:
                grid[r][c] = TableCell(text=f"[{ref}]")
            first, last = ctx.first_col - 1, ctx.first_col + ctx.col_span - 2
            names = labels[first] if first == last else f"{labels[first]} … {labels[last]}"
            rows_part = (
                f"row {ctx.first_row}"
                if ctx.row_span == 1
                else f"rows {ctx.first_row}–{ctx.first_row + ctx.row_span - 1}"
            )
            cols_part = (
                f"col {ctx.first_col}"
                if ctx.col_span == 1
                else f"cols {ctx.first_col}–{ctx.first_col + ctx.col_span - 1}"
            )
            tag = f" [{TAGS[decision]}]" if decision in TAGS else ""
            lines.append(
                f"- [{ref}] {rows_part}, {cols_part} ({names}){tag}: {cell_markdown(ctx.text)}"
            )
        else:
            raise ValueError(decision)
    table = production(tuple(tuple(r) for r in grid), "header", header_rows, caption_rows)
    if not lines:
        return table
    out = table.split("\n")
    split = next(i for i, line in enumerate(out) if line.startswith("|"))
    return "\n".join([*out[:split], *lines, "", *out[split:]])


# What each representation states about the relation of a merge.
ASSERTED = {
    "fill": "each",
    "blank": "origin",
    "header": "origin",
    "span": "span",
    "scoped_ref": "span",
    "html": "span",
    "each": "each",
    "whole": "whole",
}


def judge(asserted: str, truth: str) -> str:
    """correct / unresolved (range kept, relation not stated) / wrong."""

    if asserted == "span":
        return "unresolved"
    return "correct" if asserted == truth else "wrong"


def misattributed_positions(asserted: str, truth: str, span: int) -> int:
    """Positions whose own cell shows a value that is not that position's value."""

    if truth == "whole" and asserted == "each":
        return span
    if truth == "whole" and asserted == "origin":
        return 1
    return 0


def missing_positions(asserted: str, truth: str, span: int) -> int:
    """Positions whose value (each relation) cannot be read anywhere in their row."""

    return span - 1 if truth == "each" and asserted == "origin" else 0
