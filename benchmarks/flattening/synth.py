"""Experiment B: a controlled dataset of merged-cell tables, with its own ground truth.

Every table is described by a ``TableSpec`` (origin texts, merges, header and caption
row counts). The ground truth (``gt_rows``) is built from the spec alone, never from
the parser; the PPTX is then written with python-pptx so the parser can be checked
against it. Text length (``target_tokens``) and merge size (``span``) are set
independently; the actual token counts are recorded next to the target.
"""

from __future__ import annotations

import json
import random
from collections.abc import Iterator
from dataclasses import asdict, dataclass, field
from pathlib import Path

from env import PRIMARY, count, counts

from pptx2markdown.model import TableCell

LENGTHS = (5, 20, 50, 100)
SPANS = (2, 4, 8, 16)
SEEDS = (0, 1, 2)

# Fragments of test-condition and remark sentences; joined until the target length.
_CONDITION = [
    "온도 25°C 환경에서",
    "상대습도 50% 조건으로",
    "24시간 안정화 후 측정",
    "시료는 3회 반복 측정하여",
    "평균값을 기록하며",
    "KS C IEC 60068-2-1 기준에 따라",
    "전원 인가 후 30분 예열하고",
    "정격 전압 220V를 유지한 상태에서",
    "측정 장비는 교정 주기 내의 장비를 사용하며",
    "편차가 ±2%를 초과하면 재측정한다",
    "진동 주파수 10~55Hz 범위에서",
    "초기값 대비 변화율로 판정하고",
    "시험 전 외관 검사를 실시하며",
    "결과는 소수점 둘째 자리까지 표기한다",
]
_REMARK = [
    "해당 항목은",
    "2024년 개정된 내부 기준을 적용하였으며",
    "협력사 제출 자료를 근거로 작성함",
    "일부 시료는 운송 중 손상되어",
    "재시험 결과를 반영함",
    "자세한 내용은 별첨 3을 참고",
    "승인 이후 변경 사항은 품질팀과 협의",
    "향후 분기별로 재검토 예정",
    "고객 요청에 따라 판정 기준을 완화함",
    "동일 로트 내 편차가 큰 경우 전수 검사로 전환",
]
_SHORT = [
    "A형",
    "B형",
    "C형",
    "모듈",
    "센서",
    "배터리",
    "모터",
    "케이블",
    "1차",
    "2차",
    "공정",
    "외주",
]


def phrase(target: int, rng: random.Random, pool: list[str]) -> str:
    """Text of about ``target`` tokens (primary tokenizer), never cut mid-fragment."""

    words: list[str] = []
    while True:
        words.append(rng.choice(pool))
        text = " ".join(words)
        if count(text, PRIMARY) >= target:
            return text


def short(rng: random.Random) -> str:
    return rng.choice(_SHORT) + "-" + str(rng.randint(10, 99))


def number(rng: random.Random) -> str:
    return f"{rng.uniform(0, 100):.1f}"


@dataclass
class TableSpec:
    id: str
    family: str
    description: str
    rows: int
    cols: int
    header_rows: int
    caption_rows: int = 0
    cells: dict[tuple[int, int], str] = field(default_factory=dict)
    merges: list[tuple[int, int, int, int]] = field(default_factory=list)
    params: dict = field(default_factory=dict)

    def merge(self, row: int, col: int, row_span: int, col_span: int, text: str) -> None:
        self.merges.append((row, col, row_span, col_span))
        self.cells[(row, col)] = text

    def covered(self) -> dict[tuple[int, int], tuple[int, int]]:
        cover = {}
        for r, c, rs, cs in self.merges:
            for rr in range(r, r + rs):
                for cc in range(c, c + cs):
                    if (rr, cc) != (r, c):
                        if (rr, cc) in cover:
                            raise ValueError(f"{self.id}: overlapping merges at {(rr, cc)}")
                        cover[(rr, cc)] = (r, c)
        return cover

    def gt_rows(self) -> tuple[tuple[TableCell, ...], ...]:
        cover = self.covered()
        spans = {(r, c): (rs, cs) for r, c, rs, cs in self.merges}
        return tuple(
            tuple(
                TableCell(merged_from=cover[(r, c)])
                if (r, c) in cover
                else TableCell(
                    text=self.cells.get((r, c), ""),
                    row_span=spans.get((r, c), (1, 1))[0],
                    col_span=spans.get((r, c), (1, 1))[1],
                )
                for c in range(self.cols)
            )
            for r in range(self.rows)
        )

    def to_json(self) -> dict:
        data = asdict(self)
        data["cells"] = [[r, c, text] for (r, c), text in sorted(self.cells.items())]
        data["merges"] = [list(m) for m in self.merges]
        data["merged_text_tokens"] = [
            {"origin": [r, c], "row_span": rs, "col_span": cs, **counts(self.cells[(r, c)])}
            for r, c, rs, cs in self.merges
        ]
        return data


def _fill(spec: TableSpec, rng: random.Random, start: int = 0) -> None:
    """Give every position without text and outside a merge a short number."""

    cover = spec.covered()
    for r in range(start, spec.rows):
        for c in range(spec.cols):
            if (r, c) not in cover and (r, c) not in spec.cells:
                spec.cells[(r, c)] = number(rng)


def _header(spec: TableSpec, labels: list[str], row: int = 0) -> None:
    for c, label in enumerate(labels):
        spec.cells[(row, c)] = label


# ---------------------------------------------------------------- structural families


def plain(rng: random.Random) -> TableSpec:
    spec = TableSpec("F01", "plain", "병합 없는 일반 표", rows=7, cols=4, header_rows=1)
    _header(spec, ["항목", "측정값", "기준", "판정"])
    for r in range(1, 7):
        spec.cells[(r, 0)] = short(rng)
        spec.cells[(r, 3)] = rng.choice(["적합", "부적합"])
    _fill(spec, rng)
    return spec


def short_vertical(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F02", "short_vertical", "짧은 분류명·제품명 세로 병합", rows=10, cols=4, header_rows=1
    )
    _header(spec, ["분류", "제품명", "측정값", "단위"])
    r = 1
    for size in (3, 2, 4):
        spec.merge(r, 0, size, 1, rng.choice(["전장", "기구", "소재", "전원"]) + str(r))
        for rr in range(r, r + size):
            spec.cells[(rr, 1)] = short(rng)
            spec.cells[(rr, 3)] = rng.choice(["mm", "kg", "V", "%"])
        r += size
    _fill(spec, rng)
    return spec


def long_vertical(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F03", "long_vertical", "긴 공통 시험 조건 세로 병합", rows=9, cols=4, header_rows=1
    )
    _header(spec, ["시료", "시험 조건", "측정값", "판정"])
    for start in (1, 5):
        spec.merge(start, 1, 4, 1, phrase(50, rng, _CONDITION))
    for r in range(1, 9):
        spec.cells[(r, 0)] = short(rng)
        spec.cells[(r, 3)] = rng.choice(["적합", "부적합"])
    _fill(spec, rng)
    return spec


def long_horizontal(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F04", "long_horizontal", "긴 설명문 가로 병합", rows=7, cols=5, header_rows=1
    )
    _header(spec, ["항목", "1분기", "2분기", "3분기", "4분기"])
    for r in range(1, 7):
        spec.cells[(r, 0)] = short(rng)
    spec.merge(2, 1, 1, 4, phrase(50, rng, _REMARK))
    spec.merge(5, 2, 1, 3, phrase(50, rng, _REMARK))
    _fill(spec, rng)
    return spec


def header_two_level(rng: random.Random) -> TableSpec:
    spec = TableSpec("F05", "header_2level", "2단 계층 헤더", rows=7, cols=6, header_rows=2)
    spec.merge(0, 0, 2, 1, "제품")
    spec.merge(0, 1, 1, 3, "전기적 특성")
    spec.merge(0, 4, 1, 2, "기계적 특성")
    _header(spec, ["", "전압", "전류", "저항", "강도", "경도"], row=1)
    del spec.cells[(1, 0)]
    for r in range(2, 7):
        spec.cells[(r, 0)] = short(rng)
    _fill(spec, rng)
    return spec


def header_three_level(rng: random.Random) -> TableSpec:
    spec = TableSpec("F06", "header_3level", "3단 계층 헤더", rows=8, cols=7, header_rows=3)
    spec.merge(0, 0, 3, 1, "구분")
    spec.merge(0, 1, 1, 6, "시험 결과")
    spec.merge(1, 1, 1, 3, "상온")
    spec.merge(1, 4, 1, 3, "고온")
    for c, label in enumerate(["최소", "평균", "최대", "최소", "평균", "최대"], start=1):
        spec.cells[(2, c)] = label
    for r in range(3, 8):
        spec.cells[(r, 0)] = short(rng)
    _fill(spec, rng)
    return spec


def multi_vertical(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F07", "multi_vertical", "다단계 세로 병합(대>중>항목)", rows=13, cols=5, header_rows=1
    )
    _header(spec, ["대분류", "중분류", "세부 항목", "값", "비고"])
    spec.merge(1, 0, 6, 1, "구동부")
    spec.merge(7, 0, 6, 1, "제어부")
    for start in (1, 4, 7, 10):
        spec.merge(start, 1, 3, 1, rng.choice(["모터", "감속기", "센서", "PCB"]) + " 계열")
    for r in range(1, 13):
        spec.cells[(r, 2)] = short(rng)
        spec.cells[(r, 4)] = rng.choice(["-", "확인", "재측정"])
    _fill(spec, rng)
    return spec


def two_dimensional(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F08", "two_dimensional", "가로·세로 동시 병합", rows=8, cols=5, header_rows=1
    )
    _header(spec, ["시료", "조건 A", "조건 B", "결과", "판정"])
    spec.merge(1, 1, 3, 2, phrase(20, rng, _CONDITION))
    spec.merge(4, 1, 4, 2, phrase(20, rng, _CONDITION))
    for r in range(1, 8):
        spec.cells[(r, 0)] = short(rng)
    _fill(spec, rng)
    return spec


def crossing(rng: random.Random) -> TableSpec:
    spec = TableSpec("F09", "crossing", "열마다 병합 범위가 교차", rows=9, cols=5, header_rows=1)
    _header(spec, ["시료", "온도 조건", "습도 조건", "측정자", "값"])
    spec.merge(1, 1, 4, 1, phrase(20, rng, _CONDITION))
    spec.merge(5, 1, 4, 1, phrase(20, rng, _CONDITION))
    spec.merge(1, 2, 2, 1, phrase(20, rng, _CONDITION))
    spec.merge(3, 2, 4, 1, phrase(20, rng, _CONDITION))
    spec.merge(2, 3, 3, 1, "김OO")
    spec.merge(5, 3, 3, 1, "이OO")
    for r in range(1, 9):
        spec.cells[(r, 0)] = short(rng)
    _fill(spec, rng)
    return spec


def caption_and_sections(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F10",
        "caption_sections",
        "전체 열 제목 행 및 구분 행",
        rows=10,
        cols=4,
        header_rows=1,
        caption_rows=1,
    )
    spec.merge(0, 0, 1, 4, "2024년 분기별 품질 시험 결과")
    _header(spec, ["항목", "측정값", "기준", "판정"], row=1)
    spec.merge(2, 0, 1, 4, "■ 1분기")
    spec.merge(6, 0, 1, 4, "■ 2분기 (" + phrase(20, rng, _REMARK) + ")")
    for r in (3, 4, 5, 7, 8, 9):
        spec.cells[(r, 0)] = short(rng)
        spec.cells[(r, 3)] = rng.choice(["적합", "부적합"])
    _fill(spec, rng)
    return spec


def empty_and_merged(rng: random.Random) -> TableSpec:
    spec = TableSpec(
        "F11", "empty_and_merged", "실제 빈 셀과 병합 영역 혼재", rows=9, cols=5, header_rows=1
    )
    _header(spec, ["항목", "담당", "1차", "2차", "비고"])
    spec.merge(1, 1, 3, 1, "품질팀")
    spec.merge(4, 1, 2, 1, "생산팀")
    spec.merge(6, 4, 3, 1, phrase(20, rng, _REMARK))
    for r in range(1, 9):
        spec.cells[(r, 0)] = short(rng)
        # Independent cells that happen to repeat: they must not look like a merge.
        spec.cells[(r, 2)] = "O" if r in (1, 2, 3, 6, 7) else "X"
        if r in (2, 5, 8):
            spec.cells[(r, 3)] = ""  # a real empty cell
        else:
            spec.cells[(r, 3)] = "O"
    spec.cells[(7, 1)] = ""  # empty, directly under a merge
    for r in (1, 2, 3, 4, 5):
        spec.cells[(r, 4)] = "" if r % 2 else "-"
    _fill(spec, rng)
    return spec


FAMILIES = (
    plain,
    short_vertical,
    long_vertical,
    long_horizontal,
    header_two_level,
    header_three_level,
    multi_vertical,
    two_dimensional,
    crossing,
    caption_and_sections,
    empty_and_merged,
)


# ---------------------------------------------------------------- length x span sweeps


def sweep_vertical(length: int, span: int, seed: int) -> TableSpec:
    rng = random.Random(f"v-{length}-{span}-{seed}")
    spec = TableSpec(
        f"SV-L{length}-S{span}-s{seed}",
        "sweep_vertical",
        "세로 병합 길이×범위 스윕",
        rows=span + 1,
        cols=4,
        header_rows=1,
        params={"target_tokens": length, "span": span, "seed": seed, "orientation": "vertical"},
    )
    _header(spec, ["No", "시험 조건", "측정값", "판정"])
    spec.merge(1, 1, span, 1, phrase(length, rng, _CONDITION))
    for r in range(1, span + 1):
        spec.cells[(r, 0)] = str(r)
        spec.cells[(r, 3)] = rng.choice(["적합", "부적합"])
    _fill(spec, rng)
    return spec


def sweep_horizontal(length: int, span: int, seed: int) -> TableSpec:
    rng = random.Random(f"h-{length}-{span}-{seed}")
    spec = TableSpec(
        f"SH-L{length}-S{span}-s{seed}",
        "sweep_horizontal",
        "가로 병합 길이×범위 스윕",
        rows=4,
        cols=span + 1,
        header_rows=1,
        params={"target_tokens": length, "span": span, "seed": seed, "orientation": "horizontal"},
    )
    _header(spec, ["항목", *(f"P{c}" for c in range(1, span + 1))])
    for r in (1, 2, 3):
        spec.cells[(r, 0)] = short(rng)
    spec.merge(2, 1, 1, span, phrase(length, rng, _REMARK))
    _fill(spec, rng)
    return spec


def dataset() -> Iterator[TableSpec]:
    for index, family in enumerate(FAMILIES):
        yield family(random.Random(f"family-{index}"))
    for length in LENGTHS:
        for span in SPANS:
            for seed in SEEDS:
                yield sweep_vertical(length, span, seed)
                yield sweep_horizontal(length, span, seed)


# ---------------------------------------------------------------- PPTX


def write_pptx(spec: TableSpec, path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Emu, Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    width = Inches(12.5)
    height = Inches(0.3) * spec.rows
    shape = slide.shapes.add_table(spec.rows, spec.cols, Inches(0.4), Inches(0.4), width, height)
    table = shape.table
    table.first_row = spec.header_rows > 0
    for c in range(spec.cols):
        table.columns[c].width = Emu(int(width / spec.cols))
    for (r, c), text in spec.cells.items():
        cell = table.cell(r, c)
        cell.text = text
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(9 if spec.cols <= 8 else 7)
    for r, c, rs, cs in spec.merges:
        table.cell(r, c).merge(table.cell(r + rs - 1, c + cs - 1))
    prs.save(path)


def write_dataset(folder: Path) -> list[TableSpec]:
    folder.mkdir(parents=True, exist_ok=True)
    specs = list(dataset())
    for spec in specs:
        write_pptx(spec, folder / f"{spec.id}.pptx")
    (folder / "ground_truth.json").write_text(
        json.dumps([spec.to_json() for spec in specs], ensure_ascii=False, indent=1)
    )
    return specs


if __name__ == "__main__":
    import sys

    out = Path(sys.argv[1] if len(sys.argv) > 1 else "/tmp/flattening-synth")
    specs = write_dataset(out)
    print(f"{len(specs)} tables -> {out}")


def example() -> TableSpec:
    """Small table used for the side-by-side figure (not part of the dataset)."""

    spec = TableSpec("EX", "example", "그림용 예시 표", rows=6, cols=4, header_rows=2)
    spec.merge(0, 0, 2, 1, "제품")
    spec.merge(0, 1, 1, 3, "시험 결과")
    spec.cells.update({(1, 1): "강도", (1, 2): "경도", (1, 3): "시험 조건"})
    spec.merge(2, 0, 2, 1, "A형")
    spec.merge(2, 3, 3, 1, "온도 25°C 환경에서 24시간 안정화 후 측정")
    spec.cells.update(
        {
            (2, 1): "10.2",
            (2, 2): "71",
            (3, 1): "12.5",
            (3, 2): "",
            (4, 0): "B형",
            (4, 1): "9.8",
            (4, 2): "70",
            (5, 0): "C형",
            (5, 1): "11.0",
            (5, 2): "68",
            (5, 3): "상온",
        }
    )
    return spec
