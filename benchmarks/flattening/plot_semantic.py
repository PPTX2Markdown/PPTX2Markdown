"""Figures for experiment F (semantic-role contrast cases).

python benchmarks/flattening/plot_semantic.py [--results benchmarks/flattening/results]
"""

from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from analyze import INK, INK2, _font, save  # noqa: E402
from env import HERE  # noqa: E402

JUDGEMENT = {
    "correct": ("#257de0", "관계를 올바르게 표현"),
    "unresolved": ("#c4c4c4", "범위만 보존(관계 미표현)"),
    "wrong": ("#ec4647", "관계를 잘못 표현"),
}
DECIDERS = [
    ("blank", "blank (기존)"),
    ("header", "header (기존)"),
    ("fill", "fill (기존 기본값) = Review keep"),
    ("scoped_ref", "scoped_ref (범위만)"),
    ("html", "HTML (span)"),
    ("cost_rule", "길이×범위 비용 규칙"),
    ("structure_best", "구조만 쓰는 최선 규칙(상한)"),
    ("rule_keyword", "규칙: 집계 키워드"),
    ("rule_numeric_span", "규칙: 숫자가 숫자 칸에 걸침"),
    ("rule_arith", "규칙: 합·평균 산술 일치"),
    ("rule_combined", "규칙 결합 = Review suggested"),
    ("review_oracle", "Review + 올바른 결정(상한)"),
]
RULES = [
    ("keyword", "집계\n키워드"),
    ("numeric_span", "숫자가\n숫자 칸에"),
    ("arith", "합·평균\n산술 일치"),
    ("combined", "규칙\n결합"),
    ("review_trigger", "Review\n질문 조건"),
]


def fig_deciders(summary: dict, figures: Path) -> None:
    fig, ax = plt.subplots(figsize=(10, 5.2))
    names = [d for d, _ in DECIDERS]
    fill_tokens = summary["fill"]["tokens_o200k_base"]
    for i, name in enumerate(names):
        s, left = summary[name], 0
        for key, (color, _) in JUDGEMENT.items():
            value = 100 * s[key] / s["merges"]
            ax.barh(i, value, left=left, color=color, height=0.68, edgecolor="white", linewidth=2)
            if value >= 8:
                ax.text(left + value / 2, i, f"{value:.0f}%", ha="center", va="center",
                        fontsize=7.5, color="white" if key != "unresolved" else INK)  # fmt: skip
            left += value
        ratio = 100 * s["tokens_o200k_base"] / fill_tokens
        ax.text(102, i, f"토큰 {ratio:.0f}", va="center", fontsize=7.5, color=INK2)
    ax.set_yticks(range(len(names)), [label for _, label in DECIDERS], fontsize=8)
    ax.invert_yaxis()
    ax.set_xlim(0, 112)
    ax.set_xlabel("병합 240개 중 비율 (%)   ·   오른쪽 숫자: 출력 토큰 합계(fill = 100, o200k)")
    ax.grid(axis="y", visible=False)
    handles = [plt.Rectangle((0, 0), 1, 1, color=c) for c, _ in JUDGEMENT.values()]
    ax.legend(handles, [label for _, label in JUDGEMENT.values()], frameon=False, fontsize=8,
              ncol=3, loc="upper center", bbox_to_anchor=(0.45, -0.12))  # fmt: skip
    ax.set_title(
        "같은 구조·다른 의미의 병합 셀: 결정 방식별 관계 표현 (합성 대조 사례 240개)",
        loc="left",
        fontsize=10,
    )
    save(fig, figures, "f1_semantic_deciders")


def fig_rules(rules: list[dict], cases: dict, figures: Path) -> None:
    variants = [r["variant"] for r in rules if r["rule"] == "keyword" and r["variant"] != "ALL"]
    fig, ax = plt.subplots(figsize=(8.2, 6.6))
    for j, (rule, _) in enumerate(RULES):
        for i, variant in enumerate(variants):
            r = next(x for x in rules if x["rule"] == rule and x["variant"] == variant)
            share = int(r["predicted_whole"]) / int(r["tables"])
            relation = r["relation"]
            if rule == "review_trigger":
                ok = share == 1.0 if relation == "whole" else None
                color = "#257de0" if ok else ("#ec4647" if ok is False else "#efefef")
                text = f"질문 {share:.0%}"
            else:
                accuracy = float(r["accuracy"])
                color = "#257de0" if accuracy == 1 else "#ec4647" if accuracy == 0 else "#f2a600"
                text = f"전체 {share:.0%}"
            ax.add_patch(plt.Rectangle((j, i), 0.96, 0.92, color=color, alpha=0.85))
            ax.text(j + 0.48, i + 0.46, text, ha="center", va="center", fontsize=7,
                    color="white" if color not in ("#efefef",) else INK)  # fmt: skip
    ax.set_xlim(0, len(RULES))
    ax.set_ylim(len(variants), 0)
    ax.set_xticks([j + 0.48 for j in range(len(RULES))], [label for _, label in RULES], fontsize=8)
    ax.set_yticks(
        [i + 0.46 for i in range(len(variants))],
        [f"{v}  ({'범위 전체' if cases[v] == 'whole' else '각 칸'})" for v in variants],
        fontsize=8,
    )
    ax.grid(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_visible(False)
    ax.tick_params(length=0)
    ax.set_title(
        "변형별 규칙 판정: '범위 전체 값'으로 본 비율\n"
        "파랑 = 정답, 빨강 = 오답, 주황 = 일부 오답, 회색 = 질문 불필요(각 칸) 항목의 질문 비율",
        loc="left",
        fontsize=9,
    )
    save(fig, figures, "f2_semantic_rules_by_variant")


def fig_levels(levels: dict, summary: dict, figures: Path) -> None:
    names = list(levels)
    values = [100 * levels[n]["best_accuracy"] for n in names]
    extra = [
        ("사전 등록 결합 규칙", 100 * summary["rule_combined"]["correct"] / 240),
        ("Review + 올바른 결정(상한)", 100 * summary["review_oracle"]["correct"] / 240),
    ]
    short = [
        "L0 구조만\n(방향·범위·길이)",
        "L1 + 값 유형\n(숫자 여부)",
        "L2 + 집계\n키워드",
        "L3 + 합·평균\n산술 일치",
    ]
    labels = short + [n.replace(" + ", "\n+ ") for n, _ in extra]
    values += [v for _, v in extra]
    colors = ["#c4c4c4"] * len(names) + ["#f2a600", "#257de0"]
    fig, ax = plt.subplots(figsize=(9, 3.6))
    ax.bar(range(len(values)), values, color=colors, width=0.62)
    for i, v in enumerate(values):
        ax.text(i, v + 1.5, f"{v:.1f}%", ha="center", fontsize=8, color=INK)
    ax.set_xticks(range(len(values)), labels, fontsize=7.5)
    ax.set_ylim(0, 110)
    ax.set_ylabel("관계 판정 정확도 (%)")
    ax.axhline(100 * 128 / 240, color=INK2, linewidth=0.8, linestyle="--")
    ax.text(-0.45, 100 * 128 / 240 - 5.5, "항상 '각 칸'(= fill)", fontsize=7,
            ha="left", color=INK2)  # fmt: skip
    ax.set_title(
        "쓸 수 있는 정보별 최선의 결정론적 규칙(같은 데이터 기준 상한)과 실제 규칙",
        loc="left",
        fontsize=10,
    )
    save(fig, figures, "f3_semantic_information_levels")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--results", type=Path, default=HERE / "results")
    args = parser.parse_args()
    _font()
    folder = args.results / "semantic"
    summary = json.loads((folder / "summary.json").read_text())
    levels = json.loads((folder / "levels.json").read_text())
    with (folder / "rules.csv").open(encoding="utf-8") as handle:
        rules = list(csv.DictReader(handle))
    cases = {r["variant"]: r["relation"] for r in rules if r["variant"] != "ALL"}
    figures = args.results / "figures"
    fig_deciders(summary, figures)
    fig_rules(rules, cases, figures)
    fig_levels(levels, summary, figures)
    print(f"figures in {figures}")


if __name__ == "__main__":
    main()
