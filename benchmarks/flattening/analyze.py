"""Summaries and figures from the CSV results (experiments A, D, E).

    python benchmarks/flattening/analyze.py [--results benchmarks/flattening/results]

Reads ``results/synthetic`` and ``results/corpus`` and writes ``results/summary.json``
and ``results/figures/*.png|svg``. With ``--private`` (the folder run_corpus wrote)
it also writes anonymized reproductions of the costliest real tables.
"""

from __future__ import annotations

import argparse
import csv
import json
import shutil
import subprocess
import tempfile
from collections import defaultdict
from pathlib import Path
from statistics import mean, median

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from env import HERE, TOKENIZERS  # noqa: E402
from flatten import MAIN, POLICIES, render  # noqa: E402
from matplotlib import font_manager  # noqa: E402
from metrics import METRICS  # noqa: E402

# Validated categorical order (dataviz reference palette), fixed per policy.
COLORS = {
    "blank": "#257de0",
    "header": "#f47230",
    "fill": "#00b894",
    "scoped_ref": "#f2a600",
    "scoped_ref_compact": "#ee7fac",
    "scoped_range": "#008a17",
    "scoped_inline": "#6a4ce2",
    "html": "#ec4647",
}
LABELS = {
    "blank": "blank",
    "header": "header",
    "fill": "fill",
    "scoped_ref": "scoped_context (ref)",
    "scoped_ref_compact": "scoped (compact)",
    "scoped_range": "scoped (range)",
    "scoped_inline": "scoped (inline ↑)",
    "html": "HTML (span)",
}
INK, INK2, GRID = "#191919", "#666666", "#e6e6e6"


def _font() -> None:
    names = {f.name for f in font_manager.fontManager.ttflist}
    for name in (
        "NanumGothic",
        "Noto Sans CJK KR",
        "AppleGothic",
        "Malgun Gothic",
        "WenQuanYi Zen Hei",
    ):
        if name in names:
            plt.rcParams["font.family"] = name
            break
    plt.rcParams.update(
        {
            "axes.unicode_minus": False,
            "axes.edgecolor": INK2,
            "axes.labelcolor": INK,
            "xtick.color": INK2,
            "ytick.color": INK2,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "grid.color": GRID,
            "grid.linewidth": 0.6,
            "axes.axisbelow": True,
            "svg.fonttype": "path",
            "figure.dpi": 150,
            "svg.hashsalt": "flattening",
        }
    )


def read(path: Path) -> list[dict]:
    with path.open(encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def num(value: str) -> float | None:
    return None if value in ("", None) else float(value)


def quantile(values: list[float], q: float) -> float:
    ordered = sorted(values)
    if not ordered:
        return float("nan")
    index = (len(ordered) - 1) * q
    low, high = int(index), min(int(index) + 1, len(ordered) - 1)
    return ordered[low] + (ordered[high] - ordered[low]) * (index - low)


def stats(values: list[float]) -> dict:
    if not values:
        return {"n": 0}
    return {
        "n": len(values),
        "mean": round(mean(values), 3),
        "median": round(median(values), 3),
        "p90": round(quantile(values, 0.9), 3),
        "p95": round(quantile(values, 0.95), 3),
        "max": round(max(values), 3),
        "min": round(min(values), 3),
    }


def save(fig, folder: Path, name: str) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    fig.savefig(folder / f"{name}.png", bbox_inches="tight", dpi=200)
    fig.savefig(folder / f"{name}.svg", bbox_inches="tight", metadata={"Date": None})
    plt.close(fig)


# ---------------------------------------------------------------- experiment A


def corpus_summary(folder: Path, scopes: dict | None = None) -> dict:
    tables, cells = read(folder / "tables.csv"), read(folder / "merged_cells.csv")
    policies = read(folder / "policy_results.csv")
    summary = {}
    scopes = scopes or {
        "real (ko_public + other_real)": ("ko_public", "other_real"),
        "ko_public": ("ko_public",),
        "fixture": ("fixture",),
    }
    for scope, groups in scopes.items():
        t = [row for row in tables if row["group"] in groups]
        c = [row for row in cells if row["group"] in groups]
        merged_tables = [row for row in t if row["has_merge"] == "True"]
        entry = {
            "decks": len({row["doc"] for row in t}),
            "tables": len(t),
            "tables_with_merge": len(merged_tables),
            "share_tables_with_merge": round(len(merged_tables) / len(t), 4) if t else None,
            "merged_cells": len(c),
            "by_region": {
                k: sum(1 for row in c if row["region"] == k) for k in ("caption", "header", "body")
            },
            "full_width": sum(row["full_width"] == "True" for row in c),
            "row_overlap": sum(row["row_overlap"] == "True" for row in c),
            "row_cross": sum(row["row_cross"] == "True" for row in c),
            "text_chars": stats([float(row["chars"]) for row in c]),
            "positions": stats([float(row["positions"]) for row in c]),
            "row_span": stats([float(row["row_span"]) for row in c]),
            "col_span": stats([float(row["col_span"]) for row in c]),
        }
        for name in TOKENIZERS:
            marginal = [float(row[f"marginal_tokens_{name}"]) for row in c]
            rates = [float(row[f"fill_increase_{name}"]) for row in merged_tables]
            total = sum(max(0.0, m) for m in marginal)
            top = (
                sorted(marginal, reverse=True)[: max(1, round(len(marginal) * 0.1))]
                if marginal
                else []
            )
            entry[name] = {
                "text_tokens": stats([float(row[f"tokens_{name}"]) for row in c]),
                "fill_added_tokens_per_merge": stats(marginal),
                "fill_increase_rate_per_table": stats(rates),
                "share_tables_increase_gt_10pct": round(
                    sum(r > 0.10 for r in rates) / len(rates), 4
                )
                if rates
                else None,
                "share_tables_increase_gt_25pct": round(
                    sum(r > 0.25 for r in rates) / len(rates), 4
                )
                if rates
                else None,
                "share_tables_increase_gt_50pct": round(
                    sum(r > 0.50 for r in rates) / len(rates), 4
                )
                if rates
                else None,
                "top10pct_merges_share_of_cost": round(sum(top) / total, 4) if total else None,
                "top10pct_merges_count": len(top),
                "fill_total_added_tokens": total,
            }
        totals = defaultdict(lambda: defaultdict(int))
        merged_ids = {row["table"] for row in merged_tables}
        for row in policies:
            if row["group"] in groups and row["table"] in merged_ids:
                for name in TOKENIZERS:
                    totals[name][row["policy"]] += int(row[f"tokens_{name}"])
        entry["policy_tokens_merged_tables"] = {k: dict(v) for k, v in totals.items()}
        entry["metrics_merged_tables"] = pooled(
            [row for row in policies if row["group"] in groups and row["table"] in merged_ids]
        )
        summary[scope] = entry
    return summary


def pooled(rows: list[dict]) -> dict:
    result = {}
    for policy in POLICIES:
        chosen = [row for row in rows if row["policy"] == policy]
        metrics = {}
        for name in METRICS:
            n = sum(int(row[f"{name}_num"]) for row in chosen)
            d = sum(int(row[f"{name}_den"]) for row in chosen)
            metrics[name] = {"num": n, "den": d, "ratio": round(n / d, 4) if d else None}
        guess = [row for row in chosen if row.get("guess_total")]
        if guess:
            g = sum(int(row["guess_total"]) for row in guess)
            ok = sum(int(row["guess_correct"]) for row in guess)
            cov = sum(int(row["guess_covered"]) for row in guess)
            metrics["guess_merges"] = {
                "precision": round(ok / g, 4) if g else None,
                "recall": round(ok / cov, 4) if cov else None,
                "guessed": g,
                "correct": ok,
                "covered": cov,
            }
        result[policy] = metrics
    return result


# ---------------------------------------------------------------- experiments D and E


def synthetic_summary(folder: Path) -> dict:
    rows = read(folder / "policy_results.csv")
    families = [row for row in rows if not row["family"].startswith("sweep")]
    sweeps = [row for row in rows if row["family"].startswith("sweep")]
    family_tokens = defaultdict(dict)
    for row in families:
        family_tokens[f"{row['table']} {row['family']}"][row["policy"]] = {
            name: int(row[f"tokens_{name}"]) for name in TOKENIZERS
        }
    grid = defaultdict(lambda: defaultdict(list))
    for row in sweeps:
        key = (row["orientation"], int(row["target_tokens"]), int(row["span"]))
        for name in TOKENIZERS:
            grid[(key, name)][row["policy"]].append(int(row[f"tokens_{name}"]))
        grid[(key, "merged_tokens")]["value"].append(int(row["merged_tokens_o200k_base"]))
    sweep = []
    for (key, name), values in sorted(grid.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        if name == "merged_tokens":
            continue
        orientation, length, span = key
        entry = {
            "orientation": orientation,
            "target_tokens": length,
            "span": span,
            "tokenizer": name,
            "actual_merged_tokens_mean": mean(grid[(key, "merged_tokens")]["value"])
            / len(TOKENIZERS)
            * len(TOKENIZERS),
        }
        for policy, tokens in values.items():
            entry[policy] = mean(tokens)
        entry["saving_scoped_ref_vs_fill"] = round(1 - entry["scoped_ref"] / entry["fill"], 4)
        entry["saving_html_vs_fill"] = round(1 - entry["html"] / entry["fill"], 4)
        entry["saving_compact_vs_fill"] = round(1 - entry["scoped_ref_compact"] / entry["fill"], 4)
        sweep.append(entry)
    breakeven = {}
    for orientation in ("vertical", "horizontal"):
        for name in TOKENIZERS:
            table = {}
            for length in (5, 20, 50, 100):
                spans = [
                    e["span"]
                    for e in sweep
                    if e["orientation"] == orientation
                    and e["tokenizer"] == name
                    and e["target_tokens"] == length
                    and e["scoped_ref"] < e["fill"]
                ]
                table[str(length)] = min(spans) if spans else None
            breakeven[f"{orientation}/{name}"] = table
    totals = {
        name: {
            p: sum(int(r[f"tokens_{name}"]) for r in families if r["policy"] == p)
            for p in POLICIES
        }
        for name in TOKENIZERS
    }
    return {
        "family_tokens": family_tokens,
        "family_totals": totals,
        "family_metrics": pooled(families),
        "sweep_metrics": pooled(sweeps),
        "sweep": sweep,
        "smallest_span_where_scoped_ref_beats_fill": breakeven,
    }


# ---------------------------------------------------------------- figures


def fig_corpus(corpus: Path, figures: Path) -> None:
    cells = [r for r in read(corpus / "merged_cells.csv") if r["group"] != "fixture"]
    tables = [
        r
        for r in read(corpus / "tables.csv")
        if r["group"] != "fixture" and r["has_merge"] == "True"
    ]
    fig, ax = plt.subplots(figsize=(6.4, 3.2))
    bins = [0, 2, 4, 8, 16, 32, 64, 128]
    regions = ("caption", "header", "body")
    colors = ("#257de0", "#f47230", "#00b894")
    data = [[float(r["tokens_o200k_base"]) for r in cells if r["region"] == k] for k in regions]
    ax.hist(
        data,
        bins=bins,
        stacked=True,
        color=colors,
        label=[f"{k} (n={len(d)})" for k, d in zip(regions, data)],
        edgecolor="white",
        linewidth=1.5,
    )
    ax.set_xscale("symlog", linthresh=2)
    ax.set_xticks(bins, [str(b) for b in bins])
    ax.set_xlabel("병합 셀 원문 토큰 수 (o200k_base)")
    ax.set_ylabel("병합 셀 수")
    ax.set_title(
        f"실제 문서 병합 셀 텍스트 길이 분포 (병합 {len(cells)}개)", loc="left", fontsize=11
    )
    ax.legend(frameon=False, fontsize=8)
    save(fig, figures, "a1_corpus_merged_text_length")

    fig, ax = plt.subplots(figsize=(6.4, 3.2))
    rates = sorted(100 * float(r["fill_increase_o200k_base"]) for r in tables)
    ax.hist(
        rates,
        bins=[-5, 0, 2, 5, 10, 25, 50, 100, 150],
        color="#00b894",
        edgecolor="white",
        linewidth=1.5,
    )
    ax.axvline(median(rates), color=INK, linewidth=1, linestyle="--")
    ax.text(
        median(rates),
        ax.get_ylim()[1] * 0.92,
        f" 중앙값 {median(rates):.1f}%",
        color=INK,
        fontsize=8,
    )
    ax.set_xlabel("표별 fill 토큰 증가율 (fill - blank) / blank, %")
    ax.set_ylabel("병합 셀이 있는 표 수")
    ax.set_title(
        f"실제 문서의 fill 토큰 증가율 분포 (표 {len(tables)}개)", loc="left", fontsize=11
    )
    save(fig, figures, "a2_corpus_fill_increase")


def fig_policy_totals(summary: dict, figures: Path) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(10, 3.4), sharey=False)
    policies = [*MAIN, "scoped_ref_compact", "scoped_range", "scoped_inline", "html"]
    panels = (
        ("합성 구조 유형 F01–F11 합계", summary["synthetic"]["family_totals"]),
        (
            "실제 문서(병합 표) 합계",
            summary["corpus"]["real (ko_public + other_real)"]["policy_tokens_merged_tables"],
        ),
    )
    for ax, (title, totals) in zip(axes, panels):
        width = 0.26
        for t_index, name in enumerate(TOKENIZERS):
            values = [totals[name][p] for p in policies]
            xs = [i + (t_index - 1) * width for i in range(len(policies))]
            ax.bar(
                xs,
                values,
                width=width - 0.03,
                color=["#257de0", "#84b9f3", "#cce3fd"][t_index],
                label=name,
                edgecolor="none",
            )
        fill = totals["o200k_base"]["fill"]
        for i, p in enumerate(policies):
            v = totals["o200k_base"][p]
            ax.text(
                i - width,
                v,
                f"{100 * (v - fill) / fill:+.0f}%",
                ha="center",
                va="bottom",
                fontsize=6.5,
                color=INK2,
            )
        ax.set_xticks(
            range(len(policies)),
            [LABELS[p] for p in policies],
            rotation=35,
            ha="right",
            fontsize=8,
        )
        ax.set_title(title, loc="left", fontsize=10)
        ax.set_ylabel("출력 토큰 수")
    axes[0].legend(frameon=False, fontsize=8, title="tokenizer", title_fontsize=8)
    fig.suptitle(
        "정책별 전체 토큰 수 (막대 위: o200k 기준 fill 대비 증감)",
        x=0.01,
        y=1.05,
        ha="left",
        fontsize=11,
    )
    save(fig, figures, "d1_policy_token_totals")


def fig_heatmaps(summary: dict, figures: Path) -> None:
    from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm

    cmap = LinearSegmentedColormap.from_list("div", ["#ec4647", "#efefef", "#257de0"])
    lengths, spans = (5, 20, 50, 100), (2, 4, 8, 16)
    for policy, key in (
        ("scoped_ref", "saving_scoped_ref_vs_fill"),
        ("html", "saving_html_vs_fill"),
    ):
        fig, axes = plt.subplots(1, 2, figsize=(9.6, 3.6), gridspec_kw={"wspace": 0.12})
        for ax, orientation in zip(axes, ("vertical", "horizontal")):
            grid = [
                [
                    next(
                        e[key]
                        for e in summary["synthetic"]["sweep"]
                        if e["orientation"] == orientation
                        and e["tokenizer"] == "o200k_base"
                        and e["target_tokens"] == L
                        and e["span"] == S
                    )
                    * 100
                    for S in spans
                ]
                for L in lengths
            ]
            image = ax.imshow(
                grid, cmap=cmap, norm=TwoSlopeNorm(0, -70, 80), origin="lower", aspect="auto"
            )
            for i, row in enumerate(grid):
                for j, value in enumerate(row):
                    ax.text(
                        j,
                        i,
                        f"{value:+.0f}%",
                        ha="center",
                        va="center",
                        fontsize=8,
                        color="white" if abs(value) > 45 else INK,
                    )
            ax.set_xticks(range(4), [str(s) for s in spans])
            ax.set_yticks(range(4), [str(n) for n in lengths])
            ax.set_xlabel("병합 범위 (셀 수)")
            if orientation == "vertical":
                ax.set_ylabel("병합 텍스트 목표 길이 (토큰)")
            ax.set_title(
                "세로 병합" if orientation == "vertical" else "가로 병합", loc="left", fontsize=10
            )
            ax.grid(False)
        fig.colorbar(image, ax=axes, shrink=0.85, label="fill 대비 토큰 절감률 (%)")
        name = "scoped_context(ref)" if policy == "scoped_ref" else "HTML(span)"
        fig.suptitle(
            f"{name}의 fill 대비 토큰 절감률 — 파랑: 절감, 빨강: 증가 (o200k_base, 3 seeds 평균)",
            x=0.01,
            ha="left",
            fontsize=10,
        )
        save(fig, figures, f"e1_heatmap_{policy}_vs_fill")


def fig_tradeoff(summary: dict, figures: Path) -> None:
    metrics = (
        ("row_literal", "행 단독\n값 명시"),
        ("row_local", "행 단독\n+ 문맥 정의"),
        ("table_value", "표 전체\n값 복원"),
        ("merge_origin", "병합 원점\n대응"),
        ("empty_distinct", "빈 셀/병합\n구분"),
        ("header_path", "헤더 계층"),
    )
    policies = [*MAIN, "scoped_range", "scoped_inline", "html"]
    fam = summary["synthetic"]["family_metrics"]
    totals = summary["synthetic"]["family_totals"]["o200k_base"]
    fig, (ax0, ax1) = plt.subplots(1, 2, figsize=(11, 3.8), gridspec_kw={"width_ratios": [1.6, 1]})
    width = 0.8 / len(policies)
    for p_index, policy in enumerate(policies):
        values = [100 * (fam[policy][m]["ratio"] or 0) for m, _ in metrics]
        xs = [i + (p_index - (len(policies) - 1) / 2) * width for i in range(len(metrics))]
        ax0.bar(xs, values, width=width - 0.015, color=COLORS[policy], label=LABELS[policy])
    ax0.set_xticks(range(len(metrics)), [label for _, label in metrics], fontsize=8)
    ax0.set_ylabel("보존/복원 비율 (%)")
    ax0.set_ylim(0, 105)
    ax0.set_title(
        "정책별 구조·의미 관계 지표 (합성 F01–F11, 위치 단위 합산)", loc="left", fontsize=10
    )
    ax0.legend(frameon=False, fontsize=7, ncol=4, loc="upper center", bbox_to_anchor=(0.5, -0.2))
    offsets = {
        "blank": (6, -12),
        "header": (6, 4),
        "scoped_ref": (-10, -14),
        "scoped_range": (-30, 8),
        "scoped_inline": (6, -12),
        "html": (-40, -14),
        "fill": (6, 4),
    }
    for policy in policies:
        x = 100 * totals[policy] / totals["fill"]
        y = 100 * (fam[policy]["table_value"]["ratio"] or 0)
        ax1.scatter(x, y, s=60, color=COLORS[policy], edgecolor="white", linewidth=1.5, zorder=3)
        ax1.annotate(
            LABELS[policy],
            (x, y),
            textcoords="offset points",
            xytext=offsets.get(policy, (5, 4)),
            fontsize=7,
            color=INK,
        )
    ax1.set_xlabel("토큰 비용 (fill = 100)")
    ax1.set_ylabel("표 전체 값 복원 (%)")
    ax1.set_ylim(78, 102)
    ax1.set_title("비용 대 관계 복원", loc="left", fontsize=10)
    save(fig, figures, "d2_metrics_vs_tokens")


def fig_cases(summary: dict, figures: Path) -> None:
    fam = summary["synthetic"]["family_tokens"]
    names = {
        "F03": "긴 조건 세로",
        "F04": "긴 설명 가로",
        "F08": "2D 병합",
        "F09": "교차 병합",
        "F02": "짧은 분류 세로",
        "F07": "다단계 세로",
        "F10": "제목·구분 행",
        "F11": "빈 셀 혼재",
        "F05": "2단 헤더",
        "F06": "3단 헤더",
    }
    keys = [k for k in fam]
    rows = []
    for key in keys:
        tid = key.split()[0]
        if tid in names:
            fill = fam[key]["fill"]["o200k_base"]
            scoped = fam[key]["scoped_ref"]["o200k_base"]
            rows.append((tid, names[tid], 100 * (scoped - fill) / fill))
    rows.sort(key=lambda r: r[2])
    fig, ax = plt.subplots(figsize=(6.4, 3.4))
    ys = range(len(rows))
    ax.barh(
        ys,
        [r[2] for r in rows],
        color=["#257de0" if r[2] < 0 else "#ec4647" for r in rows],
        height=0.6,
    )
    for y, r in zip(ys, rows):
        ax.text(
            r[2],
            y,
            f" {r[2]:+.0f}% ",
            va="center",
            ha="left" if r[2] >= 0 else "right",
            fontsize=8,
            color=INK,
        )
    ax.set_yticks(list(ys), [f"{r[0]} {r[1]}" for r in rows], fontsize=8)
    ax.axvline(0, color=INK2, linewidth=0.8)
    ax.set_xlabel("scoped_context(ref)의 fill 대비 토큰 증감 (%) — 음수가 유리")
    ax.set_title("Scoped Context가 유리한 사례(파랑)와 불리한 사례(빨강)", loc="left", fontsize=10)
    ax.set_xlim(min(r[2] for r in rows) - 15, max(r[2] for r in rows) + 15)
    save(fig, figures, "e2_scoped_favorable_unfavorable")


def fig_outputs(figures: Path, outputs: Path) -> None:
    import synth

    spec = synth.example()
    rows = spec.gt_rows()
    policies = ["blank", "header", "fill", "scoped_ref", "scoped_inline", "html"]
    fig, axes = plt.subplots(3, 2, figsize=(11, 6.2), gridspec_kw={"hspace": 0.25, "wspace": 0.05})
    from env import count

    for ax, policy in zip(axes.flat, policies):
        text = render(rows, policy, spec.header_rows, spec.caption_rows)
        (outputs / f"{policy}.{'html' if policy == 'html' else 'md'}").write_text(
            text + "\n", encoding="utf-8"
        )
        ax.axis("off")
        ax.set_title(f"{LABELS[policy]} — {count(text)} tokens", loc="left", fontsize=9, color=INK)
        ax.text(
            0,
            0.97,
            text,
            va="top",
            ha="left",
            fontsize=6.3,
            family=plt.rcParams["font.family"],
            transform=ax.transAxes,
            color=INK,
            linespacing=1.35,
        )
    fig.suptitle("동일 표(그림용 예시 EX)의 정책별 실제 출력", x=0.01, ha="left", fontsize=11)
    save(fig, figures, "d3_policy_outputs_example")


def _autocrop(source: Path, target: Path) -> None:
    try:
        from PIL import Image, ImageChops
    except ImportError:
        shutil.copy(source, target)
        return
    image = Image.open(source).convert("RGB")
    box = ImageChops.difference(image, Image.new("RGB", image.size, "white")).getbbox()
    if box:
        pad = 12
        box = (
            max(0, box[0] - pad),
            max(0, box[1] - pad),
            min(image.width, box[2] + pad),
            min(image.height, box[3] + pad),
        )
        image = image.crop(box)
    image.save(target)


def table_image(spec, figures: Path, name: str) -> bool:
    """Draw the table as PowerPoint would, through LibreOffice; False if unavailable."""

    import synth

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice or not shutil.which("pdftoppm"):
        return False
    with tempfile.TemporaryDirectory() as tmp:
        deck = Path(tmp) / f"{name}.pptx"
        synth.write_pptx(spec, deck)
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(deck)],
            check=True,
            capture_output=True,
            timeout=180,
        )
        subprocess.run(
            [
                "pdftoppm",
                "-png",
                "-r",
                "160",
                "-singlefile",
                str(Path(tmp) / f"{name}.pdf"),
                str(Path(tmp) / name),
            ],
            check=True,
            timeout=120,
        )
        figures.mkdir(parents=True, exist_ok=True)
        _autocrop(Path(tmp) / f"{name}.png", figures / f"{name}.png")
        subprocess.run(
            ["pdftocairo", "-svg", str(Path(tmp) / f"{name}.pdf"), str(figures / f"{name}.svg")],
            check=False,
            timeout=120,
        )
    return True


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--results", type=Path, default=HERE / "results")
    parser.add_argument("--private", type=Path, default=None)
    args = parser.parse_args()
    _font()
    figures = args.results / "figures"
    summary = {
        "synthetic": synthetic_summary(args.results / "synthetic"),
        "corpus": corpus_summary(args.results / "corpus"),
    }
    extended = args.results / "corpus_header_extended"
    if extended.exists():
        summary["corpus_header_extended"] = corpus_summary(extended)
    oss = args.results / "corpus_oss"
    if oss.exists():
        summary["corpus_oss"] = corpus_summary(oss, {"oss_test": ("oss_test",)})
    (args.results / "summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=1) + "\n"
    )
    fig_corpus(args.results / "corpus", figures)
    fig_policy_totals(summary, figures)
    fig_heatmaps(summary, figures)
    fig_tradeoff(summary, figures)
    fig_cases(summary, figures)
    example_out = args.results / "synthetic" / "outputs" / "EX"
    example_out.mkdir(parents=True, exist_ok=True)
    fig_outputs(figures, example_out)

    import synth

    table_image(synth.example(), figures, "b1_example_table_original")
    table_image(
        next(s for s in synth.dataset() if s.id == "F09"), figures, "b2_crossing_table_original"
    )
    if args.private:
        from reproduce import reproduce

        from pptx2markdown.model import TableCell

        private = json.loads((args.private / "tables.json").read_text())
        cells = read(args.results / "corpus" / "merged_cells.csv")
        cost = defaultdict(int)
        for row in cells:
            if row["group"] != "fixture":
                cost[row["table"]] += int(row["marginal_tokens_o200k_base"])
        repro = []
        for table_id, _ in sorted(cost.items(), key=lambda kv: -kv[1])[:3]:
            entry = next(t for t in private if t["table"] == table_id)
            rows = tuple(tuple(TableCell(**cell) for cell in row) for row in entry["rows"])
            spec = reproduce(table_id, rows, entry["header_rows"], entry["caption_rows"])
            repro.append(spec.to_json())
            table_image(spec, figures, f"a3_reproduction_{table_id}")
            out = args.results / "corpus" / "reproductions" / table_id
            out.mkdir(parents=True, exist_ok=True)
            for policy in POLICIES:
                text = render(spec.gt_rows(), policy, spec.header_rows, spec.caption_rows)
                (out / f"{policy}.{'html' if policy == 'html' else 'md'}").write_text(
                    text + "\n", encoding="utf-8"
                )
        (args.results / "corpus" / "reproductions.json").write_text(
            json.dumps(repro, ensure_ascii=False, indent=1) + "\n"
        )
    print(f"summary and figures in {args.results}")


if __name__ == "__main__":
    main()
