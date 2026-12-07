"""Experiments B, C and D on the synthetic dataset.

    python benchmarks/flattening/run_synthetic.py [--out benchmarks/flattening/results]

Generates the PPTX dataset, parses each deck once with ``decide="keep"``, checks the
parsed Canonical Document against the ground truth, applies the ground-truth
header and caption rows (the same for every policy) and renders every policy.
"""

from __future__ import annotations

import argparse
import tempfile
from pathlib import Path

import synth
from common import flat_row, measure, parse_tables, recipe_matches, write_csv, write_json
from env import HERE, environment
from flatten import POLICIES


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", type=Path, default=HERE / "results")
    parser.add_argument("--decks", type=Path, default=None, help="keep generated PPTX here")
    args = parser.parse_args()
    out = args.out / "synthetic"
    decks = args.decks or Path(tempfile.mkdtemp(prefix="flattening-synth-"))
    specs = synth.write_dataset(decks)

    rows, checks, summary = [], [], []
    for spec in specs:
        document, tables, recipe = parse_tables(decks / f"{spec.id}.pptx")
        assert len(tables) == 1, spec.id
        _, block = tables[0]
        gt = spec.gt_rows()
        check = {
            "table": spec.id,
            "parsed_equals_ground_truth": block.rows == gt,
            "parser_header_rows": block.header_rows,
            "parser_caption_rows": block.caption_rows,
            "gt_header_rows": spec.header_rows,
            "gt_caption_rows": spec.caption_rows,
            "recipe_after_parse": recipe.model_dump(mode="json") if recipe else None,
            "recipe_path_matches_renderer": recipe_matches(
                document, block, spec.header_rows, spec.caption_rows
            ),
        }
        checks.append(check)
        # Rows from the single parse; header/caption from the ground truth.
        results = measure(block.rows, spec.header_rows, spec.caption_rows)
        base = {
            "table": spec.id,
            "family": spec.family,
            "orientation": spec.params.get("orientation", ""),
            "target_tokens": spec.params.get("target_tokens", ""),
            "span": spec.params.get("span", ""),
            "seed": spec.params.get("seed", ""),
            "header_rows": spec.header_rows,
            "caption_rows": spec.caption_rows,
            "n_rows": spec.rows,
            "n_cols": spec.cols,
            "n_merges": len(spec.merges),
        }
        if spec.params:
            merged = spec.to_json()["merged_text_tokens"][0]
            for name in ("o200k_base", "cl100k_base", "tekken"):
                base[f"merged_tokens_{name}"] = merged[name]
        for policy in POLICIES:
            rows.append(flat_row(base, policy, results[policy], results))
            suffix = "html" if policy == "html" else "md"
            target = out / "outputs" / spec.id / f"{policy}.{suffix}"
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(results[policy]["output"] + "\n", encoding="utf-8")
        summary.append({"table": spec.id, **{p: results[p]["metrics"] for p in POLICIES}})

    write_csv(out / "policy_results.csv", rows)
    write_json(out / "checks.json", checks)
    write_json(out / "metrics_detail.json", summary)
    write_json(out / "ground_truth.json", [spec.to_json() for spec in specs])
    write_json(
        out / "config.json",
        {
            "environment": environment(),
            "parse_options": {"decide": "keep", "include_assets": False, "merged_cells": "fill"},
            "header_and_caption": "ground truth per table, identical for every policy",
            "recipe": "Rule(target=<table id>, header_rows=GT, caption_rows=GT, merged_cells=policy) "
            "for the production policies; experimental renderers get the same rows and counts",
            "answers": None,
            "llm": None,
            "lengths": list(synth.LENGTHS),
            "spans": list(synth.SPANS),
            "seeds": list(synth.SEEDS),
        },
    )
    bad = [
        c["table"]
        for c in checks
        if not (c["parsed_equals_ground_truth"] and c["recipe_path_matches_renderer"])
    ]
    print(f"{len(specs)} tables, {len(rows)} rows; parser/recipe mismatches: {bad or 'none'}")


if __name__ == "__main__":
    main()
