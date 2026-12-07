"""Experiment F: can structure alone pick the flattening of a merged cell?

    python benchmarks/flattening/run_semantic.py [--out benchmarks/flattening/results]

Builds the semantic-role contrast tables (semantic.py), writes them as PPTX, parses
each once with ``decide="keep"``, checks the rows against the ground truth and then
compares, per merge:

- the library policies (blank, header, fill) and the experimental scoped_ref / HTML,
- structure-only choices (the length x span cost rule, and the best any rule on the
  structural signature could do on this dataset),
- the pre-registered content rules (keyword, numeric span, arithmetic, combined),
- a simulated Review -> Decide -> Recipe flow: a rule flags merges, a decision is
  taken per flagged merge (keep, the rule's suggestion, or the ground truth standing
  in for a user or an external model: an upper bound, no LLM is called), the choice
  is recorded per cell and rendered deterministically.
"""

from __future__ import annotations

import argparse
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

import semantic as S
import synth
from common import parse_tables, write_csv, write_json
from env import HERE, TOKENIZERS, counts, environment
from flatten import render
from metrics import evaluate

BASELINES = ("blank", "header", "fill", "scoped_ref", "html")
LEVELS = {
    "L0 구조(방향·범위·길이 비용)": ("orientation", "span", "cost_favours_scoped"),
    "L1 + 값 유형(순수 숫자·숫자 포함·인접 숫자)": (
        "orientation",
        "span",
        "cost_favours_scoped",
        "numeric",
        "has_digit",
        "numeric_neighbours",
    ),
    "L2 + 집계 키워드(셀·라벨)": (
        "orientation",
        "span",
        "cost_favours_scoped",
        "numeric",
        "has_digit",
        "numeric_neighbours",
        "keyword_text",
        "keyword_label",
    ),
    "L3 + 산술 일치(합·평균)": (
        "orientation",
        "span",
        "cost_favours_scoped",
        "numeric",
        "has_digit",
        "numeric_neighbours",
        "keyword_text",
        "keyword_label",
        "arith",
    ),
}
SAMPLE = {"span": 3, "seed": 0}  # tables whose full outputs are kept


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", type=Path, default=HERE / "results")
    parser.add_argument("--decks", type=Path, default=None)
    args = parser.parse_args()
    out = args.out / "semantic"
    decks = args.decks or Path(tempfile.mkdtemp(prefix="flattening-semantic-"))
    decks.mkdir(parents=True, exist_ok=True)
    specs = S.dataset()

    tables = []
    for spec in specs:
        synth.write_pptx(spec, decks / f"{spec.id}.pptx")
        _, found, recipe = parse_tables(decks / f"{spec.id}.pptx")
        assert len(found) == 1 and recipe is None, spec.id
        block = found[0][1]
        tables.append(
            {
                "spec": spec,
                "rows": block.rows,
                "parsed_equals_ground_truth": block.rows == spec.gt_rows(),
                "parser_header_rows": block.header_rows,
                "features": S.features(block.rows, spec.header_rows),
            }
        )

    # Structure-only upper bound (in-sample): majority relation per signature.
    signature = LEVELS["L0 구조(방향·범위·길이 비용)"]
    votes: dict[tuple, Counter] = defaultdict(Counter)
    for t in tables:
        votes[tuple(t["features"][k] for k in signature)][t["spec"].params["relation"]] += 1
    structure_best = {key: c.most_common(1)[0][0] for key, c in votes.items()}

    decision_rows, merge_rows, recipes = [], [], defaultdict(list)
    for t in tables:
        spec, rows, f = t["spec"], t["rows"], t["features"]
        truth = spec.params["relation"]
        r0, c0, rs, cs = S.target_merge(rows)
        span = rs * cs
        h, cap = spec.header_rows, spec.caption_rows

        def emit(name: str, decision: str, output: str, policy_for_metrics: str, source: str):
            asserted = S.ASSERTED[decision]
            m = evaluate(rows, output, policy_for_metrics, h, cap)
            tok = counts(output)
            decision_rows.append(
                {
                    "table": spec.id,
                    "variant": spec.params["variant"],
                    "role": spec.params["role"],
                    "relation": truth,
                    "orientation": spec.params["orientation"],
                    "span": span,
                    "seed": spec.params["seed"],
                    "merged_tokens_o200k_base": f["tokens"],
                    "decider": name,
                    "decision": decision,
                    "decision_source": source,
                    "asserted": asserted,
                    "judgement": S.judge(asserted, truth),
                    "misattributed_positions": S.misattributed_positions(asserted, truth, span),
                    "missing_positions": S.missing_positions(asserted, truth, span),
                    **{f"tokens_{k}": tok[k] for k in TOKENIZERS},
                    **{
                        f"{k}_{part}": m[k][part]
                        for k in ("text_preserved", "merge_origin", "table_value", "row_literal")
                        for part in ("num", "den")
                    },
                }
            )
            if spec.params["span"] == SAMPLE["span"] and spec.params["seed"] == SAMPLE["seed"]:
                ext = "html" if name == "html" else "md"
                target = out / "outputs" / spec.id / f"{name}.{ext}"
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_text(output + "\n", encoding="utf-8")
            return tok

        for policy in BASELINES:
            decision = {"scoped_ref": "span", "html": "html"}.get(policy, policy)
            emit(policy, decision, render(rows, policy, h, cap), policy, "policy")

        def decided(decision: str) -> str:
            return S.render_decisions(rows, h, cap, {(r0, c0): decision})

        fill_tokens = counts(decided("fill"))[S.PRIMARY]
        each_tokens = counts(decided("each"))[S.PRIMARY]
        cheaper_each = "each" if each_tokens < fill_tokens else "fill"

        def choose(relation: str) -> str:
            # A correct relation in its cheaper explicit form.
            return "whole" if relation == "whole" else cheaper_each

        cost = "span" if f["cost_favours_scoped"] else "fill"
        emit("cost_rule", cost, decided(cost), "scoped_ref", "structure")
        best = structure_best[tuple(f[k] for k in signature)]
        emit("structure_best", choose(best), decided(choose(best)), "scoped_ref", "structure")
        for rule_name, rule in S.RULES.items():
            guess = rule(f)
            emit(f"rule_{rule_name}", choose(guess), decided(choose(guess)), "scoped_ref", "rule")
        flagged = S.review_trigger(f)
        plans = {
            "review_keep": "fill",
            "review_suggested": choose(S.rule_combined(f)) if flagged else "fill",
            "review_oracle": choose(truth) if flagged else "fill",
            "oracle_all": choose(truth),
        }
        for name, decision in plans.items():
            source = "default" if not flagged and name.startswith("review") else name
            emit(name, decision, decided(decision), "scoped_ref", source)
            if name in ("review_suggested", "review_oracle"):
                recipes[name].append(
                    {
                        "table": spec.id,
                        "origin": [r0, c0],
                        "row_span": rs,
                        "col_span": cs,
                        "strategy": decision,
                        "relation": S.ASSERTED[decision],
                        "flagged": flagged,
                        "source": source,
                    }
                )

        merge_rows.append(
            {
                "table": spec.id,
                "variant": spec.params["variant"],
                "role": spec.params["role"],
                "relation": truth,
                "parsed_equals_ground_truth": t["parsed_equals_ground_truth"],
                **f,
                "review_flagged": flagged,
                **{f"rule_{k}": rule(f) for k, rule in S.RULES.items()},
                "structure_best": best,
                "fill_tokens_o200k_base": fill_tokens,
                "each_tokens_o200k_base": each_tokens,
            }
        )

    # Recipes replay deterministically: same decisions -> byte-identical output.
    replay = {}
    by_id = {t["spec"].id: t for t in tables}
    for name, entries in recipes.items():
        same = True
        for e in entries:
            t = by_id[e["table"]]
            decisions = {tuple(e["origin"]): e["strategy"]}
            a = S.render_decisions(t["rows"], 1, 0, decisions)
            b = S.render_decisions(t["rows"], 1, 0, dict(decisions))
            same &= a == b
        replay[name] = same
        write_json(out / "recipes" / f"{name}.json", entries)

    # Information levels: best achievable relation accuracy and mixed signatures.
    levels = {}
    for level, keys in LEVELS.items():
        groups: dict[tuple, list[dict]] = defaultdict(list)
        for m in merge_rows:
            groups[tuple(m[k] for k in keys)].append(m)
        correct, mixed = 0, []
        for key, members in groups.items():
            c = Counter(m["relation"] for m in members)
            correct += max(c.values())
            if len(c) > 1:
                mixed.append(
                    {
                        "signature": dict(zip(keys, key, strict=True)),
                        "each": sorted({m["variant"] for m in members if m["relation"] == "each"}),
                        "whole": sorted(
                            {m["variant"] for m in members if m["relation"] == "whole"}
                        ),
                        "tables": len(members),
                    }
                )
        levels[level] = {
            "features": list(keys),
            "signatures": len(groups),
            "best_accuracy": round(correct / len(merge_rows), 4),
            "best_correct": correct,
            "merges": len(merge_rows),
            "mixed_signatures": len(mixed),
            "tables_in_mixed_signatures": sum(x["tables"] for x in mixed),
            "mixed_examples": mixed[:12],
        }

    rules = []
    for name in [*S.RULES, "review_trigger"]:
        for variant in [*S.BY_ID, "ALL"]:
            chosen = [m for m in merge_rows if variant == "ALL" or m["variant"] == variant]
            if name == "review_trigger":
                pred = ["whole" if m["review_flagged"] else "each" for m in chosen]
            else:
                pred = [m[f"rule_{name}"] for m in chosen]
            truth = [m["relation"] for m in chosen]
            tp = sum(p == t == "whole" for p, t in zip(pred, truth, strict=True))
            fp = sum(p == "whole" and t == "each" for p, t in zip(pred, truth, strict=True))
            fn = sum(p == "each" and t == "whole" for p, t in zip(pred, truth, strict=True))
            rules.append(
                {
                    "rule": name,
                    "variant": variant,
                    "relation": S.BY_ID[variant].relation if variant in S.BY_ID else "",
                    "tables": len(chosen),
                    "predicted_whole": sum(p == "whole" for p in pred),
                    "accuracy": round(
                        sum(p == t for p, t in zip(pred, truth, strict=True)) / len(chosen), 4
                    ),
                    "whole_tp": tp,
                    "whole_fp": fp,
                    "whole_fn": fn,
                }
            )

    summary = {}
    for name in sorted({d["decider"] for d in decision_rows}):
        rows_ = [d for d in decision_rows if d["decider"] == name]
        c = Counter(d["judgement"] for d in rows_)
        by_rel = {
            rel: dict(Counter(d["judgement"] for d in rows_ if d["relation"] == rel))
            for rel in ("each", "whole")
        }
        summary[name] = {
            "merges": len(rows_),
            "correct": c["correct"],
            "unresolved": c["unresolved"],
            "wrong": c["wrong"],
            "by_relation": by_rel,
            "misattributed_positions": sum(d["misattributed_positions"] for d in rows_),
            "missing_positions": sum(d["missing_positions"] for d in rows_),
            **{f"tokens_{k}": sum(d[f"tokens_{k}"] for d in rows_) for k in TOKENIZERS},
            "text_preserved": [
                sum(d["text_preserved_num"] for d in rows_),
                sum(d["text_preserved_den"] for d in rows_),
            ],
            "table_value": [
                sum(d["table_value_num"] for d in rows_),
                sum(d["table_value_den"] for d in rows_),
            ],
            "merge_origin": [
                sum(d["merge_origin_num"] for d in rows_),
                sum(d["merge_origin_den"] for d in rows_),
            ],
            "review_items": sum(m["review_flagged"] for m in merge_rows)
            if name.startswith("review")
            else 0,
        }

    write_json(
        out / "cases.json",
        [
            {
                **t["spec"].to_json(),
                "expected": {
                    "relation": t["spec"].params["relation"],
                    "fill_is_faithful": t["spec"].params["relation"] == "each",
                    "review_should_flag": t["spec"].params["relation"] == "whole"
                    or t["features"]["cost_favours_scoped"],
                },
            }
            for t in tables
        ],
    )
    write_csv(out / "merges.csv", merge_rows)
    write_csv(out / "decisions.csv", decision_rows)
    write_csv(out / "rules.csv", rules)
    write_json(out / "levels.json", levels)
    write_json(out / "summary.json", summary)
    write_json(
        out / "config.json",
        {
            "environment": environment(),
            "parse_options": {"decide": "keep", "include_assets": False, "merged_cells": "fill"},
            "variants": [v.__dict__ for v in S.VARIANTS],
            "spans": list(S.SPANS),
            "seeds": list(S.SEEDS),
            "orientations": list(S.ORIENTATIONS),
            "cost_rule": f"(S-1)(L-1) > {S.COST_A} + {S.COST_B}*S (scoped_ref, experiment E)",
            "rules_committed_before_first_run": "cfa9176",
            "oracle": "ground truth relation standing in for a user/external decision; "
            "an upper bound, no LLM was called",
            "recipe_replay_identical": replay,
            "parsed_equals_ground_truth": sum(t["parsed_equals_ground_truth"] for t in tables),
            "tables": len(tables),
        },
    )
    print(
        f"{len(tables)} tables, parsed == GT: {sum(t['parsed_equals_ground_truth'] for t in tables)}"
    )
    for name, s in summary.items():
        print(
            f"{name:18} correct {s['correct']:3} unresolved {s['unresolved']:3} "
            f"wrong {s['wrong']:3} misattr {s['misattributed_positions']:4} "
            f"tokens {s['tokens_o200k_base']}"
        )
    for level, v in levels.items():
        print(level, v["best_accuracy"], v["mixed_signatures"])


if __name__ == "__main__":
    main()
