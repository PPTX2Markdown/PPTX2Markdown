"""Parse once (decide=keep), then render every policy from the same rows."""

from __future__ import annotations

import csv
import json
from pathlib import Path

from pptx2markdown import parse
from pptx2markdown.model import TableBlock
from pptx2markdown.recipe import Recipe, Rule, apply_recipe

from env import TOKENIZERS, count
from flatten import POLICIES, PRODUCTION, Rows, render
from metrics import METRICS, evaluate

PARSE_OPTIONS = {"decide": "keep", "include_assets": False, "merged_cells": "fill"}


def parse_tables(path: Path, **extra):
    """Every TableBlock of one deck, with the slide page, from a single parse."""

    options = {**PARSE_OPTIONS, **extra}
    with parse(path, **options) as presentation:
        document = presentation.document
        recipe = presentation.recipe
    tables = [
        (slide.page, block)
        for slide in document.slides
        for block in slide.blocks
        if isinstance(block, TableBlock) and block.rows
    ]
    return document, tables, recipe


def recipe_matches(document, block: TableBlock, header_rows: int, caption_rows: int) -> bool:
    """The production Recipe path gives the same Markdown as calling the renderer.

    Confirms that a Rule changing only header/caption/merged_cells changes nothing
    but the table Markdown, and that the experiment's production policies are
    exactly what a user of the library would get.
    """

    for policy in PRODUCTION:
        rule = Rule(
            target=block.id,
            header_rows=header_rows,
            caption_rows=caption_rows,
            merged_cells=policy,
            reason="flattening experiment",
        )
        applied = apply_recipe(document, Recipe(rules=(rule,)))
        found = next(
            b for slide in applied.slides for b in slide.blocks if b.id == block.id
        )
        if found.markdown != render(block.rows, policy, header_rows, caption_rows):
            return False
        if found.rows != block.rows:
            return False
    return True


def measure(rows: Rows, header_rows: int, caption_rows: int, policies=POLICIES):
    """Output, token counts and metrics of each policy for one table."""

    results = {}
    for policy in policies:
        output = render(rows, policy, header_rows, caption_rows)
        results[policy] = {
            "output": output,
            "chars": len(output),
            "tokens": {name: count(output, name) for name in TOKENIZERS},
            "metrics": evaluate(rows, output, policy, header_rows, caption_rows),
        }
    return results


def flat_row(base: dict, policy: str, result: dict, reference: dict) -> dict:
    """One CSV row: tokens per tokenizer, change vs fill and blank, metric ratios."""

    row = {**base, "policy": policy, "chars": result["chars"]}
    for name in TOKENIZERS:
        tokens = result["tokens"][name]
        fill = reference["fill"]["tokens"][name]
        blank = reference["blank"]["tokens"][name]
        row[f"tokens_{name}"] = tokens
        row[f"saving_vs_fill_{name}"] = round((fill - tokens) / fill, 6) if fill else None
        row[f"increase_vs_blank_{name}"] = round((tokens - blank) / blank, 6) if blank else None
    for name in METRICS:
        metric = result["metrics"][name]
        row[f"{name}_num"] = metric["num"]
        row[f"{name}_den"] = metric["den"]
    guess = result["metrics"].get("guess_merges")
    if guess:
        row["guess_correct"] = guess["correct"]
        row["guess_total"] = guess["guessed"]
        row["guess_covered"] = guess["covered"]
    return row


def write_csv(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fields: list[str] = []
    for row in rows:
        fields.extend(key for key in row if key not in fields)
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)


def write_json(path: Path, data) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
