# Merged-cell flattening experiment

[한국어](README.ko.md) · [Report (Korean)](REPORT.ko.md) · [Experiment F: semantic roles (Korean)](REPORT_semantic.ko.md)

Compares the table flattening policies (`blank`, `header`, `fill`) with an
experimental Scoped Context renderer and HTML (`rowspan`/`colspan`) on the same
Canonical Document. Nothing under `src/` changes; the experimental renderers live
only in this folder. See the Korean README for the file list and reproduction
commands; everything runs with `decide="keep"`, no answers and no LLM.

Experiment F (`semantic.py`, `run_semantic.py`, `semantic_corpus.py`,
`plot_semantic.py`) builds 240 synthetic tables whose merges share the same
structure but differ in semantic role (common attribute, category, total,
average, description, summary), and tests whether structural features and
pre-registered rules (commit `cfa9176`) can choose the flattening strategy.
Structure alone caps at 53.3% and the best deterministic signals at 80.0%;
a per-merge decision recorded in a Recipe reproduces all 240 deterministically.
No LLM was called; the "correct decision" rows are an upper bound.
