# Tables (incl. a pipe in a cell)

← [Typed Markdown/HTML stays literal](escaping.md) · [All cases](README.md) · [Summary](../results.md) · [Merged cells keep row meaning](merged-cells.md) →

## What it checks

A 3×3 table; one cell holds `a|b`. A pipe inside a cell must be escaped, or the Markdown table gains a column.

**Passes when:** A 3×3 pipe table with header Region | Q1 | Q2, and the last cell reads `a\|b`.

## The deck

Built by `build_table` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![table slide 1](img/table-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  table at (1.0, 1.0) in
    | 'Region' | 'Q1' | 'Q2' |
    | 'Seoul' | '10' | '12' |
    | 'Busan' | '7' | 'a|b' |
```

Markdown that would pass (one of many):

```markdown
| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a\|b |
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | pipe table is not 3×3 (row widths [3, 3, 4]) |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (6 lines)</summary>

```markdown
[Page_1]

| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a\|b |
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
<!-- Slide number: 1 -->
| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a|b |
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a\|b |
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a\|b |
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
| Region | Q1 | Q2 |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Busan | 7 | a\|b |
```

</details>
