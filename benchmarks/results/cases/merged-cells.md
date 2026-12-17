# Merged cells keep row meaning

← [Tables (incl. a pipe in a cell)](table.md) · [All cases](README.md) · [Summary](../results.md) · [Equations (OMML) as LaTeX](math.md) →

## What it checks

A 4×3 table: “Sales” spans two columns, “Seoul” spans two rows. In a pipe table, the second Seoul row must still say Seoul, or a chunk with that row no longer says which region 11 and 13 belong to.

**Passes when:** A 4×3 pipe table whose third row is Seoul | 11 | 13. (HTML tables with rowspan fail here; the format-tolerant view on the summary page reads them as pipe rows.)

## The deck

Built by `build_merged` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![merged-cells slide 1](img/merged-cells-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  table at (1.0, 1.0) in
    | 'Region' | 'Sales' [spans 1×2] | (merged) |
    | 'Seoul' [spans 2×1] | '10' | '12' |
    | (merged) | '11' | '13' |
    | 'Busan' | '7' | '8' |
```

Markdown that would pass (one of many):

```markdown
| Region | Sales | Sales |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Seoul | 11 | 13 |
| Busan | 7 | 8 |
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the second Seoul row starts with '', so it has lost its region |
| anydoc 0.2.5 | ❌ fail | the second Seoul row starts with '', so it has lost its region |
| kordoc 4.25.52 | ❌ fail | no pipe table (an HTML table instead) (format-tolerant view: ✅ pass) |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (7 lines)</summary>

```markdown
[Page_1]

| Region | Sales | Sales |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Seoul | 11 | 13 |
| Busan | 7 | 8 |
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (6 lines)</summary>

```markdown
<!-- Slide number: 1 -->
| Region | Sales |  |
| --- | --- | --- |
| Seoul | 10 | 12 |
|  | 11 | 13 |
| Busan | 7 | 8 |
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
| Region | Sales |  |
| --- | --- | --- |
| Seoul | 10 | 12 |
|  | 11 | 13 |
| Busan | 7 | 8 |
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (6 lines)</summary>

```markdown
<table>
<tr><th>Region</th><th colspan="2">Sales</th></tr>
<tr><td rowspan="2">Seoul</td><td>10</td><td>12</td></tr>
<tr><td>11</td><td>13</td></tr>
<tr><td>Busan</td><td>7</td><td>8</td></tr>
</table>
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
| Region | Sales |  |
| --- | --- | --- |
| Seoul | 10 | 12 |
| Seoul | 11 | 13 |
| Busan | 7 | 8 |
```

</details>
