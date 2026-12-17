# Chart data

← [Image alt text](image-alt.md) · [All cases](README.md) · [Summary](../results.md) · [Text inside grouped shapes](group.md) →

## What it checks

A column chart: series Units, North 14 and South 23. Native charts keep their numbers in the file; a picture of the chart would not.

**Passes when:** North, South, 14 and 23 all appear.

## The deck

Built by `build_chart` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![chart slide 1](img/chart-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  chart at (1.0, 1.0) in
    series 'Units': North 14, South 23
```

Markdown that would pass (one of many):

```markdown
| | Units |
| --- | --- |
| North | 14 |
| South | 23 |
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ✅ pass |  |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ❌ fail | missing: North, South, 14, 23 |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (8 lines)</summary>

```markdown
[Page_1]

**Chart type:** Column Chart

|       | Units |
| ----- | ----- |
| North | 14    |
| South | 23    |
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (8 lines)</summary>

```markdown
<!-- Slide number: 1 -->

### Chart

| Category | Units |
|---|---|
| North | 14.0 |
| South | 23.0 |
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
|  | Units |
| --- | --- |
| North | 14 |
| South | 23 |
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (0 lines)</summary>

_(empty output)_

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (6 lines)</summary>

```markdown
**차트 (세로 막대형)**

| 항목 | Units |
| --- | --- |
| North | 14 |
| South | 23 |
```

</details>
