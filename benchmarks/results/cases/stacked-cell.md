# Header typed one character per line

← [Second column of a Two Content layout](two-content.md) · [All cases](README.md) · [Summary](../results.md) · [Strict Open XML deck](strict.md) →

## What it checks

A narrow header cell typed upright, 구 / 분 with a line break between the characters (common in Korean tables). Kept as is, the header becomes “구 분” or “구<br>분” and no longer matches the word 구분.

**Passes when:** A pipe-table row whose first cell is exactly 구분.

## The deck

Built by `build_stacked_cell` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![stacked-cell slide 1](img/stacked-cell-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  table at (1.0, 1.0) in
    | '구\x0b분' | '값' |
    | '매출' | '10' |
```

Markdown that would pass (one of many):

```markdown
| 구분 | 값 |
| --- | --- |
| 매출 | 10 |
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the cell keeps a raw line break (\v), which splits the table row in two |
| anydoc 0.2.5 | ❌ fail | the header cell reads as '구<br>분', not 구분 |
| kordoc 4.25.52 | ❌ fail | the header cell reads as '구 분', not 구분 |
| kordoc-rag 4.25.52 | ❌ fail | the header cell reads as '구 분', not 구분 |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
[Page_1]

| 구분 | 값 |
| --- | --- |
| 매출 | 10 |
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

_Invisible control characters are shown as symbols (␋ is \v)._

```markdown
<!-- Slide number: 1 -->
| 구␋분 | 값 |
| --- | --- |
| 매출 | 10 |
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
| 구<br>분 | 값 |
| --- | --- |
| 매출 | 10 |
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
| 구 분 | 값 |
| --- | --- |
| 매출 | 10 |
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
| 구 분 | 값 |
| --- | --- |
| 매출 | 10 |
```

</details>
