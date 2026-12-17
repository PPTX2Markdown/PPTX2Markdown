# Large first text box becomes a heading

← [Title placeholder becomes a heading](title.md) · [All cases](README.md) · [Summary](../results.md) · [Two-column reading order](two-columns.md) →

## What it checks

No title placeholder: a 36 pt text box at the top and a 16 pt body box. Many real decks are built from plain text boxes, so the heading has to be inferred from size and position.

**Passes when:** A line `#…# Market Overview`.

## The deck

Built by `build_font_size_heading` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![font-size-heading slide 1](img/font-size-heading-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (0.5, 0.3) in
    'Market Overview'  [36 pt]
  text_box at (0.5, 2.0) in
    'Demand rose in every region this year.'  [16 pt]
```

Markdown that would pass (one of many):

```markdown
# Market Overview

Demand rose in every region this year.
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | “Market Overview” is plain text, not a heading |
| anydoc 0.2.5 | ❌ fail | “Market Overview” is plain text, not a heading |
| kordoc 4.25.52 | ❌ fail | “Market Overview” is plain text, not a heading |
| kordoc-rag 4.25.52 | ❌ fail | “Market Overview” is plain text, not a heading |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
[Page_1]

# Market Overview

Demand rose in every region this year.
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Market Overview
Demand rose in every region this year.
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
Market Overview

Demand rose in every region this year.
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
Market Overview

Demand rose in every region this year.
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
Market Overview

Demand rose in every region this year.
```

</details>
