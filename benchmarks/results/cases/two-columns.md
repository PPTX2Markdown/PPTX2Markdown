# Two-column reading order

← [Large first text box becomes a heading](font-size-heading.md) · [All cases](README.md) · [Summary](../results.md) · [Nested bullet levels](nested-list.md) →

## What it checks

Two columns of text boxes, stored in the file in a shuffled order (right first, then left). A reader goes down the left column, then the right; Markdown that follows the file order mixes them.

**Passes when:** The four texts appear in the order Left first, Left second, Right first, Right second.

## The deck

Built by `build_two_columns` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![two-columns slide 1](img/two-columns-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (5.2, 1.5) in
    'Right first'
  text_box at (0.5, 2.6) in
    'Left second'
  text_box at (0.5, 1.0) in
    'Left first'
  text_box at (5.2, 2.3) in
    'Right second'
```

Markdown that would pass (one of many):

```markdown
Left first

Left second

Right first

Right second
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | read as Left first → Right first → Right second → Left second |
| anydoc 0.2.5 | ❌ fail | read as Right first → Left second → Left first → Right second |
| kordoc 4.25.52 | ❌ fail | read as Right first → Left second → Left first → Right second |
| kordoc-rag 4.25.52 | ❌ fail | read as Right first → Left second → Left first → Right second |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (9 lines)</summary>

```markdown
[Page_1]

Left first

Left second

Right first

Right second
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Left first
Right first
Right second
Left second
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (7 lines)</summary>

```markdown
Right first

Left second

Left first

Right second
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (7 lines)</summary>

```markdown
Right first

Left second

Left first

Right second
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (7 lines)</summary>

```markdown
Right first

Left second

Left first

Right second
```

</details>
