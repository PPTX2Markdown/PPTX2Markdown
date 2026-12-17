# Second column of a Two Content layout

← [Deck without slides](empty.md) · [All cases](README.md) · [Summary](../results.md) · [Header typed one character per line](stacked-cell.md) →

## What it checks

A Two Content slide: “Build in house” left, “Buy a platform” right. The default master numbers its date placeholder like the second column, which can hide the right column.

**Passes when:** Both texts appear.

## The deck

Built by `build_two_content` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![two-content slide 1](img/two-content-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Two Content”
  placeholder title at (0.5, 0.3) in
    'Options'
  placeholder object at (0.5, 1.8) in
    'Build in house'
  placeholder object at (5.1, 1.8) in
    'Buy a platform'
```

Markdown that would pass (one of many):

```markdown
# Options

Build in house

Buy a platform
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ✅ pass |  |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (7 lines)</summary>

```markdown
[Page_1]

# Options

- Build in house

- Buy a platform
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
<!-- Slide number: 1 -->
# Options
Build in house
Buy a platform
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
## Options

- Build in house

- Buy a platform
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
## Options

- Build in house
- Buy a platform
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (4 lines)</summary>

```markdown
## Options

- Build in house
- Buy a platform
```

</details>
