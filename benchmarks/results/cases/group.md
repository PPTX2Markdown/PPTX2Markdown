# Text inside grouped shapes

← [Chart data](chart.md) · [All cases](README.md) · [Summary](../results.md) · [Deck without slides](empty.md) →

## What it checks

A text box “Inside a group” inside a group shape.

**Passes when:** The text appears.

## The deck

Built by `build_group` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![group slide 1](img/group-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  group at (1.0, 1.0) in
    text_box at (1.0, 1.0) in
      'Inside a group'
```

Markdown that would pass (one of many):

```markdown
Inside a group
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

<details><summary>Markdown (3 lines)</summary>

```markdown
[Page_1]

Inside a group
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (2 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Inside a group
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
Inside a group
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
Inside a group
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
Inside a group
```

</details>
