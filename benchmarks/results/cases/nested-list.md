# Nested bullet levels

← [Two-column reading order](two-columns.md) · [All cases](README.md) · [Summary](../results.md) · [Hyperlinks](hyperlink.md) →

## What it checks

A bulleted body with level-1 items (Design, Build) under level-0 items (Phase one, Phase two). Flattening the levels loses which step belongs to which phase.

**Passes when:** “Phase one” and “Design” are Markdown list items, and “Design” is indented more.

## The deck

Built by `build_nested_list` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![nested-list slide 1](img/nested-list-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Title and Content”
  placeholder title at (0.5, 0.3) in
    'Plan'
  placeholder object at (0.5, 1.8) in
    'Phase one'
    'Design'  [level 1]
    'Build'  [level 1]
    'Phase two'
```

Markdown that would pass (one of many):

```markdown
- Phase one
  - Design
  - Build
- Phase two
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the items are not Markdown list items |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (8 lines)</summary>

```markdown
[Page_1]

# Plan

- Phase one
  - Design
  - Build
- Phase two
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (6 lines)</summary>

```markdown
<!-- Slide number: 1 -->
# Plan
Phase one
Design
Build
Phase two
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (8 lines)</summary>

```markdown
## Plan

- Phase one

  - Design
  - Build

- Phase two
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (6 lines)</summary>

```markdown
## Plan

- Phase one
  - Design
  - Build
- Phase two
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (6 lines)</summary>

```markdown
## Plan

- Phase one
  - Design
  - Build
- Phase two
```

</details>
