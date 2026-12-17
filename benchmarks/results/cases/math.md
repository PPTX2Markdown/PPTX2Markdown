# Equations (OMML) as LaTeX

← [Merged cells keep row meaning](merged-cells.md) · [All cases](README.md) · [Summary](../results.md) · [Speaker notes](notes.md) →

## What it checks

A text box “Energy” plus the equation E = mc², stored as PowerPoint stores it: Office Math (OMML), with a fallback for readers without it. LibreOffice, which drew the picture below, shows the fallback, so the equation is not in the picture.

**Passes when:** `E=mc^2` appears once spaces and braces are removed (so `m{c}^{2}` counts).

## The deck

Built by `build_math` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![math slide 1](img/math-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  alternate content (mc:AlternateContent), text 'Energy'
    choice: a text box with an Office Math equation (m:t text 'E=mc2')
    fallback: the same text box without the equation
```

Markdown that would pass (one of many):

```markdown
Energy

$$
E=mc^{2}
$$
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | no E = mc² in LaTeX; the slide text is missing too |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ❌ fail | no E = mc² in LaTeX |
| kordoc-rag 4.25.52 | ❌ fail | no E = mc² in LaTeX |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (7 lines)</summary>

```markdown
[Page_1]

Energy

$$
E=m{c}^{2}
$$
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
<!-- Slide number: 1 -->
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
Energy

$$
E=mc^{2}
$$
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Energy
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Energy
```

</details>
