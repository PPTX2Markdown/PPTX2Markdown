# Title placeholder becomes a heading

← [Each slide is delimited](slide-boundaries.md) · [All cases](README.md) · [Summary](../results.md) · [Large first text box becomes a heading](font-size-heading.md) →

## What it checks

A Title Only slide whose title placeholder says “Quarterly Review”. The title is the slide's topic, so it should become a Markdown heading that chunkers and readers can use.

**Passes when:** A line `#…# Quarterly Review` (heading level 1 to 6).

## The deck

Built by `build_title` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![title slide 1](img/title-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Title Only”
  placeholder title at (0.5, 0.3) in
    'Quarterly Review'
  text_box at (1.0, 3.0) in
    'Body text'
```

Markdown that would pass (one of many):

```markdown
# Quarterly Review

Body text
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

<details><summary>Markdown (5 lines)</summary>

```markdown
[Page_1]

# Quarterly Review

Body text
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
<!-- Slide number: 1 -->
# Quarterly Review
Body text
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
## Quarterly Review

Body text
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
## Quarterly Review

Body text
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
## Quarterly Review

Body text
```

</details>
