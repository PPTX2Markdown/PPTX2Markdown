# Each slide is delimited

[All cases](README.md) · [Summary](../results.md) · [Title placeholder becomes a heading](title.md) →

## What it checks

Three slides, one text box each. A retriever that splits or cites by slide needs to see where one slide ends and the next begins.

**Passes when:** At least three slide markers: `[Page_N]`, `<!-- Slide number: N -->` or a `# Slide N` heading.

## The deck

Built by `build_slide_boundaries` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![slide-boundaries slide 1](img/slide-boundaries-1.png)
![slide-boundaries slide 2](img/slide-boundaries-2.png)
![slide-boundaries slide 3](img/slide-boundaries-3.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    'Topic alpha'
Slide 2, layout “Blank”
  text_box at (1.0, 1.0) in
    'Topic beta'
Slide 3, layout “Blank”
  text_box at (1.0, 1.0) in
    'Topic gamma'
```

Markdown that would pass (one of many):

```markdown
[Page_1]

Topic alpha

[Page_2]

Topic beta

[Page_3]

Topic gamma
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ✅ pass |  |
| anydoc 0.2.5 | ❌ fail | 0 slide markers for 3 slides |
| kordoc 4.25.52 | ❌ fail | 0 slide markers for 3 slides |
| kordoc-rag 4.25.52 | ❌ fail | 0 slide markers for 3 slides |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (11 lines)</summary>

```markdown
[Page_1]

Topic alpha

[Page_2]

Topic beta

[Page_3]

Topic gamma
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (8 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Topic alpha

<!-- Slide number: 2 -->
Topic beta

<!-- Slide number: 3 -->
Topic gamma
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
Topic alpha

Topic beta

Topic gamma
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
Topic alpha

Topic beta

Topic gamma
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
Topic alpha

Topic beta

Topic gamma
```

</details>
