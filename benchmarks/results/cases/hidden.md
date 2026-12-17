# Hidden slides are marked

← [Speaker notes](notes.md) · [All cases](README.md) · [Summary](../results.md) · [Image alt text](image-alt.md) →

## What it checks

Two slides; the second, “Backup material”, is hidden. A reader should be able to tell (and filter) hidden content.

**Passes when:** “Backup material” appears and the word “hidden” is within 200 characters before it.

## The deck

Built by `build_hidden` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![hidden slide 1](img/hidden-1.png)
![hidden slide 2](img/hidden-2.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    'Shown slide'
Slide 2 (hidden), layout “Blank”
  text_box at (1.0, 1.0) in
    'Backup material'
```

Markdown that would pass (one of many):

```markdown
[Page_2]

<!-- hidden: true -->

Backup material
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the hidden slide is shown like any other slide |
| anydoc 0.2.5 | ❌ fail | the hidden slide is shown like any other slide |
| kordoc 4.25.52 | ❌ fail | the hidden slide is dropped |
| kordoc-rag 4.25.52 | ❌ fail | the hidden slide is dropped |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (9 lines)</summary>

```markdown
[Page_1]

Shown slide

[Page_2]

<!-- hidden: true -->

Backup material
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (5 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Shown slide

<!-- Slide number: 2 -->
Backup material
```

</details>

### anydoc 0.2.5: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
Shown slide

Backup material
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Shown slide
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Shown slide
```

</details>
