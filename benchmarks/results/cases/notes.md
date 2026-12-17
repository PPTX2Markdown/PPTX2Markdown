# Speaker notes

← [Equations (OMML) as LaTeX](math.md) · [All cases](README.md) · [Summary](../results.md) · [Hidden slides are marked](hidden.md) →

## What it checks

A slide with “Visible text” and the speaker notes “Remember the Seoul office”. Notes often hold the explanation the slide leaves out.

**Passes when:** The notes text appears.

## The deck

Built by `build_notes` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![notes slide 1](img/notes-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    'Visible text'
  notes: 'Remember the Seoul office'
```

Markdown that would pass (one of many):

```markdown
Visible text

Remember the Seoul office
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

Visible text

[Speaker_Notes]

Remember the Seoul office
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Visible text

### Notes:
Remember the Seoul office
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
Visible text

> Remember the Seoul office
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
Visible text

> 발표자 노트: Remember the Seoul office
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
Visible text

> 발표자 노트: Remember the Seoul office
```

</details>
