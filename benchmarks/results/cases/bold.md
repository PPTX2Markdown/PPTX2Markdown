# Bold runs

← [Hyperlinks](hyperlink.md) · [All cases](README.md) · [Summary](../results.md) · [Typed Markdown/HTML stays literal](escaping.md) →

## What it checks

One paragraph, “Revenue grew **12 percent**”, where only the number is bold. Emphasis often marks the key figure.

**Passes when:** `**12 percent**` or `__12 percent__`.

## The deck

Built by `build_bold` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![bold slide 1](img/bold-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    'Revenue grew 12 percent'  [bold: '12 percent']
```

Markdown that would pass (one of many):

```markdown
Revenue grew **12 percent**
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | “12 percent” is not bold |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ❌ fail | “12 percent” is not bold |
| kordoc-rag 4.25.52 | ❌ fail | “12 percent” is not bold |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
[Page_1]

Revenue grew **12 percent**
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (2 lines)</summary>

```markdown
<!-- Slide number: 1 -->
Revenue grew 12 percent
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
Revenue grew **12 percent**
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Revenue grew 12 percent
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
Revenue grew 12 percent
```

</details>
