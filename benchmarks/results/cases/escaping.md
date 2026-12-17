# Typed Markdown/HTML stays literal

← [Bold runs](bold.md) · [All cases](README.md) · [Summary](../results.md) · [Tables (incl. a pipe in a cell)](table.md) →

## What it checks

Text boxes whose text is literally `# not a heading` and `<script>alert(1)</script>`. Text the author typed must not turn into Markdown structure or live HTML.

**Passes when:** Both texts are kept, no line starts with an unescaped `# not a heading`, and there is no unescaped `<script>`.

## The deck

Built by `build_escaping` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![escaping slide 1](img/escaping-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    '# not a heading'
  text_box at (1.0, 2.5) in
    '<script>alert(1)</script>'
```

Markdown that would pass (one of many):

```markdown
\# not a heading

\<script>alert(1)\</script>
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the typed “#” became a real heading |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (5 lines)</summary>

```markdown
[Page_1]

\# not a heading

\<script>alert(1)\</script>
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (3 lines)</summary>

```markdown
<!-- Slide number: 1 -->
# not a heading
<script>alert(1)</script>
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
\# not a heading

\<script>alert(1)\</script>
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
\# not a heading

\<script>alert(1)\</script>
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
\# not a heading

\<script>alert(1)\</script>
```

</details>
