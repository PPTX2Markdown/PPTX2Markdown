# Hyperlinks

← [Nested bullet levels](nested-list.md) · [All cases](README.md) · [Summary](../results.md) · [Bold runs](bold.md) →

## What it checks

The word “documentation” is a hyperlink to https://example.com/docs.

**Passes when:** `[documentation](https://example.com/docs)` appears.

## The deck

Built by `build_hyperlink` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![hyperlink slide 1](img/hyperlink-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  text_box at (1.0, 1.0) in
    'documentation'  [link: https://example.com/docs]
```

Markdown that would pass (one of many):

```markdown
[documentation](https://example.com/docs)
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ❌ fail | the link address is dropped |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
[Page_1]

[documentation](https://example.com/docs)
```

</details>

### markitdown 0.1.10: ❌ fail

<details open><summary>Markdown (2 lines)</summary>

```markdown
<!-- Slide number: 1 -->
documentation
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
[documentation](https://example.com/docs)
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
[documentation](https://example.com/docs)
```

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
[documentation](https://example.com/docs)
```

</details>
