# Image alt text

← [Hidden slides are marked](hidden.md) · [All cases](README.md) · [Summary](../results.md) · [Chart data](chart.md) →

## What it checks

A picture whose alt text is “Revenue by quarter chart”. Alt text is often the only text about an image.

**Passes when:** The alt text appears.

## The deck

Built by `build_image_alt` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![image-alt slide 1](img/image-alt-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
Slide 1, layout “Blank”
  picture at (1.0, 1.0) in
    alt text: 'Revenue by quarter chart'
```

Markdown that would pass (one of many):

```markdown
![Revenue by quarter chart](media/image1.png)
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ✅ pass |  |
| anydoc 0.2.5 | ✅ pass |  |
| kordoc 4.25.52 | ❌ fail | the alt text is dropped |
| kordoc-rag 4.25.52 | ❌ fail | the alt text is dropped |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
[Page_1]

![Revenue by quarter chart](media/asset-c81c8c9c77ff6df8)
```

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (3 lines)</summary>

```markdown
<!-- Slide number: 1 -->

![Revenue by quarter chart](Picture1.jpg)
```

</details>

### anydoc 0.2.5: ✅ pass

<details><summary>Markdown (1 lines)</summary>

```markdown
Revenue by quarter chart
```

</details>

### kordoc 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
![image](image_001.png)
```

</details>

### kordoc-rag 4.25.52: ❌ fail

<details open><summary>Markdown (1 lines)</summary>

```markdown
![image](image_001.png)
```

</details>
