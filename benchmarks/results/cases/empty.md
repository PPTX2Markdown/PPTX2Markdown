# Deck without slides

← [Text inside grouped shapes](group.md) · [All cases](README.md) · [Summary](../results.md) · [Second column of a Two Content layout](two-content.md) →

## What it checks

A valid deck with no slides at all.

**Passes when:** The converter returns without an error (any output passes).

## The deck

Built by `build_empty` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

What is in the file, in stored order:

```text
(no slides)
```

## Results

| Converter | Result | Why |
| --- | --- | --- |
| pptx2markdown 0.3.0 | ✅ pass |  |
| markitdown 0.1.10 | ✅ pass |  |
| anydoc 0.2.5 | 💥 error | raised `anydoc.MalformedError: malformed document (ppt/presentation.xml): presentation has no slide list` |
| kordoc 4.25.52 | ✅ pass |  |
| kordoc-rag 4.25.52 | ✅ pass |  |

## Outputs

### pptx2markdown 0.3.0: ✅ pass

<details><summary>Markdown (0 lines)</summary>

_(empty output)_

</details>

### markitdown 0.1.10: ✅ pass

<details><summary>Markdown (0 lines)</summary>

_(empty output)_

</details>

### anydoc 0.2.5: 💥 error

<details><summary>Traceback</summary>

```text
Traceback (most recent call last):
  File "/home/user/pptx2markdown/benchmarks/run.py", line 137, in main
    markdown = convert(deck)
               ^^^^^^^^^^^^^
  File "/home/user/pptx2markdown/benchmarks/run.py", line 57, in <lambda>
    return lambda path: anydoc.to_markdown(path)
                        ^^^^^^^^^^^^^^^^^^^^^^^^
  File "/home/user/.bench/lib/python3.12/site-packages/anydoc/__init__.py", line 82, in to_markdown
    return _to_markdown(path)
           ^^^^^^^^^^^^^^^^^^
anydoc.MalformedError: malformed document (ppt/presentation.xml): presentation has no slide list
```

</details>

### kordoc 4.25.52: ✅ pass

<details><summary>Markdown (0 lines)</summary>

_(empty output)_

</details>

### kordoc-rag 4.25.52: ✅ pass

<details><summary>Markdown (0 lines)</summary>

_(empty output)_

</details>
