# Strict Open XML deck

← [Header typed one character per line](stacked-cell.md) · [All cases](README.md) · [Summary](../results.md)

## What it checks

The title deck saved with ISO 29500 Strict namespaces (PowerPoint's “Strict Open XML Presentation”).

**Passes when:** Both “Quarterly Review” and “Body text” appear.

## The deck

Built by `build_strict` in [`decks.py`](../../decks.py); rebuild it with `python benchmarks/run.py --keep DIR`.

![strict slide 1](img/strict-1.png)

_Rendered with LibreOffice; PowerPoint may look slightly different._

What is in the file, in stored order:

```text
(python-pptx cannot read this deck: KeyError; see “What it checks”)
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
| markitdown 0.1.10 | 💥 error | raised `- PptxConverter threw KeyError with message: "no relationship of type 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' in collection"` |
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

### markitdown 0.1.10: 💥 error

<details><summary>Traceback</summary>

```text
Traceback (most recent call last):
  File "/home/user/pptx2markdown/benchmarks/run.py", line 137, in main
    markdown = convert(deck)
               ^^^^^^^^^^^^^
  File "/home/user/pptx2markdown/benchmarks/run.py", line 51, in <lambda>
    return lambda path: converter.convert(str(path)).text_content
                        ^^^^^^^^^^^^^^^^^^^^^^^^^^^^
  File "/home/user/.bench/lib/python3.12/site-packages/markitdown/_markitdown.py", line 378, in convert
    return self.convert_local(source, stream_info=stream_info, **kwargs)
           ^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^
  File "/home/user/.bench/lib/python3.12/site-packages/markitdown/_markitdown.py", line 432, in convert_local
    return self._convert(file_stream=fh, stream_info_guesses=guesses, **kwargs)
           ^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^
  File "/home/user/.bench/lib/python3.12/site-packages/markitdown/_markitdown.py", line 662, in _convert
    return self._convert_with_context(
           ^^^^^^^^^^^^^^^^^^^^^^^^^^^
  File "/home/user/.bench/lib/python3.12/site-packages/markitdown/_markitdown.py", line 758, in _convert_with_context
    raise FileConversionException(attempts=failed_attempts)
markitdown._exceptions.FileConversionException: File conversion failed after 1 attempts:
 - PptxConverter threw KeyError with message: "no relationship of type 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' in collection"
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
