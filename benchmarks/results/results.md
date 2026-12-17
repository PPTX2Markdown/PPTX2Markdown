Each feature links to a page with the deck, what passes, and every converter's Markdown ([all cases](cases/README.md)).

| Feature | pptx2markdown 0.3.0 | markitdown 0.1.10 | anydoc 0.2.5 | kordoc 4.25.52 | kordoc-rag 4.25.52 |
| --- | :---: | :---: | :---: | :---: | :---: |
| [Each slide is delimited](cases/slide-boundaries.md) | ✅ | ✅ | ❌ | ❌ | ❌ |
| [Title placeholder becomes a heading](cases/title.md) | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Large first text box becomes a heading](cases/font-size-heading.md) | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Two-column reading order](cases/two-columns.md) | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Nested bullet levels](cases/nested-list.md) | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Hyperlinks](cases/hyperlink.md) | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Bold runs](cases/bold.md) | ✅ | ❌ | ✅ | ❌ | ❌ |
| [Typed Markdown/HTML stays literal](cases/escaping.md) | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Tables (incl. a pipe in a cell)](cases/table.md) | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Merged cells keep row meaning](cases/merged-cells.md) | ✅ | ❌ | ❌ | ❌ | ✅ |
| [Equations (OMML) as LaTeX](cases/math.md) | ✅ | ❌ | ✅ | ❌ | ❌ |
| [Speaker notes](cases/notes.md) | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Hidden slides are marked](cases/hidden.md) | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Image alt text](cases/image-alt.md) | ✅ | ✅ | ✅ | ❌ | ❌ |
| [Chart data](cases/chart.md) | ✅ | ✅ | ✅ | ❌ | ✅ |
| [Text inside grouped shapes](cases/group.md) | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Deck without slides](cases/empty.md) | ✅ | ✅ | 💥 | ✅ | ✅ |
| [Second column of a Two Content layout](cases/two-content.md) | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Header typed one character per line](cases/stacked-cell.md) | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Strict Open XML deck](cases/strict.md) | ✅ | 💥 | ✅ | ✅ | ✅ |
| **Passed** | **20/20** | **8/20** | **13/20** | **10/20** | **12/20** |

Format-tolerant view (HTML tables read as pipe rows; supplementary, not the score above):

| Feature | pptx2markdown | markitdown | anydoc | kordoc | kordoc-rag |
| --- | :---: | :---: | :---: | :---: | :---: |
| Merged cells keep row meaning | ✅ | ❌ | ❌ | ✅ | ✅ |
| **Passed** | **20/20** | **8/20** | **13/20** | **11/20** | **12/20** |

Time for a 300-slide deck (text, table per slide), Python 3.12.3, Linux-6.18.44-fc-v2771-x86_64-with-glibc2.39:

| Converter | Seconds |
| --- | ---: |
| pptx2markdown | 0.804 |
| markitdown | 0.693 |
| anydoc | 0.023 |
| kordoc | 0.17 |
| kordoc-rag | 0.156 |

5 more runs of the same deck, after the run above:

| Converter | Median s | Min s | Max s |
| --- | ---: | ---: | ---: |
| pptx2markdown | 0.7505 | 0.6864 | 0.9265 |
| markitdown | 0.6578 | 0.6362 | 0.7216 |
| anydoc | 0.0195 | 0.0192 | 0.0201 |
| kordoc | 0.1128 | 0.0942 | 0.1701 |
| kordoc-rag | 0.135 | 0.0867 | 0.1963 |
