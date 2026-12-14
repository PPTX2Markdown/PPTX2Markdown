| Feature | pptx2markdown 0.2.0 | markitdown 0.1.10 | anydoc 0.2.5 | kordoc 4.25.52 | kordoc-rag 4.25.52 |
| --- | :---: | :---: | :---: | :---: | :---: |
| Each slide is delimited | ✅ | ✅ | ❌ | ❌ | ❌ |
| Title placeholder becomes a heading | ✅ | ✅ | ✅ | ✅ | ✅ |
| Large first text box becomes a heading | ✅ | ❌ | ❌ | ❌ | ❌ |
| Two-column reading order | ✅ | ❌ | ❌ | ❌ | ❌ |
| Nested bullet levels | ✅ | ❌ | ✅ | ✅ | ✅ |
| Hyperlinks | ✅ | ❌ | ✅ | ✅ | ✅ |
| Bold runs | ✅ | ❌ | ✅ | ❌ | ❌ |
| Typed Markdown/HTML stays literal | ✅ | ❌ | ✅ | ✅ | ✅ |
| Tables (incl. a pipe in a cell) | ✅ | ❌ | ✅ | ✅ | ✅ |
| Merged cells keep row meaning | ✅ | ❌ | ❌ | ❌ | ✅ |
| Equations (OMML) as LaTeX | ✅ | ❌ | ✅ | ❌ | ❌ |
| Speaker notes | ✅ | ✅ | ✅ | ✅ | ✅ |
| Hidden slides are marked | ✅ | ❌ | ❌ | ❌ | ❌ |
| Image alt text | ✅ | ✅ | ✅ | ❌ | ❌ |
| Chart data | ✅ | ✅ | ✅ | ❌ | ✅ |
| Text inside grouped shapes | ✅ | ✅ | ✅ | ✅ | ✅ |
| Deck without slides | ✅ | ✅ | 💥 | ✅ | ✅ |
| Second column of a Two Content layout | ✅ | ✅ | ✅ | ✅ | ✅ |
| Header typed one character per line | ✅ | ❌ | ❌ | ❌ | ❌ |
| Strict Open XML deck | ✅ | 💥 | ✅ | ✅ | ✅ |
| **Passed** | **20/20** | **8/20** | **13/20** | **10/20** | **12/20** |

Format-tolerant view (HTML tables read as pipe rows; supplementary, not the score above):

| Feature | pptx2markdown | markitdown | anydoc | kordoc | kordoc-rag |
| --- | :---: | :---: | :---: | :---: | :---: |
| Merged cells keep row meaning | ✅ | ❌ | ❌ | ✅ | ✅ |
| **Passed** | **20/20** | **8/20** | **13/20** | **11/20** | **12/20** |

Time for a 300-slide deck (text, table per slide), Python 3.12.13, macOS-26.5.2:

| Converter | Seconds |
| --- | ---: |
| pptx2markdown | 0.361 |
| markitdown | 0.319 |
| anydoc | 0.013 |
| kordoc | 0.109 |
| kordoc-rag | 0.099 |

5 more runs of the same deck, after the run above:

| Converter | Median s | Min s | Max s |
| --- | ---: | ---: | ---: |
| pptx2markdown | 0.3443 | 0.3364 | 0.3757 |
| markitdown | 0.3272 | 0.3204 | 0.3389 |
| anydoc | 0.0123 | 0.0119 | 0.0128 |
| kordoc | 0.0812 | 0.078 | 0.087 |
| kordoc-rag | 0.0818 | 0.0798 | 0.0898 |
