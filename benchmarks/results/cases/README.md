# Benchmark cases

One page per row of [the summary](../results.md): the deck, what passes, and each converter's Markdown.

| Case | What it checks | pptx2markdown | markitdown | anydoc | kordoc | kordoc-rag |
| --- | --- | :---: | :---: | :---: | :---: | :---: |
| [Each slide is delimited](slide-boundaries.md) | At least three slide markers: `[Page_N]`, `<!-- Slide number: N -->` or a `# Slide N` heading. | ✅ | ✅ | ❌ | ❌ | ❌ |
| [Title placeholder becomes a heading](title.md) | A line `#…# Quarterly Review` (heading level 1 to 6). | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Large first text box becomes a heading](font-size-heading.md) | A line `#…# Market Overview`. | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Two-column reading order](two-columns.md) | The four texts appear in the order Left first, Left second, Right first, Right second. | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Nested bullet levels](nested-list.md) | “Phase one” and “Design” are Markdown list items, and “Design” is indented more. | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Hyperlinks](hyperlink.md) | `[documentation](https://example.com/docs)` appears. | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Bold runs](bold.md) | `**12 percent**` or `__12 percent__`. | ✅ | ❌ | ✅ | ❌ | ❌ |
| [Typed Markdown/HTML stays literal](escaping.md) | Both texts are kept, no line starts with an unescaped `# not a heading`, and there is no unescaped `<script>`. | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Tables (incl. a pipe in a cell)](table.md) | A 3×3 pipe table with header Region | Q1 | Q2, and the last cell reads `a\|b`. | ✅ | ❌ | ✅ | ✅ | ✅ |
| [Merged cells keep row meaning](merged-cells.md) | A 4×3 pipe table whose third row is Seoul | 11 | 13. (HTML tables with rowspan fail here; the format-tolerant view on the summary page reads them as pipe rows.) | ✅ | ❌ | ❌ | ❌ | ✅ |
| [Equations (OMML) as LaTeX](math.md) | `E=mc^2` appears once spaces and braces are removed (so `m{c}^{2}` counts). | ✅ | ❌ | ✅ | ❌ | ❌ |
| [Speaker notes](notes.md) | The notes text appears. | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Hidden slides are marked](hidden.md) | “Backup material” appears and the word “hidden” is within 200 characters before it. | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Image alt text](image-alt.md) | The alt text appears. | ✅ | ✅ | ✅ | ❌ | ❌ |
| [Chart data](chart.md) | North, South, 14 and 23 all appear. | ✅ | ✅ | ✅ | ❌ | ✅ |
| [Text inside grouped shapes](group.md) | The text appears. | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Deck without slides](empty.md) | The converter returns without an error (any output passes). | ✅ | ✅ | 💥 | ✅ | ✅ |
| [Second column of a Two Content layout](two-content.md) | Both texts appear. | ✅ | ✅ | ✅ | ✅ | ✅ |
| [Header typed one character per line](stacked-cell.md) | A pipe-table row whose first cell is exactly 구분. | ✅ | ❌ | ❌ | ❌ | ❌ |
| [Strict Open XML deck](strict.md) | Both “Quarterly Review” and “Body text” appear. | ✅ | 💥 | ✅ | ✅ | ✅ |
