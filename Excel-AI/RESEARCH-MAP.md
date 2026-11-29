# ExcelTable Research Map — Four Collections

The user-provided research scope contains four public collections and 33 supplied pagination URLs.

| Collection | User-stated pages | Landing URL |
|---|---:|---|
| Formula Examples | 9 | https://exceltable.com/formula-example/ |
| Analyses & Reports | 7 | https://exceltable.com/en/analyses-reports/ |
| Templates | 7 | https://exceltable.com/en/templates/ |
| Data Charts | 10 | https://exceltable.com/data-charts/ |
| **Total** | **33 page URLs** | |

## Research approach

- Directly open each user-supplied page URL.
- Where direct fetch fails with HTTP 406, cache miss or timeout, use indexed search results only when the result clearly identifies the requested page.
- Use the public sitemap for topic discovery, not as proof that an article's full text or downloads were inspected.
- Inspect individual articles for selected examples of formulas, designs, workflows and workbook structure.
- Do not copy full article content, screenshots or downloadable workbooks into the public repository without permission.
- Write original formula examples, descriptions, workbook specifications and Python implementations.

## Current coverage snapshot

### Formula Examples
Directly retrieved:
- Page 1
- Page 8

Search-indexed:
- Page 7

Other supplied pagination pages did not return full content to the reader during this pass. Formula topics were supplemented using the public sitemap and indexed article results. Selected individual articles are listed in SOURCE-ARTICLE-NOTES.md.

### Analyses & Reports
Directly retrieved:
- Page 6

Search-indexed:
- Page 2
- Page 3
- Page 5
- Page 7

Pages 1 and 4 were not fully retrievable. Selected individual articles are documented in SOURCE-ARTICLE-NOTES.md.

### Templates
Directly retrieved:
- Page 1
- Page 2
- Page 3
- Page 5

Pages 4, 6 and 7 did not return full page content in this pass. Related download-library search results may refer to a broader or older category, so they are not silently treated as page-level evidence for the supplied /templates URLs.

### Data Charts
Directly retrieved:
- Page 1
- Page 4
- Page 7

Search-indexed:
- Page 2
- Page 3
- Page 5
- Page 6
- Page 8
- Page 9

Page 10 did not return content in this pass.

## Research is not bulk mirroring

The catalogue records article titles and short topic descriptions, with links to the original pages. The playbooks contain independently authored explanations, formula patterns, design rules and implementation blueprints. The repo does not contain complete copied ExcelTable articles, images or third-party workbook downloads.

## Remaining review work

1. Retry inaccessible pages with a different access route and compare page content against indexed snippets.
2. Open selected template article links and inspect downloadable files locally, where access and licence allow.
3. Record workbook sheet names, tables, formulas, named ranges, data validations, charts, pivots, queries, connections, macros and file version in a template audit report.
4. Create original synthetic-data workbook implementations for the most useful patterns.
5. Add unit tests for formula outputs and Python equivalents.
