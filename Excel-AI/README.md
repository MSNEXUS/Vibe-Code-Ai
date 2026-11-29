# Excel AI

A practical Excel knowledge base and Python-assisted spreadsheet toolkit.

This section is an original, source-attributed learning and implementation library inspired by topics covered in ExcelTable.com's **Excel Formula Examples** and **Analyses & Reports** collections.

> Copyright and attribution: this repository does not republish ExcelTable articles, screenshots, paid/private material, or downloadable workbooks. It contains independently written explanations, new examples, formula patterns and implementation notes, with links back to the source articles. Consult the original source for its full treatment and examples.

## Scope

- Formula cookbook: lookup, text, logical, date/time, financial, statistical, dynamic-array and table formulas.
- Analysis and reporting: financial ratios, working capital, receivables/payables, forecasting, KPI, ABC/XYZ, variance and sensitivity analysis.
- Reusable example datasets and workbook specifications.
- Excel 365 / Excel 2024 compatibility notes.
- Python companion architecture for extracting, validating, analysing and exporting spreadsheet data.

## Navigation

- [Formula Cookbook](FORMULA-COOKBOOK.md)
- [Analyses & Reports Playbook](ANALYSES-AND-REPORTS.md)
- [Excel AI Architecture](ARCHITECTURE.md)
- [Formula and report example catalogue](SOURCE-CATALOG.md)
- [Expanded 9-page / 7-page collection index](COLLECTION-INDEX.md)
- [Selected source-article formula and analysis notes](SOURCE-ARTICLE-NOTES.md)
- [Extended formula reference](EXTENDED-FORMULA-REFERENCE.md)
- [Analysis methods catalogue](ANALYSIS-METHODS-CATALOGUE.md)
- [Dashboard and workbook template gallery](DASHBOARD-TEMPLATES-GALLERY.md)
- [Charts and visualisation playbook](CHARTS-AND-VISUALIZATION-PLAYBOOK.md)
- [Four-collection research map](RESEARCH-MAP.md)
- [Source and coverage notes](SOURCES-AND-COVERAGE.md)

## Formula conventions

- Examples use English Excel function names and comma argument separators.
- Examples target Microsoft 365 / Excel 2024 unless marked otherwise.
- Structured references use illustrative table names such as `Transactions`, `Sales`, and `Ledger`.
- Financial examples should use consistent signs, dates, currencies and accounting definitions.
- Formula outputs must be independently tested against a known result before production use.

## Python companion

The recommended hybrid pattern is:

1. Excel remains the familiar workbook interface and reporting surface.
2. Python handles repeatable ingestion, validation, transformation and analysis.
3. SQLite or another appropriate local database stores structured records when persistence and auditability are needed.
4. Excel files are generated/refreshed as outputs; original source files are retained unchanged.

See [ARCHITECTURE.md](ARCHITECTURE.md).

## Disclaimer

This is an educational reference. Financial ratios and forecasting outputs depend on definitions, accounting policies, data quality and assumptions. They are not professional audit, investment, lending or tax advice.
