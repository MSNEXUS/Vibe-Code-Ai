# Excel AI — Hybrid Architecture

## Chosen direction

**Hybrid interface with Python as the processing engine.** Excel remains a user-facing workbook/reporting layer; Python owns repeatable processing and validation.

## Logical components

```text
Excel 2024 Interface
  ├── Input / review worksheets
  ├── Dashboard and PivotTables
  └── Exported report workbooks
          │
          ▼
Python Application Layer
  ├── import adapters (xlsx, csv, pdf)
  ├── validation and reconciliation
  ├── formula/report calculation services
  ├── analysis modules
  └── Excel export / refresh
          │
          ▼
Storage
  ├── SQLite for local structured records
  ├── original source files (immutable evidence)
  └── generated reports / audit exports
```

## Responsibilities

### Excel
- Friendly input and review surface.
- Formula demonstrations and teaching examples.
- Dashboard, PivotTable and chart presentation.
- Filtered exports for users.
- No authoritative source-data rewriting.

### Python
- File selection and import orchestration.
- Header mapping and type validation.
- Decimal-safe financial calculations.
- Reconciliation and exception generation.
- Formula/analysis recipes exposed as tested functions.
- Workbook generation using openpyxl or XlsxWriter.
- Optional pandas for tabular transformations.

### SQLite
- Persistent local database for records and metadata.
- Transactions, categories, rules, import batches and audit trail.
- Unique constraints, foreign keys and indexes.
- Integer minor currency units or Decimal text representation for money.

## Proposed project structure

```text
Excel-AI/
  README.md
  FORMULA-COOKBOOK.md
  ANALYSES-AND-REPORTS.md
  ARCHITECTURE.md
  SOURCE-CATALOG.md
  SOURCES-AND-COVERAGE.md
  examples/
    README.md
  data/
    README.md
  python/
    README.md
  tests/
    README.md
```

## Engineering rules

1. Preserve source values; write cleaned/normalized values into separate fields.
2. Never use a display-formatted value as the only authoritative money value.
3. Use Decimal or integer minor units for financial calculations.
4. Validate row counts, keys, sign/direction and totals before accepting an import.
5. Use explicit, named formulas and documented assumptions.
6. Test formulas with known inputs and expected outputs.
7. Include source links and attribution for external inspiration.
8. Keep downloaded third-party template files out of the repository unless their licence clearly permits redistribution.
9. Keep secrets, private account data and personal financial statements out of Git.
10. Make refresh and export operations reproducible and logged.

## Compatibility

The user's confirmed environment is Microsoft Excel 2024 64-bit. Core formulas in the cookbook use functions available in modern Excel; formulas using XLOOKUP, FILTER, SORT, TAKE, TEXTBEFORE and TEXTAFTER require a modern dynamic-array capable version. Provide alternatives for older Excel where needed.

## Next implementation increments

- Build a Python formula/analysis library with unit tests.
- Add safe workbook import/export adapters.
- Add sample synthetic datasets (not copied website templates).
- Build a sample Excel dashboard generated from synthetic data.
- Add a small local desktop UI only after the processing APIs stabilise.
