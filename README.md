# ExcelDiffMaker

A .NET 9 console application that compares two Excel documents and produces an output file containing only the new or changed rows from the comparison document.

## Features

- **Differential row comparison** — Identifies rows in the comparison document that don't exist in the source, using exact content-based matching across all cells
- **Carte blanche tab copying** — Optionally copies specified tabs entirely from the comparison document without any comparison logic
- **Header preservation** — Copies header rows (above the starting row) from the comparison document into the output
- **Formatting retention** — Preserves cell styles, fonts, fills, borders, number formats, alignment, row heights, and column widths
- **Formula support** — Copies formulas as-is and uses cached values for comparison
- **Handles mixed data types** — Strings, numbers, dates, booleans, and empty cells are all compared correctly

## Requirements

- [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0)

## Build

```bash
dotnet build
```

## Usage

```
ExcelDiffMaker <source> <comparison> <output> <startRow> [tab1] [tab2] ...
```

### Arguments

| Argument | Required | Description |
|---|---|---|
| `source` | Yes | Path to the source Excel document (.xlsx) |
| `comparison` | Yes | Path to the comparison Excel document (.xlsx) |
| `output` | Yes | Path for the output Excel document to create (.xlsx) |
| `startRow` | Yes | Row number (1-based) where data begins; rows above this are treated as headers |
| `tab1, tab2, ...` | No | Tab names to copy carte blanche from the comparison document |

### Examples

Compare two workbooks, starting analysis at row 5:

```bash
ExcelDiffMaker "source.xlsx" "comparison.xlsx" "output.xlsx" 5
```

Compare with carte blanche tabs "Summary" and "Metadata":

```bash
ExcelDiffMaker "source.xlsx" "comparison.xlsx" "output.xlsx" 5 "Summary" "Metadata"
```

## How It Works

1. **Carte blanche tabs** — Any tab names passed as arguments 5+ are copied in their entirety from the comparison document to the output.

2. **Differential tabs** — For all other tabs in the comparison document:
   - Rows 1 through `startRow - 1` are copied as headers.
   - Each data row (from `startRow` onward) in the source document is hashed into a lookup set.
   - Each data row in the comparison document is checked against the source set. Only rows that do **not** exist in the source are written to the output.

3. **Missing source tabs** — If a tab exists in the comparison document but not in the source, all data rows are copied to the output.

4. **Tab order** — The output document preserves the tab order from the comparison document.

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.

## Author

Lonnie Watson
