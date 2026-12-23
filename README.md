# ExcelDiffMaker

<img src="ExcelDiffMaker/Assets/AppIcon.png" width="96" alt="ExcelDiffMaker icon: a comparison sheet in front of a source sheet, its new row picked out">

A .NET 9 console application that compares two Excel documents and produces an output file containing only the new or changed rows from the comparison document.

## Features

- **Selective differential comparison** — Only the tabs you specify are diffed; rows in the comparison document that don't exist in the source are kept, using exact content-based matching across all cells
- **Carte blanche tab copying** — All tabs not listed for diffing are copied entirely from the comparison document without any comparison logic
- **Header preservation** — Copies header rows (above the starting row) from the comparison document into the output
- **Formatting retention** — Preserves cell styles, fonts, fills, borders, number formats, alignment, row heights, and column widths
- **Formula support** — Copies formulas as-is and uses cached values for comparison
- **Handles mixed data types** — Strings, numbers, dates, booleans, and empty cells are all compared correctly

## Download

Builds for Windows, macOS and Linux (x64 and Arm64 each) are on the repository's
[Releases](https://github.com/Harlock123/ExcelDiffMaker/releases) page: `latest` is the newest build of main, and
each `v*` tag is a release. Each download is one self-contained program (no .NET install needed). It's a console
program: run it from a terminal or command prompt.

- **Windows:** unzip `ExcelDiffMaker-win-x64.zip` (or `-win-arm64`) and run `ExcelDiffMaker.exe`.
- **macOS:** `tar -xzf ExcelDiffMaker-osx-arm64.tar.gz` (Apple silicon; `-osx-x64` for Intel) and run
  `./ExcelDiffMaker`. The first time, macOS won't run it because it isn't signed with an Apple developer ID: open
  **System Settings › Privacy & Security**, click **Allow Anyway** next to ExcelDiffMaker, and run it again. If
  that option doesn't appear, run `xattr -d com.apple.quarantine ExcelDiffMaker` once in the folder you unpacked
  it to.
- **Linux:** `tar -xzf ExcelDiffMaker-linux-x64.tar.gz` (or `-linux-arm64`) and run `./ExcelDiffMaker`.

`ExcelDiffMaker --version` (or `-v`) prints the version.

## Building

Needs the [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0) or newer.

```bash
dotnet build -c Release -warnaserror
dotnet publish ExcelDiffMaker/ExcelDiffMaker.csproj -c Release -r linux-x64 --self-contained true \
  -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:IncludeAllContentForSelfExtract=true
```

The version is `<Version>` in `ExcelDiffMaker/ExcelDiffMaker.csproj`. CI (`.github/workflows/build.yml`) builds
every push, refreshes the `latest` pre-release from main, and makes a release on `v*` tags.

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
| `tab1, tab2, ...` | No | Tab names to examine for differences (all other tabs are copied carte blanche) |

### Examples

Diff only the "Data" tab, copy everything else carte blanche:

```bash
ExcelDiffMaker "source.xlsx" "comparison.xlsx" "output.xlsx" 5 "Data"
```

Diff the "Data" and "Records" tabs, copy everything else carte blanche:

```bash
ExcelDiffMaker "source.xlsx" "comparison.xlsx" "output.xlsx" 5 "Data" "Records"
```

## How It Works

1. **Differential tabs** — Any tab names passed as arguments 5+ are compared against the source:
   - Rows 1 through `startRow - 1` are copied as headers.
   - Each data row (from `startRow` onward) in the source document is hashed into a lookup set.
   - Each data row in the comparison document is checked against the source set. Only rows that do **not** exist in the source are written to the output.

2. **Carte blanche tabs** — All other tabs in the comparison document are copied in their entirety to the output.

3. **Missing source tabs** — If a diff tab exists in the comparison document but not in the source, all data rows are copied to the output.

4. **Tab order** — The output document preserves the tab order from the comparison document.

## The icon

`ExcelDiffMaker/Assets/AppIcon.svg` (and `AppIcon-small.svg`, drawn on a pixel grid for 16–24 px) is the source;
run `ExcelDiffMaker/Assets/make-icons.sh` after changing either, and commit the `AppIcon.ico`, `AppIcon.png` and
`AppIcon.icns` it writes. The `.ico` is embedded in the Windows `.exe` (`ApplicationIcon`).

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.

## Author

Lonnie Watson
