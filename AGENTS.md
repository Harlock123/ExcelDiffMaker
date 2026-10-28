# AGENTS.md

Notes for anyone, human or AI agent, changing this code. `README.md` covers what the tool does and its arguments;
this file covers how the code is put together and what to watch when changing it.

## What this is

A small .NET 9 console tool that compares two `.xlsx` workbooks and writes a third. Tabs named on the command
line keep only the rows of the comparison workbook that are not in the source; every other tab is copied whole.
It uses ClosedXML (0.105.0) and runs anywhere .NET 9 does.

## Commands

```bash
dotnet build ExcelDiffMaker.sln
dotnet run --project ExcelDiffMaker -- <source> <comparison> <output> <startRow> [tab1] [tab2] ...
```

There are no tests yet. With fewer than four arguments the tool prints its usage and exits with code 1.

## Layout

- `ExcelDiffMaker.sln`: the solution, with one project.
- `ExcelDiffMaker/ExcelDiffMaker.csproj`: `net9.0` executable, nullable and implicit usings on.
- `ExcelDiffMaker/Program.cs`: the whole program.
  - `Main` checks the arguments and the input files, and creates the output folder if needed.
  - `ProcessWorkbooks` walks the comparison workbook's tabs in order and picks diff or copy for each.
  - `ProcessDifferentialSheet` copies the header rows, then copies each data row whose signature is not in the
    source tab.
  - `GetRowSignature` joins a row's cached cell values with tabs; this is what "the same row" means.
  - `CopyRow` copies formulas (or values), styles and the row height.

## Rules that keep it working

- **Rows match on cached values.** Comparison uses `CachedValue`, so formula cells compare by their last
  calculated result, and rows match only if every cell up to the wider of the two tabs' used columns is equal.
- **The comparison workbook drives the output.** Tab order, headers (rows above `startRow`) and column widths come
  from it, never from the source.
- **Diff tab names are case-insensitive** (`StringComparer.OrdinalIgnoreCase`). A diff tab missing from the source
  copies all its data rows; one missing from the comparison only prints a warning.
- **Exit codes.** `Main` returns 1 on bad arguments, missing files or any exception, and 0 on success. Keep errors
  on `Console.Error`.

## Making a change

- Try changes against small sample workbooks; there is no test project to catch regressions.
- Keep `PrintUsage` and the README's argument table in step with any change to the arguments.
