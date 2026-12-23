using ClosedXML.Excel;

namespace ExcelDiffMaker;

public static class Program
{
    public static int Main(string[] args)
    {
        if (args is ["--version" or "-v"])
        {
            var version = typeof(Program).Assembly.GetName().Version;
            Console.WriteLine($"ExcelDiffMaker {version?.ToString(3)}");
            return 0;
        }

        // Validate minimum argument count
        if (args.Length < 4)
        {
            PrintUsage();
            return 1;
        }

        var sourcePath = args[0];
        var comparisonPath = args[1];
        var outputPath = args[2];

        // Parse and validate starting row
        if (!int.TryParse(args[3], out var startingRow) || startingRow < 1)
        {
            Console.Error.WriteLine($"Error: Invalid starting row '{args[3]}'. Must be a positive integer.");
            return 1;
        }

        // Collect tab names to examine for differences from remaining arguments
        var diffTabs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 4; i < args.Length; i++)
            diffTabs.Add(args[i]);

        // Validate input files exist
        if (!File.Exists(sourcePath))
        {
            Console.Error.WriteLine($"Error: Source file not found: {sourcePath}");
            return 1;
        }

        if (!File.Exists(comparisonPath))
        {
            Console.Error.WriteLine($"Error: Comparison file not found: {comparisonPath}");
            return 1;
        }

        // Ensure the output directory exists
        var outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
        {
            Directory.CreateDirectory(outputDir);
            Console.WriteLine($"Created output directory: {outputDir}");
        }

        try
        {
            ProcessWorkbooks(sourcePath, comparisonPath, outputPath, startingRow, diffTabs);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            return 1;
        }

        Console.WriteLine();
        Console.WriteLine($"Output written to: {outputPath}");
        Console.WriteLine("Done.");
        return 0;
    }

    private static void ProcessWorkbooks(
        string sourcePath,
        string comparisonPath,
        string outputPath,
        int startingRow,
        HashSet<string> diffTabs)
    {
        using var sourceWb = new XLWorkbook(sourcePath);
        using var comparisonWb = new XLWorkbook(comparisonPath);
        using var outputWb = new XLWorkbook();

        Console.WriteLine($"Source file:     {sourcePath}");
        Console.WriteLine($"Comparison file: {comparisonPath}");
        Console.WriteLine($"Starting row:    {startingRow}");

        if (diffTabs.Count > 0)
            Console.WriteLine($"Diff tabs: {string.Join(", ", diffTabs)}");
        else
            Console.WriteLine("No diff tabs specified — all tabs will be copied carte blanche.");

        Console.WriteLine();

        // Process each worksheet in the comparison workbook, preserving tab order
        foreach (var compSheet in comparisonWb.Worksheets)
        {
            var sheetName = compSheet.Name;

            if (diffTabs.Contains(sheetName))
            {
                // Differential comparison
                Console.WriteLine($"[{sheetName}] Performing differential comparison...");

                // Check if this tab exists in the source workbook
                IXLWorksheet? sourceSheet = null;
                if (sourceWb.Worksheets.TryGetWorksheet(sheetName, out var found))
                    sourceSheet = found;

                ProcessDifferentialSheet(compSheet, sourceSheet, outputWb, startingRow, sheetName);
            }
            else
            {
                // Copy the entire tab from the comparison document
                Console.WriteLine($"[{sheetName}] Copying carte blanche from comparison...");
                CopyEntireSheet(compSheet, outputWb);
                Console.WriteLine($"[{sheetName}] Copied completely.");
            }
        }

        // Warn about diff tabs that weren't found in the comparison workbook
        foreach (var tabName in diffTabs)
        {
            if (!comparisonWb.Worksheets.TryGetWorksheet(tabName, out _))
                Console.WriteLine($"Warning: Diff tab '{tabName}' not found in comparison document.");
        }

        outputWb.SaveAs(outputPath);
    }

    /// <summary>
    /// Copies an entire worksheet from source to the output workbook.
    /// </summary>
    private static void CopyEntireSheet(IXLWorksheet source, XLWorkbook outputWb)
    {
        source.CopyTo(outputWb, source.Name);
    }

    /// <summary>
    /// Processes a tab by copying headers and only those data rows from the comparison
    /// that do not exist in the source.
    /// </summary>
    private static void ProcessDifferentialSheet(
        IXLWorksheet compSheet,
        IXLWorksheet? sourceSheet,
        XLWorkbook outputWb,
        int startingRow,
        string sheetName)
    {
        var outputSheet = outputWb.Worksheets.Add(sheetName);

        // Determine the used range boundaries from the comparison sheet
        var compUsedRange = compSheet.RangeUsed();
        if (compUsedRange is null)
        {
            Console.WriteLine($"[{sheetName}] Comparison sheet is empty. Created empty tab.");
            return;
        }

        var lastColComp = compUsedRange.LastColumn().ColumnNumber();

        // Copy header rows (row 1 through startingRow - 1) from the comparison sheet
        var headerRowCount = startingRow - 1;
        if (headerRowCount > 0)
            CopyRows(compSheet, outputSheet, 1, headerRowCount, 1, lastColComp);

        // Build a set of row signatures from the source sheet for fast lookup
        var sourceRowSignatures = new HashSet<string>();
        if (sourceSheet is not null)
        {
            var sourceUsedRange = sourceSheet.RangeUsed();
            if (sourceUsedRange is not null)
            {
                var lastRowSource = sourceUsedRange.LastRow().RowNumber();
                var lastColSource = sourceUsedRange.LastColumn().ColumnNumber();
                // Use the wider column range for comparison
                var compCols = Math.Max(lastColComp, lastColSource);

                for (var r = startingRow; r <= lastRowSource; r++)
                    sourceRowSignatures.Add(GetRowSignature(sourceSheet, r, compCols));

                // Also update lastColComp to use the wider range for comparison consistency
                lastColComp = compCols;
            }
        }

        // Walk through comparison data rows and copy those not found in source
        var lastRowComp = compUsedRange.LastRow().RowNumber();
        var outputRow = startingRow;
        var copiedCount = 0;
        var skippedCount = 0;

        for (var r = startingRow; r <= lastRowComp; r++)
        {
            var signature = GetRowSignature(compSheet, r, lastColComp);

            if (sourceRowSignatures.Contains(signature))
            {
                skippedCount++;
            }
            else
            {
                CopyRow(compSheet, outputSheet, r, outputRow, lastColComp);
                outputRow++;
                copiedCount++;
            }
        }

        // If the source sheet didn't exist, note it
        if (sourceSheet is null)
            Console.WriteLine($"[{sheetName}] Tab not found in source — all data rows copied.");

        Console.WriteLine($"[{sheetName}] {copiedCount} new row(s) copied, {skippedCount} existing row(s) skipped.");

        // Copy column widths from comparison sheet
        for (var c = 1; c <= lastColComp; c++)
        {
            var compCol = compSheet.Column(c);
            if (compCol.Width > 0)
                outputSheet.Column(c).Width = compCol.Width;
        }
    }

    /// <summary>
    /// Generates a string signature for a row based on all cell values up to the given column count.
    /// This enables fast, content-based row comparison.
    /// </summary>
    private static string GetRowSignature(IXLWorksheet sheet, int row, int colCount)
    {
        var parts = new string[colCount];
        for (var c = 1; c <= colCount; c++)
        {
            var cell = sheet.Cell(row, c);
            // Use the cached value to capture the resolved content regardless of data type.
            // This handles strings, numbers, dates, booleans, and formula results uniformly.
            parts[c - 1] = cell.CachedValue.ToString() ?? string.Empty;
        }

        return string.Join("\t", parts);
    }

    /// <summary>
    /// Copies a range of rows from one sheet to another, preserving values and formatting.
    /// </summary>
    private static void CopyRows(
        IXLWorksheet source,
        IXLWorksheet target,
        int fromRow,
        int toRow,
        int targetStartRow,
        int colCount)
    {
        var targetRow = targetStartRow;
        for (var r = fromRow; r <= toRow; r++)
        {
            CopyRow(source, target, r, targetRow, colCount);
            targetRow++;
        }
    }

    /// <summary>
    /// Copies a single row's cell values, formulas, and formatting from source to target.
    /// </summary>
    private static void CopyRow(
        IXLWorksheet source,
        IXLWorksheet target,
        int sourceRow,
        int targetRow,
        int colCount)
    {
        // Copy the row height
        target.Row(targetRow).Height = source.Row(sourceRow).Height;

        for (var c = 1; c <= colCount; c++)
        {
            var sourceCell = source.Cell(sourceRow, c);
            var targetCell = target.Cell(targetRow, c);

            // Copy value or formula
            if (sourceCell.HasFormula)
            {
                targetCell.FormulaA1 = sourceCell.FormulaA1;
            }
            else
            {
                targetCell.Value = sourceCell.Value;
            }

            // Copy cell style (font, fill, border, number format, alignment)
            targetCell.Style = sourceCell.Style;
        }
    }

    private static void PrintUsage()
    {
        Console.WriteLine("ExcelDiffMaker - Compare and merge Excel documents");
        Console.WriteLine();
        Console.WriteLine("Usage:");
        Console.WriteLine("  ExcelDiffMaker <source> <comparison> <output> <startRow> [tab1] [tab2] ...");
        Console.WriteLine();
        Console.WriteLine("Arguments:");
        Console.WriteLine("  source       Path to the source Excel document (.xlsx)");
        Console.WriteLine("  comparison   Path to the comparison Excel document (.xlsx)");
        Console.WriteLine("  output       Path for the output Excel document to create (.xlsx)");
        Console.WriteLine("  startRow     Row number (1-based) to begin analysis");
        Console.WriteLine("  tab1, tab2   Optional tab names to examine for differences");
        Console.WriteLine();
        Console.WriteLine("Examples:");
        Console.WriteLine("  ExcelDiffMaker \"source.xlsx\" \"comparison.xlsx\" \"output.xlsx\" 5 \"Data\"");
        Console.WriteLine("  ExcelDiffMaker \"source.xlsx\" \"comp.xlsx\" \"out.xlsx\" 5 \"Data\" \"Records\"");
        Console.WriteLine();
        Console.WriteLine("Description:");
        Console.WriteLine("  Tabs listed after the start row are compared against the source; only rows");
        Console.WriteLine("  from the comparison that do not exist in the source are written to the output.");
        Console.WriteLine("  All other tabs are copied carte blanche from the comparison document.");
    }
}
