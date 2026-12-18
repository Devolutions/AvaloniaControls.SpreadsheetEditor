namespace SpreadsheetEditor.Controls.Xls;

using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

using Avalonia.Media;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using global::SpreadsheetEditor.Controls.Formulas;
using global::SpreadsheetEditor.Controls.Models;

using ExcelAlignment = NPOI.SS.UserModel.HorizontalAlignment;
using ExcelVerticalAlignment = NPOI.SS.UserModel.VerticalAlignment;
using VerticalAlignment = Avalonia.Layout.VerticalAlignment;
using CellValue = global::SpreadsheetEditor.Controls.Formulas.CellValue;
using CellAddress = global::SpreadsheetEditor.Controls.Models.CellAddress;

internal static partial class XlsFile
{
    private const int RowLimit = 65_536;
    private const int ColumnLimit = 256;
    // The grid uses rectangular view models. A single cell at the far edge of an otherwise empty
    // BIFF8 sheet can otherwise cause millions of cells to be allocated before the first paint.
    private const long MaterializedCellLimit = 1_000_000;
    private const double DefaultCharacterWidth = 7;
    private const double ColumnPadding = 5;
    private const double PointsToPixels = 96d / 72;

    internal static IReadOnlyList<(string Name, SheetData Data)> Read(byte[] source, CancellationToken token)
    {
        using MemoryStream input = new(source, writable: false);
        using HSSFWorkbook workbook = new(input, preserveNodes: true);
        List<(string Name, SheetData Data)> sheets = new(workbook.NumberOfSheets);
        Dictionary<short, CellData> styles = new();
        HSSFPalette palette = workbook.GetCustomPalette();
        var extendedColors = ReadExtendedColors(workbook, palette);
        long cellCount = 0;
        for (int index = 0; index < workbook.NumberOfSheets; index++)
        {
            token.ThrowIfCancellationRequested();
            HSSFSheet sheet = (HSSFSheet)workbook.GetSheetAt(index);
            sheets.Add((sheet.SheetName, ReadSheet(workbook, palette, styles, extendedColors, sheet, index, ref cellCount, token)));
        }

        if (sheets.Count == 0)
        {
            throw new InvalidDataException("The Excel 97–2003 workbook has no worksheets.");
        }

        return sheets;
    }

    private static SheetData ReadSheet(HSSFWorkbook workbook, HSSFPalette palette,
        Dictionary<short, CellData> styles, Dictionary<(short, ExtendedColor), Color> extendedColors,
        HSSFSheet sheet, int index, ref long cellCount, CancellationToken token)
    {
        int rowCount = Math.Max(1, sheet.LastRowNum + 1);
        int columnCount = 1;
        List<int> hiddenRows = new();
        List<int> hiddenColumns = new();
        List<MergeRange> merges = new(sheet.NumMergedRegions);
        for (int i = 0; i < sheet.NumMergedRegions; i++)
        {
            CellRangeAddress merge = sheet.GetMergedRegion(i);
            rowCount = Math.Max(rowCount, merge.LastRow + 1);
            columnCount = Math.Max(columnCount, merge.LastColumn + 1);
            merges.Add(new MergeRange(merge.FirstRow, merge.FirstColumn,
                merge.LastRow - merge.FirstRow + 1, merge.LastColumn - merge.FirstColumn + 1));
        }

        foreach (IRow row in sheet)
        {
            columnCount = Math.Max(columnCount, row.LastCellNum);
            if (row.ZeroHeight)
            {
                hiddenRows.Add(row.RowNum);
            }
        }

        for (int column = 0; column < ColumnLimit; column++)
        {
            if (sheet.IsColumnHidden(column))
            {
                hiddenColumns.Add(column);
            }
        }

        cellCount += (long)rowCount * columnCount;
        if (cellCount > MaterializedCellLimit)
        {
            throw new NotSupportedException("This Excel 97–2003 workbook exceeds the grid's current worksheet size limit.");
        }

        Drawings drawings = ReadDrawings(workbook, sheet);
        // The first 16 XFs in BIFF8 are built-in styles; XF 15 is the default cell XF.
        CellData defaultCell = GetStyle(workbook, palette, styles, extendedColors, workbook.GetCellStyleAt(15));
        ICellStyle?[] columnStyles = Enumerable.Range(0, columnCount).Select(sheet.GetColumnStyle).ToArray();
        IReadOnlyList<CellData>[] rows = new IReadOnlyList<CellData>[rowCount];
        double[] heights = new double[rowCount];
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
        {
            token.ThrowIfCancellationRequested();
            IRow? row = sheet.GetRow(rowIndex);
            ICellStyle? rowStyle = row?.RowStyle;
            CellData[] cells = new CellData[columnCount];
            for (int column = 0; column < columnCount; column++)
            {
                ICell? cell = row?.GetCell(column);
                ICellStyle? cellStyle = cell?.CellStyle ?? rowStyle ?? columnStyles[column];
                CellData style = cellStyle is null ? defaultCell : GetStyle(workbook, palette, styles, extendedColors, cellStyle);
                cells[column] = cell is null ? style : ReadCell(workbook, palette, cell, style);
                if (drawings.Notes.TryGetValue(new CellAddress(rowIndex, column), out var note))
                    cells[column] = cells[column] with { Comment = note.Text, CommentAuthor = note.Author };
            }
            rows[rowIndex] = cells;
            heights[rowIndex] = (row?.HeightInPoints ?? sheet.DefaultRowHeightInPoints) * PointsToPixels;
        }

        Dictionary<string, string> names = new(StringComparer.OrdinalIgnoreCase);
        foreach (IName name in workbook.GetAllNames())
        {
            if (!name.IsFunctionName && !name.IsDeleted && (name.SheetIndex == -1 || name.SheetIndex == index))
            {
                string? formula = name.RefersToFormula;
                if (!string.IsNullOrEmpty(formula))
                {
                    names[name.NameName] = formula;
                }
            }
        }

        CellRange? filterRange = null;
        if (names.Remove("_FilterDatabase", out string? filterFormula) &&
            CellRange.TryParse(filterFormula[(filterFormula.LastIndexOf('!') + 1)..], out CellRange filter))
            filterRange = filter;
        var (bars, rules) = ReadConditionalFormats(sheet, palette, rows);
        PaneInformation? pane = sheet.PaneInformation;
        WSBoolRecord? outline = sheet.Sheet.FindFirstRecordBySid(WSBoolRecord.sid) as WSBoolRecord;
        return new SheetData
        {
            Cells = rows,
            DefaultCell = defaultCell,
            DefaultColumnWidth = FromColumnWidth(sheet.DefaultColumnWidth * 256),
            ColumnWidths = Enumerable.Range(0, ColumnLimit).Select(column => FromColumnWidth(sheet.GetColumnWidth(column))).ToArray(),
            RowHeights = heights,
            HiddenColumns = hiddenColumns,
            HiddenRows = hiddenRows,
            Merges = merges,
            Names = names,
            Images = drawings.Images,
            Charts = drawings.Charts,
            Shapes = drawings.Shapes,
            DataBars = bars,
            CellValueRules = rules,
            AutoFilterRange = filterRange,
            LegacyFilteredColumns = filterRange is { } range
                ? sheet.Sheet.Records.OfType<Record>().Where(record => record.Sid == 0x009E)
                    .Select(record => record.Serialize()).Where(bytes => bytes.Length >= 6)
                    .Select(bytes => (int)BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(4)))
                    .Where(column => column < range.ColumnSpan).Select(column => range.Column + column).Distinct().ToArray()
                : Array.Empty<int>(),
            PivotHeaders = ReadPivotHeaders(sheet),
            ShowGridLines = sheet.DisplayGridlines,
            FrozenRows = pane?.IsFreezePane() == true ? pane.HorizontalSplitPosition : 0,
            FrozenColumns = pane?.IsFreezePane() == true ? pane.VerticalSplitPosition : 0,
            RowGroups = ReadGroups(rowCount, row => sheet.GetRow(row)?.OutlineLevel ?? 0,
                row => sheet.GetRow(row)?.ZeroHeight == true, outline?.RowSumsBelow ?? true),
            ColumnGroups = ReadGroups(ColumnLimit, column => sheet.GetColumnOutlineLevel(column),
                sheet.IsColumnHidden, outline?.RowSumsRight ?? true),
            TabColor = sheet.Sheet.FindFirstRecordBySid(SheetExtRecord.sid) is SheetExtRecord { IsAutoColor: false } color
                ? ReadColor(palette, color.TabColorIndex) : null,
            Visibility = workbook.IsSheetVeryHidden(index) ? "veryHidden" : workbook.IsSheetHidden(index) ? "hidden" : "visible",
            ProtectionXml = sheet.Protect ? "<sheetProtection sheet=\"1\" />" : null,
        };
    }

    private static List<SheetOutlineGroup> ReadGroups(int count, Func<int, int> levelAt, Func<int, bool> hidden, bool summaryAfter)
    {
        List<SheetOutlineGroup> groups = new();
        for (int level = 1; level <= 7; level++)
        {
            int start = -1;
            bool collapsed = false;
            for (int index = 0; index <= count; index++)
            {
                if (index < count && levelAt(index) >= level)
                {
                    if (start < 0)
                    {
                        start = index;
                        collapsed = true;
                    }
                    collapsed &= hidden(index);
                }
                else if (start >= 0)
                {
                    groups.Add(new SheetOutlineGroup(start, index - start, level, collapsed, summaryAfter));
                    start = -1;
                }
            }
        }
        return groups;
    }

    private static List<CellAddress> ReadPivotHeaders(HSSFSheet sheet)
    {
        List<CellAddress> headers = new();
        foreach (Record record in sheet.Sheet.Records.OfType<Record>().Where(record => record.Sid == 0x00B0))
        {
            ReadOnlySpan<byte> view = record.Serialize().AsSpan(4);
            if (view.Length < 26) continue;
            int firstRow = BinaryPrimitives.ReadUInt16LittleEndian(view);
            int firstColumn = BinaryPrimitives.ReadUInt16LittleEndian(view[4..]);
            int firstHeaderRow = BinaryPrimitives.ReadUInt16LittleEndian(view[8..]);
            int firstDataRow = BinaryPrimitives.ReadUInt16LittleEndian(view[10..]);
            int firstDataColumn = BinaryPrimitives.ReadUInt16LittleEndian(view[12..]);
            int rowFields = BinaryPrimitives.ReadUInt16LittleEndian(view[22..]);
            int columnFields = BinaryPrimitives.ReadUInt16LittleEndian(view[24..]);
            if (firstDataRow > 0 && rowFields > 0)
                headers.Add(new CellAddress(firstDataRow - 1, firstColumn));
            if (columnFields > 0)
                headers.Add(new CellAddress(Math.Max(firstRow, firstHeaderRow - 1), firstDataColumn));
        }
        return headers;
    }

    private static CellData ReadCell(HSSFWorkbook workbook, HSSFPalette palette, ICell cell, CellData style)
    {
        bool formula = cell.CellType == CellType.Formula;
        CellValue value = GetValue(cell, formula ? cell.CachedFormulaResultType : cell.CellType);
        string text = formula ? "=" + cell.CellFormula :
            value.Kind == CellValueKind.Number ? value.Number.ToString("R", CultureInfo.InvariantCulture) : value.AsText();
        return style with
        {
            Text = text,
            Alignment = cell.CellStyle.Alignment == ExcelAlignment.General ? value.Kind switch
            {
                CellValueKind.Number => TextAlignment.Right,
                CellValueKind.Boolean or CellValueKind.Error => TextAlignment.Center,
                _ => style.Alignment,
            } : style.Alignment,
            FormulaResult = !formula ? null : value.Kind == CellValueKind.Number
                ? NumberFormatter.Format(value.Number, style.NumberFormat) : value.AsText(),
            FormulaNumericValue = formula && value.Kind == CellValueKind.Number ? value.Number : null,
            FormulaValue = formula ? value : null,
            RichText = !formula && cell.CellType == CellType.String ? ReadRichText(workbook, palette, cell, text) : null,
            Comment = cell.CellComment?.String.String,
            CommentAuthor = cell.CellComment?.Author,
            Hyperlink = cell.Hyperlink is { } link
                ? (link.Type == HyperlinkType.Document ? "#" : string.Empty) + link.Address
                : null,
        };
    }

    private static CellValue GetValue(ICell cell, CellType type) => type switch
    {
        CellType.Numeric => CellValue.FromNumber(cell.NumericCellValue),
        CellType.String => CellValue.FromText(cell.StringCellValue),
        CellType.Boolean => CellValue.FromBool(cell.BooleanCellValue),
        CellType.Error => CellValue.FromError(FormulaError.ForInt(cell.ErrorCellValue).String),
        _ => CellValue.Empty,
    };

    private static CellData GetStyle(HSSFWorkbook workbook, HSSFPalette palette, Dictionary<short, CellData> styles,
        Dictionary<(short, ExtendedColor), Color> extendedColors, ICellStyle style)
    {
        if (styles.TryGetValue(style.Index, out CellData cached))
        {
            return cached;
        }

        IFont font = workbook.GetFontAt(style.FontIndex);
        Color? Resolve(ExtendedColor property, short index) =>
            extendedColors.TryGetValue((style.Index, property), out Color color) ? color : ReadColor(palette, index);
        CellEdge? Edge(BorderStyle kind, ExtendedColor property, short index) =>
            ReadEdge(kind, Resolve(property, index));
        Color? background = style.FillPattern == FillPattern.NoFill ? null : Resolve(ExtendedColor.FillForeground, style.FillForegroundColor);
        CellEdge? diagonal = Edge(style.BorderDiagonalLineStyle, ExtendedColor.Diagonal, style.BorderDiagonalColor);
        CellAppearance appearance = new()
        {
            VerticalAlignment = style.VerticalAlignment switch
            {
                ExcelVerticalAlignment.Top => VerticalAlignment.Top,
                ExcelVerticalAlignment.Center => VerticalAlignment.Center,
                _ => VerticalAlignment.Bottom,
            },
            Rotation = style.Rotation,
            Indent = style.Indention,
            ShrinkToFit = style.ShrinkToFit,
            DoubleUnderline = font.Underline is FontUnderlineType.Double or FontUnderlineType.DoubleAccounting,
            AccountingUnderline = font.Underline is FontUnderlineType.SingleAccounting or FontUnderlineType.DoubleAccounting,
            Script = FontScript(font),
            HorizontalMode = style.Alignment switch
            {
                ExcelAlignment.Fill => "fill",
                ExcelAlignment.CenterSelection => "centerAcross",
                ExcelAlignment.Distributed => "distributed",
                _ => null,
            },
            Locked = style.IsLocked,
            Top = Edge(style.BorderTop, ExtendedColor.TopBorder, style.TopBorderColor),
            Bottom = Edge(style.BorderBottom, ExtendedColor.BottomBorder, style.BottomBorderColor),
            Left = Edge(style.BorderLeft, ExtendedColor.LeftBorder, style.LeftBorderColor),
            Right = Edge(style.BorderRight, ExtendedColor.RightBorder, style.RightBorderColor),
            DiagonalUp = ((int)style.BorderDiagonal & 2) != 0 ? diagonal : null,
            DiagonalDown = ((int)style.BorderDiagonal & 1) != 0 ? diagonal : null,
            Fill = style.FillPattern is FillPattern.NoFill or FillPattern.SolidForeground ? null : new CellFill
            {
                Pattern = FillPatternName(style.FillPattern),
                Foreground = background,
                Background = Resolve(ExtendedColor.FillBackground, style.FillBackgroundColor),
            },
        };
        CellData result = new(string.Empty, font.IsBold, font.IsItalic, font.Underline != FontUnderlineType.None,
            Resolve(ExtendedColor.Text, font.Color), background, font.FontHeightInPoints,
            style.Alignment == ExcelAlignment.Center || style.Alignment == ExcelAlignment.CenterSelection ? TextAlignment.Center :
            style.Alignment == ExcelAlignment.Right ? TextAlignment.Right :
            style.Alignment == ExcelAlignment.Justify ? TextAlignment.Justify : TextAlignment.Left,
            style.GetDataFormatString(), font.FontName, font.IsStrikeout)
        {
            WrapText = style.WrapText,
            Appearance = appearance,
        };
        styles.Add(style.Index, result);
        return result;
    }

    private static Color? ReadColor(HSSFPalette palette, short index) =>
        index != IndexedColors.Automatic.Index && palette.GetColor(index)?.GetTriplet() is { Length: 3 } rgb
            ? Color.FromRgb((byte)rgb[0], (byte)rgb[1], (byte)rgb[2])
            : null;

    private static CellEdge? ReadEdge(BorderStyle style, Color? color) =>
        style == BorderStyle.None ? null : new CellEdge(
            char.ToLowerInvariant(style.ToString()[0]) + style.ToString()[1..], color ?? Colors.Black);

    private static string? FontScript(IFont font) => font.TypeOffset == FontSuperScript.Super ? "superscript" :
        font.TypeOffset == FontSuperScript.Sub ? "subscript" : null;

    private static IReadOnlyList<CellRun>? ReadRichText(HSSFWorkbook workbook, HSSFPalette palette, ICell cell, string text)
    {
        if (cell.RichStringCellValue is not HSSFRichTextString { NumFormattingRuns: > 0 } rich)
        {
            return null;
        }

        List<CellRun> runs = new();
        int start = 0;
        short fontIndex = cell.CellStyle.FontIndex;
        for (int i = 0; i <= rich.NumFormattingRuns; i++)
        {
            int end = i == rich.NumFormattingRuns ? text.Length : Math.Clamp(rich.GetIndexOfFormattingRun(i), start, text.Length);
            if (end > start)
            {
                IFont font = workbook.GetFontAt(fontIndex);
                runs.Add(new CellRun(text[start..end], font.IsBold, font.IsItalic, font.Underline != FontUnderlineType.None,
                    ReadColor(palette, font.Color), null, font.IsStrikeout)
                {
                    FontFamily = font.FontName,
                    FontSize = font.FontHeightInPoints,
                    Script = FontScript(font),
                });
            }
            if (i < rich.NumFormattingRuns)
            {
                fontIndex = rich.GetFontOfFormattingRun(i);
                start = end;
            }
        }
        return runs;
    }

    private static double FromColumnWidth(double units) => units / 256d * DefaultCharacterWidth + ColumnPadding;

    private static int ToColumnWidth(double pixels) =>
        (int)Math.Clamp(Math.Round((pixels - ColumnPadding) * 256 / DefaultCharacterWidth), 0, 255 * 256);

    private static string FillPatternName(FillPattern pattern) => pattern switch
    {
        FillPattern.FineDots => "mediumGray",
        FillPattern.AltBars => "darkGray",
        FillPattern.SparseDots => "lightGray",
        FillPattern.ThickHorizontalBands => "darkHorizontal",
        FillPattern.ThickVerticalBands => "darkVertical",
        FillPattern.ThickBackwardDiagonals => "darkDown",
        FillPattern.ThickForwardDiagonals => "darkUp",
        FillPattern.BigSpots => "darkGrid",
        FillPattern.Bricks => "darkTrellis",
        FillPattern.ThinHorizontalBands => "lightHorizontal",
        FillPattern.ThinVerticalBands => "lightVertical",
        FillPattern.ThinBackwardDiagonals => "lightDown",
        FillPattern.ThinForwardDiagonals => "lightUp",
        FillPattern.Squares => "lightGrid",
        FillPattern.Diamonds => "lightTrellis",
        FillPattern.LessDots => "gray125",
        FillPattern.LeastDots => "gray0625",
        _ => "solid",
    };
}
