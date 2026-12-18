namespace SpreadsheetEditor.Controls.Xls;

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

using Avalonia.Media;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using global::SpreadsheetEditor.Controls.Formulas;
using global::SpreadsheetEditor.Controls.Models;

using ExcelAlignment = NPOI.SS.UserModel.HorizontalAlignment;
using ExcelVerticalAlignment = NPOI.SS.UserModel.VerticalAlignment;
using VerticalAlignment = Avalonia.Layout.VerticalAlignment;

internal static partial class XlsFile
{
    internal sealed record Document(byte[] Bytes, IReadOnlyList<(string Name, SheetData Data)> Sheets);

    internal static void Write(Stream destination, Document source,
        IReadOnlyList<(string Name, SheetData Data)> edited, CancellationToken token)
    {
        if (edited.Count != source.Sheets.Count)
        {
            throw new NotSupportedException("Worksheets cannot be added or removed when saving an Excel 97–2003 workbook.");
        }

        using MemoryStream input = new(source.Bytes, writable: false);
        using HSSFWorkbook workbook = new(input, preserveNodes: true);
        HSSFPalette palette = workbook.GetCustomPalette();
        Dictionary<(short, CellData, CellData), ICellStyle> styles = new();
        bool changed = false;
        bool valuesChanged = false;
        for (int i = 0; i < edited.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            (string originalName, SheetData original) = source.Sheets[i];
            (string editedName, SheetData current) = edited[i];
            if (!string.Equals(originalName, editedName, StringComparison.Ordinal))
            {
                throw new NotSupportedException("Worksheets cannot be renamed or reordered when saving an Excel 97–2003 workbook.");
            }

            ISheet sheet = workbook.GetSheetAt(i);
            changed |= ApplyLayout(sheet, original, current);
            for (int row = 0; row < current.Cells.Count; row++)
            {
                token.ThrowIfCancellationRequested();
                IReadOnlyList<CellData> currentRow = current.Cells[row];
                IReadOnlyList<CellData>? originalRow = row < original.Cells.Count ? original.Cells[row] : null;
                for (int col = 0; col < currentRow.Count; col++)
                {
                    CellData before = originalRow is not null && col < originalRow.Count ? originalRow[col] : original.DefaultCell;
                    CellData after = currentRow[col];
                    CellData oldStyle = GetStyleKey(before);
                    CellData newStyle = GetStyleKey(after);
                    bool valueChanged = before.Text != after.Text;
                    bool commentChanged = before.Comment != after.Comment || before.CommentAuthor != after.CommentAuthor;
                    bool linkChanged = before.Hyperlink != after.Hyperlink;
                    bool richTextChanged = !(before.RichText ?? Array.Empty<CellRun>())
                        .SequenceEqual(after.RichText ?? Array.Empty<CellRun>());
                    bool formatChanged = oldStyle != newStyle;
                    if (!valueChanged && !formatChanged && !commentChanged && !linkChanged && !richTextChanged)
                    {
                        continue;
                    }

                    if (row >= RowLimit || col >= ColumnLimit)
                    {
                        throw new InvalidOperationException("Excel 97–2003 supports up to 65,536 rows and 256 columns.");
                    }
                    if (sheet.Protect && (before.Appearance?.Locked != false || formatChanged || commentChanged || linkChanged || richTextChanged))
                    {
                        throw new InvalidOperationException("This cell is locked by worksheet protection.");
                    }

                    IRow targetRow = sheet.GetRow(row) ?? sheet.CreateRow(row);
                    ICell? target = targetRow.GetCell(col);
                    if (target is null)
                    {
                        target = targetRow.CreateCell(col);
                        if ((targetRow.RowStyle ?? sheet.GetColumnStyle(col)) is { } inherited)
                        {
                            target.CellStyle = inherited;
                        }
                    }
                    if (formatChanged)
                    {
                        var key = (target.CellStyle.Index, oldStyle, newStyle);
                        if (!styles.TryGetValue(key, out ICellStyle? style))
                        {
                            style = ApplyStyle(workbook, palette, target.CellStyle, oldStyle, newStyle);
                            styles.Add(key, style);
                        }
                        target.CellStyle = style;
                    }
                    if (valueChanged)
                    {
                        WriteValue(target, after);
                        valuesChanged = true;
                    }
                    if (richTextChanged && !FormulaEngine.IsFormula(after.Text))
                    {
                        WriteRichText(workbook, palette, target, after);
                    }
                    if (commentChanged)
                    {
                        WriteComment(workbook, sheet, target, after);
                    }
                    if (linkChanged)
                    {
                        WriteLink(workbook, target, after.Hyperlink);
                    }
                    changed = true;
                }
            }
        }

        if (valuesChanged)
        {
            RefreshFormulaCaches(workbook, token);
        }

        token.ThrowIfCancellationRequested();
        if (!changed)
        {
            destination.Write(source.Bytes);
            return;
        }

        // Serialize completely before writing to the host stream. Hosts can replace their file only
        // after this returns successfully, even if a parser or an XLS limit rejects the edit.
        using MemoryStream result = new();
        workbook.Write(result, leaveOpen: true);
        token.ThrowIfCancellationRequested();
        result.Position = 0;
        result.CopyTo(destination);
    }

    private static bool ApplyLayout(ISheet sheet, SheetData original, SheetData current)
    {
        if (!original.Images.SequenceEqual(current.Images) || !original.Charts.SequenceEqual(current.Charts) ||
            !original.Tables.SequenceEqual(current.Tables) || original.AutoFilterRange != current.AutoFilterRange ||
            !original.ColumnFilters.SequenceEqual(current.ColumnFilters))
        {
            throw new NotSupportedException("Edits to Excel 97–2003 drawings, charts, tables, or filter definitions cannot be saved.");
        }

        bool changed = false;
        for (int column = 0; column < current.ColumnWidths.Count; column++)
        {
            double previous = column < original.ColumnWidths.Count ? original.ColumnWidths[column] : original.DefaultColumnWidth;
            if (Math.Abs(previous - current.ColumnWidths[column]) < 0.01)
            {
                continue;
            }
            if (column >= ColumnLimit)
            {
                throw new InvalidOperationException("Excel 97–2003 supports up to 256 columns.");
            }
            sheet.SetColumnWidth(column, ToColumnWidth(current.ColumnWidths[column]));
            changed = true;
        }

        for (int row = 0; row < current.RowHeights.Count; row++)
        {
            double previous = row < original.RowHeights.Count ? original.RowHeights[row] : 0;
            double height = current.RowHeights[row];
            if (Math.Abs(previous - height) < 0.01)
            {
                continue;
            }
            if (row >= RowLimit)
            {
                throw new InvalidOperationException("Excel 97–2003 supports up to 65,536 rows.");
            }
            IRow target = sheet.GetRow(row) ?? sheet.CreateRow(row);
            target.HeightInPoints = height > 0 ? (float)(height / PointsToPixels) : sheet.DefaultRowHeightInPoints;
            changed = true;
        }

        HashSet<int> hiddenRows = original.HiddenRows.ToHashSet();
        hiddenRows.SymmetricExceptWith(current.HiddenRows);
        foreach (int row in hiddenRows)
        {
            if (row >= RowLimit)
            {
                throw new InvalidOperationException("Excel 97–2003 supports up to 65,536 rows.");
            }
            (sheet.GetRow(row) ?? sheet.CreateRow(row)).ZeroHeight = current.HiddenRows.Contains(row);
            changed = true;
        }
        HashSet<int> hiddenColumns = original.HiddenColumns.ToHashSet();
        hiddenColumns.SymmetricExceptWith(current.HiddenColumns);
        foreach (int column in hiddenColumns)
        {
            if (column >= ColumnLimit)
            {
                throw new InvalidOperationException("Excel 97–2003 supports up to 256 columns.");
            }
            sheet.SetColumnHidden(column, current.HiddenColumns.Contains(column));
            changed = true;
        }
        foreach (SheetOutlineGroup group in current.RowGroups.Except(original.RowGroups))
        {
            sheet.SetRowGroupCollapsed(group.Start, group.Collapsed);
            changed = true;
        }
        foreach (SheetOutlineGroup group in current.ColumnGroups.Except(original.ColumnGroups))
        {
            sheet.SetColumnGroupCollapsed(group.Start, group.Collapsed);
            changed = true;
        }

        if (!original.Merges.SequenceEqual(current.Merges))
        {
            HashSet<MergeRange> removed = original.Merges.Except(current.Merges).ToHashSet();
            for (int index = sheet.NumMergedRegions - 1; index >= 0; index--)
            {
                CellRangeAddress merge = sheet.GetMergedRegion(index);
                if (removed.Contains(new MergeRange(merge.FirstRow, merge.FirstColumn,
                    merge.LastRow - merge.FirstRow + 1, merge.LastColumn - merge.FirstColumn + 1)))
                {
                    sheet.RemoveMergedRegion(index);
                }
            }
            foreach (MergeRange merge in current.Merges.Except(original.Merges))
            {
                sheet.AddMergedRegion(new CellRangeAddress(merge.Row, merge.Row + merge.RowSpan - 1,
                    merge.Column, merge.Column + merge.ColumnSpan - 1));
            }
            changed = true;
        }
        if (changed && sheet.Protect)
        {
            throw new InvalidOperationException("Worksheet protection prevents changing its layout.");
        }
        return changed;
    }

    private static void WriteValue(ICell cell, CellData data)
    {
        if (cell.IsPartOfArrayFormulaGroup)
        {
            throw new InvalidOperationException("A cell that belongs to an Excel array formula cannot be edited individually.");
        }

        string text = data.Text;
        if (FormulaEngine.IsFormula(text))
        {
            cell.SetCellFormula(text[1..]);
            return;
        }
        if (cell.CellType == CellType.Formula)
        {
            cell.SetCellFormula(null);
        }
        if (text.Length == 0)
        {
            cell.SetBlank();
        }
        else if (text[0] == '\'')
        {
            cell.SetCellValue(text[1..]);
        }
        else if (data.NumberFormat != "@" && double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands,
            CultureInfo.InvariantCulture, out double number) && double.IsFinite(number))
        {
            cell.SetCellValue(number);
        }
        else if (data.NumberFormat != "@" && bool.TryParse(text, out bool boolean))
        {
            cell.SetCellValue(boolean);
        }
        else
        {
            cell.SetCellValue(text);
        }
    }

    private static void RefreshFormulaCaches(HSSFWorkbook workbook, CancellationToken token)
    {
        IFormulaEvaluator evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
        evaluator.IgnoreMissingWorkbooks = true;
        workbook.ForceFormulaRecalculation = true;
        for (int index = 0; index < workbook.NumberOfSheets; index++)
        {
            foreach (IRow row in workbook.GetSheetAt(index))
            {
                token.ThrowIfCancellationRequested();
                foreach (ICell cell in row)
                {
                    if (cell.CellType != CellType.Formula || cell.IsPartOfArrayFormulaGroup)
                    {
                        continue;
                    }

                    try
                    {
                        // Evaluate without overwriting the formula or an existing cache when the
                        // evaluator cannot resolve a function, external link, or dependency.
                        NPOI.SS.UserModel.CellValue? value = evaluator.Evaluate(cell);
                        switch (value?.CellType)
                        {
                            case CellType.Numeric:
                                cell.SetCellValue(value.NumberValue);
                                break;
                            case CellType.String:
                                cell.SetCellValue(value.StringValue);
                                break;
                            case CellType.Boolean:
                                cell.SetCellValue(value.BooleanValue);
                                break;
                        }
                    }
                    catch (Exception ex) when (ex is NotImplementedException or NotSupportedException or InvalidOperationException
                        or NPOI.SS.Formula.Eval.NotImplementedFunctionException or NPOI.Util.RuntimeException)
                    {
                        // Excel will calculate these formulas when it opens the updated workbook.
                    }
                }
            }
        }
    }

    private static void WriteComment(HSSFWorkbook workbook, ISheet sheet, ICell cell, CellData data)
    {
        if (string.IsNullOrEmpty(data.Comment))
        {
            cell.RemoveCellComment();
            return;
        }
        ICreationHelper helper = workbook.GetCreationHelper();
        IComment? comment = cell.CellComment;
        if (comment is null)
        {
            IClientAnchor anchor = helper.CreateClientAnchor();
            anchor.Row1 = cell.RowIndex;
            anchor.Row2 = Math.Min(cell.RowIndex + 4, RowLimit - 1);
            anchor.Col1 = cell.ColumnIndex;
            anchor.Col2 = Math.Min(cell.ColumnIndex + 3, ColumnLimit - 1);
            comment = sheet.CreateDrawingPatriarch().CreateCellComment(anchor);
            cell.CellComment = comment;
        }
        comment.String = helper.CreateRichTextString(data.Comment);
        comment.Author = data.CommentAuthor ?? string.Empty;
    }

    private static void WriteRichText(HSSFWorkbook workbook, HSSFPalette palette, ICell cell, CellData data)
    {
        if (data.RichText is not { Count: > 0 } runs)
        {
            if (cell.CellType == CellType.String) cell.SetCellValue(data.Text);
            return;
        }

        IRichTextString rich = workbook.GetCreationHelper().CreateRichTextString(data.Text);
        IFont basis = workbook.GetFontAt(cell.CellStyle.FontIndex);
        int start = 0;
        foreach (CellRun run in runs)
        {
            int end = start + run.Text.Length;
            if (end > start)
            {
                IFont font = workbook.CreateFont();
                workbook.Workbook.GetFontRecordAt(font.Index).CloneStyleFrom(workbook.Workbook.GetFontRecordAt(basis.Index));
                font.FontName = run.FontFamily ?? basis.FontName;
                font.FontHeight = run.FontSize is { } size ? size * 20 : basis.FontHeight;
                font.IsBold = run.Bold;
                font.IsItalic = run.Italic;
                font.IsStrikeout = run.Strikethrough;
                font.Underline = run.Underline ? FontUnderlineType.Single : FontUnderlineType.None;
                font.Color = ColorIndex(palette, run.Foreground);
                font.TypeOffset = run.Script == "superscript" ? FontSuperScript.Super :
                    run.Script == "subscript" ? FontSuperScript.Sub : FontSuperScript.None;
                rich.ApplyFont(start, end, font);
            }
            start = end;
        }
        cell.SetCellValue(rich);
    }

    private static void WriteLink(HSSFWorkbook workbook, ICell cell, string? address)
    {
        cell.RemoveHyperlink();
        if (string.IsNullOrEmpty(address))
        {
            return;
        }
        HyperlinkType type = address.StartsWith('#') ? HyperlinkType.Document :
            address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? HyperlinkType.Email :
            Uri.TryCreate(address, UriKind.Absolute, out Uri? uri) && !uri.IsFile ? HyperlinkType.Url : HyperlinkType.File;
        IHyperlink link = workbook.GetCreationHelper().CreateHyperlink(type);
        link.Address = type == HyperlinkType.Document ? address[1..] : address;
        cell.Hyperlink = link;
    }

    private static CellData GetStyleKey(CellData data) => data with
    {
        Text = string.Empty,
        FormulaResult = null,
        FormulaNumericValue = null,
        FormulaValue = null,
        Comment = null,
        CommentAuthor = null,
        Hyperlink = null,
        RichText = null,
    };

    private static ICellStyle ApplyStyle(HSSFWorkbook workbook, HSSFPalette palette, ICellStyle original,
        CellData before, CellData after)
    {
        ICellStyle style = workbook.CreateCellStyle();
        style.CloneStyleFrom(original);
        CellAppearance previous = before.Appearance ?? new CellAppearance();
        CellAppearance appearance = after.Appearance ?? new CellAppearance();
        if (before.FontFamily != after.FontFamily || before.FontSize != after.FontSize || before.Bold != after.Bold ||
            before.Italic != after.Italic || before.Underline != after.Underline || before.Strikethrough != after.Strikethrough ||
            before.Foreground != after.Foreground || previous.DoubleUnderline != appearance.DoubleUnderline ||
            previous.Script != appearance.Script)
        {
            IFont source = workbook.GetFontAt(original.FontIndex);
            IFont font = workbook.CreateFont();
            workbook.Workbook.GetFontRecordAt(font.Index).CloneStyleFrom(workbook.Workbook.GetFontRecordAt(source.Index));
            font.FontName = after.FontFamily ?? source.FontName;
            font.FontHeight = before.FontSize != after.FontSize ? Math.Clamp(after.FontSize, 1, 409) * 20 : source.FontHeight;
            font.IsBold = after.Bold;
            font.IsItalic = after.Italic;
            font.IsStrikeout = after.Strikethrough;
            font.Color = before.Foreground != after.Foreground ? ColorIndex(palette, after.Foreground) : source.Color;
            font.Underline = before.Underline != after.Underline || previous.DoubleUnderline != appearance.DoubleUnderline
                ? appearance.DoubleUnderline ? FontUnderlineType.Double :
                  after.Underline ? FontUnderlineType.Single : FontUnderlineType.None
                : source.Underline;
            font.TypeOffset = previous.Script != appearance.Script ? appearance.Script switch
            {
                "superscript" => FontSuperScript.Super,
                "subscript" => FontSuperScript.Sub,
                _ => FontSuperScript.None,
            } : source.TypeOffset;
            style.SetFont(font);
        }

        if (before.Background != after.Background || previous.Fill != appearance.Fill)
        {
            style.FillPattern = appearance.Fill?.Pattern is { } pattern
                ? Enum.GetValues<FillPattern>().FirstOrDefault(item => FillPatternName(item) == pattern, FillPattern.SolidForeground)
                : after.Background is null ? FillPattern.NoFill : FillPattern.SolidForeground;
            style.FillForegroundColor = ColorIndex(palette, appearance.Fill?.Foreground ?? after.Background);
            style.FillBackgroundColor = ColorIndex(palette, appearance.Fill?.Background);
        }
        if (before.Alignment != after.Alignment)
        {
            style.Alignment = after.Alignment switch
            {
                TextAlignment.Center => ExcelAlignment.Center,
                TextAlignment.Right => ExcelAlignment.Right,
                _ => ExcelAlignment.Left,
            };
        }
        if (previous.VerticalAlignment != appearance.VerticalAlignment)
        {
            style.VerticalAlignment = appearance.VerticalAlignment switch
            {
                VerticalAlignment.Top => ExcelVerticalAlignment.Top,
                VerticalAlignment.Center => ExcelVerticalAlignment.Center,
                _ => ExcelVerticalAlignment.Bottom,
            };
        }
        if (before.NumberFormat != after.NumberFormat)
        {
            style.DataFormat = workbook.CreateDataFormat().GetFormat(after.NumberFormat ?? "General");
        }
        if (before.WrapText != after.WrapText) style.WrapText = after.WrapText;
        if (previous.ShrinkToFit != appearance.ShrinkToFit) style.ShrinkToFit = appearance.ShrinkToFit;
        if (previous.Locked != appearance.Locked) style.IsLocked = appearance.Locked;
        if (previous.Rotation != appearance.Rotation) style.Rotation = (short)Math.Clamp(appearance.Rotation, -90, 90);
        if (previous.Indent != appearance.Indent) style.Indention = (short)Math.Clamp(appearance.Indent, 0, 15);
        if (previous.Top != appearance.Top)
        {
            style.BorderTop = ToBorderStyle(appearance.Top);
            style.TopBorderColor = ColorIndex(palette, appearance.Top?.Color);
        }
        if (previous.Bottom != appearance.Bottom)
        {
            style.BorderBottom = ToBorderStyle(appearance.Bottom);
            style.BottomBorderColor = ColorIndex(palette, appearance.Bottom?.Color);
        }
        if (previous.Left != appearance.Left)
        {
            style.BorderLeft = ToBorderStyle(appearance.Left);
            style.LeftBorderColor = ColorIndex(palette, appearance.Left?.Color);
        }
        if (previous.Right != appearance.Right)
        {
            style.BorderRight = ToBorderStyle(appearance.Right);
            style.RightBorderColor = ColorIndex(palette, appearance.Right?.Color);
        }
        return style;
    }

    private static short ColorIndex(HSSFPalette palette, Color? color) => color is { } rgb
        ? (palette.FindColor(rgb.R, rgb.G, rgb.B) ?? palette.FindSimilarColor(rgb.R, rgb.G, rgb.B)).Indexed
        : IndexedColors.Automatic.Index;

    private static BorderStyle ToBorderStyle(CellEdge? edge) =>
        Enum.TryParse(edge?.Style, ignoreCase: true, out BorderStyle style) ? style : BorderStyle.None;

}
