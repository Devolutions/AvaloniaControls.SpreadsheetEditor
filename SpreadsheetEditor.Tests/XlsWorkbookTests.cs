using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

using Avalonia.Controls;
using Avalonia.Headless.XUnit;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using SpreadsheetEditor.Controls.Models;
using CellRangeAddress = NPOI.SS.Util.CellRangeAddress;
using EditorControl = SpreadsheetEditor.Controls.SpreadsheetEditor;

using Xunit;

namespace SpreadsheetEditor.Tests;

public sealed class XlsWorkbookTests
{
    [AvaloniaFact]
    public async Task EditingAndReopeningPreservesTheOriginalWorkbook()
    {
        using MemoryStream input = CreateWorkbook();
        EditorControl editor = new();
        await editor.OpenXlsAsync(input);

        Assert.True(editor.HasXlsSource);
        Assert.Equal(new[] { "Inputs", "Summary" }, editor.Sheets.Select(sheet => sheet.Name));
        Assert.Equal("25.00", editor.Sheets[1].GetCell(new CellAddress(0, 0))!.ComputedValue);
        Assert.Equal("0.00", editor.ViewModel.GetCell(new CellAddress(0, 0))!.NumberFormat);
        Assert.True(editor.ViewModel.GetCell(new CellAddress(0, 0))!.Bold);

        editor.ViewModel.GetCell(new CellAddress(0, 0))!.Text = "21.25";
        editor.ViewModel.GetCell(new CellAddress(0, 0))!.Italic = true;
        editor.AddSheet();
        using MemoryStream output = new();
        await editor.SaveXlsAsync(output);
        byte[] bytes = output.ToArray();
        Assert.Equal(Convert.FromHexString("D0CF11E0A1B11AE1"), bytes[..8]);

        output.Position = 0;
        using (HSSFWorkbook workbook = new(output, preserveNodes: true))
        {
            Assert.Equal(2, workbook.NumberOfSheets);
            ISheet inputs = workbook.GetSheet("Inputs");
            ICell edited = inputs.GetRow(0).GetCell(0);
            ICell unedited = inputs.GetRow(0).GetCell(1);
            Assert.Equal(21.25, edited.NumericCellValue);
            Assert.Equal("0.00", edited.CellStyle.GetDataFormatString());
            Assert.Equal(IndexedColors.LightOrange.Index, edited.CellStyle.FillForegroundColor);
            Assert.Equal(BorderStyle.Double, edited.CellStyle.BorderBottom);
            Assert.True(workbook.GetFontAt(edited.CellStyle.FontIndex).IsBold);
            Assert.True(workbook.GetFontAt(edited.CellStyle.FontIndex).IsItalic);
            Assert.False(workbook.GetFontAt(unedited.CellStyle.FontIndex).IsItalic);
            Assert.True(edited.CellStyle.WrapText);
            Assert.True(inputs.IsColumnHidden(2));
            Assert.Equal(18 * 256, inputs.GetColumnWidth(0));
            ICell result = workbook.GetSheet("Summary").GetRow(0).GetCell(0);
            Assert.Equal("Inputs!A1*2", result.CellFormula);
            Assert.Equal(42.5, result.NumericCellValue);
            Assert.Equal(1, workbook.GetSheet("Summary").NumMergedRegions);
        }

        using MemoryStream reopened = new(bytes);
        editor.OpenXls(reopened);
        Assert.Equal("21.25", editor.ViewModel.GetCell(new CellAddress(0, 0))!.Text);
        Assert.Equal("42.50", editor.Sheets[1].GetCell(new CellAddress(0, 0))!.ComputedValue);
    }

    [AvaloniaFact]
    public void AnUneditedWorkbookSavesItsOriginalBytesAfterTheGridIsShown()
    {
        using MemoryStream input = CreateWorkbook();
        byte[] bytes = input.ToArray();
        EditorControl editor = new();
        Window window = new() { Content = editor, Width = 900, Height = 650 };
        window.Show();
        try
        {
            editor.OpenXls(input);
            window.UpdateLayout();
            using MemoryStream output = new();
            editor.SaveXls(output);
            Assert.Equal(bytes, output.ToArray());

            editor.NewSheet(5, 5);
            Assert.False(editor.HasXlsSource);
            Assert.Throws<InvalidOperationException>(() => editor.SaveXls(output));
        }
        finally
        {
            window.Close();
        }
    }

    [AvaloniaFact]
    public void EditsBeyondTheLegacyColumnLimitDoNotWriteAnyBytes()
    {
        using MemoryStream input = CreateWorkbook();
        EditorControl editor = new();
        editor.OpenXls(input);
        editor.ViewModel.EnsureSize(1, 257);
        editor.ViewModel.GetCell(new CellAddress(0, 256))!.Text = "outside XLS limits";

        using MemoryStream output = new();
        Assert.Throws<InvalidOperationException>(() => editor.SaveXls(output));
        Assert.Equal(0, output.Length);
    }

    [AvaloniaFact]
    public void ImportsRichTextNumberFormatsAndWorksheetView()
    {
        using HSSFWorkbook workbook = new();
        ISheet sheet = workbook.CreateSheet("Styles");
        sheet.DisplayGridlines = false;
        sheet.CreateFreezePane(1, 2);
        sheet.GroupColumn(1, 2);
        sheet.GroupRow(2, 3);
        IRow row = sheet.CreateRow(0);
        ICell code = row.CreateCell(0);
        ICellStyle textStyle = workbook.CreateCellStyle();
        textStyle.DataFormat = workbook.CreateDataFormat().GetFormat("@");
        code.CellStyle = textStyle;
        code.SetCellValue("000123");

        ICell rounded = row.CreateCell(1);
        ICellStyle units = workbook.CreateCellStyle();
        units.DataFormat = workbook.CreateDataFormat().GetFormat("0.0 \"kg\"");
        rounded.CellStyle = units;
        rounded.SetCellValue(41.25);

        IFont font = workbook.CreateFont();
        font.IsBold = true;
        HSSFRichTextString rich = new("Mixed text");
        rich.ApplyFont(0, 5, font);
        row.CreateCell(2).SetCellValue(rich);
        using MemoryStream input = new();
        workbook.Write(input, leaveOpen: true);
        input.Position = 0;
        EditorControl editor = new();
        editor.OpenXls(input);

        var model = editor.ViewModel;
        Assert.False(model.ShowGridLines);
        Assert.Equal(1, model.FrozenColumns);
        Assert.Equal(2, model.FrozenRows);
        Assert.Single(model.RowGroups);
        Assert.Single(model.ColumnGroups);
        Assert.Equal("000123", model.GetCell(new CellAddress(0, 0))!.DisplayText);
        Assert.Equal("41.3 kg", model.GetCell(new CellAddress(0, 1))!.DisplayText);
        Assert.Collection(model.GetCell(new CellAddress(0, 2))!.EffectiveRuns,
            run => { Assert.Equal("Mixed", run.Text); Assert.True(run.Bold); },
            run => { Assert.Equal(" text", run.Text); Assert.False(run.Bold); });
    }

    private static MemoryStream CreateWorkbook()
    {
        using HSSFWorkbook workbook = new();
        ISheet inputs = workbook.CreateSheet("Inputs");
        ISheet summary = workbook.CreateSheet("Summary");
        inputs.SetColumnWidth(0, 18 * 256);
        inputs.SetColumnHidden(2, true);

        ICellStyle style = workbook.CreateCellStyle();
        var font = workbook.CreateFont();
        font.IsBold = true;
        style.SetFont(font);
        style.FillForegroundColor = IndexedColors.LightOrange.Index;
        style.FillPattern = FillPattern.SolidForeground;
        style.BorderBottom = BorderStyle.Double;
        style.WrapText = true;
        style.DataFormat = workbook.CreateDataFormat().GetFormat("0.00");
        IRow row = inputs.CreateRow(0);
        ICell amount = row.CreateCell(0);
        amount.CellStyle = style;
        amount.SetCellValue(12.5);
        ICell unchanged = row.CreateCell(1);
        unchanged.CellStyle = style;
        unchanged.SetCellValue(99.25);
        summary.AddMergedRegion(new CellRangeAddress(2, 2, 0, 1));
        ICell result = summary.CreateRow(0).CreateCell(0);
        result.CellStyle = style;
        result.SetCellFormula("Inputs!A1*2");
        workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
        MemoryStream input = new();
        workbook.Write(input, leaveOpen: true);
        input.Position = 0;
        return input;
    }
}
