namespace SpreadsheetEditor.Controls.Xls;

using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Avalonia.Controls.Charts;
using Avalonia.Media;
using NPOI.DDF;
using NPOI.HSSF.Record;
using NPOI.HSSF.Record.Chart;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula.PTG;
using NPOI.SS.UserModel;
using global::SpreadsheetEditor.Controls.Models;

internal static partial class XlsFile
{
    private sealed record DrawingObject(CommonObjectDataSubRecord Data, IRichTextString? Text);

    private sealed record Drawings(List<SheetChart> Charts, List<SheetImage> Images, List<SheetShape> Shapes,
        Dictionary<CellAddress, (string Text, string? Author)> Notes);

    private static Drawings ReadDrawings(HSSFWorkbook workbook, HSSFSheet sheet)
    {
        Drawings result = new(new(), new(), new(), new());
        using MemoryStream records = new();
        List<DrawingObject> objects = new();
        List<List<Record>> chartRecords = new();
        List<Record>? chart = null;
        List<NoteRecord> notes = new();
        foreach (Record record in sheet.Sheet.Records.OfType<Record>())
        {
            if (record is BOFRecord bof && (int)bof.Type == 0x0020)
            {
                chart = new();
                chartRecords.Add(chart);
            }
            if (chart is not null)
            {
                chart.Add(record);
                if (record is EOFRecord) chart = null;
                continue;
            }
            if (record is DrawingRecord)
            {
                records.Write(record.Serialize().AsSpan(4));
            }
            else if (record is ObjRecord obj && obj.SubRecords.OfType<CommonObjectDataSubRecord>().FirstOrDefault() is { } info)
            {
                objects.Add(new DrawingObject(info, null));
            }
            else if (record is TextObjectRecord text && objects.Count > 0)
            {
                objects[^1] = objects[^1] with { Text = text.Str };
            }
            else if (record is NoteRecord note)
            {
                notes.Add(note);
            }
        }

        Dictionary<int, DrawingObject> byId = objects.GroupBy(obj => obj.Data.ObjectId)
            .ToDictionary(group => (int)group.Key, group => group.First());
        foreach (NoteRecord note in notes)
        {
            if (byId.TryGetValue(note.ShapeId, out var obj) && obj.Text?.String is { } text)
                result.Notes[new CellAddress(note.Row, note.Column)] = (text, note.Author);
        }

        if (records.Length < 8)
            return result;

        // A chart substream interrupts the drawing records. Reassemble the worksheet drawing
        // before decoding it so anchors and objects after a chart remain available.
        byte[] drawingBytes = records.ToArray();
        DefaultEscherRecordFactory factory = new();
        List<EscherContainerRecord> shapes = new();
        try
        {
            for (int start = 0; start <= drawingBytes.Length - 8;)
            {
                EscherRecord drawing = factory.CreateRecord(drawingBytes, start);
                int size = drawing.FillFields(drawingBytes, start, factory);
                if (size <= 0) break;
                CollectDrawingShapes(drawing, shapes);
                start += size;
            }
        }
        catch (Exception e) when (e is ArgumentException or IndexOutOfRangeException or NPOI.Util.RecordFormatException)
        {
            // Malformed optional drawing data must not prevent opening the worksheet's cells.
        }

        HSSFChart[] charts = chartRecords.Count == 0 ? Array.Empty<HSSFChart>() : HSSFChart.GetSheetCharts(sheet);
        IPictureData[]? pictures = null;
        int chartIndex = 0;
        for (int i = 0; i < shapes.Count; i++)
        {
            EscherContainerRecord shape = shapes[i];
            EscherClientAnchorRecord? anchor = shape.ChildRecords.OfType<EscherClientAnchorRecord>().FirstOrDefault();
            EscherSpRecord? definition = shape.ChildRecords.OfType<EscherSpRecord>().FirstOrDefault();
            if (anchor is null || definition is null) continue;
            var geometry = DrawingGeometry(sheet, anchor);
            if (geometry.Width <= 0 || geometry.Height <= 0) continue;
            DrawingObject? obj = i < objects.Count ? objects[i] : null;
            EscherOptRecord? options = shape.ChildRecords.OfType<EscherOptRecord>().FirstOrDefault();

            if (definition.ShapeType == 201 || (int?)obj?.Data.ObjectType == 5)
            {
                if (chartIndex < charts.Length && chartIndex < chartRecords.Count &&
                    ReadChart(charts[chartIndex], chartRecords[chartIndex], geometry) is { } imported)
                    result.Charts.Add(imported);
                chartIndex++;
            }
            else if (definition.ShapeType == 75 || (int?)obj?.Data.ObjectType == 8)
            {
                pictures ??= workbook.GetAllPictures().Cast<IPictureData>().ToArray();
                int index = DrawingProperty(options, 260) - 1;
                if (index >= 0 && index < pictures.Length)
                {
                    result.Images.Add(new SheetImage
                    {
                        Row = geometry.Row, Column = geometry.Column,
                        OffsetX = (int)Math.Round(geometry.OffsetX), OffsetY = (int)Math.Round(geometry.OffsetY),
                        Width = (int)Math.Round(geometry.Width), Height = (int)Math.Round(geometry.Height),
                        Data = pictures[index].Data,
                    });
                }
            }
            else if ((int?)obj?.Data.ObjectType != 25 && obj?.Text is { } text && text.String is { Length: > 0 } label)
            {
                short fontIndex = text is HSSFRichTextString { NumFormattingRuns: > 0 } rich ? rich.GetFontOfFormattingRun(0) : (short)0;
                result.Shapes.Add(new SheetShape(geometry.Row, geometry.Column, geometry.OffsetX, geometry.OffsetY,
                    geometry.Width, geometry.Height, DrawingColor(options, 385), DrawingColor(options, 448), label)
                {
                    TextColor = fontIndex > 0 && fontIndex <= workbook.NumberOfFonts
                        ? ReadColor(workbook.GetCustomPalette(), workbook.GetFontAt(fontIndex).Color) : null,
                });
            }
        }
        return result;
    }

    private static void CollectDrawingShapes(EscherRecord record, List<EscherContainerRecord> shapes)
    {
        if (record is not EscherContainerRecord container) return;
        if (container.ChildRecords.OfType<EscherClientDataRecord>().Any())
        {
            shapes.Add(container);
            return;
        }
        foreach (EscherRecord child in container.ChildRecords)
            CollectDrawingShapes(child, shapes);
    }

    private static int DrawingProperty(EscherOptRecord? record, int property, int fallback = 0) =>
        record?.EscherProperties.OfType<EscherSimpleProperty>()
            .FirstOrDefault(item => item.PropertyNumber == property)?.PropertyValue ?? fallback;

    private static Color? DrawingColor(EscherOptRecord? record, int property)
    {
        int value = DrawingProperty(record, property, -1);
        return value < 0 || (value & 0xFF000000) != 0 ? null : Rgb(value);
    }

    private static Color Rgb(int value) => Color.FromRgb((byte)value, (byte)(value >> 8), (byte)(value >> 16));

    private readonly record struct DrawingBounds(
        int Row, int Column, double OffsetX, double OffsetY, double Width, double Height,
        int EndRow, int EndColumn, double EndOffsetX, double EndOffsetY);

    private static DrawingBounds DrawingGeometry(ISheet sheet, EscherClientAnchorRecord anchor)
    {
        int col1 = Math.Clamp((int)anchor.Col1, 0, ColumnLimit - 1);
        int col2 = Math.Clamp((int)anchor.Col2, col1, ColumnLimit - 1);
        int row1 = Math.Clamp((int)anchor.Row1, 0, RowLimit - 1);
        int row2 = Math.Clamp((int)anchor.Row2, row1, RowLimit - 1);
        double ColumnSize(int column) => sheet.IsColumnHidden(column) ? 0 : FromColumnWidth(sheet.GetColumnWidth(column));
        double RowSize(int row) => sheet.GetRow(row) is { ZeroHeight: true } ? 0 :
            (sheet.GetRow(row)?.HeightInPoints ?? sheet.DefaultRowHeightInPoints) * PointsToPixels;
        double x = ColumnSize(col1) * anchor.Dx1 / 1024;
        double y = RowSize(row1) * anchor.Dy1 / 256;
        double right = ColumnSize(col2) * anchor.Dx2 / 1024;
        double bottom = RowSize(row2) * anchor.Dy2 / 256;
        double width = right - x;
        double height = bottom - y;
        for (int column = col1; column < col2; column++) width += ColumnSize(column);
        for (int row = row1; row < row2; row++) height += RowSize(row);
        return new(row1, col1, x, y, width, height, row2, col2, right, bottom);
    }

    private static SheetChart? ReadChart(HSSFChart chart, List<Record> records, DrawingBounds bounds)
    {
        BarRecord? bar = records.OfType<BarRecord>().FirstOrDefault();
        ChartKind kind = chart.Type.ToString() switch
        {
            "Pie" => ChartKind.Pie,
            "Line" => ChartKind.Line,
            "Area" => ChartKind.Area,
            "Scatter" => ChartKind.Scatter,
            "Radar" => ChartKind.Radar,
            "Bar" when bar?.IsStacked == true => ChartKind.StackedBar,
            "Bar" => ChartKind.Bar,
            _ => ChartKind.Line,
        };
        List<ChartSeriesSpec> series = new();
        Dictionary<int, Color> sliceColors = new();
        CellRange? categories = null;
        int[] seriesStart = records.Select((record, index) => (record, index))
            .Where(item => item.record is SeriesRecord).Select(item => item.index).ToArray();
        for (int i = 0; i < chart.Series.Length; i++)
        {
            HSSFChart.HSSFSeries source = chart.Series[i];
            if (LinkedRange(source.GetDataValues()) is not { } range) continue;
            categories ??= LinkedRange(source.GetDataCategoryLabels());
            Color? color = null;
            ChartMarker? marker = null;
            if (i < seriesStart.Length)
            {
                Record[] section = records.Skip(seriesStart[i] + 1)
                    .TakeWhile(record => record is not SeriesRecord and not ShtPropsRecord).ToArray();
                color = kind == ChartKind.Line
                    ? section.OfType<LineFormatRecord>().FirstOrDefault() is { } line ? Rgb(line.LineColor) : null
                    : section.OfType<AreaFormatRecord>().FirstOrDefault() is { } fill ? Rgb(fill.ForegroundColor) : null;
                if (kind == ChartKind.Line && section.OfType<MarkerFormatRecord>().FirstOrDefault() is { } format &&
                    Convert.ToInt32(format.DataMarkerType) is int markerType && markerType != 0)
                {
                    MarkerShape shape = markerType switch
                    {
                        1 => MarkerShape.Square, 2 => MarkerShape.Diamond, 3 => MarkerShape.Triangle,
                        4 or 5 or 9 => MarkerShape.Cross, 6 or 7 => MarkerShape.HorizontalLine, _ => MarkerShape.Circle,
                    };
                    marker = new ChartMarker(shape, Math.Clamp(format.Size / 15d, 3, 24),
                        format.NotShowInt ? null : Rgb(format.RGBBack),
                        format.NotShowBorder ? null : Rgb(format.RGBFore));
                }
                if (kind == ChartKind.Pie && i == 0)
                {
                    int point = -1;
                    foreach (Record record in section)
                    {
                        if (record is DataFormatRecord data) point = data.PointNumber;
                        if (record is AreaFormatRecord slice && point >= 0 && point < 0xFFFF)
                            sliceColors.TryAdd(point, Rgb(slice.ForegroundColor));
                    }
                }
            }
            series.Add(new ChartSeriesSpec(source.SeriesTitle ?? $"Series {i + 1}", range) { Color = color, Marker = marker });
        }
        if (series.Count == 0) return null;
        AttachedLabelRecord? label = records.OfType<AttachedLabelRecord>().FirstOrDefault();
        ValueRangeRecord? axis = records.OfType<ValueRangeRecord>().FirstOrDefault();
        Color? titleColor = null;
        TextRecord? linkedText = null;
        foreach (Record record in records)
        {
            if (record is TextRecord text) linkedText = text;
            if (record is ObjectLinkRecord { AnchorId: 1 } && linkedText is { IsAutoColor: false })
            {
                titleColor = Rgb(linkedText.RgbColor);
                break;
            }
        }
        return new SheetChart
        {
            Kind = kind, HorizontalBars = bar?.IsHorizontal == true, Series = series, Categories = categories,
            Title = chart.ChartTitle, ShowLegend = records.OfType<LegendRecord>().Any(),
            TitleColor = titleColor,
            ShowDataLabels = label is { IsShowActual: true } or { IsShowPercent: true } or { IsShowLabel: true },
            PieLabelsAsPercentage = kind == ChartKind.Pie ? label?.IsShowPercent == true : null,
            SliceColors = sliceColors,
            AxisMinimum = axis is { IsAutomaticMinimum: false } ? axis.MinimumAxisValue : kind is ChartKind.Bar or ChartKind.StackedBar ? 0 : null,
            AxisMaximum = axis is { IsAutomaticMaximum: false } ? axis.MaximumAxisValue : null,
            AxisMajorStep = axis is { IsAutomaticMajor: false, MajorIncrement: > 0 } ? axis.MajorIncrement : null,
            AnchorRow = bounds.Row, AnchorColumn = bounds.Column, OffsetX = bounds.OffsetX, OffsetY = bounds.OffsetY,
            ToRow = bounds.EndRow, ToColumn = bounds.EndColumn, ToOffsetX = bounds.EndOffsetX, ToOffsetY = bounds.EndOffsetY,
            Width = bounds.Width, Height = bounds.Height,
        };
    }

    private static CellRange? LinkedRange(LinkedDataRecord? data)
    {
        if (data?.FormulaOfLink is not IEnumerable tokens) return null;
        foreach (object token in tokens)
        {
            if (token is AreaPtgBase area)
                return new CellRange(area.FirstRow, area.FirstColumn,
                    area.LastRow - area.FirstRow + 1, area.LastColumn - area.FirstColumn + 1);
            if (token is RefPtgBase cell)
                return new CellRange(cell.Row, cell.Column, 1, 1);
        }
        return null;
    }
}
