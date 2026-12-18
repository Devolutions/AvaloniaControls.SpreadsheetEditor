namespace SpreadsheetEditor.Controls.Xls;

using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Avalonia.Media;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using global::SpreadsheetEditor.Controls.Models;

using ExcelColor = NPOI.SS.UserModel.ExtendedColor;

internal static partial class XlsFile
{
    private static (List<SheetDataBar> Bars, List<SheetCellValueRule> Rules) ReadConditionalFormats(
        HSSFSheet sheet, HSSFPalette palette, IReadOnlyList<IReadOnlyList<CellData>> cells)
    {
        List<SheetDataBar> bars = new();
        List<SheetCellValueRule> rules = new();
        var extensions = ReadConditionalExtensions(sheet, palette, cells, bars);
        ISheetConditionalFormatting formatting = sheet.SheetConditionalFormatting;
        for (int group = 0; group < formatting.NumConditionalFormattings; group++)
        {
            IConditionalFormatting ranges = formatting.GetConditionalFormattingAt(group);
            foreach (CellRangeAddress address in ranges.GetFormattingRanges())
            {
                CellRange range = ToRange(address);
                double[]? values = null;
                for (int index = 0; index < ranges.NumberOfRules; index++)
                {
                    IConditionalFormattingRule rule = ranges.GetRule(index);
                    if (rule.ConditionType == ConditionType.DataBar && rule.DataBarFormatting is { } bar &&
                        ConditionalColor(palette, bar.Color) is { } color)
                    {
                        values ??= RangeValues(cells, range);
                        bars.Add(new SheetDataBar
                        {
                            Range = range, Color = color, ShowValue = !bar.IsIconOnly,
                            Min = Threshold(bar.MinThreshold, values), Max = Threshold(bar.MaxThreshold, values),
                            RightToLeft = !bar.IsLeftToRight, Priority = rule.Priority,
                        });
                    }
                    else if (rule.ConditionType == ConditionType.ColorScale && rule.ColorScaleFormatting is { } scale)
                    {
                        values ??= RangeValues(cells, range);
                        CellGradientStop[] colors = scale.Thresholds.Zip(scale.Colors, (threshold, color) =>
                            (Threshold: Threshold(threshold, values), Color: ConditionalColor(palette, color)))
                            .Where(item => item.Color is not null)
                            .Select(item => new CellGradientStop(item.Threshold, item.Color!.Value)).ToArray();
                        if (colors.Length > 1)
                        {
                            rules.Add(new SheetCellValueRule
                            {
                                Range = range, Comparison = CellValueComparison.Equal, Threshold = 0,
                                Priority = rule.Priority, ColorScale = colors,
                            });
                        }
                    }
                    else if (rule.ConditionType == ConditionType.IconSet && rule.MultiStateFormatting is { } icons)
                    {
                        values ??= RangeValues(cells, range);
                        rules.Add(new SheetCellValueRule
                        {
                            Range = range, Comparison = CellValueComparison.Equal, Threshold = 0, Priority = rule.Priority,
                            IconSet = icons.IconSet.ToString().Split(" - ", 2)[^1],
                            IconThresholds = icons.Thresholds.Select(threshold => Threshold(threshold, values)).ToArray(),
                            ReverseIcons = icons.IsReversed, ShowValue = !icons.IsIconOnly,
                        });
                    }
                    else if (rule.ConditionType == ConditionType.CellValueIs || rule.ConditionType == ConditionType.Formula)
                    {
                        extensions.TryGetValue((range, index), out var extension);
                        ReadClassicRule(rule, range, palette, extension, rules);
                    }
                }
            }
        }

        return (bars, rules.OrderBy(rule => rule.Priority == 0 ? int.MaxValue : rule.Priority).ToList());
    }

    private static void ReadClassicRule(IConditionalFormattingRule rule, CellRange range,
        HSSFPalette palette, ConditionalExtension extension, List<SheetCellValueRule> output)
    {
        if (extension.Active == false) return;
        bool expression = rule.ConditionType == ConditionType.Formula;
        CellValueComparison? comparison = rule.ComparisonOperation switch
        {
            ComparisonOperator.GreaterThan => CellValueComparison.GreaterThan,
            ComparisonOperator.GreaterThanOrEqual => CellValueComparison.GreaterThanOrEqual,
            ComparisonOperator.LessThan => CellValueComparison.LessThan,
            ComparisonOperator.LessThanOrEqual => CellValueComparison.LessThanOrEqual,
            ComparisonOperator.Equal => CellValueComparison.Equal,
            ComparisonOperator.NotEqual => CellValueComparison.NotEqual,
            _ => null,
        };
        double threshold = 0;
        if (!expression && (comparison is null || !double.TryParse(rule.Formula1,
            NumberStyles.Float, CultureInfo.InvariantCulture, out threshold)))
        {
            return;
        }

        IFontFormatting? font = rule.FontFormatting;
        IPatternFormatting? fill = rule.PatternFormatting;
        output.Add(new SheetCellValueRule
        {
            Range = range, Priority = extension.Priority > 0 ? extension.Priority : rule.Priority,
            StopIfTrue = extension.StopIfTrue,
            Comparison = comparison ?? CellValueComparison.Equal, Threshold = threshold,
            Expression = expression ? rule.Formula1 : null,
            Foreground = extension.Foreground ?? (font is null ? null : ReadColor(palette, font.FontColorIndex)),
            Bold = font is HSSFFontFormatting { IsFontWeightModified: true } ? font.IsBold : null,
            Background = extension.Background ?? (fill is null ? null :
                ReadColor(palette, fill.FillBackgroundColor) ?? ReadColor(palette, fill.FillForegroundColor)),
        });
    }

    private readonly record struct ConditionalExtension(int Priority, bool? Active, bool StopIfTrue, Color? Foreground, Color? Background);

    private static Dictionary<(CellRange, int), ConditionalExtension> ReadConditionalExtensions(HSSFSheet sheet,
        HSSFPalette palette, IReadOnlyList<IReadOnlyList<CellData>> cells, List<SheetDataBar> bars)
    {
        Dictionary<(CellRange, int), ConditionalExtension> colors = new();
        CellRange? additionalRange = null;
        foreach (Record record in sheet.Sheet.Records.OfType<Record>())
        {
            if (record is CFRule12Record detached && additionalRange is { } range)
            {
                var extension = new HSSFConditionalFormattingRule(sheet, detached);
                if (extension.ConditionType == ConditionType.DataBar && extension.DataBarFormatting is { } bar &&
                    ConditionalColor(palette, bar.Color) is { } color)
                {
                    double[] values = RangeValues(cells, range);
                    bars.Add(new SheetDataBar
                    {
                        Range = range, Color = color, ShowValue = !bar.IsIconOnly, RightToLeft = !bar.IsLeftToRight,
                        Min = Threshold(bar.MinThreshold, values), Max = Threshold(bar.MaxThreshold, values), Priority = extension.Priority,
                    });
                }
            }
            additionalRange = null;
            if (record.Sid != 0x087B) continue;
            ReadOnlySpan<byte> data = record.Serialize().AsSpan(4);
            if (data.Length < 18) continue;

            // CFEx carries the bounding range of the rules it extends. Some Excel versions save a
            // second data bar here, outside the ordinary HSSF conditional-formatting collection.
            int firstRow = BinaryPrimitives.ReadUInt16LittleEndian(data[4..]);
            int lastRow = BinaryPrimitives.ReadUInt16LittleEndian(data[6..]);
            int firstCol = BinaryPrimitives.ReadUInt16LittleEndian(data[8..]);
            int lastCol = BinaryPrimitives.ReadUInt16LittleEndian(data[10..]);
            if (lastRow < firstRow || lastCol < firstCol || lastCol >= ColumnLimit) continue;
            CellRange target = new(firstRow, firstCol, lastRow - firstRow + 1, lastCol - firstCol + 1);
            if (BinaryPrimitives.ReadUInt32LittleEndian(data[12..]) == 1)
            {
                additionalRange = target;
                continue;
            }
            if (data.Length < 30) continue;
            int ruleIndex = BinaryPrimitives.ReadUInt16LittleEndian(data[18..]);
            int priority = BinaryPrimitives.ReadUInt16LittleEndian(data[22..]);
            int size = data[25] == 0 ? 0 : BinaryPrimitives.ReadInt32LittleEndian(data[26..]);
            var (foreground, background) = size > 0 && size <= data.Length - 30
                ? ReadDifferentialColors(data.Slice(30, size), palette)
                : default;
            colors[(target, ruleIndex)] = new ConditionalExtension(priority, (data[24] & 1) != 0, (data[24] & 2) != 0, foreground, background);
        }
        return colors;
    }

    private static (Color?, Color?) ReadDifferentialColors(ReadOnlySpan<byte> dxf, HSSFPalette palette)
    {
        // A DXFN's legacy fields are variable. Its optional XFExtNoFRT suffix is self-sized.
        for (int i = 0; i <= dxf.Length - 8; i++)
        {
            ReadOnlySpan<byte> data = dxf[i..];
            if (BinaryPrimitives.ReadUInt16LittleEndian(data) != 0 ||
                BinaryPrimitives.ReadUInt16LittleEndian(data[2..]) != 0xFFFF ||
                BinaryPrimitives.ReadUInt16LittleEndian(data[4..]) != 0)
                continue;
            int count = BinaryPrimitives.ReadUInt16LittleEndian(data[6..]);
            data = data[8..];
            Color? foreground = null, background = null;
            int read = 0;
            for (; read < count && data.Length >= 4; read++)
            {
                ExtendedColor property = (ExtendedColor)BinaryPrimitives.ReadUInt16LittleEndian(data);
                int size = BinaryPrimitives.ReadUInt16LittleEndian(data[2..]);
                if (size < 4 || size > data.Length) break;
                if (size >= 20)
                {
                    if (property == ExtendedColor.Text) foreground = ReadExtendedColor(data[4..size], palette);
                    if (property == ExtendedColor.FillBackground) background = ReadExtendedColor(data[4..size], palette);
                }
                data = data[size..];
            }
            if (read == count && data.IsEmpty) return (foreground, background);
        }
        return default;
    }

    private static double[] RangeValues(IReadOnlyList<IReadOnlyList<CellData>> cells, CellRange range)
    {
        List<double> values = new();
        for (int r = range.Row; r < Math.Min(cells.Count, range.Row + range.RowSpan); r++)
        {
            for (int c = range.Column; c < Math.Min(cells[r].Count, range.Column + range.ColumnSpan); c++)
            {
                CellData cell = cells[r][c];
                if (cell.NumberFormat != "@" &&
                    double.TryParse(cell.FormulaNumericValue?.ToString(CultureInfo.InvariantCulture) ?? cell.Text,
                        NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && double.IsFinite(value))
                {
                    values.Add(value);
                }
            }
        }
        values.Sort();
        return values.ToArray();
    }

    private static double Threshold(IConditionalFormattingThreshold threshold, double[] values)
    {
        double min = values.Length == 0 ? 0 : values[0];
        double max = values.Length == 0 ? 1 : values[^1];
        double value = threshold.Value ?? 0;
        if (threshold.RangeType == RangeType.MIN) return min;
        if (threshold.RangeType == RangeType.MAX) return max;
        if (threshold.RangeType == RangeType.PERCENT) return min + (max - min) * value / 100;
        if (threshold.RangeType == RangeType.PERCENTILE && values.Length > 0)
        {
            double index = Math.Clamp(value / 100, 0, 1) * (values.Length - 1);
            int floor = (int)index;
            return values[floor] + (values[(int)Math.Ceiling(index)] - values[floor]) * (index - floor);
        }
        return value;
    }

    private static Color? ConditionalColor(HSSFPalette palette, IColor color) => color is ExcelColor extended
        ? extended.RGBWithTint is { Length: >= 3 } rgb ? Color.FromRgb(rgb[0], rgb[1], rgb[2]) :
            extended.IsIndexed ? ReadColor(palette, extended.Index) : null
        : null;

    private static CellRange ToRange(CellRangeAddress range) =>
        new(range.FirstRow, range.FirstColumn, range.LastRow - range.FirstRow + 1, range.LastColumn - range.FirstColumn + 1);
}
