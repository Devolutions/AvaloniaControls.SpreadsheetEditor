namespace SpreadsheetEditor.Controls.Xls;

using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using Avalonia.Media;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;

internal static partial class XlsFile
{
    private enum ExtendedColor
    {
        FillForeground = 4,
        FillBackground = 5,
        TopBorder = 7,
        BottomBorder = 8,
        LeftBorder = 9,
        RightBorder = 10,
        Diagonal = 11,
        Text = 13,
    }

    private static Dictionary<(short Style, ExtendedColor Property), Color> ReadExtendedColors(
        HSSFWorkbook workbook, HSSFPalette palette)
    {
        Dictionary<(short, ExtendedColor), Color> colors = new();
        IReadOnlyDictionary<int, Color> theme = ReadThemeColors(workbook);
        foreach (Record record in workbook.Workbook.Records.OfType<Record>())
        {
            if (record.Sid != 0x087D)
            {
                continue;
            }

            // BIFF8 XFExt properties supplement the indexed colors on the original XF.
            ReadOnlySpan<byte> data = record.Serialize().AsSpan(4);
            if (data.Length < 20)
            {
                continue;
            }
            short style = BinaryPrimitives.ReadInt16LittleEndian(data[14..]);
            int count = BinaryPrimitives.ReadUInt16LittleEndian(data[18..]);
            data = data[20..];
            for (int i = 0; i < count && data.Length >= 4; i++)
            {
                ExtendedColor property = (ExtendedColor)BinaryPrimitives.ReadUInt16LittleEndian(data);
                int size = BinaryPrimitives.ReadUInt16LittleEndian(data[2..]);
                if (size < 4 || size > data.Length)
                {
                    break;
                }
                if (size >= 20 && Enum.IsDefined(property) && ReadExtendedColor(data[4..size], palette, theme) is { } color)
                {
                    colors[(style, property)] = color;
                }
                data = data[size..];
            }
        }
        return colors;
    }

    private static Color? ReadExtendedColor(ReadOnlySpan<byte> value, HSSFPalette palette, IReadOnlyDictionary<int, Color>? theme = null)
    {
        int type = BinaryPrimitives.ReadUInt16LittleEndian(value);
        Color? color = type switch
        {
            1 => ReadColor(palette, BinaryPrimitives.ReadInt16LittleEndian(value[4..])),
            2 => Color.FromRgb(value[4], value[5], value[6]),
            3 when theme is not null && theme.TryGetValue(BinaryPrimitives.ReadInt32LittleEndian(value[4..]), out Color themed) => themed,
            _ => null,
        };
        short tint = BinaryPrimitives.ReadInt16LittleEndian(value[2..]);
        if (tint == 0 || color is not { } original)
        {
            return color;
        }

        HslColor hsl = original.ToHsl();
        double amount = tint < 0 ? tint / 32768d : tint / 32767d;
        double lightness = amount < 0 ? hsl.L * (1 + amount) : hsl.L + (1 - hsl.L) * amount;
        return new HslColor(hsl.A, hsl.H, hsl.S, lightness).ToRgb();
    }

    private static Dictionary<int, Color> ReadThemeColors(HSSFWorkbook workbook)
    {
        Dictionary<int, Color> colors = new();
        Record? theme = workbook.Workbook.Records.OfType<Record>().FirstOrDefault(record => record.Sid == 0x0896);
        if (theme?.Serialize() is not { Length: > 20 } bytes) return colors;
        try
        {
            using var package = new MemoryStream(bytes.AsSpan(20).ToArray(), writable: false);
            using var archive = new ZipArchive(package, ZipArchiveMode.Read);
            ZipArchiveEntry? part = archive.Entries.FirstOrDefault(entry => entry.Name == "theme1.xml");
            if (part is null || part.Length > 1_000_000) return colors;
            using Stream stream = part.Open();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { MaxCharactersInDocument = 1_000_000 });
            XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement? scheme = XDocument.Load(reader).Descendants(drawing + "clrScheme").FirstOrDefault();
            if (scheme is null) return colors;
            // The XF font/fill references use the spreadsheet order for the two light/dark pairs.
            string[] names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
                "accent5", "accent6", "hlink", "folHlink"];
            for (int i = 0; i < names.Length; i++)
            {
                XElement? definition = scheme.Element(drawing + names[i])?.Elements().FirstOrDefault();
                string? hex = (string?)definition?.Attribute("lastClr") ?? (string?)definition?.Attribute("val");
                if (hex?.Length == 6 && Color.TryParse("#" + hex, out Color color)) colors[i] = color;
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or XmlException)
        {
            // The fallback BIFF palette still renders the workbook if the optional theme is damaged.
        }
        return colors;
    }
}
