namespace SpreadsheetEditor.Controls.Formulas;

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Avalonia.Media;
using ExcelNumberFormat;

// ClosedXML's ECMA-376 formatter also handles dates, fractions, literals, scientific notation,
// locale currency symbols and the positive/negative/zero format sections.
public static class NumberFormatter
{
    private static readonly ConcurrentDictionary<string, NumberFormat> Formats = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, int> DecimalPlaces = new(StringComparer.Ordinal);

    public static string Format(double value, string? code)
    {
        if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase) || !double.IsFinite(value))
            return value.ToString("0.##########", CultureInfo.InvariantCulture);
        NumberFormat format = Formats.GetOrAdd(code, static c => new NumberFormat(c));
        if (!format.IsValid)
            return value.ToString(CultureInfo.InvariantCulture);
        try
        {
            if (code.Contains('.') && value != 0)
            {
                int places = DecimalPlaces.GetOrAdd(code, static mask => DecimalPrecision(mask));
                if (places >= 0)
                {
                    double away = Math.Round(value, places, MidpointRounding.AwayFromZero);
                    if (away != Math.Round(value, places, MidpointRounding.ToEven)) value = away;
                }
            }
            string display = format.Format(value, CultureInfo.InvariantCulture);
            // Excel's zero date prints Saturday for weekday formats in the 1900 date system.
            if (value == 0 && code.Contains("ddd", StringComparison.OrdinalIgnoreCase))
            {
                display = Regex.Replace(display, @"\bMonday\b", "Saturday");
                display = Regex.Replace(display, @"\bMon\b", "Sat");
            }
            return display;
        }
        catch (OverflowException) when (value == 0)
        {
            // ExcelNumberFormat calculates the exponent with log10. Zero has no logarithm.
            List<string> sections = SplitSections(code);
            string section = sections.Count > 2 ? sections[2] : sections[0];
            Match scientific = Regex.Match(section, @"^(?:\[[^\]]+\])*(?<format>[#0]+(?:\.[#0]+)?[Ee][+-]0+)$");
            return scientific.Success ? value.ToString(scientific.Groups["format"].Value, CultureInfo.InvariantCulture) : "0";
        }
    }

    private static int DecimalPrecision(string mask)
    {
        int? precision = null;
        foreach (string section in SplitSections(mask).Take(2))
        {
            string tokens = Regex.Replace(section, @"\[[^\]]*\]|""[^""]*""|\\.", string.Empty);
            Match match = Regex.Match(tokens, @"^[#0,()\-+$ €]*\.(?<digits>[#0]+)[#0() $€]*$");
            if (!match.Success || match.Groups["digits"].Length > 15) return -1;
            int digits = match.Groups["digits"].Length;
            if (precision is { } previous && previous != digits) return -1;
            precision = digits;
        }
        return precision ?? -1;
    }

    public static Color? Foreground(double value, string? code)
    {
        if (string.IsNullOrEmpty(code) || !code.Contains('[')) return null;
        List<string> sections = SplitSections(code);
        string section = sections[value < 0 && sections.Count > 1 ? 1 : value == 0 && sections.Count > 2 ? 2 : 0];
        foreach (string candidate in sections)
        {
            Match condition = Regex.Match(candidate, @"\[(<=|>=|<>|=|<|>)(-?[0-9.]+)\]");
            if (!condition.Success) continue;
            if (!double.TryParse(condition.Groups[2].Value, CultureInfo.InvariantCulture, out double threshold)) continue;
            bool matches = condition.Groups[1].Value switch
            {
                "<=" => value <= threshold, ">=" => value >= threshold, "<>" => value != threshold,
                "=" => value == threshold, "<" => value < threshold, _ => value > threshold,
            };
            if (matches) { section = candidate; break; }
        }
        Match color = Regex.Match(section, @"\[(Black|Blue|Cyan|Green|Magenta|Red|White|Yellow)\]", RegexOptions.IgnoreCase);
        return color.Success ? Color.Parse(color.Groups[1].Value) : null;
    }

    private static List<string> SplitSections(string code)
    {
        List<string> result = new();
        bool quoted = false;
        int start = 0;
        for (int i = 0; i < code.Length; i++)
        {
            if (code[i] == '\\') { i++; continue; }
            if (code[i] == '"') quoted = !quoted;
            if (code[i] == ';' && !quoted) { result.Add(code[start..i]); start = i + 1; }
        }
        result.Add(code[start..]);
        return result;
    }

    public static string? AccountingPrefix(string? code)
    {
        if (code is null || !code.Contains('*')) return null;
        Match localeCurrency = Regex.Match(code, @"\[\$([^\]-]+)(?:-[^\]]+)?\]");
        if (localeCurrency.Success) return localeCurrency.Groups[1].Value;
        Match symbol = Regex.Match(code, @"\p{Sc}");
        return symbol.Success ? symbol.Value : null;
    }
}
