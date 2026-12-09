namespace SpreadsheetEditor.Controls;

using System;
using System.Linq;
using System.Text.RegularExpressions;

using Avalonia.Controls;

internal readonly record struct EditTextSelection(string Text, int Start, int End)
{
    public static EditTextSelection Read(TextBox box) => new(box.Text ?? string.Empty,
        Math.Min(box.SelectionStart, box.SelectionEnd), Math.Max(box.SelectionStart, box.SelectionEnd));

    public static void Replace(TextBox box, int start, int length, string text, bool select)
    {
        box.SelectionStart = start;
        box.SelectionEnd = start + length;
        box.SelectedText = text;
        if (select)
        {
            box.SelectionStart = start;
            box.SelectionEnd = start + text.Length;
        }
    }
}

internal static class FormulaEditing
{
    private const string A1 = @"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}";

    // Skip strings, quoted sheet names, and structured-reference fields before looking for A1 tokens.
    private static readonly Regex References = new(
        @"(?:""(?:[^""]|"""")*""|'(?:[^']|'')*'|\[[^\]]*\])|" +
        @"(?<![\w.$])(?<cell>" + A1 + @")(?![\w.$]|\s*[!(\[])" +
        @"(?::(?<last>" + A1 + @")(?![\w.$]|\s*[!(\[]))?",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    // An equals sign by itself can start picking before the cell has a formula body.
    public static bool StartsFormula(string text) => text.StartsWith('=');

    public static (int Start, int Length)? ReferenceSelection(EditTextSelection selection)
    {
        if (!StartsFormula(selection.Text)) return null;
        Match[] references = References.Matches(selection.Text)
            .Where(match => match.Groups["cell"].Success && (selection.Start == selection.End
                ? match.Index <= selection.Start && selection.Start <= match.Index + match.Length
                : match.Index < selection.End && match.Index + match.Length > selection.Start)).ToArray();
        return references.Length == 0 ? null
            : (references[0].Index, references[^1].Index + references[^1].Length - references[0].Index);
    }

    public static string CycleReference(string references)
    {
        Match first = References.Match(references);
        string cell = first.Groups["cell"].Value;
        bool columnFixed = cell.StartsWith('$');
        bool rowFixed = cell.AsSpan(1).Contains('$');
        bool nextColumnFixed = !columnFixed;
        bool nextRowFixed = columnFixed == rowFixed;
        return References.Replace(references, match =>
        {
            if (!match.Groups["cell"].Success) return match.Value;
            string fixedCell = ApplyStyle(match.Groups["cell"].Value);
            return match.Groups["last"] is { Success: true } last ? fixedCell + ":" + ApplyStyle(last.Value) : fixedCell;
        });

        string ApplyStyle(string address)
        {
            string relative = address.Replace("$", string.Empty, StringComparison.Ordinal);
            int rowStart = relative.TakeWhile(char.IsLetter).Count();
            return (nextColumnFixed ? "$" : string.Empty) + relative[..rowStart] +
                (nextRowFixed ? "$" : string.Empty) + relative[rowStart..];
        }
    }

    public static bool ExpectsReference(EditTextSelection selection)
    {
        if (!StartsFormula(selection.Text)) return false;
        ReadOnlySpan<char> prefix = selection.Text.AsSpan(0, selection.Start).TrimEnd();
        if (prefix.IsEmpty || !"=(,+-*/^&<>:;".Contains(prefix[^1])) return false;

        // Doubled quotes don't change whether this position is inside a string or a sheet name.
        char quote = '\0';
        foreach (char character in prefix)
        {
            if (character == quote) quote = '\0';
            else if (quote == '\0' && character is '"' or '\'') quote = character;
        }
        return quote == '\0';
    }
}
