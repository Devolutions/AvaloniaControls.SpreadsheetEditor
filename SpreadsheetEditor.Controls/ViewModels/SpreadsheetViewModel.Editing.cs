namespace SpreadsheetEditor.Controls.ViewModels;

using System;
using System.Collections.Generic;
using System.Linq;

using ClosedXML.Parser;

using global::SpreadsheetEditor.Controls.Models;

internal readonly record struct CellEditValue(CellData Data, IReadOnlyList<CellRun>? Runs)
{
    public static CellEditValue Capture(CellViewModel cell) => new(cell.ToData(), cell.Runs?.ToArray());

    public bool Matches(CellViewModel cell) => WithoutResult(this.Data) == WithoutResult(cell.ToData()) &&
        (this.Runs ?? Array.Empty<CellRun>()).SequenceEqual(cell.Runs ?? Array.Empty<CellRun>());

    public void Restore(CellViewModel cell)
    {
        cell.ApplyData(this.Data);
        if (this.Runs is { Count: > 0 }) cell.SetRichRuns(this.Runs.ToList());
    }

    private static CellData WithoutResult(CellData cell) => cell with
    {
        FormulaResult = null,
        FormulaNumericValue = null,
        FormulaValue = null,
    };
}

internal sealed record CellEdit(SpreadsheetViewModel Sheet, CellAddress Address, CellEditValue Before, CellRange Range)
{
    public static CellEdit? Begin(SpreadsheetViewModel? sheet, CellAddress address, CellRange range) =>
        sheet is not null && sheet.GetCell(address) is { } cell ? new CellEdit(sheet, address, CellEditValue.Capture(cell), range) : null;
}

public partial class SpreadsheetViewModel
{
    internal void FinishCellEdit(CellEdit edit, bool cancel, bool fillSelection)
    {
        if (this.GetCell(edit.Address) is not { } cell) return;
        bool changed = !edit.Before.Matches(cell);
        if (cancel)
        {
            if (changed) this.RunBatch(() => edit.Before.Restore(cell));
            return;
        }

        Dictionary<CellAddress, CellEditValue> undo = new();
        if (changed) undo.Add(edit.Address, edit.Before);
        if (fillSelection && this.CanEdit(edit.Range) && !this.Merges.Any(merge => Intersects(edit.Range, merge)))
        {
            this.FillEntry(edit, cell, undo);
        }
        if (undo.Count > 0) this.PushUndo(new CellChanges(undo));
    }

    private void FillEntry(CellEdit edit, CellViewModel source, Dictionary<CellAddress, CellEditValue> undo)
    {
        if (edit.Range is { RowSpan: 1, ColumnSpan: 1 }) return;

        string text = source.Text;
        string? relative = GetRelativeFormula(text, edit.Address);

        this.RunBatch(() =>
        {
            for (int row = edit.Range.Row; row < edit.Range.Row + edit.Range.RowSpan; row++)
            for (int column = edit.Range.Column; column < edit.Range.Column + edit.Range.ColumnSpan; column++)
            {
                CellAddress address = new(row, column);
                if (address == edit.Address || this.GetCell(address) is not { } target) continue;
                string entry = relative is null ? text : "=" + FormulaConverter.ToA1(relative, row + 1, column + 1);
                if (target.Text == entry) continue;
                undo.Add(address, CellEditValue.Capture(target));
                target.Text = entry;
            }
        });
    }
}
