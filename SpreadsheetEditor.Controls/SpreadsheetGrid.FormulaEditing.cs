namespace SpreadsheetEditor.Controls;

using System;
using System.Linq;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.VisualTree;

using global::SpreadsheetEditor.Controls.Models;

public partial class SpreadsheetGrid
{
    internal TextBox? FormulaBar { get; set; }

    private readonly Border formulaReferenceOutline = new()
    {
        BorderBrush = ActiveHeaderBackground,
        BorderThickness = new Thickness(2),
        IsHitTestVisible = false,
        IsVisible = false,
        ZIndex = 7,
    };

    private (string Formula, int Start, int Length)? pickedReference;
    private CellAddress? referenceAnchor;
    private CellAddress? referenceFocus;
    private bool? formulaPointMode;
    private IPointer? formulaReferencePointer;

    private void InitializeFormulaReferencePicking()
    {
        // Handle the press before Avalonia moves keyboard focus from the formula input to the grid.
        this.AddHandler(PointerPressedEvent, this.OnFormulaReferencePressed, RoutingStrategies.Tunnel);
        this.AddHandler(PointerReleasedEvent, this.OnFormulaReferenceReleased, RoutingStrategies.Tunnel);
        this.cells.PointerMoved += this.OnFormulaReferenceMoved;
        this.cells.PointerCaptureLost += (_, _) => this.formulaReferencePointer = null;
    }

    private void OnFormulaReferencePressed(object? sender, PointerPressedEventArgs e)
    {
        if (this.ReadOnly || !e.GetCurrentPoint(this.cells).Properties.IsLeftButtonPressed ||
            this.ReadFormulaInput() is not { } input || !this.CanPickFormulaReference(input) ||
            e.Source is not Visual source) return;

        Border? cell = source.GetSelfAndVisualAncestors().OfType<Border>()
            .FirstOrDefault(border => border.Tag is CellAddress);
        if (cell?.Tag is not CellAddress address || cell.Name == "ColumnFilterButton") return;

        this.InsertFormulaReference(input, address, address);
        this.formulaReferencePointer = e.Pointer;
        e.Pointer.Capture(this.cells);
        e.Handled = true;
    }

    private void OnFormulaReferenceMoved(object? sender, PointerEventArgs e)
    {
        if (e.Pointer != this.formulaReferencePointer || this.referenceAnchor is not { } anchor ||
            this.ReadFormulaInput() is not { } input || !this.IsCurrentReference(input)) return;

        Point point = e.GetPosition(this.cells);
        CellAddress address = new(this.RowAtY(point.Y), this.ColAtX(point.X));
        if (this.referenceFocus != address) this.InsertFormulaReference(input, anchor, address);
    }

    private void OnFormulaReferenceReleased(object? sender, PointerReleasedEventArgs e)
    {
        if (e.Pointer != this.formulaReferencePointer) return;
        this.formulaReferencePointer = null;
        e.Pointer.Capture(null);
        e.Handled = true;
    }

    private EditTextSelection? ReadFormulaInput() => this.FormulaBar is { IsFocused: true } bar
        ? EditTextSelection.Read(bar)
        : this.IsEditing ? this.editor.ReadSelection() : null;

    private void ReplaceFormulaInput(int start, int length, string value, bool select = false)
    {
        if (this.FormulaBar is { IsFocused: true } bar) EditTextSelection.Replace(bar, start, length, value, select);
        else this.editor.ReplaceSelection(start, length, value, select);
    }

    internal bool TryCycleFormulaReference()
    {
        if (this.ReadOnly || this.ReadFormulaInput() is not { } input) return false;
        bool current = this.IsCurrentReference(input);
        (int Start, int Length)? span = current && this.pickedReference is { } picked
            ? (picked.Start, picked.Length) : FormulaEditing.ReferenceSelection(input);
        if (span is not { } reference) return false;

        string value = FormulaEditing.CycleReference(input.Text.Substring(reference.Start, reference.Length));
        this.ReplaceFormulaInput(reference.Start, reference.Length, value, select: input.Start != input.End);
        if (current)
        {
            this.pickedReference = (input.Text.Remove(reference.Start, reference.Length).Insert(reference.Start, value), reference.Start, value.Length);
            this.RefreshFormulaReferenceOutline();
        }
        else
        {
            this.ClearPickedReference();
        }
        return true;
    }

    internal bool ToggleFormulaPointMode()
    {
        if (this.ReadFormulaInput() is not { } input || !FormulaEditing.StartsFormula(input.Text)) return false;

        this.formulaPointMode = !this.CanPickFormulaReference(input);
        this.ClearPickedReference();
        return true;
    }

    internal void ResetFormulaReferencePicking()
    {
        this.formulaReferencePointer?.Capture(null);
        this.formulaReferencePointer = null;
        this.formulaPointMode = null;
        this.ClearPickedReference();
    }

    private void ClearPickedReference()
    {
        this.pickedReference = null;
        this.referenceAnchor = null;
        this.referenceFocus = null;
        this.formulaReferenceOutline.IsVisible = false;
    }

    private bool IsCurrentReference(EditTextSelection input) => this.pickedReference is { } picked &&
        picked.Formula == input.Text && input.Start == input.End && input.End == picked.Start + picked.Length;

    private bool CanPickFormulaReference(EditTextSelection input) => FormulaEditing.StartsFormula(input.Text) &&
        (this.formulaPointMode ?? (this.IsCurrentReference(input) || FormulaEditing.ExpectsReference(input) ||
            (input.Start != input.End && FormulaEditing.ReferenceSelection(input) is not null)));

    internal bool TryMoveFormulaReference(int rows, int columns, bool extend)
    {
        if (this.sheet is not { } sheet || this.ReadOnly || this.ReadFormulaInput() is not { } input ||
            !this.CanPickFormulaReference(input)) return false;

        bool current = this.IsCurrentReference(input);
        CellAddress cursor = current ? this.referenceFocus ?? sheet.ActiveCell : sheet.ActiveCell;
        CellAddress next = new(Math.Clamp(cursor.Row + rows, 0, sheet.RowCount - 1),
            Math.Clamp(cursor.Column + columns, 0, sheet.ColumnCount - 1));
        CellAddress anchor = extend && current ? this.referenceAnchor ?? cursor : next;
        this.InsertFormulaReference(input, anchor, next);
        this.formulaReferenceOutline.BringIntoView();
        return true;
    }

    private void InsertFormulaReference(EditTextSelection input, CellAddress anchor, CellAddress focus)
    {
        CellRange range = ReferenceRange(anchor, focus);
        string value = range.ToA1();
        (int start, int length) = this.IsCurrentReference(input) && this.pickedReference is { } previous
            ? (previous.Start, previous.Length) : (input.Start, input.End - input.Start);
        this.ReplaceFormulaInput(start, length, value);
        this.pickedReference = (input.Text.Remove(start, length).Insert(start, value), start, value.Length);
        this.referenceAnchor = anchor;
        this.referenceFocus = focus;
        this.RefreshFormulaReferenceOutline();
    }

    internal void RefreshFormulaReferenceOutline()
    {
        if (this.referenceAnchor is not { } anchor || this.referenceFocus is not { } focus ||
            this.ReadFormulaInput() is not { } input || !this.IsCurrentReference(input))
        {
            this.formulaReferenceOutline.IsVisible = false;
            return;
        }

        CellRange range = ReferenceRange(anchor, focus);
        if (!this.cells.Children.Contains(this.formulaReferenceOutline)) this.cells.Children.Add(this.formulaReferenceOutline);
        this.PlaceSheetControl(this.formulaReferenceOutline, range.Row, range.Column, range.RowSpan, range.ColumnSpan);
        this.formulaReferenceOutline.IsVisible = true;
    }

    private static CellRange ReferenceRange(CellAddress anchor, CellAddress focus) => new(
        Math.Min(anchor.Row, focus.Row), Math.Min(anchor.Column, focus.Column),
        Math.Abs(anchor.Row - focus.Row) + 1, Math.Abs(anchor.Column - focus.Column) + 1);
}
