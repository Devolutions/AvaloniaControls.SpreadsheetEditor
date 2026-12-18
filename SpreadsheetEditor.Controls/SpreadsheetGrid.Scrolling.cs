namespace SpreadsheetEditor.Controls;

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Immutable;

using global::SpreadsheetEditor.Controls.Models;
using global::SpreadsheetEditor.Controls.ViewModels;

public partial class SpreadsheetGrid
{
    private const int RecycledCellLimit = 512;
    private const int TextMeasurementLimit = 4096;
    private readonly Dictionary<Control, SimpleCellPresenter> simpleCells = new();
    private readonly HashSet<Control> parkedCells = new();
    private readonly Dictionary<CellViewModel, TextMeasurement> textMeasurements = new();
    private readonly Dictionary<string, FontFamily> fontFamilies = new(StringComparer.Ordinal);
    private readonly Dictionary<Color, IBrush> cellBrushes = new();
    private double lastViewportOffsetY;

    private readonly record struct TextMeasurement(string Text, string? Family, double Size, bool Bold, bool Italic,
        IReadOnlyList<CellRun>? Runs, double Width);

    private FontFamily CellFontFamily(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return FontFamily.Default;
        if (this.fontFamilies.TryGetValue(name, out FontFamily? family)) return family;
        if (this.fontFamilies.Count >= 128) this.fontFamilies.Clear();
        family = new FontFamily(name);
        this.fontFamilies.Add(name, family);
        return family;
    }

    private IBrush CellBrush(Color color)
    {
        if (this.cellBrushes.TryGetValue(color, out IBrush? brush)) return brush;
        if (this.cellBrushes.Count >= 256) this.cellBrushes.Clear();
        brush = new ImmutableSolidColorBrush(color);
        this.cellBrushes.Add(color, brush);
        return brush;
    }

    private bool CanRecycleCell(CellViewModel cell, int row, int column, int rowSpan = 1, int columnSpan = 1) =>
        rowSpan == 1 && columnSpan == 1 &&
        cell.Appearance is not { Rotation: not 0 } and not { Indent: > 0 } and not { ShrinkToFit: true } and
            not { Script: not null } and not { Fill: not null } and not { Left: not null } and
            not { Right: not null } and not { Top: not null } and not { Bottom: not null } and
            not { DiagonalUp: not null } and not { DiagonalDown: not null } and not { HorizontalMode: not null } and
            not { AccountingUnderline: true } &&
        string.IsNullOrWhiteSpace(cell.Comment) && string.IsNullOrWhiteSpace(cell.Hyperlink) &&
        this.FindDataBar(row, column) is null && this.sheet?.FilterHeaderRange(row, column) is null &&
        this.sheet?.PivotHeaders.Contains(new CellAddress(row, column)) != true &&
        !this.HasConditionalIcon(row, column) &&
        Formulas.NumberFormatter.AccountingPrefix(cell.NumberFormat) is null;

    private Control? ReuseCell(CellViewModel cell, int row, int column, int rowSpan, int columnSpan, bool spilling, bool omitRightBorder)
    {
        if (!this.CanRecycleCell(cell, row, column, rowSpan, columnSpan)) return null;
        SimpleCellPresenter presenter = this.viewportLayer.RecycledCells.TryPop(out SimpleCellPresenter? recycled)
            ? recycled : new SimpleCellPresenter(this);
        this.parkedCells.Remove(presenter.Border);
        presenter.Bind(cell, new CellAddress(row, column), spilling, omitRightBorder);
        this.simpleCells.Add(presenter.Border, presenter);
        this.calculatedCellRefreshes.Add((cell, presenter.Border, presenter.Refresh));
        return presenter.Border;
    }

    private bool RecycleCell(ViewportLayer layer, Control control)
    {
        if (!this.simpleCells.Remove(control, out SimpleCellPresenter? presenter)) return false;
        presenter.Unbind();
        if (layer.RecycledCells.Count >= RecycledCellLimit) return false;
        layer.RecycledCells.Push(presenter);
        this.parkedCells.Add(control);
        return true;
    }

    private void AttachCell(Control control)
    {
        if (control.Parent is null) this.viewportLayer.Cells.Children.Add(control);
    }

    private void ClearRecycledCells()
    {
        foreach (SimpleCellPresenter presenter in this.simpleCells.Values) presenter.Unbind();
        this.simpleCells.Clear();
        foreach (ViewportLayer layer in this.viewportLayers) layer.RecycledCells.Clear();
        foreach (Control control in this.parkedCells)
            if (control.Parent is Panel parent) parent.Children.Remove(control);
        this.parkedCells.Clear();
        this.textMeasurements.Clear();
        this.completedViewportRows.Clear();
    }

    private sealed class CellPointerHandlers
    {
        private readonly SpreadsheetGrid owner;
        private readonly Border border;
        private readonly Border? filterButton;
        private IPointer? pointer;
        public CellViewModel? Cell { get; private set; }
        public CellAddress Address { get; private set; }
        public bool HasCapture => ReferenceEquals(this.pointer?.Captured, this.border);

        public CellPointerHandlers(SpreadsheetGrid owner, Border border, Border? filterButton = null)
        {
            this.owner = owner;
            this.border = border;
            this.filterButton = filterButton;
            border.PointerPressed += this.OnPressed;
            border.PointerMoved += this.OnMoved;
            border.PointerReleased += this.OnReleased;
            border.PointerCaptureLost += (_, _) =>
            {
                this.pointer = null;
            };
        }

        public void Bind(CellViewModel? cell, CellAddress address)
        {
            if (this.HasCapture)
            {
                this.pointer!.Capture(null);
                this.owner.rangeDragging = false;
            }
            this.Cell = cell;
            this.Address = address;
        }

        private void OnPressed(object? sender, PointerPressedEventArgs e)
        {
            if (this.Cell is not { } cell || (this.filterButton is not null && IsWithin(e.Source as Visual, this.filterButton))) return;
            if (e.GetCurrentPoint(this.border).Properties.IsRightButtonPressed)
            {
                if (!this.owner.InSelection(this.Address)) this.owner.SelectOnly(this.Address);
                return;
            }
            if (e.KeyModifiers.HasFlag(KeyModifiers.Control) && !string.IsNullOrWhiteSpace(cell.Hyperlink))
            {
                this.owner.OpenHyperlink(cell.Hyperlink);
                return;
            }
            if (e.ClickCount >= 2)
            {
                this.owner.BeginEdit(this.Address, e.GetPosition(this.owner));
                return;
            }
            if (e.KeyModifiers.HasFlag(KeyModifiers.Shift))
            {
                this.owner.ExtendSelectionTo(this.Address);
                return;
            }
            this.owner.SelectOnly(this.Address);
            this.owner.rangeDragging = true;
            this.pointer = e.Pointer;
            e.Pointer.Capture(this.border);
        }

        private void OnMoved(object? sender, PointerEventArgs e)
        {
            if (!ReferenceEquals(e.Pointer.Captured, this.border)) return;
            Point point = e.GetPosition(this.owner.cells);
            CellAddress address = new(this.owner.RowAtY(point.Y), this.owner.ColAtX(point.X));
            if (this.owner.rangeDragging) this.owner.ExtendSelectionTo(address);
        }

        private void OnReleased(object? sender, PointerReleasedEventArgs e)
        {
            if (!ReferenceEquals(e.Pointer.Captured, this.border)) return;
            e.Pointer.Capture(null);
            this.pointer = null;
            this.owner.rangeDragging = false;
        }
    }

    // Complex cells retain their existing presenter; ordinary cells can safely reuse a text block and border.
    private sealed class SimpleCellPresenter
    {
        private readonly SpreadsheetGrid owner;
        private readonly TextBlock text = new() { Name = "CellText" };
        private readonly Run plainRun = new();
        private readonly CellPointerHandlers pointer;
        private CellViewModel? cell;
        private CellAddress address;
        private bool spilling;
        private bool omitRightBorder;
        private bool subscribed;
        public Border Border { get; }
        public bool HasPointerCapture => this.pointer.HasCapture;

        public SimpleCellPresenter(SpreadsheetGrid owner)
        {
            this.owner = owner;
            this.Border = new Border { Child = this.text };
            this.pointer = new CellPointerHandlers(owner, this.Border);
        }

        public void Bind(CellViewModel cell, CellAddress address, bool spilling, bool omitRightBorder)
        {
            this.cell = cell;
            this.address = address;
            this.spilling = spilling;
            this.omitRightBorder = omitRightBorder;
            this.Border.Tag = address;
            this.text.Tag = address;
            this.pointer.Bind(cell, address);
            this.Refresh();
            this.owner.PlaceSheetControl(this.Border, address.Row, address.Column, 1, 1);
            this.Border.IsVisible = true;
            cell.PropertyChanged += this.OnCellChanged;
            this.subscribed = true;
        }

        public void Suspend()
        {
            if (this.subscribed && this.cell is { } cell) cell.PropertyChanged -= this.OnCellChanged;
            this.subscribed = false;
        }

        public void Unbind()
        {
            this.Suspend();
            this.cell = null;
            this.pointer.Bind(null, default);
            this.Border.Tag = null;
            this.text.Tag = null;
            this.Border.IsVisible = false;
            this.plainRun.Text = string.Empty;
        }

        public void Refresh()
        {
            if (this.cell is not { } cell) return;
            SheetCellValueRule? rule = this.owner.FindCellValueRule(this.address.Row, this.address.Column, cell);
            this.text.VerticalAlignment = cell.VerticalAlignment;
            this.text.Margin = cell.Appearance is not null ? new Thickness(4, 0) : new Thickness(4, cell.WrapText ? 0 : 2);
            this.text.TextTrimming = this.spilling || cell.WrapText ? TextTrimming.None : TextTrimming.CharacterEllipsis;
            this.text.TextWrapping = cell.WrapText ? TextWrapping.Wrap : TextWrapping.NoWrap;
            this.text.FontSize = cell.FontSize * this.owner.zoom;
            if (string.IsNullOrWhiteSpace(cell.FontFamily)) this.text.ClearValue(TextBlock.FontFamilyProperty);
            else this.text.FontFamily = this.owner.CellFontFamily(cell.FontFamily);
            this.text.TextAlignment = cell.TextAlignment;
            this.text.Foreground = this.owner.cellText;
            this.Border.BorderBrush = this.owner.CellGridLine;
            this.Border.BorderThickness = new Thickness(0, 0, this.omitRightBorder ? 0 : 1, 1);
            this.Border.Background = (rule?.BackgroundFor(cell.NumericValue) ?? cell.BackgroundColor) is { } color ? this.owner.CellBrush(color) : Brushes.Transparent;
            if (this.spilling)
            {
                this.text.Inlines?.Clear();
                this.text.Padding = default;
            }
            else if ((cell.IsFormula || cell.Runs is null) && rule?.IconSet is null && cell.Appearance?.DoubleUnderline != true)
                this.RefreshPlainText(cell, rule);
            else this.owner.RenderInlines(this.text, cell, rule);
        }

        private void RefreshPlainText(CellViewModel cell, SheetCellValueRule? rule)
        {
            this.text.Padding = default;
            this.text.Inlines ??= new InlineCollection();
            if (this.text.Inlines.Count != 1 || !ReferenceEquals(this.text.Inlines[0], this.plainRun))
            {
                this.text.Inlines.Clear();
                this.text.Inlines.Add(this.plainRun);
            }
            this.plainRun.Text = cell.DisplayText;
            this.plainRun.FontWeight = (rule?.Bold ?? cell.Bold) ? FontWeight.Bold : FontWeight.Normal;
            this.plainRun.FontStyle = cell.FontStyle;
            this.plainRun.TextDecorations = cell.TextDecorations;
            Color? foreground = rule?.Foreground ?? (cell.NumericValue is { } value ? Formulas.NumberFormatter.Foreground(value, cell.NumberFormat) : null) ?? cell.ForegroundColor;
            if (foreground is { } color) this.plainRun.Foreground = this.owner.CellBrush(color);
            else this.plainRun.ClearValue(TextElement.ForegroundProperty);
        }

        private void OnCellChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (!this.subscribed) return;
            this.owner.completedViewportRows.Remove(this.address.Row);
            if (this.cell is not { } cell || this.owner.applyingCellFormat) return;
            if (!this.owner.CanRecycleCell(cell, this.address.Row, this.address.Column))
            {
                this.owner.Rebuild();
                return;
            }
            switch (e.PropertyName)
            {
                case nameof(CellViewModel.Text) or nameof(CellViewModel.EffectiveRuns):
                    if (this.owner.editingSession) return;
                    if (this.spilling || this.owner.ComputeSpill(this.address.Row, this.address.Column, cell) is not (0, 0))
                    {
                        this.owner.Rebuild();
                        return;
                    }
                    this.Refresh();
                    break;
                case nameof(CellViewModel.WrapText) or nameof(CellViewModel.FontFamily) or nameof(CellViewModel.FontSize) or nameof(CellViewModel.TextAlignment):
                    this.owner.Rebuild();
                    break;
                case nameof(CellViewModel.Background):
                    this.Refresh();
                    break;
            }
        }
    }
}
