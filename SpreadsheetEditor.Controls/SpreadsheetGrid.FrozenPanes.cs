namespace SpreadsheetEditor.Controls;

using System;
using System.Globalization;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using global::SpreadsheetEditor.Controls.Models;
using global::SpreadsheetEditor.Controls.ViewModels;

public partial class SpreadsheetGrid
{
    private FrozenPaneSurface? frozenCells;
    private FrozenPaneSurface? frozenColumnHeaders;
    private FrozenPaneSurface? frozenRowHeaders;
    private Vector frozenOffset;

    private void InstallFrozenPanes(Grid root)
    {
        this.frozenCells = new FrozenPaneSurface(this, PaneSurface.Cells);
        this.frozenColumnHeaders = new FrozenPaneSurface(this, PaneSurface.Columns);
        this.frozenRowHeaders = new FrozenPaneSurface(this, PaneSurface.Rows);
        foreach ((FrozenPaneSurface pane, int row, int column) in new[]
        {
            (this.frozenCells, 1, 1), (this.frozenColumnHeaders, 0, 1), (this.frozenRowHeaders, 1, 0),
        })
        {
            Grid.SetRow(pane, row);
            Grid.SetColumn(pane, column);
            root.Children.Add(pane);
        }
        root.AddHandler(PointerPressedEvent, this.OnFrozenPanePressed, RoutingStrategies.Tunnel);
    }

    private void UpdateFrozenPanes(Vector offset)
    {
        this.frozenOffset = offset;
        if (this.frozenCells is null) return;
        bool rows = this.sheet?.FrozenRows > 0 && this.rowOffsets.Length > 1;
        bool columns = this.sheet?.FrozenColumns > 0 && this.columnOffsets.Length > 1;
        this.frozenCells.IsVisible = rows || columns;
        this.frozenColumnHeaders!.IsVisible = columns && offset.X > 0;
        this.frozenRowHeaders!.IsVisible = rows && offset.Y > 0;
        this.frozenCells.InvalidateVisual();
        this.frozenColumnHeaders.InvalidateVisual();
        this.frozenRowHeaders.InvalidateVisual();
    }

    private void OnFrozenPanePressed(object? sender, PointerPressedEventArgs args)
    {
        if (this.frozenCells is not { IsVisible: true } pane ||
            this.sheet is not { } sheet || args.Source is not Visual source ||
            !IsWithin(source, this.cellScroller) || !args.GetCurrentPoint(pane).Properties.IsLeftButtonPressed)
            return;

        Point position = args.GetPosition(pane);
        double width = this.OffsetToColumn(sheet.FrozenColumns);
        double height = this.OffsetToRow(sheet.FrozenRows);
        bool fixedColumn = position.X >= 0 && position.X < width && this.frozenOffset.X > 0;
        bool fixedRow = position.Y >= 0 && position.Y < height && this.frozenOffset.Y > 0;
        if (!fixedColumn && !fixedRow) return;
        this.SelectCell(new CellAddress(
            this.RowAtY(position.Y + (fixedRow ? 0 : this.frozenOffset.Y)),
            this.ColAtX(position.X + (fixedColumn ? 0 : this.frozenOffset.X))));
        args.Handled = true;
    }

    private enum PaneSurface { Cells, Columns, Rows }

    private sealed class FrozenPaneSurface : Control
    {
        private readonly SpreadsheetGrid owner;
        private readonly PaneSurface surface;

        public FrozenPaneSurface(SpreadsheetGrid owner, PaneSurface surface)
        {
            this.owner = owner;
            this.surface = surface;
            this.IsHitTestVisible = false;
            this.IsVisible = false;
            this.ClipToBounds = true;
        }

        public override void Render(DrawingContext context)
        {
            base.Render(context);
            if (this.owner.sheet is not { } sheet || this.owner.rowOffsets.Length == 0 || this.owner.columnOffsets.Length == 0)
                return;
            double width = Math.Min(this.owner.OffsetToColumn(sheet.FrozenColumns), this.Bounds.Width);
            double height = Math.Min(this.owner.OffsetToRow(sheet.FrozenRows), this.Bounds.Height);
            if (this.surface == PaneSurface.Columns)
            {
                context.FillRectangle(this.owner.headerBackground, new Rect(0, 0, width, this.Bounds.Height));
                for (int column = 0; column < Math.Min(sheet.FrozenColumns, sheet.ColumnCount); column++)
                {
                    double x = this.owner.OffsetToColumn(column), next = this.owner.OffsetToColumn(column + 1);
                    DrawHeader(context, CellAddress.ColumnToLetters(column), new Rect(x, 0, next - x, this.Bounds.Height));
                }
                return;
            }
            if (this.surface == PaneSurface.Rows)
            {
                context.FillRectangle(this.owner.headerBackground, new Rect(0, 0, this.Bounds.Width, height));
                for (int row = 0; row < Math.Min(sheet.FrozenRows, sheet.RowCount); row++)
                {
                    double y = this.owner.OffsetToRow(row), next = this.owner.OffsetToRow(row + 1);
                    DrawHeader(context, (row + 1).ToString(CultureInfo.InvariantCulture), new Rect(0, y, this.Bounds.Width, next - y));
                }
                return;
            }

            Pen divider = new(this.owner.headerLine);
            Vector scroll = this.owner.frozenOffset;
            if (scroll.Y > 0 && height > 0)
                DrawCells(context, new Rect(width, 0, Math.Max(0, this.Bounds.Width - width), height), scroll.X, 0);
            if (scroll.X > 0 && width > 0)
                DrawCells(context, new Rect(0, height, width, Math.Max(0, this.Bounds.Height - height)), 0, scroll.Y);
            if ((scroll.X > 0 || scroll.Y > 0) && width > 0 && height > 0)
                DrawCells(context, new Rect(0, 0, width, height), 0, 0);
            if (width > 0) context.DrawLine(divider, new Point(width, 0), new Point(width, this.Bounds.Height));
            if (height > 0) context.DrawLine(divider, new Point(0, height), new Point(this.Bounds.Width, height));
        }

        private void DrawHeader(DrawingContext context, string label, Rect bounds)
        {
            if (bounds.Width <= 0 || bounds.Height <= 0) return;
            var text = new FormattedText(label, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                Typeface.Default, 11 * this.owner.zoom, this.owner.cellText);
            context.DrawRectangle(null, new Pen(this.owner.headerLine), bounds);
            context.DrawText(text, new Point(bounds.X + (bounds.Width - text.Width) / 2, bounds.Y + (bounds.Height - text.Height) / 2));
        }

        private void DrawCells(DrawingContext context, Rect clip, double xOffset, double yOffset)
        {
            if (clip.Width <= 0 || clip.Height <= 0 || this.owner.sheet is not { } sheet) return;
            using var clipped = context.PushClip(clip);
            context.FillRectangle(this.owner.sheetSurface, clip);
            int firstRow = this.owner.RowAtY(clip.Y + yOffset), lastRow = this.owner.RowAtY(clip.Bottom + yOffset);
            int firstCol = this.owner.ColAtX(clip.X + xOffset), lastCol = this.owner.ColAtX(clip.Right + xOffset);
            for (int row = firstRow; row <= lastRow; row++)
            {
                for (int column = firstCol; column <= lastCol; column++)
                {
                    if (this.owner.covered?[row, column] == true) continue;
                    DrawCell(context, sheet, row, column, xOffset, yOffset);
                }
            }
            foreach (MergeRange merge in sheet.Merges)
            {
                if ((merge.Row < firstRow || merge.Column < firstCol) && merge.Row <= lastRow &&
                    merge.Column <= lastCol && merge.Row + merge.RowSpan > firstRow && merge.Column + merge.ColumnSpan > firstCol)
                    DrawCell(context, sheet, merge.Row, merge.Column, xOffset, yOffset);
            }
        }

        private void DrawCell(DrawingContext context, SpreadsheetViewModel sheet, int row, int column, double xOffset, double yOffset)
        {
            if (sheet.GetCell(new CellAddress(row, column)) is not { } cell) return;
            (int rowSpan, int colSpan) = this.owner.spans?[row, column] ?? (1, 1);
            double x = this.owner.OffsetToColumn(column) - xOffset;
            double y = this.owner.OffsetToRow(row) - yOffset;
            double width = this.owner.OffsetToColumn(column + colSpan) - x - xOffset;
            double height = this.owner.OffsetToRow(row + rowSpan) - y - yOffset;
            if (width <= 0 || height <= 0) return;
            Rect bounds = new(x, y, width, height);
            context.FillRectangle(cell.Background ?? this.owner.sheetSurface, bounds);
            if (sheet.ShowGridLines)
            {
                Pen pen = new(this.owner.sheetGridLine);
                context.DrawLine(pen, bounds.TopRight, bounds.BottomRight);
                context.DrawLine(pen, bounds.BottomLeft, bounds.BottomRight);
            }
            if (sheet.ActiveCell == new CellAddress(row, column))
                context.DrawRectangle(null, new Pen(SelectionBorder, 2), bounds.Deflate(1));
            if (cell.DisplayText.Length == 0) return;
            var typeface = new Typeface(this.owner.CellFontFamily(cell.FontFamily),
                cell.Italic ? FontStyle.Italic : FontStyle.Normal, cell.Bold ? FontWeight.Bold : FontWeight.Normal);
            var text = new FormattedText(cell.DisplayText, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                typeface, cell.FontSize * this.owner.zoom, cell.ForegroundColor is { } color ? this.owner.CellBrush(color) : this.owner.cellText);
            double dx = cell.TextAlignment == TextAlignment.Center ? (width - text.Width) / 2 :
                cell.TextAlignment == TextAlignment.Right ? width - text.Width - 4 : 4;
            double dy = cell.VerticalAlignment == Avalonia.Layout.VerticalAlignment.Center ? (height - text.Height) / 2 :
                cell.VerticalAlignment == Avalonia.Layout.VerticalAlignment.Top ? 2 : height - text.Height - 2;
            using (context.PushClip(bounds)) context.DrawText(text, new Point(x + Math.Max(0, dx), y + Math.Max(0, dy)));
        }
    }
}
