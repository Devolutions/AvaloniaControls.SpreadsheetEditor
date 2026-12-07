namespace SpreadsheetEditor.Controls;

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;

using global::SpreadsheetEditor.Controls.Models;
using global::SpreadsheetEditor.Controls.ViewModels;

public partial class SpreadsheetGrid
{
    private sealed class ViewportLayer
    {
        public Canvas Cells { get; } = new();
        public Canvas Rows { get; } = new();
        public Canvas Columns { get; } = new();
        public HashSet<int> CompletedRows { get; } = new();
        public Stack<SimpleCellPresenter> RecycledCells { get; } = new();
        public (int FirstRow, int LastRow, int FirstColumn, int LastColumn)? Range { get; set; }
        public Vector Offset { get; set; }
        public DispatcherOperation? RetirementWork { get; set; }
    }

    private ViewportLayer viewportLayer = new();
    private ViewportLayer? presentedViewportLayer;
    private readonly List<ViewportLayer> viewportLayers = new();
    private readonly TranslateTransform scrollCompensation = new();
    private DispatcherOperation? viewportWork;
    private bool preparingVisibleRows;
    private bool waitingForViewportLayer;
    private long lastViewportSlice = Stopwatch.GetTimestamp();
    private bool scrollExtentUpdatePending;
    private Vector? pendingSheetScrollPosition;
    private static readonly TimeSpan PrefetchQuietTime = TimeSpan.FromMilliseconds(80);
    private long lastWheelInput;
    private bool wheelBurst;
    private Thumb? scrollingThumb;
    private long lastThumbMovement;
    private DispatcherTimer? prefetchTimer;
    private Action? deferredPrefetch;
    private HashSet<int> completedViewportRows => this.viewportLayer.CompletedRows;
    private (int FirstRow, int LastRow, int FirstColumn, int LastColumn)? renderedViewport
    {
        get => this.viewportLayer.Range;
        set => this.viewportLayer.Range = value;
    }

    private void InstallViewportLayer(ViewportLayer layer, bool visible)
    {
        if (!this.viewportLayers.Contains(layer))
        {
            this.viewportLayers.Add(layer);
            this.cells.Children.Add(layer.Cells);
            this.rowHeaders.Children.Add(layer.Rows);
            this.columnHeaders.Children.Add(layer.Columns);
        }
        this.SizeViewportLayer(layer);
        SetLayerVisible(layer, visible);
    }

    private ViewportLayer? GetDraftViewport()
    {
        ViewportLayer? layer = this.viewportLayers.FirstOrDefault(candidate => candidate != this.presentedViewportLayer &&
            candidate.RetirementWork is null);
        // Recycle the two layers even on sustained drags. A new layer here would move cells
        // between canvases or allocate another set of controls while retirement catches up.
        if (layer is null && this.viewportLayers.Count < 2) layer = new ViewportLayer();
        if (layer is null) return null;
        layer.Range = null;
        layer.CompletedRows.Clear();
        return layer;
    }

    private void SizeViewportLayer(ViewportLayer layer)
    {
        layer.Cells.Width = this.cells.Width;
        layer.Cells.Height = this.cells.Height;
        layer.Rows.Width = this.rowHeaders.Width;
        layer.Rows.Height = this.rowHeaders.Height;
        layer.Columns.Width = this.columnHeaders.Width;
        layer.Columns.Height = this.columnHeaders.Height;
    }

    private static void SetLayerVisible(ViewportLayer layer, bool visible)
    {
        foreach (Canvas canvas in new[] { layer.Cells, layer.Rows, layer.Columns })
        {
            canvas.Opacity = visible ? 1 : 0;
            canvas.IsHitTestVisible = visible;
        }
    }

    private bool VisibleCellsReady(ViewportLayer layer, (int FirstRow, int LastRow, int FirstColumn, int LastColumn) visible)
    {
        if (layer.Range is not { } range || visible.FirstRow < range.FirstRow || visible.LastRow > range.LastRow ||
            visible.FirstColumn < range.FirstColumn || visible.LastColumn > range.LastColumn) return false;
        for (int row = visible.FirstRow; row <= visible.LastRow; row++)
            if (this.rowHeights[row] > 0 && !layer.CompletedRows.Contains(row)) return false;
        return true;
    }

    private void QueueViewportSlice(Action update)
    {
        this.viewportWork = Dispatcher.UIThread.InvokeAsync(() =>
        {
            this.viewportWork = null;
            this.lastViewportSlice = Stopwatch.GetTimestamp();
            update();
        }, DispatcherPriority.Background);
    }

    private void TrackScrollbarDrags()
    {
        this.cellScroller.AddHandler(Thumb.DragStartedEvent, (_, e) =>
        {
            if (e.Source is Thumb thumb && thumb.GetVisualAncestors().OfType<ScrollBar>().FirstOrDefault() is { } bar &&
                bar.GetVisualAncestors().OfType<ScrollViewer>().FirstOrDefault() == this.cellScroller)
            {
                this.scrollingThumb = thumb;
                this.lastThumbMovement = Stopwatch.GetTimestamp();
            }
        }, RoutingStrategies.Bubble, handledEventsToo: true);
        this.cellScroller.AddHandler(Thumb.DragCompletedEvent, (_, e) =>
        {
            if (e.Source != this.scrollingThumb) return;
            this.scrollingThumb = null;
            this.ResumeViewportPrefetch();
        }, RoutingStrategies.Bubble, handledEventsToo: true);
    }

    private void TrackWheelInput(object? sender, PointerWheelEventArgs e)
    {
        if (e.Delta.Y == 0 || e.Delta.X != 0 || (e.KeyModifiers & (KeyModifiers.Control | KeyModifiers.Shift)) != 0) return;
        if (e.Source is Visual source && source != this.cellScroller &&
            source.GetVisualAncestors().OfType<ScrollViewer>().FirstOrDefault() != this.cellScroller) return;
        long now = Stopwatch.GetTimestamp();
        this.wheelBurst = this.lastWheelInput != 0 && Stopwatch.GetElapsedTime(this.lastWheelInput, now) < PrefetchQuietTime;
        this.lastWheelInput = now;
    }

    private bool WheelBurstInProgress => this.wheelBurst && Stopwatch.GetElapsedTime(this.lastWheelInput) < PrefetchQuietTime;

    private Vector LimitWheelViewportOffset(Vector offset)
    {
        if (!this.WheelBurstInProgress || this.scrollingThumb is not null || this.presentedViewportLayer is not { } displayed ||
            displayed.Offset.X != offset.X || this.cellScroller.Viewport.Height <= 0) return offset;

        // A fast burst can outrun cell layout. Advance by a small fraction of the current view
        // so the next update can reuse most of its rows even when the scroll offset is far ahead.
        double step = Math.Clamp(this.cellScroller.Viewport.Height / 10, 50, 132);
        return offset.WithY(displayed.Offset.Y + Math.Clamp(offset.Y - displayed.Offset.Y, -step, step));
    }

    private bool PrefetchPaused => this.WheelBurstInProgress ||
        (this.scrollingThumb is not null && Stopwatch.GetElapsedTime(this.lastThumbMovement) < PrefetchQuietTime);

    private bool DeferViewportPrefetch(Action prefetch)
    {
        if (!this.PrefetchPaused) return false;
        this.deferredPrefetch = prefetch;
        this.prefetchTimer ??= new DispatcherTimer(PrefetchQuietTime, DispatcherPriority.Background, (_, _) =>
        {
            if (!this.PrefetchPaused) this.ResumeViewportPrefetch();
        });
        this.prefetchTimer.Start();
        return true;
    }

    private void ResumeViewportPrefetch()
    {
        Action? prefetch = this.deferredPrefetch;
        this.CancelViewportPrefetch();
        if (prefetch is not null) Dispatcher.UIThread.Post(prefetch, DispatcherPriority.Background);
    }

    private void CancelViewportPrefetch()
    {
        this.deferredPrefetch = null;
        this.prefetchTimer?.Stop();
    }

    private void SyncHeaderOffset(Vector offset)
    {
        this.columnHeaderScroller.Offset = this.columnHeaderScroller.Offset.WithX(offset.X);
        this.rowHeaderScroller.Offset = this.rowHeaderScroller.Offset.WithY(offset.Y);
    }

    internal Vector SheetScrollPosition => this.pendingSheetScrollPosition ?? this.cellScroller.Offset / this.zoom;

    private Vector RequestedViewportOffset
    {
        get
        {
            if (this.pendingSheetScrollPosition is not { } position) return this.cellScroller.Offset;
            Vector scaled = position * this.zoom;
            return new Vector(
                Math.Min(scaled.X, Math.Max(0, this.cells.Width - this.cellScroller.Viewport.Width)),
                Math.Min(scaled.Y, Math.Max(0, this.cells.Height - this.cellScroller.Viewport.Height)));
        }
    }

    private void RestoreSheetScrollPosition(Vector position)
    {
        if (!this.pendingSheetScrollPosition.HasValue)
            this.cellScroller.LayoutUpdated += this.ApplySheetScrollPosition;
        this.pendingSheetScrollPosition = position;
    }

    private void ApplySheetScrollPosition(object? sender, EventArgs e)
    {
        if (this.pendingSheetScrollPosition is not { } position || !this.cellScroller.IsArrangeValid) return;
        // The ScrollViewer coerces its offset against the last layout's extent. Wait until the
        // incoming extent is arranged so a small sheet can't clamp a larger sheet's stored position.
        this.cellScroller.LayoutUpdated -= this.ApplySheetScrollPosition;
        this.pendingSheetScrollPosition = null;
        Vector previous = this.cellScroller.Offset;
        this.cellScroller.Offset = position * this.zoom;
        if (this.cellScroller.Offset == previous) this.OnScrollOffsetChanged(previous);
        this.ScheduleScrollExtentUpdate();
    }

    private void ScheduleScrollExtentUpdate()
    {
        if (this.scrollExtentUpdatePending) return;
        this.scrollExtentUpdatePending = true;
        Dispatcher.UIThread.Post(() =>
        {
            this.scrollExtentUpdatePending = false;
            if (TopLevel.GetTopLevel(this) is null || this.pendingSheetScrollPosition.HasValue) return;
            this.AdjustRowsForScroll();
            this.AdjustColumnsForScroll();
        }, DispatcherPriority.Background);
    }

    private void AppendRowsForScroll(int target)
    {
        if (this.sheet is null || this.covered is null || this.spans is null) return;
        int previousRows = this.rowHeights.Length;
        int columns = this.columnWidths.Length;
        this.sheet.EnsureSize(target, columns);
        Array.Resize(ref this.rowHeights, target);
        Array.Resize(ref this.rowOffsets, target + 1);
        bool[,] covered = new bool[target, columns];
        (int RowSpan, int ColumnSpan)[,] spans = new (int, int)[target, columns];
        Array.Copy(this.covered, covered, this.covered.Length);
        Array.Copy(this.spans, spans, this.spans.Length);
        this.covered = covered;
        this.spans = spans;
        for (int row = previousRows; row < target; row++)
            for (int column = 0; column < columns; column++) spans[row, column] = (1, 1);
        foreach (MergeRange merge in this.sheet.Merges)
        {
            if (merge.Row < 0 || merge.Column < 0 || merge.Row >= target || merge.Column >= columns || merge.Row + merge.RowSpan <= previousRows) continue;
            spans[merge.Row, merge.Column] = (Math.Min(merge.RowSpan, target - merge.Row), Math.Min(merge.ColumnSpan, columns - merge.Column));
            for (int row = Math.Max(previousRows, merge.Row); row < Math.Min(target, merge.Row + merge.RowSpan); row++)
                for (int column = merge.Column; column < Math.Min(columns, merge.Column + merge.ColumnSpan); column++)
                    if (row != merge.Row || column != merge.Column) covered[row, column] = true;
        }
        // Existing rows and charts keep their layout; only the newly appended blank rows need measuring.
        for (int row = previousRows; row < target; row++)
        {
            RowViewModel model = this.sheet.Rows[row];
            double maxFont = model.Cells.Count == 0 ? CellViewModel.DefaultFontSize : model.Cells.Max(cell => cell.FontSize);
            this.rowHeights[row] = model.IsHidden ? 0 : model.Height is { } height ? height * this.zoom :
                this.MeasureWrappedRowHeight(row, Math.Max(DefaultRowHeight, maxFont + 8) * this.zoom);
            this.rowOffsets[row + 1] = this.rowOffsets[row] + this.rowHeights[row];
        }
        this.UpdateCanvasExtents();
        this.ScheduleViewportRender();
    }

    private void OnScrollOffsetChanged(Vector offset)
    {
        if (this.pendingSheetScrollPosition.HasValue)
        {
            if (this.presentedViewportLayer is { } restoring) this.ShowViewportOffset(restoring.Offset, offset);
            return;
        }
        if (this.scrollingThumb is not null) this.lastThumbMovement = Stopwatch.GetTimestamp();
        if (this.presentedViewportLayer is { } presented && this.rowHeights.Length > 0 && this.columnWidths.Length > 0 &&
            !this.rangeDragging && !this.chartDragging && !this.resizing)
        {
            if (this.VisibleCellsReady(presented, this.VisibleViewport()))
            {
                presented.Offset = offset;
            }
            this.ShowViewportOffset(presented.Offset, offset);
        }
        else this.SyncHeaderOffset(offset);
        this.ScheduleViewportRender();
        // On busy input queues background jobs can wait indefinitely. Let one bounded slice
        // through after a frame interval, then give input priority again for the next slice.
        if (Stopwatch.GetElapsedTime(this.lastViewportSlice).TotalMilliseconds >= 16)
        {
            DispatcherOperation? work = this.viewportWork;
            if (work is null && this.waitingForViewportLayer)
                work = this.viewportLayers.FirstOrDefault(layer => layer.RetirementWork is not null)?.RetirementWork;
            if (work?.Status == DispatcherOperationStatus.Pending) work.Priority = DispatcherPriority.Default;
        }
    }

    private void ShowViewportOffset(Vector displayed, Vector requested)
    {
        this.scrollCompensation.X = requested.X - displayed.X;
        this.scrollCompensation.Y = requested.Y - displayed.Y;
        this.SyncHeaderOffset(displayed);
    }

    private void CancelDraftViewport()
    {
        if (this.presentedViewportLayer is not { } presented || this.viewportLayer == presented) return;
        ViewportLayer draft = this.viewportLayer;
        this.viewportLayer = presented;
        this.viewportWork?.Abort();
        this.viewportWork = null;
        this.RetireViewportLayer(draft);
    }

    private void InvalidateViewportPreparation()
    {
        this.viewportRenderGeneration++;
        this.preparingVisibleRows = false;
        this.CancelDraftViewport();
    }

    private (int Missing, int Total) CountVisibleCells((int FirstRow, int LastRow, int FirstColumn, int LastColumn) visible)
    {
        int columns = visible.LastColumn - visible.FirstColumn + 1;
        int existingColumns = this.renderedViewport is { } range
            ? Math.Max(0, Math.Min(visible.LastColumn, range.LastColumn) - Math.Max(visible.FirstColumn, range.FirstColumn) + 1) : 0;
        int missing = 0;
        int total = 0;
        for (int row = visible.FirstRow; row <= visible.LastRow; row++)
        {
            if (this.rowHeights[row] == 0) continue;
            total += columns;
            missing += columns - (this.completedViewportRows.Contains(row) ? existingColumns : 0);
        }
        return (missing, total);
    }

    private void PresentViewport(ViewportLayer layer, Vector offset)
    {
        ViewportLayer? previous = this.presentedViewportLayer;
        this.presentedViewportLayer = layer;
        layer.Offset = offset;
        SetLayerVisible(layer, true);
        this.ShowViewportOffset(offset, this.cellScroller.Offset);
        if (previous is not null && previous != layer)
        {
            SetLayerVisible(previous, false);
            this.RetireViewportLayer(previous);
        }
    }

    private void ReleaseViewportControls(ViewportLayer layer, IReadOnlyCollection<Control> controls)
    {
        if (controls.Count == 0) return;
        this.SuspendControlSubscriptions(controls);
        foreach (Control control in controls)
            if (!this.RecycleCell(layer, control) && control.Parent is Panel parent) parent.Children.Remove(control);
    }

    private void SuspendControlSubscriptions(IReadOnlyCollection<Control> controls)
    {
        HashSet<Control> released = controls.ToHashSet();
        this.cellSubscriptions.RemoveAll(item =>
        {
            if (!released.Contains(item.Control)) return false;
            item.Cell.PropertyChanged -= item.Handler;
            return true;
        });
        this.calculatedCellRefreshes.RemoveAll(item => released.Contains(item.Control));
        foreach (Control control in controls)
            if (this.simpleCells.TryGetValue(control, out SimpleCellPresenter? presenter)) presenter.Suspend();
    }

    private void RetireViewportLayer(ViewportLayer layer)
    {
        if (layer.RetirementWork is not null) return;
        this.SuspendControlSubscriptions(layer.Cells.Children.ToArray());
        Queue<Control> controls = new(layer.Cells.Children.Where(control => !this.parkedCells.Contains(control))
            .Concat(layer.Rows.Children).Concat(layer.Columns.Children));
        void ReleaseBatch()
        {
            if (!this.viewportLayers.Contains(layer)) return;
            this.lastViewportSlice = Stopwatch.GetTimestamp();
            List<Control> batch = new(24);
            while (batch.Count < 24 && controls.TryDequeue(out Control? control)) batch.Add(control);
            // Subscriptions were removed when the layer was hidden.
            foreach (Control control in batch)
                if (!this.RecycleCell(layer, control) && control.Parent is Panel parent) parent.Children.Remove(control);
            if (controls.Count > 0)
                layer.RetirementWork = Dispatcher.UIThread.InvokeAsync(ReleaseBatch, DispatcherPriority.Background);
            else
            {
                layer.RetirementWork = null;
                if (this.waitingForViewportLayer)
                {
                    this.waitingForViewportLayer = false;
                    this.ScheduleViewportRender();
                }
            }
        }
        layer.RetirementWork = Dispatcher.UIThread.InvokeAsync(ReleaseBatch, DispatcherPriority.Background);
    }
}
