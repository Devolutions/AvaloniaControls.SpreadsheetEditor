namespace SpreadsheetEditor.Tests;

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Presenters;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;

using SpreadsheetEditor.Controls;
using SpreadsheetEditor.Controls.Models;
using SpreadsheetEditor.Controls.ViewModels;
using SpreadsheetEditor.Controls.Xlsx;

using Xunit;

using EditorControl = SpreadsheetEditor.Controls.SpreadsheetEditor;

public sealed class ScrollingTests(ITestOutputHelper output)
{
    [AvaloniaFact]
    public async Task WorksheetTabsRestoreTheirOwnScrollOffsetsDuringRapidSwitches()
    {
        static SheetData Sheet(int rows, int columns) => new()
        {
            Cells = Enumerable.Range(0, rows).Select(_ => Enumerable.Repeat(CellData.Plain(""), columns).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, rows).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, columns).ToArray(),
        };
        EditorControl editor = new();
        editor.LoadWorkbook(new[] { ("Large", Sheet(400, 25)), ("Small", Sheet(60, 10)), ("Unvisited", Sheet(300, 20)) });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        StackPanel tabs = editor.FindControl<StackPanel>("SheetTabs")!;
        void Activate(int index) => ((Button)tabs.Children[index]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Window window = new() { Content = editor, Width = 750, Height = 580 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            Vector largeOffset = new(960, 3600);
            Vector smallOffset = new(96, 240);
            scroll.Offset = largeOffset;
            CellAddress selected = new(145, 10);
            grid.SelectCell(selected);
            // Switch while the last scroll request is still queued for rendering.
            Activate(1);
            await Frame(window);
            Assert.Equal(default, scroll.Offset);
            scroll.Offset = smallOffset;
            await Frame(window);

            Activate(0);
            await Frame(window);
            Assert.Equal(largeOffset, scroll.Offset);
            Assert.Equal(selected, editor.ViewModel.ActiveCell);
            Activate(1);
            Activate(2);
            await Frame(window);
            Assert.Equal(default, scroll.Offset);
            Activate(1);
            await Frame(window);
            Assert.Equal(smallOffset, scroll.Offset);
            Activate(0);
            await Frame(window);
            Assert.Equal(largeOffset, scroll.Offset);

            editor.LoadSheet(Sheet(400, 25));
            await Frame(window);
            Assert.Equal(default, scroll.Offset);
        }
        finally
        {
            window.Close();
        }
    }

    [AvaloniaFact]
    public async Task RecycledCellsUseTheNewAddressAndReleaseTheirPreviousModel()
    {
        EditorControl editor = new() { FontFamily = new FontFamily("Courier New") };
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 1000).Select(row => Enumerable.Range(0, 12)
                .Select(column => CellData.Plain($"{row}/{column}") with
                {
                    Foreground = row % 2 == 0 ? Colors.Red : Colors.Blue,
                    Background = row % 2 == 0 ? Colors.LightYellow : Colors.White,
                    Bold = row % 2 == 0,
                    FontFamily = row % 2 == 0 ? "Arial" : null,
                }).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 1000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 12).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1000, Height = 650 };
        window.Show();
        try
        {
            await Frame(window);
            Border[] original = grid.GetVisualDescendants().OfType<Border>().Where(border => border.Tag is CellAddress).ToArray();
            HashSet<Border> treeChanges = new();
            foreach (Border border in original)
            {
                border.AttachedToVisualTree += (_, _) => treeChanges.Add(border);
                border.DetachedFromVisualTree += (_, _) => treeChanges.Add(border);
            }
            CellAddress[] previousAddresses = original.Select(border => (CellAddress)border.Tag!).ToArray();
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            for (int step = 1; step <= 40; step++)
            {
                scroll.Offset = new Vector(0, step * 24);
                await Frame(window);
            }
            Border reused = grid.GetVisualDescendants().OfType<Border>().First(border => original.Contains(border) &&
                border.Tag is CellAddress address && address.Row >= scroll.Offset.Y / 24 &&
                address.Row <= (scroll.Offset.Y + scroll.Viewport.Height - 24) / 24 && address.Column == 1 &&
                address != previousAddresses[Array.IndexOf(original, border)]);
            CellAddress address = (CellAddress)reused.Tag!;
            Assert.DoesNotContain(reused, treeChanges);
            TextBlock text = Assert.IsType<TextBlock>(reused.Child);
            string DisplayedText() => string.Concat(text.Inlines!.OfType<Avalonia.Controls.Documents.Run>().Select(run => run.Text));
            Assert.Equal($"{address.Row}/{address.Column}", DisplayedText());
            Assert.Equal(address.Row % 2 == 0 ? Colors.Red : Colors.Blue,
                Assert.IsAssignableFrom<ISolidColorBrush>(text.Inlines![0].Foreground).Color);
            Assert.Equal(address.Row % 2 == 0 ? new FontFamily("Arial") : editor.FontFamily, text.FontFamily);
            Point click = reused.TranslatePoint(new Point(10, 10), window)!.Value;
            window.MouseDown(click, MouseButton.Left);
            window.MouseUp(click, MouseButton.Left);
            Assert.Equal(address, editor.ViewModel.ActiveCell);

            editor.ViewModel.GetCell(address)!.Text = "Edited";
            Assert.Equal("Edited", DisplayedText());
            CellAddress oldAddress = previousAddresses[Array.IndexOf(original, reused)];
            editor.ViewModel.GetCell(oldAddress)!.Text = "Offscreen edit";
            Assert.Equal("Edited", DisplayedText());

            editor.ViewModel.GetCell(address)!.Comment = "Review this cell";
            await Frame(window);
            Border annotated = grid.GetVisualDescendants().OfType<Border>().Single(border => Equals(border.Tag, address));
            Assert.NotSame(reused, annotated);
            Assert.NotNull(ToolTip.GetTip(annotated));
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task FastScrollAndDirectionChangesKeepTheCompleteFrameUntilTheNewViewportIsReady()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 1000).Select(row => Enumerable.Range(0, 40)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 1000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 40).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1000, Height = 650 };
        window.Show();
        try
        {
            await Frame(window);
            int changes = 0;
            editor.ContentChanged += (_, _) => changes++;
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            foreach (Vector offset in new[]
            {
                new Vector(0, 2400), new Vector(0, 7200), new Vector(0, 3600),
                new Vector(480, 10800), new Vector(192, 2400), new Vector(192, 7200), default,
            })
            {
                Border previousCell = grid.GetVisualDescendants().OfType<Border>().First(border =>
                    border.Tag is CellAddress && border.IsVisible && border.GetVisualAncestors().OfType<Control>().All(parent => parent.Opacity > 0));
                Point previousPosition = previousCell.TranslatePoint(default, window)!.Value;
                scroll.Offset = offset;
                window.UpdateLayout();
                await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Input);
                Assert.Equal(previousPosition, previousCell.TranslatePoint(default, window)!.Value);
                await Frame(window);
                CellAddress[] materialized = grid.GetVisualDescendants().OfType<Border>()
                    .Select(border => border.Tag).OfType<CellAddress>().ToArray();
                Assert.Equal(materialized.Length, materialized.Distinct().Count());
                int lastRow = (int)((scroll.Offset.Y + scroll.Viewport.Height - 0.001) / 24);
                int lastColumn = (int)((scroll.Offset.X + scroll.Viewport.Width - 0.001) / 96);
                for (int row = (int)(scroll.Offset.Y / 24); row <= lastRow; row++)
                    for (int column = (int)(scroll.Offset.X / 96); column <= lastColumn; column++)
                        Assert.Contains(new CellAddress(row, column), materialized);
            }
            Assert.Equal(0, changes);
            Assert.Equal(new CellAddress(0, 0), editor.ViewModel.ActiveCell);
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task InputCanChangeTheScrollTargetWhileTheNextViewportIsBeingPrepared()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 2000).Select(row => Enumerable.Range(0, 12)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 2000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 12).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1000, Height = 650 };
        window.Show();
        EventHandler? onLayout = null;
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            Border original = grid.GetVisualDescendants().OfType<Border>().Single(border => Equals(border.Tag, new CellAddress(0, 0)));
            Point originalPosition = original.TranslatePoint(default, window)!.Value;
            int inputOpportunities = 0;
            bool interrupted = false;
            onLayout = (_, _) => Dispatcher.UIThread.Post(() =>
            {
                if (original.Parent is not Control parent || parent.Opacity == 0 || !Equals(original.Tag, new CellAddress(0, 0))) return;
                Assert.Equal(originalPosition, original.TranslatePoint(default, window)!.Value);
                inputOpportunities++;
                if (inputOpportunities == 2)
                {
                    interrupted = true;
                    scroll.Offset = new Vector(0, 7200);
                }
            }, DispatcherPriority.Input);
            window.LayoutUpdated += onLayout;
            scroll.Offset = new Vector(0, 2400);
            await Frame(window);
            window.LayoutUpdated -= onLayout;
            onLayout = null;
            Assert.True(interrupted);
            Assert.True(inputOpportunities > 2);
            Assert.Equal(7200, scroll.Offset.Y);
            Assert.Contains(grid.GetVisualDescendants().OfType<TextBlock>(),
                text => text.Name == "CellText" && Equals(text.Tag, new CellAddress(300, 0)) &&
                    text.GetVisualAncestors().OfType<Control>().All(parent => parent.Opacity > 0));
            int originalRows = editor.ViewModel.RowCount;
            scroll.Offset = new Vector(0, scroll.Extent.Height - scroll.Viewport.Height);
            await Frame(window);
            Assert.True(editor.ViewModel.RowCount > originalRows);
            Assert.Equal("0/0", editor.ViewModel.GetCell(new CellAddress(0, 0))!.Text);
            CellViewModel oldCell = editor.ViewModel.GetCell(new CellAddress((int)(scroll.Offset.Y / 24), 0))!;
            scroll.Offset = new Vector(0, 2400);
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            editor.NewSheet(4, 4);
            oldCell.Text = "Late update from the previous sheet";
            oldCell.Comment = "An old comment";
            await Frame(window);
            Assert.Equal(string.Empty, editor.ViewModel.GetCell(new CellAddress(0, 0))!.Text);
            Assert.DoesNotContain(grid.GetVisualDescendants().OfType<TextBlock>(),
                text => text.Inlines?.OfType<Avalonia.Controls.Documents.Run>().Any(run => run.Text == oldCell.Text) == true);
        }
        finally
        {
            if (onLayout is not null) window.LayoutUpdated -= onLayout;
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task WheelSizedJumpsKeepOverlappingRowsOnWideViewports()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 3000).Select(row => Enumerable.Range(0, 18)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 3000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 18).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1650, Height = 1100 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            scroll.Offset = new Vector(0, 2000 * 24);
            await Frame(window);
            Border CellAt(int row) => grid.GetVisualDescendants().OfType<Border>().Single(border =>
                Equals(border.Tag, new CellAddress(row, 0)) && border.Parent is Canvas { Opacity: 1 });
            for (int step = 0; step < 6; step++)
            {
                int row = 2000 + step * 12 + 15;
                Border retained = CellAt(row);
                // Several wheel ticks can be delivered before the next viewport slice runs.
                for (int tick = 0; tick < 6; tick++) scroll.Offset += new Vector(0, 48);
                await Frame(window);
                Assert.Same(retained, CellAt(row));
                int lastVisible = (int)((scroll.Offset.Y + scroll.Viewport.Height - 0.001) / 24);
                Assert.NotNull(CellAt(lastVisible));
            }
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task SustainedWheelInputKeepsAdvancingTheSameViewportWhenTheOffsetRunsAhead()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 4000).Select(row => Enumerable.Range(0, 18)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 4000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 18).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1650, Height = 1100 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            scroll.Offset = new Vector(0, 2000 * 24);
            await Frame(window);
            ScrollContentPresenter presenter = scroll.GetVisualDescendants().OfType<ScrollContentPresenter>().First();
            Pointer pointer = new(12341, PointerType.Mouse, true);
            Border[] VisibleColumn() => grid.GetVisualDescendants().OfType<Border>().Where(border =>
                border.Tag is CellAddress { Column: 0 } && border.Parent is Canvas { Opacity: 1 }).ToArray();
            Canvas canvas = Assert.IsType<Canvas>(VisibleColumn()[0].Parent);
            HashSet<int> observedRows = new();
            for (int step = 0; step < 65; step++)
            {
                // Deliver several wheel notches before the dispatcher has time to advance the view.
                for (int notch = 0; notch < 9; notch++)
                    presenter.RaiseEvent(new PointerWheelEventArgs(presenter, pointer, window, default, 0,
                        new PointerPointProperties(), KeyModifiers.None, new Vector(0, -1)));
                await Task.Delay(5);
                Border[] visible = VisibleColumn();
                Assert.NotEmpty(visible);
                Assert.Same(canvas, visible[0].Parent);
                observedRows.Add(visible.Max(border => ((CellAddress)border.Tag!).Row));
            }
            Assert.True(observedRows.Count > 4, "The sheet should continue advancing throughout the wheel burst.");
            Assert.Equal(2000 * 24 + 65 * 9 * 50, scroll.Offset.Y);
            await Frame(window);
            Assert.Contains(VisibleColumn(), border => Equals(border.Tag, new CellAddress((int)(scroll.Offset.Y / 24), 0)));
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task ContinuousScrollRequestsKeepPresentingCompleteViews()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 5000).Select(row => Enumerable.Range(0, 12)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 5000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 12).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1000, Height = 650 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            ScrollBar scrollbar = scroll.GetVisualDescendants().OfType<ScrollBar>().First(bar => bar.Orientation == Orientation.Vertical);
            Thumb thumb = scrollbar.GetVisualDescendants().OfType<Thumb>().Single();
            IEnumerable<Border> VisibleCells() => grid.GetVisualDescendants().OfType<Border>()
                .Where(border => border.Tag is CellAddress { Column: 0 } && border.Parent is Canvas { Opacity: 1 });

            const int requestCount = 100;
            const int jump = 40 * 24;
            HashSet<int> displayedRows = new();
            Dictionary<Border, Canvas> cellCanvases = new();
            thumb.RaiseEvent(new VectorEventArgs { RoutedEvent = Thumb.DragStartedEvent });
            for (int request = 1; request <= requestCount; request++)
            {
                scrollbar.Value = request * jump;
                // Keep feeding positions without waiting for an entire viewport to finish.
                await Task.Delay(5);
                Border[] cells = VisibleCells().ToArray();
                displayedRows.Add(cells.Select(border => ((CellAddress)border.Tag!).Row).DefaultIfEmpty(-1).Min());
                foreach (Border cell in cells)
                {
                    Canvas canvas = Assert.IsType<Canvas>(cell.Parent);
                    if (!cellCanvases.TryAdd(cell, canvas)) Assert.Same(cellCanvases[cell], canvas);
                }
            }
            thumb.RaiseEvent(new VectorEventArgs { RoutedEvent = Thumb.DragCompletedEvent });

            Assert.DoesNotContain(-1, displayedRows);
            Assert.True(displayedRows.Count > 2, "The sheet should present several views while new positions are still arriving.");
            Assert.Equal(2, cellCanvases.Values.Distinct().Count());
            await Frame(window);
            Assert.Equal(requestCount * jump, scroll.Offset.Y);
            Assert.Contains(VisibleCells(), border => Equals(border.Tag, new CellAddress(requestCount * jump / 24, 0)));
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task LargeScrollbarJumpsYieldToInputBeforePreparingTheNewViewport()
    {
        EditorControl editor = new();
        editor.LoadSheet(new SheetData
        {
            Cells = Enumerable.Range(0, 5000).Select(row => Enumerable.Range(0, 12)
                .Select(column => CellData.Plain($"{row}/{column}")).ToArray()).ToArray(),
            RowHeights = Enumerable.Repeat(24d, 5000).ToArray(),
            ColumnWidths = Enumerable.Repeat(96d, 12).ToArray(),
        });
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1000, Height = 650 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            scroll.AllowAutoHide = false;
            await Frame(window);
            ScrollBar verticalBar = scroll.GetVisualDescendants().OfType<ScrollBar>().First(bar => bar.Orientation == Orientation.Vertical);
            Thumb thumb = verticalBar.GetVisualDescendants().OfType<Thumb>().Single();
            Track track = verticalBar.GetVisualDescendants().OfType<Track>().Single();
            Point start = thumb.TranslatePoint(new Point(thumb.Bounds.Width / 2, thumb.Bounds.Height / 2), window)!.Value;
            double[] latency = new double[12];
            double[] render = new double[12];
            for (int step = 0; step < latency.Length; step++)
            {
                Stopwatch timer = Stopwatch.StartNew();
                // Headless MouseMove drains the entire dispatcher; setting the scrollbar value
                // exercises the same scroll request without hiding input latency behind that helper.
                verticalBar.Value = (step + 1) * 25 * (verticalBar.Maximum - verticalBar.Minimum) / (track.Bounds.Height - thumb.Bounds.Height);
                await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Input);
                latency[step] = timer.Elapsed.TotalMilliseconds;
                await Frame(window);
                render[step] = timer.Elapsed.TotalMilliseconds;
                Assert.True(scroll.Offset.Y > 0);
                Assert.InRange(thumb.TranslatePoint(new Point(thumb.Bounds.Width / 2, thumb.Bounds.Height / 2), window)!.Value.Y,
                    start.Y + (step + 1) * 25 - 1, start.Y + (step + 1) * 25 + 1);
            }
            Array.Sort(latency);
            Array.Sort(render);
            output.WriteLine($"Large jumps; input median/max: {latency[6]:F2}/{latency[^1]:F2} ms; full update median/max: {render[6]:F2}/{render[^1]:F2} ms");
            int firstRow = (int)(scroll.Offset.Y / 24);
            Assert.Contains(grid.GetVisualDescendants().OfType<TextBlock>(),
                text => text.Name == "CellText" && Equals(text.Tag, new CellAddress(firstRow, 0)));
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    [AvaloniaFact]
    public async Task RepeatedScrollingKeepsTheViewportBoundedAndSelectionIntact()
    {
        EditorControl editor = new();
        string? workbookPath = Environment.GetEnvironmentVariable("SPREADSHEET_SCROLL_WORKBOOK");
        if (workbookPath is not null)
        {
            using FileStream source = File.OpenRead(workbookPath);
            string worksheetName = Environment.GetEnvironmentVariable("SPREADSHEET_SCROLL_SHEET") ?? "Users";
            editor.LoadSheet(XlsxFile.ReadWorkbook(source).Single(sheet => sheet.Name == worksheetName).Data);
        }
        else
        {
            editor.LoadSheet(new SheetData
            {
                Cells = Enumerable.Range(0, 5000).Select(row => Enumerable.Range(0, 16)
                    .Select(column => CellData.Plain(column % 4 == 3 ? "" : $"User {row}, column {column}")).ToArray()).ToArray(),
                ColumnWidths = Enumerable.Repeat(96d, 16).ToArray(),
                RowHeights = Enumerable.Repeat(24d, 5000).ToArray(),
            });
        }
        SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
        Window window = new() { Content = editor, Width = 1100, Height = 650 };
        window.Show();
        try
        {
            await Frame(window);
            ScrollViewer scroll = grid.GetVisualDescendants().OfType<ScrollViewer>()
                .OrderByDescending(viewer => viewer.Extent.Width * viewer.Extent.Height).First();
            double[] elapsed = new double[100];
            int[] collections = Enumerable.Range(0, 3).Select(GC.CollectionCount).ToArray();
            long allocated = GC.GetAllocatedBytesForCurrentThread();
            double scrollStep = double.TryParse(Environment.GetEnvironmentVariable("SPREADSHEET_SCROLL_STEP"), out double requestedStep) ? requestedStep : 66;
            for (int step = 0; step < elapsed.Length; step++)
            {
                Stopwatch timer = Stopwatch.StartNew();
                scroll.Offset = new Vector(0, (step + 1) * scrollStep);
                await Frame(window);
                elapsed[step] = timer.Elapsed.TotalMilliseconds;
            }
            allocated = GC.GetAllocatedBytesForCurrentThread() - allocated;
            output.WriteLine($"GC collections: {string.Join(", ", Enumerable.Range(0, 3).Select(generation => GC.CollectionCount(generation) - collections[generation]))}");
            Array.Sort(elapsed);
            output.WriteLine($"Rows: {editor.ViewModel.RowCount}; scroll updates: {elapsed.Length}; median: {elapsed[50]:F2} ms; p95: {elapsed[95]:F2} ms; allocated: {allocated / 1048576d:F2} MiB");
            TextBlock[] cells = grid.GetVisualDescendants().OfType<TextBlock>().Where(text => text.Name == "CellText").ToArray();
            Assert.InRange(cells.Length, 1, 2000);
            Assert.Contains(cells, text => text.Tag is CellAddress address && address.Row > 100);
            Assert.Equal(new CellAddress(0, 0), editor.ViewModel.ActiveCell);
            scroll.Offset = default;
            await Frame(window);
            Assert.Contains(grid.GetVisualDescendants().OfType<TextBlock>(), text => text.Name == "CellText" && Equals(text.Tag, new CellAddress(0, 0)));
        }
        finally
        {
            editor.NewSheet(1, 1);
            window.Close();
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        }
    }

    private static async Task Frame(Window window)
    {
        window.UpdateLayout();
        AvaloniaHeadlessPlatform.ForceRenderTimerTick(1);
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.SystemIdle);
        window.UpdateLayout();
        AvaloniaHeadlessPlatform.ForceRenderTimerTick(1);
    }
}
