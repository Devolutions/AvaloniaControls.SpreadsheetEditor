namespace SpreadsheetEditor.Tests;

using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Controls.Documents.Primitives;
using Avalonia.Controls.Documents.TextModel;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Markup.Xaml.Styling;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using Avalonia.VisualTree;

using SkiaSharp;
using SpreadsheetEditor.Controls;
using SpreadsheetEditor.Controls.Models;
using SpreadsheetEditor.Controls.ViewModels;
using SpreadsheetEditor.Controls.Xlsx;
using EditorControl = SpreadsheetEditor.Controls.SpreadsheetEditor;
using Xunit;

public sealed class CellSelectionCaretTests
{
    [AvaloniaFact]
    public async Task MultilineEditFitsTheLastLineAndKeepsTheFormulaBarOnOneLine()
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 640, Height = 380 };
        try
        {
            EditorControl editor = new();
            CellAddress address = new(0, 0);
            editor.ViewModel.SetCell(address, "first");
            SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
            TextBox formula = Assert.IsType<TextBox>(editor.FindControl<Border>("EditorHost")!.Child);
            window.Content = editor;
            window.Show();
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);
            double formulaHeight = formula.Bounds.Height;
            grid.FocusCell();
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);

            CellEditor input = Assert.Single(grid.GetVisualDescendants().OfType<CellEditor>());
            RichTextEditor rich = Assert.Single(input.GetVisualDescendants().OfType<RichTextEditor>());
            IInteractiveTextHost host = rich;
            const string wrapped = "fourth line that wraps inside the column";
            double heightBeforeTyping = 0;
            foreach (string line in new[] { "second", "third", wrapped })
            {
                window.KeyPress(Key.Enter, RawInputModifiers.Alt, PhysicalKey.Enter, null);
                window.UpdateLayout();
                heightBeforeTyping = input.Bounds.Height;
                window.KeyTextInput(line);
                await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);
            }

            Assert.True(input.Bounds.Height > heightBeforeTyping);
            TextPointer caret = host.Selection!.CaretPosition;
            Rect caretRect = host.TextView!.GetRectangleFromTextPosition(caret, caret.LogicalDirection);
            Point caretBottom = ((Visual)host.TextView).TranslatePoint(caretRect.BottomRight, input)!.Value;
            Assert.InRange(caretBottom.Y, 1, input.Bounds.Height - 1);
            string multiline = "first\nsecond\nthird\n" + wrapped;
            Assert.Equal(multiline, formula.Text);
            Assert.Equal(formulaHeight, formula.Bounds.Height, precision: 2);

            formula.Focus();
            formula.CaretIndex = 0;
            window.KeyTextInput("A");
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);
            Assert.Equal("A" + multiline, editor.ViewModel.GetCell(address)!.Text);
            Assert.Equal(formulaHeight, formula.Bounds.Height, precision: 2);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    [AvaloniaFact]
    public async Task EditingSingleLineTextKeepsItsBaselineAndTheCellOutline()
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 640, Height = 380 };
        try
        {
            EditorControl editor = new();
            CellAddress address = new(0, 0);
            editor.ViewModel.SetCell(address, "sdfsdf");
            SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
            window.Content = editor;
            window.Show();
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);

            Border cell = Assert.Single(grid.GetVisualDescendants().OfType<Border>(), border => Equals(border.Tag, address));
            Rect cellBounds = new(cell.TranslatePoint(default, grid)!.Value, cell.Bounds.Size);
            int displayBaseline = LastInkRow(grid, cellBounds);

            grid.FocusCell();
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);
            CellEditor input = Assert.Single(grid.GetVisualDescendants().OfType<CellEditor>());
            RichTextEditor rich = Assert.Single(input.GetVisualDescendants().OfType<RichTextEditor>());
            rich.CaretBrush = Brushes.Transparent;
            Rect inputBounds = new(input.TranslatePoint(default, grid)!.Value, input.Bounds.Size);
            int editedBaseline = LastInkRow(grid, cellBounds);
            Assert.InRange(editedBaseline - displayBaseline, -1, 1);
            Assert.True(inputBounds.Right < cellBounds.Right);
            Assert.True(inputBounds.Bottom < cellBounds.Bottom);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    private static int LastInkRow(Control control, Rect region)
    {
        using RenderTargetBitmap image = new(new PixelSize((int)Math.Ceiling(control.Bounds.Width),
            (int)Math.Ceiling(control.Bounds.Height)), new Vector(96, 96));
        image.Render(control);
        using MemoryStream stream = new();
        image.Save(stream, new PngBitmapEncoderOptions());
        using SKBitmap bitmap = SKBitmap.Decode(stream.ToArray());
        for (int y = (int)Math.Ceiling(region.Bottom) - 1; y > region.Top; y--)
        {
            for (int x = (int)Math.Ceiling(region.Left) + 3; x < region.Right - 3; x++)
            {
                SKColor pixel = bitmap.GetPixel(x, y);
                if (pixel.Alpha > 128 && pixel.Red < 100 && pixel.Green < 100 && pixel.Blue < 100) return y;
            }
        }

        throw new InvalidOperationException("The cell contains no visible text.");
    }

    [AvaloniaTheory]
    [InlineData("")]
    [InlineData("last")]
    public async Task AltEnterInsertsAndSavesALineBreakWithoutLeavingTheCell(string suffix)
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 640, Height = 380 };
        try
        {
            EditorControl editor = new();
            CellAddress address = new(0, 0);
            editor.ViewModel.SetCell(address, "first" + suffix);
            SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
            window.Content = editor;
            window.Show();
            grid.FocusForSelection();
            window.KeyPress(Key.F2, RawInputModifiers.None, PhysicalKey.F2, null);
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);

            RichTextEditor rich = Assert.Single(grid.GetVisualDescendants().OfType<RichTextEditor>());
            Assert.True(rich.IsKeyboardFocusWithin);
            double originalHeight = rich.Bounds.Height;
            for (int i = 0; i < suffix.Length; i++) window.KeyPress(Key.Left, RawInputModifiers.None, PhysicalKey.ArrowLeft, null);
            window.KeyPress(Key.Enter, RawInputModifiers.Alt, PhysicalKey.Enter, null);
            window.UpdateLayout();
            Assert.True(grid.IsEditing);
            Assert.Equal(address, editor.ViewModel.ActiveCell);
            CellViewModel cell = editor.ViewModel.GetCell(address)!;
            Assert.Equal("first\n" + suffix, cell.Text);
            Assert.True(cell.WrapText);
            Assert.True(rich.Bounds.Height > originalHeight);

            IInteractiveTextHost host = rich;
            TextPointer caret = host.Selection!.CaretPosition;
            TextPointer first = rich.Document!.ContentStart!;
            Rect caretRect = host.TextView!.GetRectangleFromTextPosition(caret, caret.LogicalDirection);
            Rect firstRect = host.TextView.GetRectangleFromTextPosition(first, first.LogicalDirection);
            Assert.True(caretRect.Top > firstRect.Top, $"First line {firstRect} at {first}; caret {caretRect} at {caret}");
            window.KeyTextInput("next ");
            Assert.Equal("first\nnext " + suffix, cell.Text);
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            Assert.False(grid.IsEditing);
            Assert.Equal(new CellAddress(1, 0), editor.ViewModel.ActiveCell);

            using MemoryStream stream = new();
            editor.SaveXlsx(stream);
            stream.Position = 0;
            CellData saved = XlsxFile.ReadWorkbook(stream)[0].Data.Cells[0][0];
            Assert.Equal(cell.Text, saved.Text);
            Assert.True(saved.WrapText);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    [AvaloniaFact]
    public async Task TypingKeepsTheCaretAcrossGridRepaints()
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 640, Height = 380 };
        try
        {
            EditorControl editor = new();
            CellAddress address = new(0, 0);
            editor.ViewModel.SetCell(address, "abcdef");
            SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
            window.Content = editor;
            window.Show();
            grid.FocusForSelection();
            window.KeyPress(Key.F2, RawInputModifiers.None, PhysicalKey.F2, null);
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);

            RichTextEditor rich = Assert.Single(grid.GetVisualDescendants().OfType<RichTextEditor>());
            Assert.True(rich.IsKeyboardFocusWithin);
            FlowDocument? document = rich.Document;
            window.KeyPress(Key.Left, RawInputModifiers.None, PhysicalKey.ArrowLeft, null);
            window.KeyPress(Key.Left, RawInputModifiers.None, PhysicalKey.ArrowLeft, null);
            window.KeyTextInput("X");
            Assert.Equal("abcdXef", editor.ViewModel.GetCell(address)!.Text);

            grid.Rebuild();
            window.UpdateLayout();
            Assert.Same(document, rich.Document);
            window.KeyTextInput("Y");
            Assert.Equal("abcdXYef", editor.ViewModel.GetCell(address)!.Text);

            window.KeyPress(Key.Left, RawInputModifiers.Shift, PhysicalKey.ArrowLeft, null);
            grid.Rebuild();
            window.UpdateLayout();
            window.KeyTextInput("Z");
            Assert.Equal("abcdXZef", editor.ViewModel.GetCell(address)!.Text);

            editor.ViewModel.SetCell(address, "replacement");
            grid.Rebuild();
            Assert.Equal("replacement", rich.Document!.ContentRange!.GetText());

            grid.SuspendEditor();
            grid.FocusCell();
            await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);
            window.KeyTextInput("!");
            Assert.Equal("replacement!", editor.ViewModel.GetCell(address)!.Text);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    [AvaloniaFact]
    public void KeyboardAndMouseSelectionsDrawTheHighlightAndMovingCaret()
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 320, Height = 120, Background = Brushes.White };
        try
        {
            CellEditor cell = new() { Width = 240, Height = 26 };
            cell.Load(new CellViewModel("Alpha bravo charlie"));
            window.Content = cell;
            window.Show();
            window.UpdateLayout();
            RichTextEditor rich = Assert.Single(cell.GetVisualDescendants().OfType<RichTextEditor>());
            rich.ApplyTemplate();
            rich.CaretBrush = Brushes.Magenta;
            IInteractiveTextHost host = rich;
            ITextView view = host.TextView!;
            Visual visual = Assert.IsAssignableFrom<Visual>(view);
            Point Position(TextPointer pointer, Visual relativeTo)
            {
                Rect rect = view.GetRectangleFromTextPosition(pointer, pointer.LogicalDirection);
                return visual.TranslatePoint(new Point(rect.X, rect.Center.Y), relativeTo)!.Value;
            }

            cell.FocusEditor();
            Assert.True(rich.IsKeyboardFocusWithin);
            window.KeyPress(Key.Left, RawInputModifiers.Shift, PhysicalKey.ArrowLeft, null);
            window.KeyPress(Key.Left, RawInputModifiers.Shift, PhysicalKey.ArrowLeft, null);
            AssertSelectionCaret(cell, host.Selection!, Position);

            TextPointer first = rich.Document!.ContentStart!.GetPositionAtOffset(2, LogicalDirection.Forward)!;
            TextPointer second = rich.Document.ContentStart!.GetPositionAtOffset(10, LogicalDirection.Forward)!;
            Point start = Position(first, window);
            Point end = Position(second, window);
            window.MouseDown(start, MouseButton.Left);
            window.MouseMove(end, RawInputModifiers.LeftMouseButton);
            window.MouseUp(end, MouseButton.Left);
            AssertSelectionCaret(cell, host.Selection!, Position);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    private static void AssertSelectionCaret(CellEditor cell, TextSelection selection, Func<TextPointer, Visual, Point> position)
    {
        Assert.False(selection.IsEmpty);
        Point activeEnd = position(selection.CaretPosition, cell);
        Point anchor = position(selection.AnchorPosition, cell);
        Assert.True(Math.Abs(activeEnd.X - anchor.X) > 4);

        using RenderTargetBitmap image = new(new PixelSize(240, 26), new Vector(96, 96));
        image.Render(cell);
        using MemoryStream stream = new();
        image.Save(stream, new PngBitmapEncoderOptions());
        using SKBitmap bitmap = SKBitmap.Decode(stream.ToArray());
        bool HasCaret(Point point) => Enumerable.Range((int)point.X - 1, 3).Any(x =>
        {
            SKColor pixel = bitmap.GetPixel(x, (int)point.Y);
            return pixel.Red > 150 && pixel.Blue > 150 && pixel.Green < 150;
        });

        Assert.True(HasCaret(activeEnd));
        Assert.False(HasCaret(anchor));

        int firstSelected = (int)Math.Ceiling(Math.Min(activeEnd.X, anchor.X)) + 1;
        int lastSelected = (int)Math.Floor(Math.Max(activeEnd.X, anchor.X)) - 1;
        int middleRow = (int)activeEnd.Y;
        bool HasHighlight(int x)
        {
            SKColor pixel = bitmap.GetPixel(x, middleRow);
            return pixel.Alpha > 30 && pixel.Blue > pixel.Red + 40 && pixel.Green > pixel.Red + 20;
        }
        Assert.Contains(Enumerable.Range(firstSelected, lastSelected - firstSelected + 1), HasHighlight);
        Assert.False(HasHighlight(lastSelected + 4));
    }
}
