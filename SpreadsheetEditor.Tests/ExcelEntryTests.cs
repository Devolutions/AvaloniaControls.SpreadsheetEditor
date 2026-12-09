namespace SpreadsheetEditor.Tests;

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.XUnit;
using Avalonia.Input;
using Avalonia.Markup.Xaml.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;

using SpreadsheetEditor.Controls;
using SpreadsheetEditor.Controls.Models;
using SpreadsheetEditor.Controls.ViewModels;
using EditorControl = SpreadsheetEditor.Controls.SpreadsheetEditor;
using Xunit;

public sealed class ExcelEntryTests
{
    [AvaloniaFact]
    public async Task EscapeRestoresTheCellAndF2EditsUndoAsOneAction()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            CellViewModel cell = editor.ViewModel.GetCell(a1)!;
            List<CellRun> runs = new()
            {
                new("rich", true, false, false, null, null),
                new(" text", false, true, false, null, null),
            };
            cell.SetRichRuns(runs);
            await PressF2(window);
            window.KeyPress(Key.A, RawInputModifiers.Control, PhysicalKey.A, null);
            window.KeyTextInput("discarded");
            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.False(grid.IsEditing);
            Assert.Equal("rich text", cell.Text);
            Assert.Equal(runs, cell.Runs);
            Assert.False(editor.CanUndo);

            await PressF2(window);
            window.KeyTextInput("!");
            window.KeyTextInput("?");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Frame(window);
            Assert.Equal("rich text!?", cell.Text);
            Assert.True(editor.CanUndo);
            window.KeyPress(Key.Z, RawInputModifiers.Control, PhysicalKey.Z, null);
            Assert.Equal("rich text", cell.Text);
            Assert.Equal(runs, cell.Runs);
            window.KeyPress(Key.Y, RawInputModifiers.Control, PhysicalKey.Y, null);
            Assert.Equal("rich text!?", cell.Text);
        });
    }

    [AvaloniaFact]
    public async Task UndoRestoresTheEditedCellAfterARowIsInserted()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            CellAddress a2 = new(1, 0);
            CellAddress a3 = new(2, 0);
            List<CellRun> original =
            [
                new("rich", true, false, false, null, null),
                new(" text", false, true, false, null, null),
            ];
            editor.ViewModel.SetCell(a1, "other row");
            editor.ViewModel.GetCell(a2)!.SetRichRuns(original);
            grid.SelectCell(a2);
            await Frame(window);
            await PressF2(window);
            window.KeyPress(Key.A, RawInputModifiers.Control, PhysicalKey.A, null);
            window.KeyTextInput("edited");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Frame(window);

            editor.ViewModel.InsertRows(0);
            Assert.Equal("other row", editor.ViewModel.GetCell(a2)!.Text);
            Assert.Equal("edited", editor.ViewModel.GetCell(a3)!.Text);

            editor.Undo();
            Assert.Equal("other row", editor.ViewModel.GetCell(a1)!.Text);
            Assert.Equal("rich text", editor.ViewModel.GetCell(a2)!.Text);
            Assert.Equal(original, editor.ViewModel.GetCell(a2)!.Runs);

            editor.Redo();
            Assert.Empty(editor.ViewModel.GetCell(a1)!.Text);
            Assert.Equal("other row", editor.ViewModel.GetCell(a2)!.Text);
            Assert.Equal("edited", editor.ViewModel.GetCell(a3)!.Text);
        });
    }

    [AvaloniaFact]
    public async Task DoubleClickPlacesCaretInsideExistingText()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            editor.ViewModel.SetCell(a1, "abcdefghij");
            grid.Rebuild();
            await Frame(window);
            Point location = CellPosition(grid, window, a1, 29);
            for (int i = 0; i < 2; i++) Click(window, location);
            await Frame(window);
            Assert.True(grid.IsEditing);
            window.KeyTextInput("X");
            string result = editor.ViewModel.GetCell(a1)!.Text;
            Assert.Equal("abcdefghij", result.Replace("X", string.Empty, StringComparison.Ordinal));
            Assert.InRange(result.IndexOf('X'), 1, 9);
        });
    }

    [AvaloniaFact]
    public async Task FormulaBarCommitsWithEnterAndCancelsWithEscape()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            editor.ViewModel.SetCell(a1, "old");
            TextBox formula = Assert.IsType<TextBox>(editor.FindControl<Border>("EditorHost")!.Child);
            formula.Focus();
            formula.SelectAll();
            window.KeyTextInput("cancel me");
            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.Equal("old", editor.ViewModel.GetCell(a1)!.Text);
            Assert.Equal(a1, editor.ViewModel.ActiveCell);

            formula.Focus();
            formula.SelectAll();
            window.KeyTextInput("keep me");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Frame(window);
            Assert.Equal("keep me", editor.ViewModel.GetCell(a1)!.Text);
            Assert.False(formula.IsFocused);
            Assert.Equal(new CellAddress(1, 0), editor.ViewModel.ActiveCell);
            editor.Undo();
            Assert.Equal("old", editor.ViewModel.GetCell(a1)!.Text);
        });
    }

    [AvaloniaFact]
    public async Task FormulaBarAltEnterInsertsALineBreakWithoutExpandingTheBar()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            editor.ViewModel.SetCell(a1, "firstlast");
            TextBox formula = Assert.IsType<TextBox>(editor.FindControl<Border>("EditorHost")!.Child);
            Border originalCell = Assert.Single(grid.GetVisualDescendants().OfType<Border>(), border => Equals(border.Tag, a1));
            double originalRowHeight = originalCell.Bounds.Height;
            double formulaHeight = formula.Bounds.Height;
            formula.Focus();
            formula.CaretIndex = 5;
            window.KeyPress(Key.Enter, RawInputModifiers.Alt, PhysicalKey.Enter, null);
            window.KeyTextInput("next ");
            await Frame(window);

            Assert.True(formula.IsFocused);
            Assert.Equal(a1, editor.ViewModel.ActiveCell);
            Assert.Equal("first\nnext last", formula.Text);
            Assert.Equal(formulaHeight, formula.Bounds.Height, precision: 2);
            ScrollViewer scroll = Assert.Single(formula.GetVisualDescendants().OfType<ScrollViewer>());
            Assert.True(scroll.Offset.Y > 0);
            Border cell = Assert.Single(grid.GetVisualDescendants().OfType<Border>(), border => Equals(border.Tag, a1));
            Assert.True(cell.Bounds.Height > originalRowHeight);
            Assert.True(editor.ViewModel.GetCell(a1)!.WrapText);

            window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
            Assert.Equal("firstlast", editor.ViewModel.GetCell(a1)!.Text);
            Assert.False(editor.ViewModel.GetCell(a1)!.WrapText);
            Assert.False(editor.CanUndo);
        });
    }

    [AvaloniaFact]
    public async Task ControlEnterFillsSelectedCellsAndRebasesFormulaReferences()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            CellAddress b1 = new(0, 1);
            editor.ViewModel.GetCell(b1)!.Bold = true;
            window.KeyPress(Key.Right, RawInputModifiers.Shift, PhysicalKey.ArrowRight, null);
            await PressF2(window);
            window.KeyTextInput("=C1+$D$2");
            window.KeyPress(Key.Enter, RawInputModifiers.Control, PhysicalKey.Enter, null);
            Assert.Equal(a1, editor.ViewModel.ActiveCell);
            Assert.Equal(new CellRange(0, 0, 1, 2), grid.SelectionRange);
            Assert.Equal("=C1+$D$2", editor.ViewModel.GetCell(a1)!.Text);
            Assert.Equal("=D1+$D$2", editor.ViewModel.GetCell(b1)!.Text);
            Assert.True(editor.ViewModel.GetCell(b1)!.Bold);

            editor.Undo();
            Assert.Empty(editor.ViewModel.GetCell(a1)!.Text);
            Assert.Empty(editor.ViewModel.GetCell(b1)!.Text);
            editor.Redo();
            Assert.Equal("=D1+$D$2", editor.ViewModel.GetCell(b1)!.Text);
        });
    }

    [AvaloniaFact]
    public async Task FormulaPointModePicksCellsAndF4CyclesReferenceTypes()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            CellAddress b1 = new(0, 1);
            CellAddress c2 = new(1, 2);
            await PressF2(window);
            window.KeyTextInput("=SUM(");
            RichTextEditor rich = Assert.Single(grid.GetVisualDescendants().OfType<RichTextEditor>());
            Point first = CellPosition(grid, window, b1);
            Point last = CellPosition(grid, window, c2);
            window.MouseDown(first, MouseButton.Left);
            window.MouseMove(last, RawInputModifiers.LeftMouseButton);
            window.MouseUp(last, MouseButton.Left);
            Assert.True(grid.IsEditing);
            Assert.Equal(a1, editor.ViewModel.ActiveCell);
            Assert.Equal("=SUM(B1:C2", editor.ViewModel.GetCell(a1)!.Text);

            foreach (string expected in new[] { "$B$1:$C$2", "B$1:C$2", "$B1:$C2", "B1:C2" })
            {
                window.KeyPress(Key.F4, RawInputModifiers.None, PhysicalKey.F4, null);
                Assert.Equal("=SUM(" + expected, editor.ViewModel.GetCell(a1)!.Text);
            }

            Assert.True(rich.IsKeyboardFocusWithin);
            Assert.True(rich.Selection!.IsEmpty);
            window.KeyTextInput(")+ ");
            Assert.Equal("=SUM(B1:C2)+ ", rich.Document!.ContentRange!.GetText());
            Assert.Equal("=SUM(B1:C2)+ ", editor.ViewModel.GetCell(a1)!.Text);
            window.KeyPress(Key.Right, RawInputModifiers.None, PhysicalKey.ArrowRight, null);
            Assert.Equal("=SUM(B1:C2)+ B1", editor.ViewModel.GetCell(a1)!.Text);
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Frame(window);
            Assert.False(grid.IsEditing);
        });
    }

    [AvaloniaFact]
    public async Task FormulaBarKeepsFocusWhenPickingAReference()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            CellAddress a1 = new(0, 0);
            CellAddress b2 = new(1, 1);
            TextBox formula = Assert.IsType<TextBox>(editor.FindControl<Border>("EditorHost")!.Child);
            formula.Focus();
            window.KeyTextInput("=");
            Click(window, CellPosition(grid, window, b2));
            Assert.True(formula.IsFocused);
            Assert.Equal(a1, editor.ViewModel.ActiveCell);
            Assert.Equal("=B2", formula.Text);

            window.KeyPress(Key.F4, RawInputModifiers.None, PhysicalKey.F4, null);
            window.KeyTextInput("+1");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            await Frame(window);
            Assert.Equal("=$B$2+1", editor.ViewModel.GetCell(a1)!.Text);
            Assert.Equal(new CellAddress(1, 0), editor.ViewModel.ActiveCell);
            editor.Undo();
            Assert.Empty(editor.ViewModel.GetCell(a1)!.Text);
        });
    }

    [AvaloniaFact]
    public async Task F4CyclesBothEndsOfATypedRange()
    {
        await WithEditor(async (editor, grid, window) =>
        {
            await PressF2(window);
            window.KeyTextInput("=SUM(B1:C3");
            window.KeyPress(Key.F4, RawInputModifiers.None, PhysicalKey.F4, null);
            Assert.Equal("=SUM($B$1:$C$3", editor.ViewModel.GetCell(new CellAddress(0, 0))!.Text);
        });
    }

    private static async Task WithEditor(Func<EditorControl, SpreadsheetGrid, Window, Task> run)
    {
        Uri theme = new("avares://Avalonia.Controls.RichTextEditor/Themes/Default.axaml");
        StyleInclude styles = new(theme) { Source = theme };
        Application.Current!.Styles.Add(styles);
        Window window = new() { Width = 800, Height = 550 };
        try
        {
            EditorControl editor = new();
            SpreadsheetGrid grid = editor.FindControl<SpreadsheetGrid>("Grid")!;
            window.Content = editor;
            window.Show();
            grid.FocusForSelection();
            await Frame(window);
            await run(editor, grid, window);
        }
        finally
        {
            window.Close();
            Application.Current.Styles.Remove(styles);
        }
    }

    private static async Task PressF2(Window window)
    {
        window.KeyPress(Key.F2, RawInputModifiers.None, PhysicalKey.F2, null);
        await Frame(window);
    }

    private static async Task Frame(Window window) =>
        await Dispatcher.UIThread.InvokeAsync(window.UpdateLayout, DispatcherPriority.SystemIdle);

    private static Point CellPosition(SpreadsheetGrid grid, Window window, CellAddress address, double left = 17)
    {
        Border cell = grid.GetVisualDescendants().OfType<Border>().Single(border => Equals(border.Tag, address));
        return cell.TranslatePoint(new Point(left, cell.Bounds.Height / 2), window)!.Value;
    }

    private static void Click(Window window, Point point)
    {
        window.MouseDown(point, MouseButton.Left);
        window.MouseUp(point, MouseButton.Left);
    }
}
