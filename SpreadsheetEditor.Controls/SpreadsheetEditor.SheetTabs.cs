namespace SpreadsheetEditor.Controls;

using System;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using global::SpreadsheetEditor.Controls.ViewModels;
using S = global::SpreadsheetEditor.Controls.Localization.EditorString;
using static global::SpreadsheetEditor.Controls.Localization.EditorText;

public partial class SpreadsheetEditor
{
    private string? tabStripActiveName;
    private int tabStripGeneration;
    private bool revealActiveSheetTab;

    private void InitializeSheetTabScrolling()
    {
        this.ScrollSheetTabsLeftButton.Click += (_, _) => this.ScrollSheetTabs(forward: false);
        this.ScrollSheetTabsRightButton.Click += (_, _) => this.ScrollSheetTabs(forward: true);
        this.SheetTabScroller.ScrollChanged += (_, _) => this.UpdateSheetTabArrows();
        this.SheetTabScroller.SizeChanged += (_, _) =>
        {
            if (this.revealActiveSheetTab) this.ScheduleSheetTabLayout();
        };
        this.SheetTabScroller.AddHandler(PointerWheelChangedEvent, (_, e) =>
        {
            if (this.SheetTabScroller.Extent.Width <= this.SheetTabScroller.Viewport.Width) return;
            double delta = e.Delta.X != 0 ? e.Delta.X : e.Delta.Y;
            this.SetSheetTabOffset(this.SheetTabScroller.Offset.X - delta * 80);
            e.Handled = true;
        }, RoutingStrategies.Tunnel);
    }

    private void ResetSheetTabScroll()
    {
        this.tabStripActiveName = null;
        this.revealActiveSheetTab = false;
        this.SheetTabScroller.Offset = default;
    }

    private void UpdateSheetTabs()
    {
        SpreadsheetViewModel[] visibleSheets = this.sheets.Where(sheet => sheet.Visibility == "visible").ToArray();
        var visible = visibleSheets.ToHashSet();
        foreach (Button tab in this.SheetTabs.Children.OfType<Button>().ToArray())
        {
            if (!visible.Contains((SpreadsheetViewModel)tab.DataContext!)) this.SheetTabs.Children.Remove(tab);
        }

        SpreadsheetViewModel selected = this.pendingSheetActivationIndex is { } index
            ? visibleSheets.FirstOrDefault(sheet => this.stagedSheetIndexes.TryGetValue(sheet, out int stagedIndex) && stagedIndex == index) ?? this.vm
            : this.vm;
        bool canDelete = this.CanChangeWorkbookStructure && visibleSheets.Length > 1;
        bool dark = this.ActualThemeVariant == ThemeVariant.Dark;
        for (int i = 0; i < visibleSheets.Length; i++)
        {
            SpreadsheetViewModel sheet = visibleSheets[i];
            // The workbook only inserts or deletes tabs. A preview becoming the full sheet keeps
            // its button in place so normal pointer capture survives an asynchronous update.
            if (i >= this.SheetTabs.Children.Count || !ReferenceEquals(this.SheetTabs.Children[i].DataContext, sheet))
            {
                this.SheetTabs.Children.Insert(i, this.CreateSheetTab(sheet));
            }

            Button tab = (Button)this.SheetTabs.Children[i];
            tab.Tag = sheet.Name;
            if (tab.Content is TextBlock text) text.Text = sheet.Name;
            bool active = ReferenceEquals(sheet, selected);
            Color? tabColor = sheet.TabColor;
            Color background = active ? (dark ? Color.FromRgb(0x3C, 0x3C, 0x3C) : Colors.White) : tabColor ?? Colors.Transparent;
            Color accent = active ? tabColor ?? Color.FromRgb(0x1A, 0x73, 0xE8) : Colors.Transparent;
            tab.Background = UseTabColor(tab.Background, background);
            tab.BorderBrush = UseTabColor(tab.BorderBrush, accent);
            // Give workbook-colored tabs readable text in either UI theme.
            bool lightText = !active && tabColor is { } color
                ? 0.2126 * color.R + 0.7152 * color.G + 0.0722 * color.B < 145
                : dark;
            tab.Foreground = lightText ? Brushes.White : Brushes.Black;

            bool staged = this.stagedSheetIndexes.TryGetValue(sheet, out int sheetIndex);
            string? tip = staged && this.failedSheetLoadIndexes.Contains(sheetIndex) ? Get(S.WorksheetLoadFailedTip)
                : staged && this.activeSheetLoadIndexes.Contains(sheetIndex) ? Get(S.WorksheetLoadingTip)
                : this.loadingSheets.Contains(sheet) ? Get(S.WorksheetLoadTip) : null;
            ToolTip.SetTip(tab, tip);
            MenuFlyout menu = (MenuFlyout)tab.ContextFlyout!;
            ((MenuItem)menu.Items[0]!).IsEnabled = this.CanChangeWorkbookStructure;
            ((MenuItem)menu.Items[1]!).IsEnabled = canDelete;
        }

        this.ScheduleSheetTabLayout(selected.Name);
    }

    private static IBrush UseTabColor(IBrush? brush, Color color) =>
        brush is ISolidColorBrush solid && solid.Color == color ? brush : new SolidColorBrush(color);

    private void RebindSheetTab(SpreadsheetViewModel target, SpreadsheetViewModel replacement)
    {
        Button? tab = this.SheetTabs.Children.OfType<Button>().FirstOrDefault(button => ReferenceEquals(button.DataContext, target));
        if (tab is not null) tab.DataContext = replacement;
    }

    private Button CreateSheetTab(SpreadsheetViewModel sheet)
    {
        Button tab = new()
        {
            DataContext = sheet,
            Content = new TextBlock { Text = sheet.Name, VerticalAlignment = VerticalAlignment.Center, FontWeight = FontWeight.Normal },
        };
        if (this.TryFindResource("SheetTabButtonTheme", this.ActualThemeVariant, out object? resource) && resource is ControlTheme theme)
        {
            tab.Theme = theme;
        }

        tab.Click += async (_, _) => await this.SwitchToSheetAsync((SpreadsheetViewModel)tab.DataContext!);
        tab.AddHandler(PointerPressedEvent, (_, e) =>
        {
            if (e.ClickCount >= 2 && e.GetCurrentPoint(tab).Properties.IsLeftButtonPressed) this.BeginRenameTab(tab);
        }, RoutingStrategies.Tunnel);

        MenuFlyout menu = new();
        MenuItem rename = new() { Header = Get(S.Rename) };
        rename.Click += (_, _) => this.BeginRenameTab(tab);
        MenuItem delete = new() { Header = Get(S.Delete) };
        delete.Click += (_, _) => this.DeleteSheet((SpreadsheetViewModel)tab.DataContext!);
        menu.Items.Add(rename);
        menu.Items.Add(delete);
        tab.ContextFlyout = menu;
        return tab;
    }

    private void BeginRenameTab(Button tab)
    {
        if (!this.CanChangeWorkbookStructure || tab.Content is not TextBlock label) return;

        TextBox box = new()
        {
            Text = label.Text,
            MinWidth = 70,
            MinHeight = 0,
            Padding = new Thickness(2, 0),
        };
        tab.Content = box;
        void Finish(bool commit)
        {
            if (!ReferenceEquals(tab.Content, box)) return;
            SpreadsheetViewModel sheet = (SpreadsheetViewModel)tab.DataContext!;
            label.Text = sheet.Name;
            tab.Content = label;
            if (commit && this.sheets.Contains(sheet)) this.RenameSheet(sheet, box.Text ?? sheet.Name);
        }

        box.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter) { Finish(commit: true); e.Handled = true; }
            else if (e.Key == Key.Escape) { Finish(commit: false); e.Handled = true; }
        };
        box.LostFocus += (_, _) => Finish(commit: true);
        Dispatcher.UIThread.Post(() => { box.Focus(); box.SelectAll(); });
    }

    private void UpdateSheetTabArrows()
    {
        double maximum = Math.Max(0, this.SheetTabScroller.Extent.Width - this.SheetTabScroller.Viewport.Width);
        this.ScrollSheetTabsLeftButton.IsEnabled = this.SheetTabScroller.Offset.X > 0.5;
        this.ScrollSheetTabsRightButton.IsEnabled = this.SheetTabScroller.Offset.X < maximum - 0.5;
    }

    private void SetSheetTabOffset(double offset)
    {
        double maximum = Math.Max(0, this.SheetTabScroller.Extent.Width - this.SheetTabScroller.Viewport.Width);
        this.SheetTabScroller.Offset = new Vector(Math.Clamp(offset, 0, maximum), 0);
        this.UpdateSheetTabArrows();
    }

    private void ScrollSheetTabs(bool forward)
    {
        double offset = this.SheetTabScroller.Offset.X;
        double[] starts = this.SheetTabs.Children.Select(tab => tab.Bounds.Left).ToArray();
        double target = forward
            ? starts.FirstOrDefault(x => x > offset + 0.5, this.SheetTabScroller.Extent.Width)
            : starts.LastOrDefault(x => x < offset - 0.5, 0);
        this.SetSheetTabOffset(target);
    }

    private void ScheduleSheetTabLayout(string? selectedName = null)
    {
        string activeName = selectedName ?? this.tabStripActiveName ?? this.vm.Name;
        this.revealActiveSheetTab |= this.tabStripActiveName != activeName;
        this.tabStripActiveName = activeName;
        int generation = ++this.tabStripGeneration;
        Dispatcher.UIThread.Post(() =>
        {
            if (generation != this.tabStripGeneration) return;
            if (this.revealActiveSheetTab && this.SheetTabScroller.Viewport.Width > 0 &&
                this.SheetTabs.Children.OfType<Button>().FirstOrDefault(tab => Equals(tab.Tag, activeName)) is { Bounds.Width: > 0 } active)
            {
                this.revealActiveSheetTab = false;
                double offset = this.SheetTabScroller.Offset.X;
                if (active.Bounds.Left < offset) this.SetSheetTabOffset(active.Bounds.Left);
                else if (active.Bounds.Right > offset + this.SheetTabScroller.Viewport.Width)
                    this.SetSheetTabOffset(active.Bounds.Width > this.SheetTabScroller.Viewport.Width
                        ? active.Bounds.Left : active.Bounds.Right - this.SheetTabScroller.Viewport.Width);
            }
            this.UpdateSheetTabArrows();
        }, DispatcherPriority.Loaded);
    }
}
