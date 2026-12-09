namespace SpreadsheetEditor.Controls;

using System;

using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents.Primitives;
using Avalonia.Controls.Documents.TextModel;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;

// Avalonia's built-in caret draws only for an empty selection. Draw its selection counterpart
// at the moving end using the editor's own text layout, including bidirectional and styled text.
internal sealed class CellSelectionCaret : Control
{
    private readonly RichTextEditor editor;
    private readonly DispatcherTimer blinkTimer;
    private Rect caret;
    private bool blinkOn;

    public CellSelectionCaret(RichTextEditor editor)
    {
        this.editor = editor;
        this.IsHitTestVisible = false;
        this.ClipToBounds = true;
        this.blinkTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
        this.blinkTimer.Tick += (_, _) =>
        {
            if (this.IsEffectivelyVisible && this.editor.IsKeyboardFocusWithin)
            {
                this.blinkOn = !this.blinkOn;
            }
            else
            {
                this.blinkTimer.Stop();
                this.blinkOn = false;
            }
            this.InvalidateVisual();
        };
    }

    protected override void OnAttachedToVisualTree(VisualTreeAttachmentEventArgs e)
    {
        base.OnAttachedToVisualTree(e);
        this.editor.SelectionChanged += this.RestartBlink;
        this.editor.PropertyChanged += this.EditorPropertyChanged;
        this.LayoutUpdated += this.UpdatePosition;
        this.RestartBlink(this, EventArgs.Empty);
    }

    protected override void OnDetachedFromVisualTree(VisualTreeAttachmentEventArgs e)
    {
        this.blinkTimer.Stop();
        this.caret = default;
        this.editor.SelectionChanged -= this.RestartBlink;
        this.editor.PropertyChanged -= this.EditorPropertyChanged;
        this.LayoutUpdated -= this.UpdatePosition;
        base.OnDetachedFromVisualTree(e);
    }

    public override void Render(DrawingContext context)
    {
        if (this.blinkOn && this.caret.Height > 0 && this.editor.CaretBrush is { } brush)
        {
            context.FillRectangle(brush, this.caret);
        }
    }

    private void EditorPropertyChanged(object? sender, AvaloniaPropertyChangedEventArgs e)
    {
        if (e.Property == InputElement.IsKeyboardFocusWithinProperty || e.Property == RichTextEditor.IsReadOnlyProperty)
        {
            this.RestartBlink(sender, EventArgs.Empty);
        }
        else if (e.Property == RichTextEditor.CaretBrushProperty)
        {
            this.InvalidateVisual();
        }
    }

    private void RestartBlink(object? sender, EventArgs e)
    {
        this.blinkTimer.Stop();
        this.blinkOn = this.IsEffectivelyVisible && this.editor.IsKeyboardFocusWithin && !this.editor.IsReadOnly &&
            ((IInteractiveTextHost)this.editor).Selection is { IsEmpty: false };
        if (this.blinkOn) this.blinkTimer.Start();
        this.UpdatePosition(sender, e);
        this.InvalidateVisual();
    }

    private void UpdatePosition(object? sender, EventArgs e)
    {
        Rect next = default;
        if (this.blinkTimer.IsEnabled && (IInteractiveTextHost)this.editor is
            { TextView: { } view, Selection: { IsEmpty: false } selection } && view is Visual visual)
        {
            TextPointer end = selection.CaretPosition;
            Rect rect = view.GetRectangleFromTextPosition(end, end.LogicalDirection);
            if (rect.Height > 0 && visual.TranslatePoint(rect.Position, this) is { } position)
            {
                next = new Rect(position.X, position.Y, 1, rect.Height);
            }
        }

        if (next == this.caret) return;
        this.caret = next;
        this.InvalidateVisual();
    }
}
