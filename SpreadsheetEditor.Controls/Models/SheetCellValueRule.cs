namespace SpreadsheetEditor.Controls.Models;

using System;
using System.Collections.Generic;
using Avalonia.Media;

// A numeric cell-is conditional font rule. Kept as a rule rather than painting imported cells so
// the text changes immediately when the user edits a value or a dependent formula recalculates.
public enum CellValueComparison
{
    GreaterThan,
    GreaterThanOrEqual,
    LessThan,
    LessThanOrEqual,
    Equal,
    NotEqual,
}

public sealed class SheetCellValueRule
{
    public required CellRange Range { get; init; }

    public required CellValueComparison Comparison { get; init; }

    public required double Threshold { get; init; }

    public Color? Foreground { get; init; }

    public bool? Bold { get; init; }

    public int Priority { get; init; }
    public bool StopIfTrue { get; init; }
    public string? Expression { get; init; }
    public string? TextThreshold { get; init; }
    public Color? Background { get; init; }
    public string? IconSet { get; init; }
    public double[] IconThresholds { get; init; } = System.Array.Empty<double>();
    public bool ShowValue { get; init; } = true;
    public bool ReverseIcons { get; init; }
    public IReadOnlyList<CellGradientStop>? ColorScale { get; init; }

    public Color? BackgroundFor(double? number)
    {
        if (number is not { } value || this.ColorScale is not { Count: > 0 } stops)
        {
            return this.Background;
        }
        if (value <= stops[0].Position) return stops[0].Color;
        for (int i = 1; i < stops.Count; i++)
        {
            if (value > stops[i].Position) continue;
            CellGradientStop start = stops[i - 1], end = stops[i];
            double fraction = end.Position > start.Position ? (value - start.Position) / (end.Position - start.Position) : 1;
            byte Mix(byte from, byte to) => (byte)Math.Round(from + (to - from) * fraction);
            return Color.FromRgb(Mix(start.Color.R, end.Color.R), Mix(start.Color.G, end.Color.G), Mix(start.Color.B, end.Color.B));
        }
        return stops[^1].Color;
    }

    public bool Matches(double value) => this.Comparison switch
    {
        CellValueComparison.GreaterThan => value > this.Threshold,
        CellValueComparison.GreaterThanOrEqual => value >= this.Threshold,
        CellValueComparison.LessThan => value < this.Threshold,
        CellValueComparison.LessThanOrEqual => value <= this.Threshold,
        CellValueComparison.Equal => value == this.Threshold,
        CellValueComparison.NotEqual => value != this.Threshold,
        _ => false,
    };
}
