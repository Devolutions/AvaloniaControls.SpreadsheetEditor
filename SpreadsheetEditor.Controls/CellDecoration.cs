namespace SpreadsheetEditor.Controls;

using System;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using global::SpreadsheetEditor.Controls.Models;

// A single lightweight drawing for patterns and border styles, rather than one control per line.
internal sealed class CellDecoration(CellAppearance appearance, double zoom, bool fill) : Control
{
    private static readonly ConditionalWeakTable<CellFill, WriteableBitmap> PatternBitmaps = new();

    public override void Render(DrawingContext context)
    {
        base.Render(context);
        Rect rect = new(this.Bounds.Size);
        if (fill)
        {
            if (appearance.Fill is not { } style) return;
            if (style.Stops.Count > 0)
            {
                double angle = style.Degree * Math.PI / 180;
                LinearGradientBrush gradient = new()
                {
                    StartPoint = new RelativePoint(0.5 - Math.Cos(angle) / 2, 0.5 - Math.Sin(angle) / 2, RelativeUnit.Relative),
                    EndPoint = new RelativePoint(0.5 + Math.Cos(angle) / 2, 0.5 + Math.Sin(angle) / 2, RelativeUnit.Relative),
                };
                foreach (CellGradientStop stop in style.Stops) gradient.GradientStops.Add(new GradientStop(stop.Color, stop.Position));
                context.DrawRectangle(gradient, null, rect);
                return;
            }
            if (style.Pattern == "solid")
            {
                context.DrawRectangle(new SolidColorBrush(style.Foreground ?? style.Background ?? Colors.White), null, rect);
                return;
            }
            if (style.Pattern is null or "none") return;
            ImageBrush tile = new(PatternBitmaps.GetValue(style, CreatePattern))
            {
                TileMode = TileMode.Tile,
                DestinationRect = new RelativeRect(0, 0, zoom * 8, zoom * 8, RelativeUnit.Absolute),
            };
            using (context.PushRenderOptions(new RenderOptions { BitmapInterpolationMode = BitmapInterpolationMode.None }))
                context.DrawRectangle(tile, null, rect);
            return;
        }
        void Edge(CellEdge? edge, Point start, Point end, Vector inward)
        {
            if (edge is null) return;
            double width = (edge.Style is "thick" ? 3 : edge.Style.StartsWith("medium", StringComparison.OrdinalIgnoreCase) ? 2 : edge.Style == "hair" ? 0.5 : 1) * zoom;
            IDashStyle? dash = edge.Style switch
            {
                "dashed" or "mediumDashed" => DashStyle.Dash,
                "dotted" => DashStyle.Dot,
                "dashDot" or "mediumDashDot" => DashStyle.DashDot,
                "dashDotDot" or "mediumDashDotDot" => DashStyle.DashDotDot,
                "slantedDashDot" => DashStyle.DashDot,
                _ => null,
            };
            Pen pen = new(new SolidColorBrush(edge.Color), width, dash);
            Vector offset = inward * (width / 2);
            context.DrawLine(pen, start + offset, end + offset);
            if (edge.Style == "double") context.DrawLine(pen, start + inward * (3 * zoom), end + inward * (3 * zoom));
        }
        Edge(appearance.Left, rect.TopLeft, rect.BottomLeft, new Vector(1, 0));
        Edge(appearance.Right, rect.TopRight, rect.BottomRight, new Vector(-1, 0));
        Edge(appearance.Top, rect.TopLeft, rect.TopRight, new Vector(0, 1));
        Edge(appearance.Bottom, rect.BottomLeft, rect.BottomRight, new Vector(0, -1));
        Edge(appearance.DiagonalUp, rect.BottomLeft, rect.TopRight, default);
        Edge(appearance.DiagonalDown, rect.TopLeft, rect.BottomRight, default);
    }

    private static WriteableBitmap CreatePattern(CellFill fill)
    {
        const int size = 8;
        WriteableBitmap bitmap = new(new PixelSize(size, size), new Vector(96, 96), PixelFormat.Bgra8888, AlphaFormat.Opaque);
        using ILockedFramebuffer pixels = bitmap.Lock();
        int fore = ToPixel(fill.Foreground ?? Colors.Black);
        int back = ToPixel(fill.Background ?? Colors.White);
        int[] row = new int[size];
        for (int y = 0; y < size; y++)
        {
            for (int x = 0; x < size; x++)
                row[x] = PatternPixel(fill.Pattern, x, y) ? fore : back;
            Marshal.Copy(row, 0, pixels.Address + y * pixels.RowBytes, size);
        }
        return bitmap;
    }

    private static int ToPixel(Color color) => unchecked((int)(0xFF000000u | (uint)color.R << 16 | (uint)color.G << 8 | color.B));

    internal static bool PatternPixel(string? pattern, int x, int y) => pattern switch
    {
        "gray0625" => x % 4 == 0 && y % 4 == 0,
        "gray125" => y % 2 == 0 && (x + y) % 4 == 0,
        "lightGray" => x % 2 == 0 && y % 2 == 0,
        "mediumGray" => (x + y) % 2 == 0,
        "darkGray" => x % 2 != 0 || y % 2 != 0,
        "darkHorizontal" => y % 4 < 2,
        "darkVertical" => x % 4 < 2,
        "lightHorizontal" => y % 4 == 0,
        "lightVertical" => x % 4 == 0,
        "darkDown" => (x - y + 8) % 4 < 2,
        "darkUp" => (x + y) % 4 < 2,
        "lightDown" => (x - y + 8) % 4 == 0,
        "lightUp" => (x + y) % 4 == 0,
        "darkGrid" => (x / 2 + y / 2) % 2 == 0,
        "lightGrid" => x % 4 == 0 || y % 4 == 0,
        "darkTrellis" => x % 4 < 2 || y % 4 < 2,
        "lightTrellis" => (x - y + 8) % 4 == 0 || (x + y) % 4 == 0,
        _ => false,
    };

    protected override Type StyleKeyOverride => typeof(Control);
}
