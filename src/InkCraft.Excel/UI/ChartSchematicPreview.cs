using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace InkCraft.Excel.UI;

/// <summary>
/// Renders crisp 160x92 Fluent Light vector schematic previews for all 17 InkCraft charts
/// inside the Chart Wizard detail workbench (zero external assets or bitmaps needed).
/// </summary>
public static class ChartSchematicPreview
{
    private static readonly SolidColorBrush Primary = Freeze(0x2B, 0x88, 0xD8);
    private static readonly SolidColorBrush PrimaryLight = Freeze(0x6C, 0xB8, 0xF6);
    private static readonly SolidColorBrush Secondary = Freeze(0xE5, 0x87, 0x4F);
    private static readonly SolidColorBrush Tertiary = Freeze(0x3A, 0xA8, 0x86);
    private static readonly SolidColorBrush Quaternary = Freeze(0x8B, 0x72, 0xBE);
    private static readonly SolidColorBrush Alert = Freeze(0xD9, 0x53, 0x5F);
    private static readonly SolidColorBrush Neutral = Freeze(0x94, 0xA3, 0xB8);
    private static readonly SolidColorBrush Band1 = Freeze(0xD9, 0xE1, 0xEA);
    private static readonly SolidColorBrush Band2 = Freeze(0xE8, 0xEE, 0xF5);
    private static readonly SolidColorBrush Band3 = Freeze(0xF4, 0xF7, 0xFA);
    private static readonly SolidColorBrush GridLine = Freeze(0xE6, 0xEB, 0xF1);
    private static readonly SolidColorBrush AxisLine = Freeze(0xCF, 0xD8, 0xE3);
    private static readonly SolidColorBrush DarkInk = Freeze(0x2C, 0x35, 0x40);

    private static SolidColorBrush Freeze(byte r, byte g, byte b)
    {
        var br = new SolidColorBrush(Color.FromRgb(r, g, b));
        br.Freeze();
        return br;
    }

    public static Canvas Build(string? chartKey)
    {
        var canvas = new Canvas { Width = 160, Height = 92, ClipToBounds = true };
        var key = (chartKey ?? string.Empty).ToLowerInvariant();

        // Subtle horizontal gridlines for cartesian charts
        if (key != "gauge" && key != "rose" && key != "waffle" && key != "panel")
        {
            foreach (var y in new double[] { 20, 42, 64 })
            {
                Line(canvas, 14, y, 148, y, GridLine, 0.8, dashed: true);
            }
            Line(canvas, 14, 78, 148, 78, AxisLine, 1.1);
        }

        switch (key)
        {
            case "pareto":
                Rect(canvas, 20, 26, 20, 52, Primary);
                Rect(canvas, 46, 42, 20, 36, Primary);
                Rect(canvas, 72, 56, 20, 22, Primary);
                Rect(canvas, 98, 65, 20, 13, Primary);
                Rect(canvas, 124, 71, 18, 7, PrimaryLight);
                Line(canvas, 14, 24, 148, 24, Alert, 1.0, dashed: true);
                Polyline(canvas, Secondary, 2.0, (30, 52), (56, 36), (82, 26), (108, 20), (133, 17));
                Dot(canvas, 30, 52, 3, Secondary); Dot(canvas, 56, 36, 3, Secondary);
                Dot(canvas, 82, 26, 3, Secondary); Dot(canvas, 108, 20, 3, Secondary);
                break;

            case "histogram":
                Rect(canvas, 20, 62, 18, 16, PrimaryLight);
                Rect(canvas, 39, 44, 18, 34, Primary);
                Rect(canvas, 58, 22, 18, 56, Primary);
                Rect(canvas, 77, 18, 18, 60, Primary);
                Rect(canvas, 96, 38, 18, 40, Primary);
                Rect(canvas, 115, 58, 18, 20, PrimaryLight);
                break;

            case "boxplot":
                DrawBox(canvas, 38, 18, 30, 54, 68, 42);
                DrawBox(canvas, 80, 24, 34, 58, 72, 46);
                DrawBox(canvas, 122, 16, 26, 48, 64, 36);
                Dot(canvas, 122, 11, 3, Alert);
                break;

            case "spc":
                Line(canvas, 14, 22, 148, 22, Alert, 1.1, dashed: true);
                Line(canvas, 14, 48, 148, 48, Neutral, 1.0);
                Line(canvas, 14, 72, 148, 72, Alert, 1.1, dashed: true);
                Polyline(canvas, Primary, 1.8, (20, 52), (38, 44), (56, 56), (74, 36), (92, 14), (110, 48), (128, 42), (144, 50));
                Dot(canvas, 92, 14, 3.8, Alert);
                break;

            case "gantt":
                Rect(canvas, 22, 18, 46, 10, Primary, 3);
                Rect(canvas, 50, 33, 52, 10, Primary, 3);
                Rect(canvas, 78, 48, 44, 10, PrimaryLight, 3);
                Rect(canvas, 104, 63, 38, 10, Secondary, 3);
                break;

            case "dumbbell":
                DrawDumbbell(canvas, 24, 34, 116);
                DrawDumbbell(canvas, 44, 48, 134);
                DrawDumbbell(canvas, 64, 28, 96);
                break;

            case "tornado":
                Line(canvas, 81, 14, 81, 78, AxisLine, 1.1);
                Rect(canvas, 26, 18, 54, 11, Primary, 2); Rect(canvas, 82, 18, 48, 11, Secondary, 2);
                Rect(canvas, 40, 34, 40, 11, Primary, 2); Rect(canvas, 82, 34, 36, 11, Secondary, 2);
                Rect(canvas, 52, 50, 28, 11, Primary, 2); Rect(canvas, 82, 50, 26, 11, Secondary, 2);
                Rect(canvas, 62, 65, 18, 11, Primary, 2); Rect(canvas, 82, 65, 16, 11, Secondary, 2);
                break;

            case "quadrant":
                Line(canvas, 81, 14, 81, 78, Neutral, 1.0, dashed: true);
                Line(canvas, 14, 46, 148, 46, Neutral, 1.0, dashed: true);
                Dot(canvas, 116, 24, 4.2, Primary); Dot(canvas, 132, 34, 4.2, Primary);
                Dot(canvas, 98, 28, 3.8, Tertiary); Dot(canvas, 46, 30, 3.8, Secondary);
                Dot(canvas, 34, 62, 3.8, Neutral); Dot(canvas, 62, 58, 3.8, Neutral);
                Dot(canvas, 112, 64, 3.8, Quaternary);
                break;

            case "lollipop":
                DrawLollipop(canvas, 30, 26, Primary);
                DrawLollipop(canvas, 56, 38, Primary);
                DrawLollipop(canvas, 82, 20, Secondary);
                DrawLollipop(canvas, 108, 48, Primary);
                DrawLollipop(canvas, 134, 32, Tertiary);
                break;

            case "slope":
                Line(canvas, 38, 16, 38, 76, AxisLine, 1.0);
                Line(canvas, 124, 16, 124, 76, AxisLine, 1.0);
                Line(canvas, 38, 50, 124, 22, Primary, 2.2); Dot(canvas, 38, 50, 3.5, Primary); Dot(canvas, 124, 22, 3.5, Primary);
                Line(canvas, 38, 26, 124, 54, Secondary, 2.2); Dot(canvas, 38, 26, 3.5, Secondary); Dot(canvas, 124, 54, 3.5, Secondary);
                Line(canvas, 38, 66, 124, 66, Neutral, 1.6); Dot(canvas, 38, 66, 3.0, Neutral); Dot(canvas, 124, 66, 3.0, Neutral);
                break;

            case "step":
                Polyline(canvas, Primary, 2.3, (20, 64), (48, 64), (48, 48), (82, 48), (82, 28), (114, 28), (114, 38), (144, 38));
                break;

            case "bullet":
                DrawBullet(canvas, 22, 102, 114);
                DrawBullet(canvas, 50, 82, 92);
                break;

            case "gauge":
                DrawArc(canvas, 80, 74, 48, 180, 108, Freeze(0xE4, 0x7A, 0x82), 14);
                DrawArc(canvas, 80, 74, 48, 108, 48, Freeze(0xF0, 0xB9, 0x6B), 14);
                DrawArc(canvas, 80, 74, 48, 48, 0, Freeze(0x58, 0xB9, 0x9B), 14);
                Line(canvas, 80, 74, 114, 38, DarkInk, 2.6);
                Dot(canvas, 80, 74, 4.5, DarkInk);
                break;

            case "mekko":
                Rect(canvas, 18, 22, 46, 26, Primary); Rect(canvas, 18, 48, 46, 30, PrimaryLight);
                Rect(canvas, 66, 22, 32, 34, Secondary); Rect(canvas, 66, 56, 32, 22, Freeze(0xF3, 0xB5, 0x8B));
                Rect(canvas, 100, 22, 42, 18, Tertiary); Rect(canvas, 100, 40, 42, 38, Freeze(0x88, 0xCE, 0xB8));
                break;

            case "waffle":
                for (var r = 0; r < 5; r++)
                {
                    for (var c = 0; c < 10; c++)
                    {
                        var idx = (4 - r) * 10 + c + 1;
                        Rect(canvas, 22 + c * 11.5, 16 + r * 12, 9.5, 10, idx <= 36 ? Primary : Band2, 2);
                    }
                }
                break;

            case "rose":
                DrawSector(canvas, 80, 46, 34, -90, -18, Primary);
                DrawSector(canvas, 80, 46, 27, -18, 54, Secondary);
                DrawSector(canvas, 80, 46, 30, 54, 126, Tertiary);
                DrawSector(canvas, 80, 46, 22, 126, 198, Quaternary);
                DrawSector(canvas, 80, 46, 25, 198, 270, PrimaryLight);
                break;

            case "panel":
                DrawMiniPanel(canvas, 10, 10, 66, 33, Primary, (16, 36), (34, 28), (52, 24), (68, 17));
                DrawMiniPanel(canvas, 84, 10, 66, 33, Secondary, (90, 26), (108, 20), (126, 30), (142, 18));
                DrawMiniPanel(canvas, 10, 50, 66, 33, Tertiary, (16, 75), (34, 70), (52, 65), (68, 59));
                DrawMiniPanel(canvas, 84, 50, 66, 33, Quaternary, (90, 76), (108, 72), (126, 66), (142, 60));
                break;

            default:
                Rect(canvas, 24, 48, 20, 30, PrimaryLight, 2);
                Rect(canvas, 54, 32, 20, 46, Primary, 2);
                Rect(canvas, 84, 22, 20, 56, Primary, 2);
                Rect(canvas, 114, 38, 20, 40, Secondary, 2);
                break;
        }

        return canvas;
    }

    private static void DrawBox(Canvas c, double x, double top, double q3, double q1, double bot, double med)
    {
        Line(c, x, top, x, bot, Neutral, 1.3);
        Line(c, x - 7, top, x + 7, top, Neutral, 1.3);
        Line(c, x - 7, bot, x + 7, bot, Neutral, 1.3);
        Rect(c, x - 10, q3, 20, q1 - q3, Primary, 2);
        Line(c, x - 10, med, x + 10, med, Brushes.White, 1.8);
    }

    private static void DrawDumbbell(Canvas c, double y, double x1, double x2)
    {
        Line(c, x1, y, x2, y, Neutral, 2.0);
        var pre = new Ellipse { Width = 9, Height = 9, Fill = Brushes.White, Stroke = Primary, StrokeThickness = 2 };
        Canvas.SetLeft(pre, x1 - 4.5); Canvas.SetTop(pre, y - 4.5);
        c.Children.Add(pre);
        Dot(c, x2, y, 4.5, Secondary);
    }

    private static void DrawLollipop(Canvas c, double x, double y, Brush color)
    {
        Line(c, x, 78, x, y, color, 2.0);
        Dot(c, x, y, 4.5, color);
    }

    private static void DrawBullet(Canvas c, double y, double actualEnd, double targetX)
    {
        Rect(c, 16, y, 46, 18, Band1);
        Rect(c, 62, y, 36, 18, Band2);
        Rect(c, 98, y, 46, 18, Band3);
        Rect(c, 16, y + 5, actualEnd - 16, 8, Primary);
        Line(c, targetX, y + 2, targetX, y + 16, Alert, 2.5);
    }

    private static void DrawMiniPanel(Canvas c, double x, double y, double w, double h, Brush color, params (double x, double y)[] pts)
    {
        var border = new Rectangle { Width = w, Height = h, RadiusX = 4, RadiusY = 4, Fill = Brushes.White, Stroke = AxisLine, StrokeThickness = 1 };
        Canvas.SetLeft(border, x); Canvas.SetTop(border, y);
        c.Children.Add(border);
        Polyline(c, color, 1.8, pts);
    }

    private static void DrawArc(Canvas c, double cx, double cy, double r, double startDeg, double endDeg, Brush stroke, double thickness)
    {
        var rad1 = startDeg * Math.PI / 180.0;
        var rad2 = endDeg * Math.PI / 180.0;
        var p1 = new Point(cx + r * Math.Cos(rad1), cy - r * Math.Sin(rad1));
        var p2 = new Point(cx + r * Math.Cos(rad2), cy - r * Math.Sin(rad2));
        var fig = new PathFigure { StartPoint = p1, IsClosed = false };
        fig.Segments.Add(new ArcSegment(p2, new Size(r, r), 0, false, SweepDirection.Clockwise, true));
        var geo = new PathGeometry(); geo.Figures.Add(fig);
        c.Children.Add(new Path { Data = geo, Stroke = stroke, StrokeThickness = thickness });
    }

    private static void DrawSector(Canvas c, double cx, double cy, double r, double startDeg, double endDeg, Brush fill)
    {
        var rad1 = startDeg * Math.PI / 180.0;
        var rad2 = endDeg * Math.PI / 180.0;
        var p1 = new Point(cx + r * Math.Cos(rad1), cy + r * Math.Sin(rad1));
        var p2 = new Point(cx + r * Math.Cos(rad2), cy + r * Math.Sin(rad2));
        var fig = new PathFigure { StartPoint = new Point(cx, cy), IsClosed = true };
        fig.Segments.Add(new LineSegment(p1, true));
        fig.Segments.Add(new ArcSegment(p2, new Size(r, r), 0, false, SweepDirection.Clockwise, true));
        var geo = new PathGeometry(); geo.Figures.Add(fig);
        c.Children.Add(new Path { Data = geo, Fill = fill, Stroke = Brushes.White, StrokeThickness = 1 });
    }

    private static void Rect(Canvas c, double x, double y, double w, double h, Brush fill, double radius = 1.5)
    {
        var rect = new Rectangle { Width = Math.Max(1, w), Height = Math.Max(1, h), Fill = fill, RadiusX = radius, RadiusY = radius };
        Canvas.SetLeft(rect, x); Canvas.SetTop(rect, y);
        c.Children.Add(rect);
    }

    private static void Line(Canvas c, double x1, double y1, double x2, double y2, Brush stroke, double thickness, bool dashed = false)
    {
        var l = new Line { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Stroke = stroke, StrokeThickness = thickness };
        if (dashed) l.StrokeDashArray = new DoubleCollection { 3, 2 };
        c.Children.Add(l);
    }

    private static void Polyline(Canvas c, Brush stroke, double thickness, params (double x, double y)[] pts)
    {
        var pl = new Polyline { Stroke = stroke, StrokeThickness = thickness, StrokeLineJoin = PenLineJoin.Round };
        foreach (var (x, y) in pts) pl.Points.Add(new Point(x, y));
        c.Children.Add(pl);
    }

    private static void Dot(Canvas c, double cx, double cy, double r, Brush fill)
    {
        var e = new Ellipse { Width = r * 2, Height = r * 2, Fill = fill };
        Canvas.SetLeft(e, cx - r); Canvas.SetTop(e, cy - r);
        c.Children.Add(e);
    }
}
