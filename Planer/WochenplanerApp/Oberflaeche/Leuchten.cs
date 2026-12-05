// =====================================================================
//  Leuchten.cs – Neon-Leuchten und abgeschrägte Ecken für Designs
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace Wochenplaner.Oberflaeche;

public static class Leuchten
{
    /// <summary>Weicher Schein in einer Farbe rundherum (null = kein Schein).</summary>
    public static Effect? Effekt(string? farbe, double radius, double deckkraft = 0.9)
    {
        if (string.IsNullOrWhiteSpace(farbe) || radius <= 0) return null;
        if (Farbumwandler.Pinsel(farbe) is not SolidColorBrush p) return null;
        var e = new DropShadowEffect
        {
            Color = p.Color, BlurRadius = radius, ShadowDepth = 0, Opacity = deckkraft,
            RenderingBias = RenderingBias.Performance
        };
        e.Freeze();
        return e;
    }

    /// <summary>
    /// Muster für die Tageszeile: "Streifen:#1A1A1A" (Warnstreifen), "Baken:#E30613" (rot-weiß wie
    /// Absperrbaken), "Schiene:#1F3A5F" (Sammelschiene mit Knoten wie im Netzplan), "Rauten:#0066B3"
    /// (weiß-blaue Rauten), "Flagge:#000000,#DD0000,#FFCE00" (Fahnenband in voller Zeilenhöhe).
    /// </summary>
    public static (Brush? Pinsel, double Breite) Muster(string? wert)
    {
        if (string.IsNullOrWhiteSpace(wert)) return (null, 0);
        var teile = wert.Split(':', 2);
        var farbe = Farbumwandler.Pinsel(teile.Length > 1 ? teile[1] : "#000000") ?? Brushes.Black;
        var gruppe = new DrawingGroup();
        Rect kachel;
        switch (teile[0].Trim().ToLowerInvariant())
        {
            case "streifen":
            case "baken":
                kachel = new Rect(0, 0, 24, 24);
                if (teile[0].Trim().Equals("baken", StringComparison.OrdinalIgnoreCase))
                    gruppe.Children.Add(new GeometryDrawing(Brushes.White, null, new RectangleGeometry(kachel)));
                else
                    gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(kachel)));
                // ein schräges Band von links unten nach rechts oben, nahtlos über die Kachelgrenze
                gruppe.Children.Add(new GeometryDrawing(farbe, null, Geometry.Parse("M0,24 L12,24 L24,12 L24,0 Z M0,12 L12,0 L0,0 Z")));
                break;
            case "schiene":
                kachel = new Rect(0, 0, 40, 24);
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(kachel)));
                gruppe.Children.Add(new GeometryDrawing(null, new Pen(farbe, 3), new LineGeometry(new Point(0, 12), new Point(40, 12))));
                gruppe.Children.Add(new GeometryDrawing(Brushes.White, new Pen(farbe, 2), new EllipseGeometry(new Point(20, 12), 4.5, 4.5)));
                break;
            case "rauten":
            {
                // Weiß-blaue Rauten wie in der bayerischen Flagge (leicht schräg), als Band in voller
                // Zeilenhöhe, nach links weich ausgeblendet. Keine Kachel, damit die Rauten nicht zerschnitten werden.
                var flaeche = new Rect(0, 0, 330, 36);
                double rh = 36 * 0.62, rb = rh * 0.72, schraeg = 0.30;
                Point P(double x, double y) => new(x + schraeg * (y - 18), y);
                gruppe.Children.Add(new GeometryDrawing(Brushes.White, null, new RectangleGeometry(flaeche)));
                var rauten = new StreamGeometry();
                using (var g = rauten.Open())
                    for (int r = -2; r <= 4; r += 2)
                        for (int c = -2; c * rb < flaeche.Width + 2 * rb; c++)
                        {
                            double cx = c * rb, cy = r * rh / 2;
                            g.BeginFigure(P(cx, cy - rh / 2), true, true);
                            g.PolyLineTo(new[] { P(cx + rb / 2, cy), P(cx, cy + rh / 2), P(cx - rb / 2, cy) }, false, false);
                        }
                rauten.Freeze();
                gruppe.Children.Add(new GeometryDrawing(farbe, null, rauten));
                var aus = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
                aus.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
                aus.GradientStops.Add(new GradientStop(Colors.Black, 0.45));
                gruppe.OpacityMask = aus;
                gruppe.ClipGeometry = new RectangleGeometry(flaeche);
                var bandR = new DrawingBrush(gruppe) { Stretch = Stretch.Fill, Viewbox = flaeche, ViewboxUnits = BrushMappingMode.Absolute };
                bandR.Freeze();
                return (bandR, 330);
            }
            case "flagge":
                // Fahnenband: drei waagrechte Streifen (Farben mit Komma), links schräg angeschnitten,
                // füllt die ganze Höhe der Tageszeile (keine Kachel)
                var farben = (teile.Length > 1 ? teile[1] : "#000000,#DD0000,#FFCE00").Split(',')
                    .Select(f => Farbumwandler.Pinsel(f.Trim()) ?? Brushes.Black).ToList();
                var feld = new Rect(0, 0, 300, 36);
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(feld)));
                double h = feld.Height / farben.Count;
                for (int i = 0; i < farben.Count; i++)
                {
                    double y1 = i * h, y2 = (i + 1) * h;
                    // Schräge: oben weiter rechts als unten, wie ein wehendes Band
                    double x1 = 36 - y1, x2 = 36 - y2;
                    gruppe.Children.Add(new GeometryDrawing(farben[i], null,
                        new PathGeometry(new[] { new PathFigure(new Point(x1, y1), new PathSegment[]
                        {
                            new LineSegment(new Point(300, y1), false), new LineSegment(new Point(300, y2), false),
                            new LineSegment(new Point(x2, y2), false)
                        }, true) })));
                }
                var band = new DrawingBrush(gruppe) { Stretch = Stretch.Fill };
                band.Freeze();
                return (band, 300);
            default:
                return (null, 0);
        }
        var pinsel = new DrawingBrush(gruppe)
        {
            TileMode = TileMode.Tile, Viewport = kachel, ViewportUnits = BrushMappingMode.Absolute,
            Viewbox = kachel, ViewboxUnits = BrushMappingMode.Absolute, Stretch = Stretch.Fill,
            AlignmentY = AlignmentY.Center
        };
        pinsel.Freeze();
        return (pinsel, teile[0].Trim().Equals("schiene", StringComparison.OrdinalIgnoreCase) ? 480 : 240);
    }

    /// <summary>Rechteck mit abgeschrägter Ecke oben links und unten rechts.</summary>
    public static Geometry Form(Rect r, double ecke)
    {
        ecke = Math.Max(0, Math.Min(ecke, Math.Min(r.Width, r.Height) / 2));
        if (ecke <= 0) return new RectangleGeometry(r);
        var f = new StreamGeometry();
        using (var g = f.Open())
        {
            g.BeginFigure(new Point(r.Left + ecke, r.Top), true, true);
            g.LineTo(new Point(r.Right, r.Top), true, true);
            g.LineTo(new Point(r.Right, r.Bottom - ecke), true, true);
            g.LineTo(new Point(r.Right - ecke, r.Bottom), true, true);
            g.LineTo(new Point(r.Left, r.Bottom), true, true);
            g.LineTo(new Point(r.Left, r.Top + ecke), true, true);
        }
        f.Freeze();
        return f;
    }
}

/// <summary>
/// Rahmen wie Border, aber mit abgeschrägten Ecken, sobald Ecke größer 0 ist
/// (sonst genau wie ein normaler Border mit Rundung).
/// </summary>
public class SchraegRahmen : Border
{
    public static readonly DependencyProperty EckeProperty = DependencyProperty.Register(
        nameof(Ecke), typeof(double), typeof(SchraegRahmen),
        new FrameworkPropertyMetadata(0.0, FrameworkPropertyMetadataOptions.AffectsRender));

    public double Ecke
    {
        get => (double)GetValue(EckeProperty);
        set => SetValue(EckeProperty, value);
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (Ecke <= 0) { base.OnRender(dc); return; }
        double dicke = BorderThickness.Left;
        var r = new Rect(dicke / 2, dicke / 2, Math.Max(0, ActualWidth - dicke), Math.Max(0, ActualHeight - dicke));
        Pen? stift = dicke > 0 && BorderBrush != null ? new Pen(BorderBrush, dicke) : null;
        dc.DrawGeometry(Background, stift, Leuchten.Form(r, Ecke));
    }
}
