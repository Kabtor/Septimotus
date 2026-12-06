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

    /// <summary>Ausblenden nach links (nur Rauten): rechts deckend, links ganz durchsichtig. Sonst null.</summary>
    public static Brush? MusterMaske(string? wert)
    {
        if (wert?.Split(':', 2)[0].Trim().ToLowerInvariant() != "rauten") return null;
        var aus = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
        aus.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
        aus.GradientStops.Add(new GradientStop(Colors.Black, 1));
        aus.Freeze();
        return aus;
    }

    /// <summary>
    /// Muster für die Tageszeile: "Streifen:#1A1A1A" (Warnstreifen), "Baken:#E30613" (rot-weiß wie
    /// Absperrbaken), "Schiene:#1F3A5F" (Sammelschiene mit Knoten), "Freileitung:#1F3A5F" (Masten mit Leiterseilen), "Balken:#2EC4B6,#F4B942" (Septimotus-Zeichen), "Rauten:#0066B3"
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
            {
                // Warnstreifen breit (40er Kachel), Baken wie gehabt (24er)
                bool baken = teile[0].Trim().Equals("baken", StringComparison.OrdinalIgnoreCase);
                double g = baken ? 24 : 40;
                kachel = new Rect(0, 0, g, g);
                gruppe.Children.Add(new GeometryDrawing(baken ? Brushes.White : Brushes.Transparent, null, new RectangleGeometry(kachel)));
                // ein schräges Band von links unten nach rechts oben, nahtlos über die Kachelgrenze
                var schraegBand = Geometry.Parse("M0,24 L12,24 L24,12 L24,0 Z M0,12 L12,0 L0,0 Z").Clone();
                schraegBand.Transform = new ScaleTransform(g / 24, g / 24);
                gruppe.Children.Add(new GeometryDrawing(farbe, null, schraegBand));
                break;
            }
            case "balken":
            {
                // Sieben Balken wie im Septimotus-Zeichen (fünf in der ersten, zwei in der zweiten Farbe),
                // rechts in der Tageszeile, nach links weich ausgeblendet
                var balkenFarben = (teile.Length > 1 ? teile[1] : "#2EC4B6,#F4B942").Split(',')
                    .Select(f => Farbumwandler.Pinsel(f.Trim()) ?? Brushes.Gray).ToList();
                var flaeche = new Rect(0, 0, 300, 40);
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(flaeche)));
                double[] laengen = { 200, 150, 180, 130, 170, 100, 80 };
                for (int i = 0; i < laengen.Length; i++)
                {
                    var farbeBalken = i < 5 ? balkenFarben[0] : balkenFarben[Math.Min(1, balkenFarben.Count - 1)];
                    gruppe.Children.Add(new GeometryDrawing(farbeBalken, null,
                        new RectangleGeometry(new Rect(90, 3 + i * 5, laengen[i], 3.4), 1.7, 1.7)));
                }
                var ausblenden = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
                ausblenden.GradientStops.Add(new GradientStop(Colors.Transparent, 0.25));
                ausblenden.GradientStops.Add(new GradientStop(Colors.Black, 0.55));
                gruppe.OpacityMask = ausblenden;
                var balken = new DrawingBrush(gruppe) { Stretch = Stretch.Uniform, AlignmentX = AlignmentX.Right,
                                                        Viewbox = flaeche, ViewboxUnits = BrushMappingMode.Absolute };
                balken.Freeze();
                return (balken, 300);
            }
            case "freileitung":
            {
                // Freileitung: Gittermasten mit durchhängenden Leiterseilen, als Band in voller Zeilenhöhe,
                // nach links weich ausgeblendet
                var flaeche = new Rect(0, 0, 400, 40);
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(flaeche)));
                var mastStift = new Pen(farbe, 1.6) { LineJoin = PenLineJoin.Round };
                var seilStift = new Pen(farbe, 1.1);
                double[] maste = { 40, 160, 280, 400 };
                var masten = new StreamGeometry();
                using (var m = masten.Open())
                {
                    void Linie(double x1, double y1, double x2, double y2)
                    { m.BeginFigure(new Point(x1, y1), false, false); m.LineTo(new Point(x2, y2), true, true); }
                    foreach (double x in maste)
                    {
                        // Schaft (unten breit, oben schmal), Spitze, zwei Querträger mit Streben, Fachwerk
                        Linie(x - 7, 40, x - 2, 6); Linie(x + 7, 40, x + 2, 6);
                        Linie(x - 2, 6, x, 1); Linie(x + 2, 6, x, 1);
                        Linie(x - 16, 11, x + 16, 11); Linie(x - 12, 21, x + 12, 21);
                        Linie(x - 16, 11, x - 2, 7); Linie(x + 16, 11, x + 2, 7);
                        Linie(x - 12, 21, x - 3.5, 17); Linie(x + 12, 21, x + 3.5, 17);
                        for (double y = 40; y > 15; y -= 8)
                        {
                            double b1 = 2 + 5 * (y - 6) / 34, b2 = 2 + 5 * (y - 8 - 6) / 34;
                            Linie(x - b1, y, x + b2, y - 8); Linie(x + b1, y, x - b2, y - 8);
                        }
                    }
                }
                masten.Freeze();
                var seile = new StreamGeometry();
                using (var sg = seile.Open())
                    for (int i = 0; i < maste.Length; i++)
                    {
                        double von = i == 0 ? -80 : maste[i - 1], bis = maste[i];
                        foreach (var (dx, y) in new[] { (-16.0, 11.0), (16.0, 11.0), (-12.0, 21.0), (12.0, 21.0) })
                        {
                            sg.BeginFigure(new Point(von + dx, y + 1), false, false);
                            sg.QuadraticBezierTo(new Point((von + bis) / 2 + dx, y + 9), new Point(bis + dx, y + 1), true, true);
                        }
                    }
                seile.Freeze();
                gruppe.Children.Add(new GeometryDrawing(null, seilStift, seile));
                gruppe.Children.Add(new GeometryDrawing(null, mastStift, masten));
                var ausblenden = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
                ausblenden.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
                ausblenden.GradientStops.Add(new GradientStop(Colors.Black, 0.3));
                gruppe.OpacityMask = ausblenden;
                gruppe.ClipGeometry = new RectangleGeometry(flaeche);
                var leitung = new DrawingBrush(gruppe) { Stretch = Stretch.Uniform, AlignmentX = AlignmentX.Right,
                                                         Viewbox = flaeche, ViewboxUnits = BrushMappingMode.Absolute };
                leitung.Freeze();
                return (leitung, 420);
            }

            case "schiene":
                kachel = new Rect(0, 0, 40, 24);
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(kachel)));
                gruppe.Children.Add(new GeometryDrawing(null, new Pen(farbe, 3), new LineGeometry(new Point(0, 12), new Point(40, 12))));
                gruppe.Children.Add(new GeometryDrawing(Brushes.White, new Pen(farbe, 2), new EllipseGeometry(new Point(20, 12), 4.5, 4.5)));
                break;
            case "rauten":
            {
                // Nur die weißen Rauten der bayerischen Flagge (leicht schräg), dazwischen durchsichtig;
                // rechts bündig über zwei Drittel der Tageszeile, nach links ausgeblendet (MusterMaske)
                double rh = 26, rb = rh * 0.72, schraeg = 0.30, hoehe = rh * 3, breite = 2600;
                Point P(double x, double y) => new(x + schraeg * (y - hoehe / 2), y);
                var rauten = new StreamGeometry();
                using (var g = rauten.Open())
                    for (int r = -1; r <= 7; r += 2)
                        for (int c = -4; c * rb < breite + 4 * rb; c++)
                        {
                            double cx = breite - c * rb - rb / 2, cy = r * rh / 2;
                            g.BeginFigure(P(cx, cy - rh / 2), true, true);
                            g.PolyLineTo(new[] { P(cx + rb / 2, cy), P(cx, cy + rh / 2), P(cx - rb / 2, cy) }, false, false);
                        }
                rauten.Freeze();
                gruppe.Children.Add(new GeometryDrawing(farbe, null, rauten));
                gruppe.ClipGeometry = new RectangleGeometry(new Rect(0, 0, breite, hoehe));
                var bandR = new DrawingBrush(gruppe)
                {
                    Stretch = Stretch.None, AlignmentX = AlignmentX.Right, AlignmentY = AlignmentY.Center,
                    Viewbox = new Rect(0, 0, breite, hoehe), ViewboxUnits = BrushMappingMode.Absolute
                };
                bandR.Freeze();
                return (bandR, -0.67);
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
        return (pinsel, teile[0].Trim().ToLowerInvariant() switch { "schiene" => 480, "streifen" => 320, _ => 240 });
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
