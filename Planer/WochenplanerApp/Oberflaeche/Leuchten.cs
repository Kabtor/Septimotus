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

    /// <summary>Wo das Muster in der Tageszeile steht: Baken mittig, alle anderen rechts.</summary>
    public static HorizontalAlignment MusterStelle(string? wert) =>
        wert?.Split(':', 2)[0].Trim().ToLowerInvariant() == "baken" ? HorizontalAlignment.Center : HorizontalAlignment.Right;

    /// <summary>Ausblenden nach links (nur Rauten): rechts deckend, links ganz durchsichtig. Sonst null.</summary>
    public static Brush? MusterMaske(string? wert)
    {
        if (wert?.Split(':', 2)[0].Trim().ToLowerInvariant() is not ("rauten" or "ortsnetz")) return null;
        var aus = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
        aus.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
        aus.GradientStops.Add(new GradientStop(Colors.Black, 1));
        aus.Freeze();
        return aus;
    }

    /// <summary>
    /// Muster für die Tageszeile: "Streifen:#1A1A1A" (Warnstreifen), "Baken:#E30613" (rot-weiß wie
    /// Absperrbaken), "Schiene:#1F3A5F" (Sammelschiene mit Knoten), "Freileitung:#1F3A5F" (Masten mit Leiterseilen), "Balken:#2EC4B6,#F4B942" (Septimotus-Zeichen), "Lichterkette" (bunte Birnen, Farben mit Komma), "Rauten:#0066B3"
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
            {
                // Warnstreifen als langes Band (keine Kachel): schwarze Schrägstreifen auf durchsichtigem Grund,
                // links schräg abgeschnitten genau an einer Streifenkante (kein halber Streifen)
                double bandW = 640, bandH = 40;
                var streifen = new StreamGeometry();
                using (var sg = streifen.Open())
                    for (double a = 0; a < bandW + bandH; a += 40)
                    {
                        sg.BeginFigure(new Point(a, 0), true, true);
                        sg.PolyLineTo(new[] { new Point(a + 20, 0), new Point(a - 20, bandH), new Point(a - 40, bandH) }, false, false);
                    }
                streifen.Freeze();
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(new Rect(0, 0, bandW, bandH))));
                gruppe.Children.Add(new GeometryDrawing(farbe, null, streifen));
                gruppe.ClipGeometry = Geometry.Parse($"M40,0 L{bandW},0 L{bandW},{bandH} L0,{bandH} Z");
                var bandS = new DrawingBrush(gruppe) { Stretch = Stretch.Fill, Viewbox = new Rect(0, 0, bandW, bandH), ViewboxUnits = BrushMappingMode.Absolute };
                bandS.Freeze();
                return (bandS, bandW);
            }
            case "lichterkette":
            {
                // Lichterkette als langes Band: Draht in Bögen, bunte Birnen mit weichem Schein, nach links ausgeblendet
                double bandW = 640, bandH = 40, bogen = 160;
                var lichtFarben = (teile.Length > 1 ? teile[1] : "#FFD36E,#FF6B5E,#7FD1FF,#9BE37A").Split(',')
                    .Select(f => (Farbumwandler.Pinsel(f.Trim()) as SolidColorBrush)?.Color ?? Colors.Gold).ToList();
                gruppe.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(new Rect(0, 0, bandW, bandH))));
                var draht = new StreamGeometry();
                using (var sg = draht.Open())
                    for (double x = 0; x < bandW; x += bogen)
                    {
                        sg.BeginFigure(new Point(x, 9), false, false);
                        sg.QuadraticBezierTo(new Point(x + bogen / 2, 33), new Point(x + bogen, 9), true, true);
                    }
                draht.Freeze();
                gruppe.Children.Add(new GeometryDrawing(null, new Pen(new SolidColorBrush(Color.FromRgb(0x3A, 0x30, 0x20)), 1.2), draht));
                int n = 0;
                for (double x = 0; x < bandW; x += bogen)
                    for (int k = 0; k < 6; k++)
                    {
                        double t = (k + 0.5) / 6;
                        var p = new Point(x + bogen * t, 9 + 2 * (1 - t) * t * 24);
                        var c = lichtFarben[n++ % lichtFarben.Count];
                        var schein = new RadialGradientBrush(Color.FromArgb(0x99, c.R, c.G, c.B), Color.FromArgb(0, c.R, c.G, c.B));
                        gruppe.Children.Add(new GeometryDrawing(schein, null, new EllipseGeometry(p, 8, 8)));
                        gruppe.Children.Add(new GeometryDrawing(new SolidColorBrush(c), null, new EllipseGeometry(p, 2.8, 3.2)));
                    }
                var aus = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
                aus.GradientStops.Add(new GradientStop(Colors.Transparent, 0));
                aus.GradientStops.Add(new GradientStop(Colors.Black, 0.3));
                gruppe.OpacityMask = aus;
                var kette = new DrawingBrush(gruppe) { Stretch = Stretch.Uniform, AlignmentX = AlignmentX.Right,
                                                       Viewbox = new Rect(0, 0, bandW, bandH), ViewboxUnits = BrushMappingMode.Absolute };
                kette.Freeze();
                return (kette, bandW);
            }
            case "baken":
            {
                // rot-weiß wie Absperrbaken, über die ganze Zeilenhöhe (24er Kachel), in der Mitte der Zeile, 38,2 % der Zeilenbreite
                kachel = new Rect(0, 0, 24, 24);
                gruppe.Children.Add(new GeometryDrawing(Brushes.White, null, new RectangleGeometry(kachel)));
                gruppe.Children.Add(new GeometryDrawing(farbe, null, Geometry.Parse("M0,24 L12,24 L24,12 L24,0 Z M0,12 L12,0 L0,0 Z")));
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
                // Nur die weißen Rauten der bayerischen Flagge (leicht schräg), dazwischen durchsichtig.
                // Genau eine Rautenreihe hoch und mit UniformToFill auf die Zeilenhöhe gezogen: bei jedem
                // Zoom ganze Rauten, rechts bündig an einer ganzen Raute; nach links ausgeblendet (MusterMaske)
                double rh = 26, rb = rh * 0.72, schraeg = 0.30, hoehe = rh, breite = 6000;
                Point P(double x, double y) => new(x + schraeg * (y - hoehe / 2), y);
                var rauten = new StreamGeometry();
                using (var g = rauten.Open())
                    for (int r = -1; r <= 3; r += 2)
                        for (int c = 0; c * rb < breite + 4 * rb; c++)
                        {
                            double cx = breite - c * rb - (r == 1 ? rb / 2 : 0), cy = r * rh / 2;
                            g.BeginFigure(P(cx, cy - rh / 2), true, true);
                            g.PolyLineTo(new[] { P(cx + rb / 2, cy), P(cx, cy + rh / 2), P(cx - rb / 2, cy) }, false, false);
                        }
                rauten.Freeze();
                gruppe.Children.Add(new GeometryDrawing(farbe, null, rauten));
                gruppe.ClipGeometry = new RectangleGeometry(new Rect(0, 0, breite, hoehe));
                var bandR = new DrawingBrush(gruppe)
                {
                    Stretch = Stretch.UniformToFill, AlignmentX = AlignmentX.Right, AlignmentY = AlignmentY.Center,
                    Viewbox = new Rect(0, 0, breite, hoehe), ViewboxUnits = BrushMappingMode.Absolute
                };
                bandR.Freeze();
                return (bandR, -0.67);
            }
            case "ortsnetz":
            {
                // Ortsnetzplan wie im Netzplan des Netzbetreibers: oben das Mittelspannungskabel (zweite Farbe),
                // darunter Ortsnetzstationen (Trafo-Zeichen) mit Niederspannungskabeln, Kabelverteilern und
                // Hausanschlüssen, Trennstelle vor der nächsten Station. Rechts bündig, nach links ausgeblendet.
                var farbenO = (teile.Length > 1 ? teile[1] : "#1F3A5F,#C0392B").Split(',')
                    .Select(f => Farbumwandler.Pinsel(f.Trim()) ?? Brushes.Black).ToList();
                var ns = farbenO[0]; var ms = farbenO.Count > 1 ? farbenO[1] : farbenO[0];
                double breiteO = 2400, hoeheO = 36;
                var msStift = new Pen(ms, 1.6); var nsStift = new Pen(ns, 1.2); var hausStift = new Pen(ns, 1);
                var msLinien = new StreamGeometry(); var nsLinien = new StreamGeometry();
                var kaesten = new StreamGeometry(); var haeuser = new StreamGeometry();
                using (var m = msLinien.Open())
                using (var n = nsLinien.Open())
                using (var k = kaesten.Open())
                using (var hs = haeuser.Open())
                {
                    void L(StreamGeometryContext c, double x1, double y1, double x2, double y2)
                    { c.BeginFigure(new Point(x1, y1), false, false); c.LineTo(new Point(x2, y2), true, false); }
                    void Kasten(StreamGeometryContext c, double x1, double y1, double x2, double y2, bool fuellen)
                    { c.BeginFigure(new Point(x1, y1), fuellen, true); c.PolyLineTo(new[] { new Point(x2, y1), new Point(x2, y2), new Point(x1, y2) }, true, false); }
                    void Haus(double x, double yBoden, bool oben)
                    {
                        double r = oben ? -1 : 1;   // oben: Haus steht auf dem Kopf zum Kabel hin gespiegelt
                        hs.BeginFigure(new Point(x - 3, yBoden), false, true);
                        hs.PolyLineTo(new[] { new Point(x - 3, yBoden + 4 * r), new Point(x, yBoden + 6.5 * r), new Point(x + 3, yBoden + 4 * r), new Point(x + 3, yBoden) }, true, false);
                    }
                    L(m, 0, 5, breiteO, 5);
                    for (double x = breiteO - 60; x > 0; x -= 470)
                    {
                        L(m, x, 5, x, 12);
                        Kasten(k, x - 8, 12, x + 8, 28, false);                       // Station
                        k.BeginFigure(new Point(x, 14.5), false, true);                // Trafo: zwei Kreise
                        k.ArcTo(new Point(x, 21.5), new Size(3.5, 3.5), 0, false, SweepDirection.Clockwise, true, false);
                        k.ArcTo(new Point(x, 14.5), new Size(3.5, 3.5), 0, false, SweepDirection.Clockwise, true, false);
                        k.BeginFigure(new Point(x, 18.5), false, true);
                        k.ArcTo(new Point(x, 25.5), new Size(3.5, 3.5), 0, false, SweepDirection.Clockwise, true, false);
                        k.ArcTo(new Point(x, 18.5), new Size(3.5, 3.5), 0, false, SweepDirection.Clockwise, true, false);
                        double ende = x - 400;
                        L(n, x - 8, 20, ende, 20);                                      // NS-Kabel nach links
                        L(n, ende - 2, 16, ende - 2, 24); L(n, ende - 6, 16, ende - 6, 24);   // Trennstelle
                        for (int i = 1; i <= 4; i++)
                        {
                            double kx = x - 8 - i * 78;
                            Kasten(k, kx - 3, 16.5, kx + 3, 23.5, true);               // Kabelverteiler
                            for (int j = -1; j <= 1; j += 2)
                            {
                                double hx = kx + j * 14;
                                L(n, kx, 20, kx, 29); L(n, kx, 29, hx, 29); Haus(hx, 29, false);
                            }
                            L(n, kx + 20, 20, kx + 20, 13); Haus(kx + 20, 13, true);   // Hausanschluss nach oben
                        }
                    }
                }
                foreach (var g in new Geometry[] { msLinien, nsLinien, kaesten, haeuser }) g.Freeze();
                gruppe.Children.Add(new GeometryDrawing(null, msStift, msLinien));
                gruppe.Children.Add(new GeometryDrawing(null, nsStift, nsLinien));
                gruppe.Children.Add(new GeometryDrawing(ns, nsStift, kaesten));
                gruppe.Children.Add(new GeometryDrawing(null, hausStift, haeuser));
                gruppe.ClipGeometry = new RectangleGeometry(new Rect(0, 0, breiteO, hoeheO));
                var bandO = new DrawingBrush(gruppe)
                {
                    Stretch = Stretch.None, AlignmentX = AlignmentX.Right, AlignmentY = AlignmentY.Center,
                    Viewbox = new Rect(0, 0, breiteO, hoeheO), ViewboxUnits = BrushMappingMode.Absolute
                };
                bandO.Freeze();
                return (bandO, -0.67);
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
        return (pinsel, teile[0].Trim().ToLowerInvariant() switch { "schiene" => 480, "baken" => -0.382, _ => 240 });   // Baken: goldener Schnitt der Zeilenbreite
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
