// =====================================================================
//  FarbAuswahl.cs – Farbrad mit R/G/B-Feldern (Grunddaten, alle Farbfelder)
// =====================================================================
//  Ein kleines Fenster:
//    * links ein rundes Farbfeld: rundherum der Farbton (rot, gelb, grün,
//      blau ...), zur Mitte hin immer blasser. Punkt hinklicken oder ziehen.
//    * darunter ein Regler für die Helligkeit (rechts hell, links dunkel)
//    * rechts drei Felder Rot, Grün, Blau (0 bis 255) und #RRGGBB
//    * darunter die bekannten Office-Farben zum schnellen Anklicken
//    * oben rechts: alte und neue Farbe nebeneinander zum Vergleichen
//  Alles hängt zusammen: Wer im Rad klickt, sieht die Zahlen sich ändern,
//  wer Zahlen tippt, sieht den Punkt wandern.
//
//  Das Rad wird einmal Pixel für Pixel gemalt (WriteableBitmap).
//  Rechnung: HSV = Farbton (Winkel), Sättigung (Abstand zur Mitte),
//  Helligkeit (Regler). VBA-Vergleich: Application.Dialogs(xlDialogEditColor),
//  nur selbst gebaut und mit Rad statt Quadrat.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace Wochenplaner.Oberflaeche;

public class FarbAuswahl : Window
{
    private const int Durchmesser = 220;

    private double _h, _s, _v = 1;     // Farbton 0..360, Sättigung 0..1, Helligkeit 0..1
    private bool _setzeGerade;         // verhindert, dass sich die Felder gegenseitig endlos anstoßen

    private readonly Canvas _rad = new() { Width = Durchmesser, Height = Durchmesser, Cursor = Cursors.Cross };
    private readonly Ellipse _punkt = new() { Width = 14, Height = 14, Stroke = Brushes.White, StrokeThickness = 2, IsHitTestVisible = false };
    private readonly Ellipse _abdunkeln = new() { Width = Durchmesser, Height = Durchmesser, Fill = Brushes.Black, IsHitTestVisible = false };
    private readonly Slider _hell = new() { Minimum = 0, Maximum = 100, Width = Durchmesser, Margin = new Thickness(0, 10, 0, 0) };
    private readonly TextBox _r = Zahl(), _g = Zahl(), _b = Zahl();
    private readonly TextBox _hex = new() { Width = 90, Padding = new Thickness(3, 2, 3, 2) };
    private readonly Border _neu = new() { Width = 60, Height = 36, BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1) };

    /// <summary>Die gewählte Farbe als #RRGGBB (nach OK).</summary>
    public string? Ergebnis { get; private set; }

    /// <summary>Zeigt das Fenster. Ergebnis: neue Farbe "#RRGGBB" oder null (Abbrechen).</summary>
    public static string? Waehlen(Window besitzer, string? start)
    {
        var f = new FarbAuswahl(start) { Owner = besitzer };
        return f.ShowDialog() == true ? f.Ergebnis : null;
    }

    private FarbAuswahl(string? start)
    {
        Title = "Farbe auswählen";
        SizeToContent = SizeToContent.WidthAndHeight;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        // ---- links: Rad + Helligkeit ------------------------------------
        _rad.Children.Add(new Image { Source = RadMalen(), Width = Durchmesser, Height = Durchmesser });
        _rad.Children.Add(_abdunkeln);   // schwarzer Kreis darüber, durchsichtig je nach Helligkeit
        _rad.Children.Add(_punkt);
        _rad.MouseLeftButtonDown += (_, e) => { _rad.CaptureMouse(); RadGeklickt(e.GetPosition(_rad)); };
        _rad.MouseMove += (_, e) => { if (_rad.IsMouseCaptured) RadGeklickt(e.GetPosition(_rad)); };
        _rad.MouseLeftButtonUp += (_, _) => _rad.ReleaseMouseCapture();
        _hell.ValueChanged += (_, _) => { if (!_setzeGerade) { _v = _hell.Value / 100; Anzeigen(vonRad: true); } };

        var links = new StackPanel();
        links.Children.Add(_rad);
        links.Children.Add(_hell);
        links.Children.Add(new TextBlock { Text = "Helligkeit", Foreground = leise, FontSize = 11, HorizontalAlignment = HorizontalAlignment.Center });

        // ---- rechts: alt/neu, R G B, Hex ---------------------------------
        var alt = new Border { Width = 60, Height = 36, BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1),
                               Background = Farbumwandler.Pinsel(start) ?? Brushes.Transparent, ToolTip = "Bisherige Farbe" };
        _neu.ToolTip = "Neue Farbe";
        var vergleich = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 12) };
        vergleich.Children.Add(Beschriftet("alt", alt, leise));
        vergleich.Children.Add(Beschriftet("neu", _neu, leise));

        var felder = new Grid();
        felder.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(50) });
        felder.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        void Zeile(string text, Control feld)
        {
            int nr = felder.RowDefinitions.Count;
            felder.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var t = new TextBlock { Text = text, Foreground = schrift, VerticalAlignment = VerticalAlignment.Center };
            Grid.SetRow(t, nr); Grid.SetRow(feld, nr); Grid.SetColumn(feld, 1);
            feld.Margin = new Thickness(0, 3, 0, 3);
            felder.Children.Add(t); felder.Children.Add(feld);
        }
        Zeile("Rot", _r); Zeile("Grün", _g); Zeile("Blau", _b); Zeile("Hex", _hex);
        foreach (var feld in new[] { _r, _g, _b }) feld.TextChanged += (_, _) => ZahlenGetippt();
        _hex.TextChanged += (_, _) => HexGetippt();

        // Farbfelder: ein Klick übernimmt. Eingebaut ist "Standard" (Office-Farben);
        // Designpakete können weitere Paletten mitbringen (DesignPakete.Paletten).
        // Je Palette ein Knopf links daneben, der aktive ist hervorgehoben.
        var raster = new UniformGrid { Columns = 7 };
        var alle = new Dictionary<string, IReadOnlyList<string>> { ["Standard"] = Standard };
        foreach (var (name, farben) in DesignPakete.PluginPaletten) if (farben.Count > 0) alle[name] = farben;
        foreach (var (name, farben) in DesignPakete.Paletten) if (farben.Count > 0) alle[name] = farben;
        if (!alle.ContainsKey(_palette)) _palette = "Standard";
        var palettenKnoepfe = new StackPanel { VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0, 0, 6, 0) };
        var knoepfeJePalette = new List<(Button Knopf, string Name)>();
        void Zeigen(string palette)
        {
            _palette = palette;
            raster.Children.Clear();
            foreach (var farbe in alle[palette])
            {
                var feldchen = new Border { Width = 20, Height = 20, Margin = new Thickness(2), BorderBrush = Brushes.Gray,
                                            BorderThickness = new Thickness(1), Background = Farbumwandler.Pinsel(farbe),
                                            Cursor = Cursors.Hand, ToolTip = FarbName(farbe) };
                feldchen.MouseLeftButtonUp += (_, _) => _hex.Text = farbe;
                raster.Children.Add(feldchen);
            }
            foreach (var (k, name) in knoepfeJePalette)
            {
                bool an = palette == name;
                k.FontWeight = an ? FontWeights.Bold : FontWeights.Normal;
                if (an) k.Foreground = Rahmenfarben.Pinsel("AktivKnopfSchrift"); else k.ClearValue(ForegroundProperty);
            }
        }
        if (alle.Count > 1)   // nur eine Palette: keine Knöpfe nötig
            foreach (var name in alle.Keys)
            {
                var k = PalettenKnopf(knopfStil);
                k.Content = name;
                k.ToolTip = name == "Standard" ? "Die normalen Farben (wie im Office)" : $"Farben aus dem Designpaket „{name}“";
                k.Click += (_, _) => Zeigen(name);
                knoepfeJePalette.Add((k, name));
                palettenKnoepfe.Children.Add(k);
            }
        Zeigen(_palette);

        var unterteil = new DockPanel { Margin = new Thickness(-70, 12, 0, 0) };
        if (alle.Count == 1) unterteil.Margin = new Thickness(0, 12, 0, 0);
        DockPanel.SetDock(palettenKnoepfe, Dock.Left);
        unterteil.Children.Add(palettenKnoepfe);
        unterteil.Children.Add(raster);

        var rechts = new StackPanel { Margin = new Thickness(18, 0, 0, 0) };
        rechts.Children.Add(vergleich);
        rechts.Children.Add(felder);
        rechts.Children.Add(unterteil);

        // ---- unten: OK / Abbrechen ---------------------------------------
        var ok = new Button { Content = "Farbe übernehmen", IsDefault = true, Style = knopfStil };   // 1.723 (Punkt 11)
        Knoepfe.Haupt(ok);
        ok.Click += (_, _) => { Ergebnis = Hex(); DialogResult = true; };
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil,
                                     Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 14, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);

        var oben = new StackPanel { Orientation = Orientation.Horizontal };
        oben.Children.Add(links);
        oben.Children.Add(rechts);
        var alles = new StackPanel { Margin = new Thickness(14) };
        alles.Children.Add(oben);
        alles.Children.Add(knoepfe);
        Content = alles;

        // Startfarbe zeigen (ungültig = Weiß)
        // (TextChanged rechnet dabei gleich Rad, Regler und Zahlen aus)
        bool gueltig = start != null && System.Text.RegularExpressions.Regex.IsMatch(start.Trim(), "^#[0-9A-Fa-f]{6}$");
        _hex.Text = gueltig ? start!.Trim().ToUpperInvariant() : "#FFFFFF";
    }

    /// <summary>Zuletzt gewählte Palette (gilt, bis das Programm beendet wird).</summary>
    private static string _palette = "Standard";

    /// <summary>Eingebaute Palette (Office-Farben).</summary>
    private static readonly string[] Standard =
    {
            "#FFFFFF", "#F2F2F2", "#D9D9D9", "#BFBFBF", "#808080", "#404040", "#000000",
            "#FCE4D6", "#F8CBAD", "#F4B084", "#ED7D31", "#C55A11", "#843C0C", "#FF0000",
            "#FFF2CC", "#FFE699", "#FFD966", "#FFC000", "#BF8F00", "#8B7F4D", "#9E0000",
            "#E2EFDA", "#C6E0B4", "#A9D08E", "#70AD47", "#4BBD89", "#548235", "#375623",
            "#DDEBF7", "#BDD7EE", "#9BC2E6", "#5B9BD5", "#2DEEF3", "#2F75B5", "#1F3864",
            "#EDE1F5", "#D9C3E9", "#B4A7D6", "#F42CBB", "#7030A0", "#5B2C83", "#FF8A8A",
    };

    /// <summary>Name der Farbe im Tooltip, wenn ein Designpaket einen kennt, sonst nur der Hex-Wert.</summary>
    private static string FarbName(string hex) =>
        DesignPakete.Farbnamen.TryGetValue(hex, out var n) || DesignPakete.PluginFarbnamen.TryGetValue(hex, out n) ? n : hex;

    private static Button PalettenKnopf(Style? stil) => new()
    {
        Style = stil, Width = 64, Height = 20, Margin = new Thickness(0, 2, 0, 2), Padding = new Thickness(2, 0, 2, 0),
        FontSize = 11, Focusable = false
    };

    private static TextBox Zahl() => new() { Width = 60, Padding = new Thickness(3, 2, 3, 2), MaxLength = 3 };

    private static FrameworkElement Beschriftet(string text, FrameworkElement feld, Brush leise)
    {
        var teil = new StackPanel { Margin = new Thickness(0, 0, 8, 0) };
        teil.Children.Add(feld);
        teil.Children.Add(new TextBlock { Text = text, Foreground = leise, FontSize = 11, HorizontalAlignment = HorizontalAlignment.Center });
        return teil;
    }

    // -----------------------------------------------------------------
    //  Rechnen
    // -----------------------------------------------------------------

    /// <summary>Malt das Rad einmal: Winkel = Farbton, Abstand zur Mitte = Sättigung, volle Helligkeit.</summary>
    private static BitmapSource RadMalen()
    {
        var bild = new WriteableBitmap(Durchmesser, Durchmesser, 96, 96, PixelFormats.Bgra32, null);
        var pixel = new byte[Durchmesser * Durchmesser * 4];
        double r = Durchmesser / 2.0;
        for (int y = 0; y < Durchmesser; y++)
            for (int x = 0; x < Durchmesser; x++)
            {
                double dx = x + 0.5 - r, dy = y + 0.5 - r, abstand = Math.Sqrt(dx * dx + dy * dy);
                if (abstand > r) continue;   // außerhalb: durchsichtig
                var (rr, gg, bb) = HsvNachRgb(Winkel(dx, dy), abstand / r, 1);
                int i = (y * Durchmesser + x) * 4;
                // Kante weich zeichnen (letzter Pixel halb durchsichtig)
                byte deckend = (byte)(Math.Clamp(r - abstand, 0, 1) * 255);
                pixel[i] = bb; pixel[i + 1] = gg; pixel[i + 2] = rr; pixel[i + 3] = deckend;
            }
        bild.WritePixels(new Int32Rect(0, 0, Durchmesser, Durchmesser), pixel, Durchmesser * 4, 0);
        bild.Freeze();
        return bild;
    }

    /// <summary>Winkel in Grad (0 = rechts, gegen den Uhrzeigersinn wie im Farbkreis).</summary>
    private static double Winkel(double dx, double dy) => (Math.Atan2(-dy, dx) * 180 / Math.PI + 360) % 360;

    private void RadGeklickt(Point p)
    {
        double r = Durchmesser / 2.0, dx = p.X - r, dy = p.Y - r;
        _h = Winkel(dx, dy);
        _s = Math.Min(1, Math.Sqrt(dx * dx + dy * dy) / r);
        if (_v < 0.05) { _v = 1; }   // ganz dunkel sieht man im Rad nichts: dann hell anfangen
        Anzeigen(vonRad: true);
    }

    private void ZahlenGetippt()
    {
        if (_setzeGerade) return;
        if (!Byte(_r, out int r) || !Byte(_g, out int g) || !Byte(_b, out int b)) return;
        (_h, _s, _v) = RgbNachHsv(r, g, b);
        Anzeigen(vonRad: false, hexAuch: true);
    }

    private void HexGetippt()
    {
        if (_setzeGerade) return;
        string t = _hex.Text.Trim();
        if (!t.StartsWith('#')) t = "#" + t;
        if (t.Length != 7 || !int.TryParse(t.AsSpan(1), NumberStyles.HexNumber, null, out int wert)) return;
        int r = (wert >> 16) & 255, g = (wert >> 8) & 255, b = wert & 255;
        (_h, _s, _v) = RgbNachHsv(r, g, b);
        _setzeGerade = true;
        _r.Text = r.ToString(); _g.Text = g.ToString(); _b.Text = b.ToString();
        _setzeGerade = false;
        Anzeigen(vonRad: false);
    }

    private static bool Byte(TextBox feld, out int wert) =>
        int.TryParse(feld.Text.Trim(), out wert) && wert is >= 0 and <= 255;

    /// <summary>Punkt, Regler, Vorschau und (je nachdem) die Zahlen aus _h/_s/_v neu setzen.</summary>
    private void Anzeigen(bool vonRad, bool hexAuch = false)
    {
        _setzeGerade = true;
        double r = Durchmesser / 2.0, w = _h * Math.PI / 180;
        Canvas.SetLeft(_punkt, r + Math.Cos(w) * _s * r - 7);
        Canvas.SetTop(_punkt, r - Math.Sin(w) * _s * r - 7);
        _punkt.Stroke = _v > 0.6 && _s < 0.4 ? Brushes.Black : Brushes.White;
        _abdunkeln.Opacity = 1 - _v;
        _hell.Value = Math.Round(_v * 100);

        var (rr, gg, bb) = HsvNachRgb(_h, _s, _v);
        if (vonRad) { _r.Text = rr.ToString(); _g.Text = gg.ToString(); _b.Text = bb.ToString(); }
        if (vonRad || hexAuch) _hex.Text = $"#{rr:X2}{gg:X2}{bb:X2}";
        _neu.Background = new SolidColorBrush(Color.FromRgb(rr, gg, bb));
        _setzeGerade = false;
    }

    private string Hex()
    {
        if (Byte(_r, out int r) && Byte(_g, out int g) && Byte(_b, out int b)) return $"#{r:X2}{g:X2}{b:X2}";
        var (rr, gg, bb) = HsvNachRgb(_h, _s, _v);
        return $"#{rr:X2}{gg:X2}{bb:X2}";
    }

    /// <summary>HSV -> RGB (h 0..360, s und v 0..1).</summary>
    private static (byte R, byte G, byte B) HsvNachRgb(double h, double s, double v)
    {
        double c = v * s, x = c * (1 - Math.Abs(h / 60 % 2 - 1)), m = v - c;
        var (r, g, b) = (h % 360) switch
        {
            < 60  => (c, x, 0.0),
            < 120 => (x, c, 0.0),
            < 180 => (0.0, c, x),
            < 240 => (0.0, x, c),
            < 300 => (x, 0.0, c),
            _     => (c, 0.0, x)
        };
        static byte K(double w) => (byte)Math.Round(Math.Clamp(w, 0, 1) * 255);
        return (K(r + m), K(g + m), K(b + m));
    }

    /// <summary>RGB (0..255) -> HSV.</summary>
    private static (double H, double S, double V) RgbNachHsv(int r, int g, int b)
    {
        double rr = r / 255.0, gg = g / 255.0, bb = b / 255.0;
        double max = Math.Max(rr, Math.Max(gg, bb)), min = Math.Min(rr, Math.Min(gg, bb)), d = max - min;
        double h = d == 0 ? 0
                 : max == rr ? 60 * ((gg - bb) / d % 6)
                 : max == gg ? 60 * ((bb - rr) / d + 2)
                 : 60 * ((rr - gg) / d + 4);
        if (h < 0) h += 360;
        return (h, max == 0 ? 0 : d / max, max);
    }
}
