// =====================================================================
//  ZeitRegler.cs – Zeit-Balken als festes Feld (z. B. neben einem Kalender)
// =====================================================================
//  Wie der Zeit-Balken im Plan (ZeitBalken.cs), aber kein eigenes Fenster:
//  Er steht direkt in einem Menü oder Fenster. Oben/unten ziehen = Beginn/
//  Ende, Mitte ziehen = verschieben, Klick daneben = Balken dorthin,
//  Raster 15 Minuten, 6 bis 17 Uhr. Schon verplante Zeiten orange.
//  Zuerst „ohne Uhrzeit“ (Balken blass); sobald man ihn anfasst, gilt die
//  Zeit. „Ohne Uhrzeit“ darunter nimmt sie wieder heraus.
//  Ohne Mausfang (CaptureMouse), damit ein Menü, in dem er steht, offen bleibt;
//  verlässt die Maus beim Ziehen die Fläche, endet das Ziehen.
//
//  VBA-Vergleich: ein Shape auf der UserForm, dessen Top und Height man zieht.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class ZeitRegler : StackPanel
{
    private const int ErsteStunde = 6, LetzteStunde = 17;
    private const double Raster = 15, Griff = 6, Breite = 96;
    private readonly double _stundeHoehe;

    /// <summary>Gewählte Zeit, null = ohne Uhrzeit.</summary>
    public (TimeSpan Von, TimeSpan Bis)? Zeit => _aktiv ? (_von, _bis) : null;

    private TimeSpan _von = TimeSpan.FromHours(7), _bis = TimeSpan.FromHours(16);
    private bool _aktiv;
    private readonly Canvas _flaeche;
    private readonly Canvas _belegtEbene = new();
    private readonly Border _balken;
    private readonly TextBlock _anzeige;
    private readonly TextBlock _ganztaegig;
    private enum Zug { Keiner, Oben, Unten, Ganz }
    private Zug _zug;
    private double _zugStartY;
    private TimeSpan _zugVon, _zugBis;

    public ZeitRegler(double hoehe = 200)
    {
        _stundeHoehe = hoehe / (LetzteStunde - ErsteStunde);
        Width = Breite + 4;
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        _anzeige = new TextBlock { FontSize = 12, FontWeight = FontWeights.SemiBold, Foreground = schrift,
                                   TextAlignment = TextAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center };
        Children.Add(new Viewbox { Child = _anzeige, StretchDirection = StretchDirection.DownOnly, MaxWidth = Breite + 4, Height = 32 });
        // ganztägige Einträge (ohne Uhrzeit) zusätzlich als Text, weil der Balken die Streifen teilweise verdeckt
        _ganztaegig = new TextBlock { FontSize = 11, Foreground = new SolidColorBrush(Color.FromRgb(0xE8, 0x8A, 0x1A)), TextWrapping = TextWrapping.Wrap,
                                      TextAlignment = TextAlignment.Center, Visibility = Visibility.Collapsed, Margin = new Thickness(0, 2, 0, 0) };
        Children.Add(_ganztaegig);

        _flaeche = new Canvas { Width = Breite, Height = hoehe, Background = Brushes.Transparent, Margin = new Thickness(0, 6, 0, 6), Cursor = Cursors.Hand };
        var linien = Rahmenfarben.Pinsel("LeisteSchrift") ?? Brushes.Gray;
        for (int h = ErsteStunde; h <= LetzteStunde; h++)
        {
            double y = (h - ErsteStunde) * _stundeHoehe;
            _flaeche.Children.Add(new System.Windows.Shapes.Line { X1 = 34, X2 = Breite, Y1 = y, Y2 = y, Stroke = linien, StrokeThickness = 1, Opacity = 0.25 });
            var zahl = new TextBlock { Text = $"{h}:00", FontSize = 10, Foreground = schrift, Opacity = 0.75, Width = 30, TextAlignment = TextAlignment.Right };
            Canvas.SetTop(zahl, y - 7);
            _flaeche.Children.Add(zahl);
        }
        _flaeche.Children.Add(_belegtEbene);
        var akzent = Rahmenfarben.Pinsel("Akzent") ?? Brushes.DodgerBlue;
        _balken = new Border { Width = Breite - 44, CornerRadius = new CornerRadius(4), Background = akzent,
                               BorderThickness = new Thickness(0, 3, 0, 3), BorderBrush = Brushes.White, IsHitTestVisible = false };
        Canvas.SetLeft(_balken, 40);
        _flaeche.Children.Add(_balken);
        _flaeche.ToolTip = "Oben/unten ziehen = Beginn/Ende, Mitte ziehen = verschieben.\nOrange = an diesem Tag schon verplant.";
        _flaeche.MouseLeftButtonDown += Druecken;
        _flaeche.MouseMove += Bewegen;
        _flaeche.MouseLeftButtonUp += (_, _) => _zug = Zug.Keiner;
        _flaeche.MouseLeave += (_, _) => _zug = Zug.Keiner;
        Children.Add(_flaeche);

        var ohne = new Button { Content = "Ohne Uhrzeit", Style = knopfStil, Focusable = false, ToolTip = "Ohne Uhrzeit einplanen" };
        Knoepfe.Klein(ohne);
        ohne.Click += (_, _) => { _aktiv = false; Zeichnen(); };
        Children.Add(ohne);
        Zeichnen();
    }

    /// <summary>Schon verplante Zeiten (orange) neu setzen, z. B. wenn ein anderer AV gewählt wurde.</summary>
    public void Belegt(IReadOnlyList<(TimeSpan Von, TimeSpan Bis, string Text)>? belegt)
    {
        _belegtEbene.Children.Clear();
        var ganzListe = (belegt ?? Array.Empty<(TimeSpan, TimeSpan, string)>())
                   .Where(b => b.Text.StartsWith(HauptFenster.GanztaegigVorsatz, StringComparison.Ordinal))
                   .Select(b => b.Text[HauptFenster.GanztaegigVorsatz.Length..]).ToList();
        _ganztaegig.Text = ganzListe.Count == 0 ? "" : "Ganztägig: " + string.Join(", ", ganzListe.Select(t => t.Length > 0 ? t : "Eintrag"));
        _ganztaegig.ToolTip = _ganztaegig.Text;
        _ganztaegig.Visibility = ganzListe.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        var orange = new SolidColorBrush(Color.FromRgb(0xE8, 0x8A, 0x1A));
        foreach (var (bv, bb, text) in belegt ?? Array.Empty<(TimeSpan, TimeSpan, string)>())
        {
            double oben = Math.Max(0, Y(bv)), unten = Math.Min(_flaeche.Height, Y(bb));
            if (unten <= oben) continue;
            bool ganz = text.StartsWith(HauptFenster.GanztaegigVorsatz, StringComparison.Ordinal);
            var block = new Border { Width = Breite - 36, Height = unten - oben, Background = ganz ? ZeitBalken.Gestreift() : orange,
                                     Opacity = ganz ? 0.6 : 0.45, CornerRadius = new CornerRadius(3),
                                     ToolTip = ganz ? "Ganztägig (ohne Uhrzeit): " + text[HauptFenster.GanztaegigVorsatz.Length..]
                                                    : $"{Zeittext.Format(bv)} – {Zeittext.Format(bb)}  {text}".Trim() };
            Canvas.SetLeft(block, 36); Canvas.SetTop(block, oben);
            _belegtEbene.Children.Add(block);
        }
    }

    private double Y(TimeSpan t) => (t.TotalHours - ErsteStunde) * _stundeHoehe;
    private TimeSpan ZeitBei(double y) =>
        TimeSpan.FromMinutes(Math.Round((ErsteStunde * 60 + y / _stundeHoehe * 60) / Raster) * Raster);

    private void Setzen(TimeSpan von, TimeSpan bis)
    {
        var min = TimeSpan.FromHours(ErsteStunde); var max = TimeSpan.FromHours(LetzteStunde); var mindest = TimeSpan.FromMinutes(Raster);
        if (von < min) von = min;
        if (bis > max) bis = max;
        if (bis - von < mindest) { if (_zug == Zug.Oben) von = bis - mindest; else bis = von + mindest; }
        if (von < min) { von = min; bis = von + mindest; }
        if (bis > max) { bis = max; von = bis - mindest; }
        _von = von; _bis = bis; _aktiv = true;
        Zeichnen();
    }

    private void Zeichnen()
    {
        Canvas.SetTop(_balken, Y(_von));
        _balken.Height = Math.Max(4, Y(_bis) - Y(_von));
        _balken.Opacity = _aktiv ? 0.9 : 0.25;
        var dauer = _bis - _von;
        _anzeige.Text = _aktiv ? $"{Zeittext.Format(_von)} – {Zeittext.Format(_bis)}\n{(int)dauer.TotalHours}:{dauer.Minutes:00} h" : "ohne Uhrzeit\n(Balken ziehen)";
    }

    private void Druecken(object sender, MouseButtonEventArgs e)
    {
        double y = e.GetPosition(_flaeche).Y, oben = Y(_von), unten = Y(_bis);
        if (Math.Abs(y - oben) <= Griff) _zug = Zug.Oben;
        else if (Math.Abs(y - unten) <= Griff) _zug = Zug.Unten;
        else if (y > oben && y < unten) _zug = Zug.Ganz;
        else { var dauer = _bis - _von; var von = ZeitBei(y); _zug = Zug.Ganz; Setzen(von, von + dauer); }
        _zugStartY = y; _zugVon = _von; _zugBis = _bis;
        if (!_aktiv) { _aktiv = true; Zeichnen(); }
        e.Handled = true;
    }

    private void Bewegen(object sender, MouseEventArgs e)
    {
        double y = e.GetPosition(_flaeche).Y;
        if (_zug == Zug.Keiner || e.LeftButton != MouseButtonState.Pressed)
        {
            _zug = Zug.Keiner;
            double oben = Y(_von), unten = Y(_bis);
            _flaeche.Cursor = Math.Abs(y - oben) <= Griff || Math.Abs(y - unten) <= Griff ? Cursors.SizeNS
                            : y > oben && y < unten ? Cursors.SizeAll : Cursors.Hand;
            return;
        }
        switch (_zug)
        {
            case Zug.Oben: Setzen(ZeitBei(y), _bis); break;
            case Zug.Unten: Setzen(_von, ZeitBei(y)); break;
            case Zug.Ganz:
                var dauer = _zugBis - _zugVon;
                var von = ZeitBei(Y(_zugVon) + (y - _zugStartY));
                if (von < TimeSpan.FromHours(ErsteStunde)) von = TimeSpan.FromHours(ErsteStunde);
                if (von + dauer > TimeSpan.FromHours(LetzteStunde)) von = TimeSpan.FromHours(LetzteStunde) - dauer;
                Setzen(von, von + dauer);
                break;
        }
    }
}
