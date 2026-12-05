// =====================================================================
//  StresstestAuswertung.cs – Diagramme nach dem Stresstest (1.243)
// =====================================================================
//  Wunsch 02.12.2026: "nach dem Stoppen schön aufbereitet mit Grafik".
//  Öffnet sich nach "Stopp" automatisch. Ohne zusätzliches Paket: die
//  Diagramme sind einfache Linien und Balken auf einer Zeichenfläche (Canvas).
//
//  Diagramme:
//    1. Antwortzeiten über die Zeit (Mittel je 10 Sekunden): Aktionen,
//       Warten auf die Schreibsperre, Ping
//    2. Durchsatz: Aktionen pro Minute
//    3. Bis der andere es sieht (Hauptfenster hat eine fremde Änderung angezeigt)
//    4. Dauer je Aktion (Mittel und 95 %) als Balken
//    5. Fehler nach Art
//    6. Größe der Datenbank- und Journal-Datei
//  Knopf "Als Bild speichern" legt ein PNG in den Protokoll-Ordner.
//
//  VBA-Vergleich: wie ein Diagrammblatt, das ein Makro nach dem Test füllt.
// =====================================================================
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class StresstestAuswertung : Window
{
    /// <summary>Eine Messung: Sekunden seit Start, Art ("neu", "Ping" ...), Millisekunden.</summary>
    public sealed record Probe(double T, string Art, double Ms);

    /// <summary>Alles, was der Stresstest beim Stoppen übergibt.</summary>
    public sealed record Daten(string Titel, string Rechner, TimeSpan Laufzeit, double Tempo, bool Simuliert,
                               List<Probe> Proben, List<(double T, double DbKb, double JournalKb)> Datei,
                               Dictionary<string, int> Fehler, int Zurueckgenommen);

    /// <summary>Zählt diese Messung als Aktion (für den Durchsatz)?</summary>
    public static bool IstAktion(string art) =>
        art is not ("Ping" or "Sperre warten" or "schreiben" or "sichtbar nach" or "melden" or "ids lesen" or "zurück");

    private readonly Brush _schrift, _leise, _gitter;
    private static readonly Brush[] Farben =
        new[] { "#4C9BE8", "#F08C3A", "#5CB85C", "#C86DD7", "#E5534B", "#3BC0C0", "#D4B03A", "#8E9AAF" }
            .Select(h => (Brush)new SolidColorBrush((Color)ColorConverter.ConvertFromString(h))).ToArray();

    public StresstestAuswertung(Daten d)
    {
        Title = "Auswertung Stresstest";
        Width = 900; Height = 860;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        _leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? _schrift;
        _gitter = new SolidColorBrush(Color.FromArgb(60, 128, 128, 128));
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var inhalt = new StackPanel { Margin = new Thickness(16) };
        inhalt.Children.Add(new TextBlock { Text = d.Titel, Foreground = _schrift, FontSize = 18, FontWeight = FontWeights.SemiBold });
        int aktionen = d.Proben.Count(p => IstAktion(p.Art));
        double minuten = Math.Max(1.0 / 60, d.Laufzeit.TotalMinutes);
        var aktZeiten = d.Proben.Where(p => IstAktion(p.Art)).Select(p => p.Ms).OrderBy(x => x).ToList();
        inhalt.Children.Add(new TextBlock
        {
            Text = $"Rechner {d.Rechner} · {DateTime.Now:dd.MM.yyyy HH:mm} · Laufzeit {d.Laufzeit:hh\\:mm\\:ss} · " +
                   $"{aktionen} Aktionen ({aktionen / minuten:0.0} pro Minute" + (d.Simuliert ? ")" : $", eingestellt {d.Tempo:0})") +
                   (aktZeiten.Count > 0 ? $" · Mittel {aktZeiten.Average():0} ms, 95 % {Quantil(aktZeiten, 0.95):0} ms, Max {aktZeiten[^1]:0} ms" : "") +
                   $" · {d.Fehler.Values.Sum()} Fehler/Konflikte · {d.Zurueckgenommen} zurückgenommen",
            Foreground = _leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 12)
        });

        // 1. Antwortzeiten über die Zeit
        double ende = Math.Max(10, d.Laufzeit.TotalSeconds);
        var reihen = new List<(string, List<Point>)>
        {
            ("Aktionen", Mittel(d.Proben.Where(p => IstAktion(p.Art)), 10)),
            ("Warten auf Sperre", Mittel(d.Proben.Where(p => p.Art == "Sperre warten"), 10)),
            ("Ping", Mittel(d.Proben.Where(p => p.Art == "Ping"), 10)),
        };
        if (d.Proben.Any(p => p.Art == "melden")) reihen.Add(("Melden (Live)", Mittel(d.Proben.Where(p => p.Art == "melden"), 10)));
        inhalt.Children.Add(Linien("Antwortzeiten (Mittel je 10 Sekunden)", "ms", ende, reihen));

        // 2. Durchsatz je Minute
        var jeMinute = d.Proben.Where(p => IstAktion(p.Art)).GroupBy(p => (int)(p.T / 60))
                               .OrderBy(g => g.Key).Select(g => ($"{g.Key + 1}.", (double)g.Count())).ToList();
        inhalt.Children.Add(Balken("Durchsatz: Aktionen pro Minute", "", jeMinute));

        // 3. Bis der andere es sieht
        var sichtbar = d.Proben.Where(p => p.Art == "sichtbar nach").ToList();
        inhalt.Children.Add(sichtbar.Count > 0
            ? Linien($"Bis eine fremde Änderung im Plan steht (Sekunden), {sichtbar.Count} Messungen, Mittel {sichtbar.Average(p => p.Ms) / 1000:0.0} s",
                     "s", ende, new() { ("sichtbar nach", sichtbar.Select(p => new Point(p.T, p.Ms / 1000)).ToList()) }, punkte: true)
            : Hinweis("Bis der andere es sieht: keine Messung. Dafür im normalen Planer die Woche zeigen, in der geschrieben " +
                      "wird (z. B. vom simulierten Kollegen), und das Fenster vorne lassen."));

        // 4. Dauer je Aktion
        var jeArt = d.Proben.GroupBy(p => p.Art).OrderBy(g => g.Key)
                            .Select(g => (g.Key, g.Select(p => p.Ms).OrderBy(x => x).ToList())).ToList();
        inhalt.Children.Add(Balken("Dauer je Aktion: Mittel (Balken) und 95 % (Strich), ms", "ms",
                                   jeArt.Select(a => (a.Key, a.Item2.Average())).ToList(),
                                   jeArt.Select(a => Quantil(a.Item2, 0.95)).ToList()));

        // 5. Fehler nach Art
        inhalt.Children.Add(d.Fehler.Count > 0
            ? Balken("Fehler und Konflikte nach Art", "", d.Fehler.OrderByDescending(f => f.Value).Select(f => (f.Key, (double)f.Value)).ToList())
            : Hinweis("Keine Fehler und keine Konflikte."));

        // 6. Dateigröße
        if (d.Datei.Count > 1)
            inhalt.Children.Add(Linien("Dateigröße (KB)", "KB", ende, new()
            {
                ("Datenbank", d.Datei.Select(x => new Point(x.T, x.DbKb)).ToList()),
                ("Journal", d.Datei.Select(x => new Point(x.T, x.JournalKb)).ToList()),
            }));

        var bild = new Button { Content = "Als Bild speichern", Style = knopfStil, MinWidth = 140, HorizontalAlignment = HorizontalAlignment.Left,
                                Margin = new Thickness(0, 10, 0, 0) };
        bild.Click += (_, _) => BildSpeichern(inhalt);
        inhalt.Children.Add(bild);

        Content = new ScrollViewer { Content = inhalt, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
    }

    private static double Quantil(List<double> sortiert, double q) =>
        sortiert.Count == 0 ? 0 : sortiert[Math.Min(sortiert.Count - 1, (int)(sortiert.Count * q))];

    /// <summary>Mittelwert je Zeitfenster (Sekunden) als Punkte (Mitte des Fensters, ms).</summary>
    private static List<Point> Mittel(IEnumerable<Probe> proben, double fenster) =>
        proben.GroupBy(p => (int)(p.T / fenster)).OrderBy(g => g.Key)
              .Select(g => new Point((g.Key + 0.5) * fenster, g.Average(p => p.Ms))).ToList();

    private UIElement Hinweis(string text) =>
        new TextBlock { Text = text, Foreground = _leise, TextWrapping = TextWrapping.Wrap, FontStyle = FontStyles.Italic,
                        Margin = new Thickness(0, 6, 0, 14) };

    // ---- Liniendiagramm -------------------------------------------------

    private UIElement Linien(string titel, string einheit, double ende, List<(string Name, List<Point> Punkte)> reihen, bool punkte = false)
    {
        const double B = 820, H = 170, L = 50, U = 22;
        var rahmen = new StackPanel { Margin = new Thickness(0, 0, 0, 14) };
        rahmen.Children.Add(new TextBlock { Text = titel, Foreground = _schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 4) });
        var flaeche = new Canvas { Width = B, Height = H + U, HorizontalAlignment = HorizontalAlignment.Left };
        double max = Math.Max(1, reihen.SelectMany(r => r.Punkte).Select(p => p.Y).DefaultIfEmpty(1).Max()) * 1.1;
        Achsen(flaeche, B, H, L, max, einheit, ende);
        for (int i = 0; i < reihen.Count; i++)
        {
            var farbe = Farben[i % Farben.Length];
            var linie = new Polyline { Stroke = farbe, StrokeThickness = punkte ? 0 : 2 };
            foreach (var p in reihen[i].Punkte)
            {
                var q = new Point(L + p.X / ende * (B - L), H - p.Y / max * H);
                linie.Points.Add(q);
                if (punkte || reihen[i].Punkte.Count == 1)
                {
                    var kreis = new Ellipse { Width = 6, Height = 6, Fill = farbe };
                    Canvas.SetLeft(kreis, q.X - 3); Canvas.SetTop(kreis, q.Y - 3);
                    flaeche.Children.Add(kreis);
                }
            }
            flaeche.Children.Add(linie);
        }
        rahmen.Children.Add(flaeche);
        rahmen.Children.Add(Legende(reihen.Select(r => r.Name).ToList()));
        return rahmen;
    }

    private void Achsen(Canvas c, double b, double h, double l, double max, string einheit, double ende)
    {
        for (int i = 0; i <= 4; i++)
        {
            double y = h - i * h / 4;
            c.Children.Add(new Line { X1 = l, X2 = b, Y1 = y, Y2 = y, Stroke = _gitter, StrokeThickness = 1 });
            var t = new TextBlock { Text = $"{max * i / 4:0.#}", Foreground = _leise, FontSize = 10 };
            Canvas.SetLeft(t, 0); Canvas.SetTop(t, y - 7);
            c.Children.Add(t);
        }
        var e = new TextBlock { Text = einheit, Foreground = _leise, FontSize = 10 };
        Canvas.SetLeft(e, 0); Canvas.SetTop(e, -2);
        if (einheit.Length > 0) c.Children.Add(e);
        // Zeitachse in Minuten
        double schritt = ende > 1200 ? 300 : ende > 300 ? 60 : 30;
        for (double s = 0; s <= ende; s += schritt)
        {
            double x = l + s / ende * (b - l);
            var t = new TextBlock { Text = $"{s / 60:0.#} min", Foreground = _leise, FontSize = 10 };
            Canvas.SetLeft(t, x - 12); Canvas.SetTop(t, h + 4);
            c.Children.Add(t);
        }
    }

    private UIElement Legende(List<string> namen)
    {
        var zeile = new WrapPanel { Margin = new Thickness(50, 2, 0, 0) };
        for (int i = 0; i < namen.Count; i++)
        {
            zeile.Children.Add(new Rectangle { Width = 12, Height = 4, Fill = Farben[i % Farben.Length], Margin = new Thickness(0, 0, 4, 0),
                                               VerticalAlignment = VerticalAlignment.Center });
            zeile.Children.Add(new TextBlock { Text = namen[i], Foreground = _leise, FontSize = 11, Margin = new Thickness(0, 0, 14, 0) });
        }
        return zeile;
    }

    // ---- Balkendiagramm (waagrecht) ------------------------------------

    private UIElement Balken(string titel, string einheit, List<(string Name, double Wert)> werte, List<double>? strich = null)
    {
        var rahmen = new StackPanel { Margin = new Thickness(0, 0, 0, 14) };
        rahmen.Children.Add(new TextBlock { Text = titel, Foreground = _schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 4) });
        if (werte.Count == 0) { rahmen.Children.Add(Hinweis("Keine Werte.")); return rahmen; }
        double max = Math.Max(1, Math.Max(werte.Max(w => w.Wert), strich?.DefaultIfEmpty(0).Max() ?? 0));
        const double Breite = 560;
        for (int i = 0; i < werte.Count; i++)
        {
            var zeile = new Grid { Height = 20, Margin = new Thickness(0, 1, 0, 1) };
            zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(150) });
            zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(Breite + 10) });
            zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            var name = new TextBlock { Text = werte[i].Name, Foreground = _leise, FontSize = 11, VerticalAlignment = VerticalAlignment.Center,
                                       TextTrimming = TextTrimming.CharacterEllipsis };
            var flaeche = new Canvas { Height = 20 };
            var balken = new Rectangle { Width = Math.Max(1, werte[i].Wert / max * Breite), Height = 14, Fill = Farben[i % Farben.Length], RadiusX = 2, RadiusY = 2 };
            Canvas.SetTop(balken, 3);
            flaeche.Children.Add(balken);
            if (strich != null && i < strich.Count)
            {
                double x = strich[i] / max * Breite;
                flaeche.Children.Add(new Line { X1 = x, X2 = x, Y1 = 1, Y2 = 19, Stroke = _schrift, StrokeThickness = 2 });
            }
            var wert = new TextBlock
            {
                Text = $"{werte[i].Wert:0.#} {einheit}" + (strich != null && i < strich.Count ? $"  (95 %: {strich[i]:0} {einheit})" : ""),
                Foreground = _schrift, FontSize = 11, VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(flaeche, 1); Grid.SetColumn(wert, 2);
            zeile.Children.Add(name); zeile.Children.Add(flaeche); zeile.Children.Add(wert);
            rahmen.Children.Add(zeile);
        }
        return rahmen;
    }

    // ---- Bild speichern -------------------------------------------------

    private void BildSpeichern(FrameworkElement inhalt)
    {
        try
        {
            var groesse = new Size(inhalt.ActualWidth, inhalt.ActualHeight);
            var ziel = new RenderTargetBitmap((int)Math.Ceiling(groesse.Width), (int)Math.Ceiling(groesse.Height), 96, 96, PixelFormats.Pbgra32);
            // mit Hintergrund malen, sonst ist das Bild durchsichtig
            var malen = new DrawingVisual();
            using (var dc = malen.RenderOpen())
            {
                dc.DrawRectangle(Background, null, new Rect(groesse));
                dc.DrawRectangle(new VisualBrush(inhalt), null, new Rect(groesse));
            }
            ziel.Render(malen);
            var png = new PngBitmapEncoder();
            png.Frames.Add(BitmapFrame.Create(ziel));
            Directory.CreateDirectory(Fehlerprotokoll.Ordner);
            string datei = System.IO.Path.Combine(Fehlerprotokoll.Ordner, $"stresstest_{Environment.MachineName}_{DateTime.Now:yyyy-MM-dd_HH-mm}.png");
            using (var f = File.Create(datei)) png.Save(f);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(datei) { UseShellExecute = true });
        }
        catch (Exception fehler)
        {
            Meldung.Show("Das Bild konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Auswertung");
        }
    }
}
