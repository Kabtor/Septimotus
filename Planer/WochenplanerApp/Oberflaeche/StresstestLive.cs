// =====================================================================
//  StresstestLive.cs – NUR ZUM TESTEN (1.473, Wunsch 07.12.2026)
// =====================================================================
//  Echtzeitgrafik im Stresstest-Fenster: die letzten 5 Minuten.
//   * Punkte = jede einzelne Messung (wie lange eine Aktion gedauert hat),
//     Linie = Mittel je 5 Sekunden, je Gruppe eine Farbe:
//     Speichern, Serien, Woche laden, Sperre warten.
//   * Graue Säulen im Hintergrund = Aktionen pro Minute (Skala rechts).
//   * Rote Striche unten = Fehler, gelbe = Deadlocks (automatisch wiederholt).
//   * Ausreißer über dem oberen Rand stehen als kleines Dreieck oben.
//  Die Skala richtet sich nach den meisten Werten (95 %), damit einzelne
//  Ausreißer die Grafik nicht platt drücken.
//  VBA-Vergleich: ein Excel-Diagramm, dessen Datenbereich jede Sekunde
//  neu gesetzt wird (nur die letzten 5 Minuten).
// =====================================================================
using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public sealed class StresstestLive : FrameworkElement
{
    private const double Fenster = 300;   // Sekunden
    private const double Eimer = 5;       // Sekunden je Mittelwert

    private static readonly (string Name, string Farbe)[] Gruppen =
    {
        ("Speichern", "#4C9BE8"), ("Serien", "#F08C3A"), ("Woche laden", "#5CB85C"), ("Sperre warten", "#C86DD7"),
    };

    /// <summary>Zu welcher Gruppe gehört eine Messung? -1 = nicht zeichnen (Ping, ids lesen ...).</summary>
    private static int GruppeVon(string art) =>
        art.StartsWith("Serie") ? 1
        : art.StartsWith("Woche") ? 2
        : art == "Sperre warten" ? 3
        : StresstestAuswertung.IstAktion(art) ? 0
        : -1;

    private List<StresstestAuswertung.Probe> _proben = new();
    private List<double> _fehler = new(), _deadlocks = new();
    private double _jetzt;

    /// <summary>Neue Daten übernehmen (Kopie, im Fenster-Thread) und neu zeichnen.</summary>
    public void Setzen(List<StresstestAuswertung.Probe> proben, List<double> fehler, List<double> deadlocks, double jetzt)
    {
        _proben = proben; _fehler = fehler; _deadlocks = deadlocks; _jetzt = jetzt;
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        var schrift = TryFindResource("LeisteSchrift") as Brush ?? Brushes.White;
        var leise = TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var gitter = new Pen(new SolidColorBrush(Color.FromArgb(50, 128, 128, 128)), 1);
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        FormattedText Text(string t, Brush b, double groesse = 10) =>
            new(t, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), groesse, b, dpi);

        double b0 = ActualWidth, h0 = ActualHeight;
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(0, 0, b0, h0));
        if (b0 < 120 || h0 < 80) return;

        // Fläche: links Platz für die ms-Skala, rechts für Aktionen/min, oben Legende, unten Zeit + Fehlerstriche
        var flaeche = new Rect(42, 22, Math.Max(10, b0 - 42 - 38), Math.Max(10, h0 - 22 - 30));
        double von = Math.Max(0, _jetzt - Fenster), bis = Math.Max(Fenster, _jetzt);
        double X(double t) => flaeche.Left + (t - (bis - Fenster)) / Fenster * flaeche.Width;

        var sichtbar = _proben.Where(p => p.T >= von).ToList();
        var mitGruppe = sichtbar.Select(p => (p, g: GruppeVon(p.Art))).Where(x => x.g >= 0).ToList();

        // Skala: 95 % der Werte passen hinein, auf eine runde Zahl
        double oben = 100;
        if (mitGruppe.Count > 0)
        {
            var sortiert = mitGruppe.Select(x => x.p.Ms).OrderBy(x => x).ToList();
            oben = Rund(Math.Max(50, sortiert[Math.Min(sortiert.Count - 1, (int)(sortiert.Count * 0.95))] * 1.3));
        }
        double Y(double ms) => flaeche.Bottom - Math.Min(1, ms / oben) * flaeche.Height;

        // Durchsatz je Eimer als graue Säulen (Skala rechts)
        int eimerAnzahl = (int)(Fenster / Eimer);
        var aktionen = new int[eimerAnzahl];
        foreach (var p in sichtbar)
        {
            if (!StresstestAuswertung.IstAktion(p.Art)) continue;
            int i = (int)((p.T - (bis - Fenster)) / Eimer);
            if (i >= 0 && i < eimerAnzahl) aktionen[i]++;
        }
        double proMinMax = Rund(Math.Max(10, aktionen.Max() * 60 / Eimer * 1.2));
        var saeule = new SolidColorBrush(Color.FromArgb(45, 160, 160, 160));
        double sb = flaeche.Width / eimerAnzahl;
        for (int i = 0; i < eimerAnzahl; i++)
        {
            if (aktionen[i] == 0) continue;
            double hoehe = aktionen[i] * 60 / Eimer / proMinMax * flaeche.Height;
            dc.DrawRectangle(saeule, null, new Rect(flaeche.Left + i * sb + 1, flaeche.Bottom - hoehe, Math.Max(1, sb - 2), hoehe));
        }

        // Gitter und Skalen
        for (int k = 0; k <= 4; k++)
        {
            double y = flaeche.Bottom - k * flaeche.Height / 4;
            dc.DrawLine(gitter, new Point(flaeche.Left, y), new Point(flaeche.Right, y));
            var t = Text(Ms(oben * k / 4), leise);
            dc.DrawText(t, new Point(flaeche.Left - t.Width - 4, y - t.Height / 2));
            var r = Text($"{proMinMax * k / 4:0}", leise);
            dc.DrawText(r, new Point(flaeche.Right + 4, y - r.Height / 2));
        }
        var einheit = Text("Aktionen/min", leise, 9);
        dc.DrawText(einheit, new Point(b0 - einheit.Width, h0 - einheit.Height));
        for (double t = Math.Ceiling((bis - Fenster) / 60) * 60; t <= bis; t += 60)
        {
            double x = X(t);
            dc.DrawLine(gitter, new Point(x, flaeche.Top), new Point(x, flaeche.Bottom));
            var z = Text($"{(int)(t / 60)}:00", leise);
            dc.DrawText(z, new Point(x - z.Width / 2, flaeche.Bottom + 12));
        }

        // Fehler (rot) und Deadlocks (gelb) als Striche unter der Fläche
        var rot = new Pen(new SolidColorBrush(Color.FromRgb(0xE5, 0x53, 0x4B)), 2);
        var gelb = new Pen(new SolidColorBrush(Color.FromRgb(0xD4, 0xB0, 0x3A)), 2);
        foreach (var t in _deadlocks.Where(t => t >= von)) dc.DrawLine(gelb, new Point(X(t), flaeche.Bottom + 1), new Point(X(t), flaeche.Bottom + 9));
        foreach (var t in _fehler.Where(t => t >= von)) dc.DrawLine(rot, new Point(X(t), flaeche.Bottom + 1), new Point(X(t), flaeche.Bottom + 9));

        // Punkte und Mittel-Linien je Gruppe
        dc.PushClip(new RectangleGeometry(new Rect(flaeche.Left, flaeche.Top - 6, flaeche.Width, flaeche.Height + 6)));
        for (int g = 0; g < Gruppen.Length; g++)
        {
            var farbe = (Color)ColorConverter.ConvertFromString(Gruppen[g].Farbe);
            var punkt = new SolidColorBrush(Color.FromArgb(110, farbe.R, farbe.G, farbe.B));
            var voll = new SolidColorBrush(farbe);
            var werte = mitGruppe.Where(x => x.g == g).Select(x => x.p).ToList();
            foreach (var p in werte)
            {
                if (p.Ms > oben)
                {
                    double x = X(p.T);
                    var dreieck = new StreamGeometry();
                    using (var c = dreieck.Open())
                    {
                        c.BeginFigure(new Point(x, flaeche.Top - 5), true, true);
                        c.LineTo(new Point(x - 3, flaeche.Top + 1), false, false);
                        c.LineTo(new Point(x + 3, flaeche.Top + 1), false, false);
                    }
                    dc.DrawGeometry(voll, null, dreieck);
                }
                else dc.DrawEllipse(punkt, null, new Point(X(p.T), Y(p.Ms)), 1.8, 1.8);
            }
            var linie = new StreamGeometry();
            bool begonnen = false;
            using (var c = linie.Open())
            {
                foreach (var e in werte.GroupBy(p => (int)(p.T / Eimer)).OrderBy(e => e.Key))
                {
                    var punktNeu = new Point(X((e.Key + 0.5) * Eimer), Y(e.Average(p => p.Ms)));
                    if (!begonnen) { c.BeginFigure(punktNeu, false, false); begonnen = true; }
                    else c.LineTo(punktNeu, true, true);
                }
            }
            if (begonnen) dc.DrawGeometry(null, new Pen(voll, 2), linie);
        }
        dc.Pop();

        // Legende mit Mittelwert der letzten 30 Sekunden
        double lx = flaeche.Left;
        for (int g = 0; g < Gruppen.Length; g++)
        {
            var letzte = mitGruppe.Where(x => x.g == g && x.p.T >= _jetzt - 30).Select(x => x.p.Ms).ToList();
            var farbe = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Gruppen[g].Farbe));
            dc.DrawRectangle(farbe, null, new Rect(lx, 6, 10, 10));
            var t = Text(Gruppen[g].Name + (letzte.Count > 0 ? $" {Ms(letzte.Average())}" : ""), schrift, 11);
            dc.DrawText(t, new Point(lx + 14, 11 - t.Height / 2));
            lx += 14 + t.Width + 16;
        }
        int dl = _deadlocks.Count(t => t >= von), fe = _fehler.Count(t => t >= von);
        var rest = Text($"letzte 5 min: {fe} Fehler, {dl} Deadlocks", fe > 0 ? rot.Brush : leise, 11);
        if (lx + rest.Width < b0) dc.DrawText(rest, new Point(b0 - rest.Width, 11 - rest.Height / 2));
    }

    private static string Ms(double ms) => ms >= 1000 ? $"{ms / 1000:0.#} s" : $"{ms:0} ms";

    /// <summary>Auf eine runde Zahl (1, 2, 5 × 10^n) aufrunden.</summary>
    private static double Rund(double wert)
    {
        double stufe = Math.Pow(10, Math.Floor(Math.Log10(wert)));
        foreach (double f in new[] { 1, 2, 2.5, 5, 10 }) if (wert <= f * stufe) return f * stufe;
        return 10 * stufe;
    }
}
