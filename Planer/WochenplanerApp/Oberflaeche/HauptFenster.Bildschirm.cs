// =====================================================================
//  HauptFenster.Bildschirm.cs – Bildschirm gedreht oder umgestellt
// =====================================================================
//  Bildschirmfoto (28.11.2026): Erst mit einem anderen Bildschirm
//  gearbeitet, dann Neustart nur mit dem Laptop: Das maximierte Fenster lag
//  schief, links und oben abgeschnitten, rechts ein Streifen Desktop.
//  Die gemerkte Lage (planer.ansicht.json) passte nicht zum neuen Bildschirm
//  (andere Größe, andere Skalierung). Bei der Firma wechseln Art, Anzahl und
//  Ausrichtung der Bildschirme oft.
//
//  Lösung: Das Fenster wird eingepasst
//    - gleich nach dem Öffnen (die gemerkte Lage kann von anderen Bildschirmen sein)
//    - und immer, wenn Windows meldet, dass sich die Bildschirme geändert haben
//      (gedreht, andere Auflösung, an-/abgesteckt), eine halbe Sekunde danach.
//  Einpassen heißt: Das Fenster muss ganz auf EINEM Bildschirm liegen (dem, auf
//  dem seine Mitte liegt, sonst dem nächsten), notfalls wird es kleiner.
//  War es maximiert, wird es danach dort neu maximiert.
//
//  VBA-Vergleich: wie Application.WindowState = xlNormal und gleich wieder
//  xlMaximized, wenn Excel nach dem Umstecken komisch aussieht.
// =====================================================================

using System.Windows;
using System.Windows.Threading;
using Microsoft.Win32;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private DispatcherTimer? _bildschirmTimer;

    /// <summary>Einmal beim Start: auf Bildschirmänderungen hören.</summary>
    private void BildschirmBeobachten()
    {
        // Windows meldet oft mehrere Änderungen kurz hintereinander (Drehen = Größe + Ausrichtung).
        // Darum erst einpassen, wenn eine halbe Sekunde Ruhe ist.
        _bildschirmTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
        _bildschirmTimer.Tick += (_, _) => { _bildschirmTimer.Stop(); FensterEinpassen(); };
        SystemEvents.DisplaySettingsChanged += BildschirmGeaendert;
        // Wichtig: beim Schließen wieder abmelden. SystemEvents lebt so lange wie das Programm,
        // sonst hielte es das geschlossene Fenster fest.
        Closed += (_, _) => SystemEvents.DisplaySettingsChanged -= BildschirmGeaendert;
        // Gleich nach dem ersten Zeichnen einmal einpassen.
        // 1.200 (Wunsch: "bei vielen Fenstern verkleinert er alle und macht sie wieder auf Vollbild, nervig"):
        // Ein maximiertes Fenster, das schon richtig auf seinem Bildschirm sitzt, bleibt in Ruhe.
        // Nur wenn es schief liegt (anderer Bildschirm, andere Skalierung), wird es neu maximiert.
        ContentRendered += (_, _) => Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            if (WindowState == WindowState.Maximized && SitztMaximiertRichtig()) { LeisteAnpassen(); FuellerAnpassen(); return; }
            FensterEinpassen();
        });
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool GetWindowRect(IntPtr fenster, out Rechteck rechteck);

    /// <summary>
    /// Deckt das maximierte Fenster genau den Arbeitsbereich seines Bildschirms ab? Windows lässt
    /// maximierte Fenster ringsum ein paar Pixel (den unsichtbaren Rand) überstehen, darum etwas Spielraum.
    /// </summary>
    private bool SitztMaximiertRichtig()
    {
        var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
        if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out var r)) return false;
        var bereich = ArbeitsbereichAn(new Point((r.Links + r.Rechts) / 2.0, (r.Oben + r.Unten) / 2.0));
        const double spiel = 24;   // Pixel
        bool Nah(double fenster, double soll, bool aussenKleiner) =>
            aussenKleiner ? fenster <= soll + 1 && fenster >= soll - spiel : fenster >= soll - 1 && fenster <= soll + spiel;
        return Nah(r.Links, bereich.Left, true) && Nah(r.Oben, bereich.Top, true)
            && Nah(r.Rechts, bereich.Right, false) && Nah(r.Unten, bereich.Bottom, false);
    }

    // Kommt aus einem anderen Programmteil (Thread) von Windows: darum über den Dispatcher
    private void BildschirmGeaendert(object? sender, EventArgs e) =>
        Dispatcher.BeginInvoke(() => { _bildschirmTimer?.Stop(); _bildschirmTimer?.Start(); });

    /// <summary>Legt das Fenster wieder sauber auf den Bildschirm.</summary>
    private void FensterEinpassen()
    {
        if (!IsLoaded || WindowState == WindowState.Minimized) return;
        bool maximiert = WindowState == WindowState.Maximized;
        // Erst "normal" (dann gelten Left/Top/Width/Height), einpassen, danach neu maximieren:
        // so maximiert Windows auf dem richtigen Bildschirm und rechnet die Größe neu.
        if (maximiert) WindowState = WindowState.Normal;

        var quelle = PresentationSource.FromVisual(this);
        if (quelle?.CompositionTarget != null)
        {
            // Umrechnung Bildschirmpixel <-> WPF-Einheiten (bei 150 % Skalierung 1,5 Pixel je Einheit)
            var zuPixel = quelle.CompositionTarget.TransformToDevice;
            var vonPixel = quelle.CompositionTarget.TransformFromDevice;
            var mitte = zuPixel.Transform(new Point(Left + Width / 2, Top + Height / 2));
            Rect bereich = ArbeitsbereichAn(mitte);   // Bildschirm ohne Taskleiste, in Pixeln
            var lo = vonPixel.Transform(bereich.TopLeft);
            var ru = vonPixel.Transform(bereich.BottomRight);
            double links = lo.X, oben = lo.Y, rechts = ru.X, unten = ru.Y;

            if (Width > rechts - links) Width = rechts - links;
            if (Height > unten - oben) Height = unten - oben;
            if (Left + Width > rechts) Left = rechts - Width;
            if (Top + Height > unten) Top = unten - Height;
            if (Left < links) Left = links;
            if (Top < oben) Top = oben;
        }

        if (maximiert) WindowState = WindowState.Maximized;
        // Leisten und Spalten an die neue Breite anpassen
        LeisteAnpassen();
        FuellerAnpassen();
    }
}
