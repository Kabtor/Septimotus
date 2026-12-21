// =====================================================================
//  FensterGemeinsam.cs – Hauptfenster ablegen = alle Planer-Fenster ablegen (1.634)
// =====================================================================
//  Anwender 21.12.2026: Wird das Hauptfenster (das zuerst geöffnete,
//  schließt man es, endet der Planer) in die Taskleiste abgelegt
//  (minimiert), gehen alle anderen Planer-Fenster mit (weitere Planer,
//  Pool, My-Planer, Bestellportal …). Holt man das Hauptfenster zurück, kommen
//  genau diese Fenster wieder, jedes in seinem alten Zustand (normal oder
//  maximiert). Ein Nebenfenster allein ablegen geht weiter wie bisher.
//  Bewusst NICHT über Window.Owner gelöst: dann lägen Nebenfenster immer
//  über dem Hauptfenster.
//  VBA-Vergleich: wie im Workbook_WindowResize des Hauptblatts alle
//  anderen Fenster mit Windows(i).WindowState = xlMinimized mitnehmen
//  und sich in einer Collection merken, welche man zurückholen muss.
// =====================================================================

using System.Windows;

namespace Wochenplaner.Oberflaeche;

public static class FensterGemeinsam
{
    // Mitgenommene Fenster und ihr Zustand vor dem Ablegen
    private static readonly List<(Window Fenster, WindowState Vorher)> _mitgenommen = new();
    private static WindowState _hauptVorher = WindowState.Normal;

    /// <summary>Einmal beim Start für das Hauptfenster aufrufen.</summary>
    public static void Anmelden(Window haupt)
    {
        _hauptVorher = haupt.WindowState;
        haupt.StateChanged += (_, _) =>
        {
            try
            {
                if (haupt.WindowState == WindowState.Minimized && _hauptVorher != WindowState.Minimized) AlleAblegen(haupt);
                else if (haupt.WindowState != WindowState.Minimized && _hauptVorher == WindowState.Minimized) AlleZurueck();
            }
            catch (Exception stillerFehler) { Daten.Fehlerprotokoll.Schreiben(stillerFehler); }
            _hauptVorher = haupt.WindowState;
        };
    }

    private static void AlleAblegen(Window haupt)
    {
        _mitgenommen.Clear();
        foreach (Window w in Application.Current.Windows)
        {
            if (w == haupt || !w.IsVisible || !w.ShowInTaskbar || w.WindowState == WindowState.Minimized) continue;
            if (GehoertZu(w, haupt)) continue;   // Dialoge mit Owner = Hauptfenster gehen von selbst mit
            _mitgenommen.Add((w, w.WindowState));
            w.WindowState = WindowState.Minimized;
        }
    }

    private static void AlleZurueck()
    {
        foreach (var (w, vorher) in _mitgenommen)
            if (w.IsLoaded && w.IsVisible && w.WindowState == WindowState.Minimized) w.WindowState = vorher;
        _mitgenommen.Clear();
    }

    private static bool GehoertZu(Window w, Window haupt)
    {
        for (var o = w.Owner; o != null; o = o.Owner) if (o == haupt) return true;
        return false;
    }
}
