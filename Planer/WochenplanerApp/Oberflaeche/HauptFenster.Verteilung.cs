// =====================================================================
//  HauptFenster.Verteilung.cs – faire Verteilung im Hauptfenster
// =====================================================================
//  * Das Fenster selbst (Oberflaeche/VerteilungFenster.cs) öffnet man in
//    Grunddaten › Einstellungen › „Faire Verteilung …“ (nur Recht 'urlaub').
//  * Automatik: Beim Start eines Steuerer-Planers rechnet der Planer
//    im Hintergrund jede EINGESCHALTETE Art (Spezialteam, Sonderdienst, Bereitschaft)
//    und trägt die festen Wochen ein, die noch fehlen (Regeln 1.2 in
//    Regeln/ROTATION_REGELN.md). Ab Werk ist alles aus: dann passiert nichts.
//    Gibt es Warnungen (z. B. kein Ersatz an einem Tag), kommt eine Meldung.
//
//  VBA-Vergleich: wie ein Workbook_Open, das einmal prüft, ob für die
//  nächsten Wochen schon jemand eingeteilt ist, und sonst einteilt.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Automatik nur einmal je Programmlauf (nicht in jedem weiteren Fenster).</summary>
    private static bool _verteilungGelaufen;

    /// <summary>Beim Start: festen Wochen der eingeschalteten Verteilungen eintragen (im Hintergrund).</summary>
    private async void VerteilungAutomatikStarten()
    {
        var db = _db;
        if (_verteilungGelaufen || db == null || !_darfUrlaub || Plan.IsReadOnly || db.NurLesen
            || OfflineKopie.Modus || Uebungsmodus.Aktiv || Testmodus.Aktiv) return;
        _verteilungGelaufen = true;
        try
        {
            var heute = Heute();
            var (eintraege, warnungen) = await Task.Run(() => db.VerteilungAutomatik(heute));
            if (_db != db) return;   // inzwischen andere Abteilung/Datenbank
            if (eintraege > 0) NeuLaden();
            // 1.598 (Anwender 17.12.2026): schon bestätigte Hinweise nicht jedes Mal wieder zeigen
            // gilt für alle Steuerer der Abteilung (steht in der Datenbank)
            var gesehen = await Task.Run(db.VerteilungGesehen);
            var neu = warnungen.Where(w => !gesehen.Contains(PlanerDatenbank.VerteilungHinweisKurz(w))).ToList();
            if (neu.Count > 0)
            {
                var antwort = Meldung.Show(this,
                    "Faire Verteilung: Bitte prüfen.\n\n" + string.Join("\n", neu.Take(15)) +
                    (neu.Count > 15 ? $"\n… und {neu.Count - 15} weitere" : "") +
                    "\n\nDetails: Grunddaten › Einstellungen › Faire Verteilung …",
                    "Faire Verteilung", MessageBoxButton.YesNo, MessageBoxImage.Warning,
                    new[] { "OK", "Ist so gewollt, nicht mehr zeigen" });
                if (antwort == MessageBoxResult.No) await Task.Run(() => db.VerteilungGesehenMerken(neu));
            }
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Faire Verteilung beim Start", fehler); }
    }
}
