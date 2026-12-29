// =====================================================================
//  Erweiterungen/Rueckmeldungen.cs – was Plugins an der Rückmeldung
//  in der Spalte „Erledigt“ einhängen (Schnittstelle 17, 1.671)
// =====================================================================
//  * Spalten-Menüpunkte: eigene Punkte im kurzen Rechtsklick-Menü einer
//    Spalte (z. B. „Aufmaß …“ bei Erledigt).
//  * Nach dem Setzen eines Status: das Plugin erfährt Zeile und Zeichen
//    (z. B. Rückfrage bei „✕ nicht möglich“).
//  * Offene Aufträge: weitere Zeilen für die Liste „Offene Aufträge“
//    (z. B. noch nicht übertragene Daten), sie zählen im roten Kreis mit.
//  Diese Datei kennt kein WPF (läuft auch in den Tests).
//  VBA-Vergleich: Ereignisse, in die ein Add-In seine Makros einhängt.
// =====================================================================

using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Erweiterungen;

/// <summary>Eine Zeile der Liste „Offene Aufträge“, die ein Plugin beisteuert.</summary>
public record OffenerPunkt(string Text, string? Tipp, Action Oeffnen, bool Warnung = false);

public static class Rueckmeldungen
{
    private static readonly List<(string Spalte, string Text, string? Tipp, bool Fett, Func<PlanZeile, bool> Aktiv, Action<PlanZeile> Aktion)> _spaltenMenue = new();
    private static readonly List<Action<PlanZeile, string>> _beiStatus = new();
    private static readonly List<Func<IReadOnlyList<OffenerPunkt>>> _offene = new();

    public static void SpaltenMenueHinzufuegen(string spalte, string text, string? tipp, bool fett, Func<PlanZeile, bool> aktiv, Action<PlanZeile> aktion)
    {
        _spaltenMenue.RemoveAll(p => p.Spalte == spalte && p.Text == text);   // Plugin neu gestartet: nicht doppelt
        _spaltenMenue.Add((spalte, text, tipp, fett, aktiv, aktion));
    }

    public static void BeiStatusHinzufuegen(Action<PlanZeile, string> aktion) => _beiStatus.Add(aktion);
    public static void OffeneHinzufuegen(Func<IReadOnlyList<OffenerPunkt>> liste) => _offene.Add(liste);

    // 1.720: Zusätze hinter dem Zellentext (nur Anzeige), je Spalte von Plugins geliefert
    // 1.721: normal = in der Schrift der Zelle (sonst grün und fett)
    private static readonly List<(string Spalte, Func<PlanZeile, string?> Zusatz, bool Normal)> _zellZusatz = new();
    public static void ZellZusatzHinzufuegen(string spalte, Func<PlanZeile, string?> zusatz, bool normal = false) => _zellZusatz.Add((spalte, zusatz, normal));
    public static bool HatZellZusatz(string spalte) => _zellZusatz.Any(z => z.Spalte == spalte);

    /// <summary>Alle Zusätze einer Art für diese Zelle hintereinander, oder null. Fehler zählen als „kein Zusatz“.</summary>
    public static string? ZellZusatz(string spalte, PlanZeile z, bool normal = false)
    {
        string? ergebnis = null;
        foreach (var (s, f, n) in _zellZusatz)
        {
            if (s != spalte || n != normal) continue;
            try { if (f(z) is { Length: > 0 } t) ergebnis += t; }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Zellzusatz", stillerFehler); }
        }
        return ergebnis;
    }

    // 1.680: „Tag erledigt“ gesetzt, aber der Nachweis (z. B. das Aufmaß) fehlt noch? Fragt jedes Plugin.
    private static readonly List<Func<PlanZeile, bool>> _nachweisFehlt = new();
    public static void NachweisFehltHinzufuegen(Func<PlanZeile, bool> fehlt) => _nachweisFehlt.Add(fehlt);
    public static bool HatNachweis => _nachweisFehlt.Count > 0;

    /// <summary>true = ein Plugin meldet, dass zu diesem Eintrag noch etwas fehlt. Fehler zählen als „fehlt nicht“.</summary>
    public static bool NachweisFehlt(PlanZeile z)
    {
        foreach (var f in _nachweisFehlt)
        {
            try { if (f(z)) return true; }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Rückmeldung Nachweis", stillerFehler); }
        }
        return false;
    }

    /// <summary>Punkte der Plugins für diese Spalte (Feldname der Plan-Spalte, z. B. "Erledigt").</summary>
    public static IEnumerable<(string Text, string? Tipp, bool Fett, Func<PlanZeile, bool> Aktiv, Action<PlanZeile> Aktion)> SpaltenMenue(string spalte) =>
        _spaltenMenue.Where(p => string.Equals(p.Spalte, spalte, StringComparison.OrdinalIgnoreCase))
                     .Select(p => (p.Text, p.Tipp, p.Fett, p.Aktiv, p.Aktion));

    /// <summary>
    /// 1.777: Was ein Doppelklick auf eine Zeile „Fertig, noch abzuschließen“ in der Liste hinter dem Knopf
    /// „Fehlende Rückmeldung“ tut (Tipp = Tooltip der Zeile). null = zum Eintrag im Plan springen wie bisher.
    /// Ein Plugin setzt es direkt (keine neue Schnittstellen-Version; ältere Kerne kennen es nicht).
    /// </summary>
    public static (string Tipp, Action<PlanZeile> Aktion)? FertigDoppelklick { get; set; }

    /// <summary>Hat ein Plugin Punkte für diese Spalte? (dann gibt es dort das kurze Menü)</summary>
    public static bool HatSpaltenMenue(string spalte) =>
        _spaltenMenue.Any(p => string.Equals(p.Spalte, spalte, StringComparison.OrdinalIgnoreCase));

    /// <summary>Nach dem Setzen eines Status alle Plugins benachrichtigen. Fehler stören den Planer nicht.</summary>
    public static void StatusGesetzt(PlanZeile zeile, string symbol)
    {
        foreach (var a in _beiStatus)
        {
            try { a(zeile, symbol); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Status gesetzt (Plugin)", f); }
        }
    }

    /// <summary>Alle offenen Punkte der Plugins.</summary>
    public static List<OffenerPunkt> Offene()
    {
        var liste = new List<OffenerPunkt>();
        foreach (var f in _offene)
        {
            try { liste.AddRange(f()); }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Offene Aufträge (Plugin)", fehler); }
        }
        return liste;
    }
}
