// =====================================================================
//  Erweiterungen/Dienst.cs – die neutrale Tagesmarkierung "Dienst"
// =====================================================================
//  Umbau-Konzept Etappe 3: Im Planer kann man jede Person an jedem Tag
//  markieren (Doppelklick auf die schmale Spalte vor dem Namen). Der
//  Planer selbst kennt dafür keine Regeln, er merkt sich nur: an diesem
//  Tag hat diese Person "Dienst". Der Name ist rot, das Feld gefärbt.
//
//  Ein Plugin kann daraus etwas Bestimmtes machen, z. B. eine
//  Rufbereitschaft:
//    * Benennen("Bereitschaft", "B", "Bereitschaften") ändert die Texte,
//    * RegelHinzufuegen(...) wird bei jedem Ein- und Ausschalten gefragt:
//      Es kann abbrechen (null) oder weitere Tage dazunehmen.
//  Gespeichert wird weiter in der Tabelle bereitschaft (gleiche Datenbank
//  wie bisher, damit ältere Planer-Versionen parallel weiterlaufen).
//
//  VBA-Vergleich: wie ein Worksheet_Change-Ereignis, in das ein Add-In
//  seine eigene Prüfung einhängt.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>Was gerade passieren soll: an diesem Tag für diese Person Dienst ein- (An) oder ausschalten.</summary>
public sealed record DienstAenderung(DateOnly Datum, int MitarbeiterId, string Name, bool An);

public static class Dienst
{
    /// <summary>Name der Markierung in Menüs und Meldungen ("Dienst", mit Plugin z. B. "Bereitschaft").</summary>
    public static string Name { get; private set; } = "Dienst";

    /// <summary>Buchstabe in der Spalte vor dem Namen.</summary>
    public static string Kurz { get; private set; } = "D";

    /// <summary>Mehrzahl, z. B. im Skill-Tree ("Dienste", "Bereitschaften").</summary>
    public static string Mehrzahl { get; private set; } = "Dienste";

    private static readonly List<(string Von, Func<DienstAenderung, IEnumerable<DateOnly>?> Regel)> Regeln = new();

    /// <summary>Texte ändern (aus einem Plugin, beim Start).</summary>
    public static void Benennen(string name, string kurz, string? mehrzahl = null)
    {
        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(kurz)) return;
        Name = name.Trim();
        Kurz = kurz.Trim();
        Mehrzahl = string.IsNullOrWhiteSpace(mehrzahl) ? Name : mehrzahl.Trim();
    }

    /// <summary>
    /// Regel einhängen. Sie bekommt die gewünschte Änderung und liefert
    /// null = nicht ändern (abbrechen) oder weitere Tage, die mit geändert werden (leer = nur dieser Tag).
    /// </summary>
    public static void RegelHinzufuegen(string von, Func<DienstAenderung, IEnumerable<DateOnly>?> regel) =>
        Regeln.Add((von, regel));

    /// <summary>
    /// Alle Regeln fragen. Ergebnis: alle Tage, die geändert werden (der gewünschte zuerst),
    /// oder null, wenn eine Regel abgebrochen hat. Wirft eine Regel einen Fehler, zählt sie nicht.
    /// </summary>
    public static List<DateOnly>? Tage(DienstAenderung aenderung)
    {
        var tage = new List<DateOnly> { aenderung.Datum };
        foreach (var (von, regel) in Regeln)
        {
            IEnumerable<DateOnly>? dazu;
            try { dazu = regel(aenderung); }
            catch (Exception f)
            {
                Daten.Fehlerprotokoll.Schreiben("Dienst-Regel von " + von, f);
                continue;
            }
            if (dazu == null) return null;
            foreach (var t in dazu) if (!tage.Contains(t)) tage.Add(t);
        }
        return tage;
    }

    /// <summary>Nur für Tests: zurück auf den Ausgangszustand.</summary>
    public static void Zuruecksetzen()
    {
        Name = "Dienst"; Kurz = "D"; Mehrzahl = "Dienste";
        Regeln.Clear();
    }
}
