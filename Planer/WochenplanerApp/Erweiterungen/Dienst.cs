// =====================================================================
//  Erweiterungen/Dienst.cs – die neutrale Tagesmarkierung "Dienst"
// =====================================================================
//  Umbau-Konzept Etappe 3: Im Planer kann man jede Person an jedem Tag
//  markieren (Doppelklick auf die schmale Spalte vor dem Namen). Der
//  Planer selbst kennt dafür keine Regeln, er merkt sich nur: an diesem
//  Tag hat diese Person "Dienst". Der Name ist rot, das Feld gefärbt.
//
//  1.615 (Anwender 20.12.2026): Die Regel fürs Wochenende ist jetzt im
//  Kern (früher eigenes Plugin "Bereitschaft"), neutral mit dem Namen der
//  Markierung (StandardRegel unten):
//    * Fehlt der Person die Fähigkeit mit dem Namen der Markierung: warnen.
//    * Donnerstag Feiertag -> Fr, Sa, So mit? Freitag -> Sa, So mit?
//      Freitag + Montag Feiertag -> Sa, So, Mo mit? Beim Austragen genauso.
//
//  Ein Plugin kann daraus etwas Bestimmtes machen, z. B. eine
//  Rufbereitschaft (das Firma-Plugin benennt sie "Bereitschaft"):
//    * Benennen("Bereitschaft", "B", "Bereitschaften") ändert die Texte,
//    * RegelHinzufuegen(...) wird bei jedem Ein- und Ausschalten gefragt:
//      Es kann abbrechen (null) oder weitere Tage dazunehmen.
//  Gespeichert wird weiter in der Tabelle bereitschaft (gleiche Datenbank
//  wie bisher, damit ältere Planer-Versionen parallel weiterlaufen).
//
//  VBA-Vergleich: wie ein Worksheet_Change-Ereignis, in das ein Add-In
//  seine eigene Prüfung einhängt.
// =====================================================================

using System.Globalization;
using Wochenplaner.Daten;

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
    public static List<DateOnly>? Tage(DienstAenderung aenderung, PlanerDatenbank? db = null, Func<string, string, bool>? frage = null)
    {
        var tage = new List<DateOnly> { aenderung.Datum };
        // 1.615: erst die eingebaute Regel (Fähigkeit, Wochenende/Feiertage), dann die der Plugins
        var regeln = new List<(string, Func<DienstAenderung, IEnumerable<DateOnly>?>)>();
        if (db != null && frage != null) regeln.Add(("Planer", a => StandardRegel(a, db, frage)));
        regeln.AddRange(Regeln);
        foreach (var (von, regel) in regeln)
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

    /// <summary>
    /// 1.615: eingebaute Regel (früher Plugin "Bereitschaft", jetzt neutral mit Name der Markierung).
    /// null = abbrechen, sonst weitere Tage. frage(text, titel) = Ja/Nein-Frage an den Benutzer.
    /// VBA-Vergleich: DoppelklickBereitschaft im alten Excel-Planer.
    /// </summary>
    public static IEnumerable<DateOnly>? StandardRegel(DienstAenderung a, PlanerDatenbank db, Func<string, string, bool> frage)
    {
        // Gibt es eine Fähigkeit mit dem Namen der Markierung (z. B. "Bereitschaft") und fehlt sie der Person: erst warnen
        if (a.An && db.HatFaehigkeit(a.MitarbeiterId, Name) == false
            && !frage($"{a.Name} hat die Fähigkeit „{Name}“ nicht.\n\nTrotzdem {Name} eintragen?", "Fehlende Berechtigung"))
            return null;

        if (Folgetage(db, a.Datum) is not { } folge) return Array.Empty<DateOnly>();
        if (a.An)
            return frage(folge.Frage, Name) ? folge.Tage : Array.Empty<DateOnly>();

        var auchDa = folge.Tage.Where(t => db.HatBereitschaft(t, a.MitarbeiterId)).ToList();
        if (auchDa.Count > 0 && frage($"{a.Name} hat auch am {TageText(auchDa)} {Name}. Dort auch entfernen?", Name))
            return auchDa;
        return Array.Empty<DateOnly>();
    }

    /// <summary>Welche Tage gehören bei Donnerstag/Freitag mit dazu? null = keine Frage nötig.</summary>
    public static (List<DateOnly> Tage, string Frage)? Folgetage(PlanerDatenbank db, DateOnly tag)
    {
        var frei = db.LadeFeiertage(tag, tag.AddDays(4)).Values.Where(f => f.IstFrei).ToDictionary(f => f.Datum);

        if (tag.DayOfWeek == DayOfWeek.Thursday && frei.TryGetValue(tag, out var donnerstag))
            return (new List<DateOnly> { tag.AddDays(1), tag.AddDays(2), tag.AddDays(3) },
                    $"Donnerstag ist ein Feiertag ({donnerstag.Name}). " +
                    $"Möchtest du auch Freitag, Samstag und Sonntag {Name} eintragen?");
        if (tag.DayOfWeek == DayOfWeek.Friday)
        {
            if (frei.TryGetValue(tag.AddDays(3), out var montag))
                return (new List<DateOnly> { tag.AddDays(1), tag.AddDays(2), tag.AddDays(3) },
                        $"Montag ist {montag.Name}. Möchtest du {Name} auch für das Wochenende und Montag eintragen?");
            return (new List<DateOnly> { tag.AddDays(1), tag.AddDays(2) },
                    $"Möchtest du auch Samstag und Sonntag {Name} eintragen?");
        }
        return null;
    }

    /// <summary>"Sa 28.11., So 29.11."</summary>
    private static string TageText(IEnumerable<DateOnly> tage) =>
        string.Join(", ", tage.Select(t => t.ToString("ddd dd.MM.", new CultureInfo("de-DE"))));

    /// <summary>Nur für Tests: zurück auf den Ausgangszustand.</summary>
    public static void Zuruecksetzen()
    {
        Name = "Dienst"; Kurz = "D"; Mehrzahl = "Dienste";
        Regeln.Clear();
    }
}
