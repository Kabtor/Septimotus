// =====================================================================
//  AnzeigenameRegel.cs – Vorschlag für den Namen im Plan (Wunsch 04.12.2026)
// =====================================================================
//  Regel (Anwender):
//    1. Nachname                      "Lehner"
//    2. gibt es den schon: Nachname + erster Buchstabe Vorname mit Punkt
//                                     "Lehner A."
//    3. gibt es auch den: statt Buchstabe eine Zahl
//                                     "Lehner 2", "Lehner 3" ...
//  Vergleich ohne Groß-/Kleinschreibung, weil der Anzeigename eindeutig
//  sein muss. Bestehende Namen werden NICHT umbenannt (wer schon "Lehner"
//  heißt, bleibt "Lehner").
//  VBA-Vergleich: eine Function, die in einer Schleife hochzählt, bis
//  WorksheetFunction.CountIf(Namen, Vorschlag) = 0 ist.
// =====================================================================

namespace Wochenplaner.Daten;

public static class AnzeigenameRegel
{
    /// <summary>Vorschlag nach der Regel oben; null, wenn kein Nachname da ist.</summary>
    public static string? Vorschlag(string? vorname, string? nachname, IEnumerable<string> vorhandene)
    {
        nachname = nachname?.Trim();
        if (string.IsNullOrEmpty(nachname)) return null;
        var belegt = new HashSet<string>(vorhandene.Select(n => n.Trim()), StringComparer.CurrentCultureIgnoreCase);

        if (!belegt.Contains(nachname)) return nachname;
        if (vorname?.Trim() is { Length: > 0 } v)
        {
            string mitBuchstabe = $"{nachname} {char.ToUpper(v[0])}.";
            if (!belegt.Contains(mitBuchstabe)) return mitBuchstabe;
        }
        for (int i = 2; ; i++)
            if (!belegt.Contains($"{nachname} {i}")) return $"{nachname} {i}";
    }
}
