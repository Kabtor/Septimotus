// Reihenfolge der Spalten einer Liste merken (1.625, zuerst im Auftragspool). Ohne WPF, damit die Tests sie prüfen können.
namespace Wochenplaner.Daten;

/// <summary>
/// 1.625 (Anwender 21.12.2026): Spalten lassen sich mit der Maus am Kopf verschieben, die Reihenfolge
/// wird gemerkt. Kommt später eine neue Spalte dazu (z. B. von einem Plugin), steht sie hinter der
/// Spalte, hinter der sie auch ohne gemerkte Reihenfolge stünde, und nicht einfach ganz hinten.
/// VBA-Vergleich: wie eine Liste der Spaltenüberschriften in einem versteckten Blatt, nach der ein
/// Makro die Spalten beim Öffnen umstellt.
/// </summary>
public static class SpaltenReihenfolge
{
    /// <summary>
    /// "standard" = Spalten in der eingebauten Reihenfolge, "gemerkt" = gespeicherte Reihenfolge (darf
    /// fehlen oder veraltete Namen enthalten). Ergebnis: alle Spalten aus "standard", jede genau einmal.
    /// </summary>
    public static List<string> Ordnen(IReadOnlyList<string> standard, IReadOnlyList<string>? gemerkt)
    {
        var bekannt = new HashSet<string>(standard);
        var ergebnis = (gemerkt ?? Array.Empty<string>()).Where(bekannt.Contains).Distinct().ToList();
        for (int i = 0; i < standard.Count; i++)
        {
            if (ergebnis.Contains(standard[i])) continue;
            // hinter den nächsten Vorgänger aus der eingebauten Reihenfolge, der schon drin ist
            int nach = -1;
            for (int j = i - 1; j >= 0 && nach < 0; j--) nach = ergebnis.IndexOf(standard[j]);
            ergebnis.Insert(nach + 1, standard[i]);
        }
        return ergebnis;
    }
}
