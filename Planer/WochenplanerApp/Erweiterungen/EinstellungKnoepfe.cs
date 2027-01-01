// =====================================================================
//  EinstellungKnoepfe.cs – Knöpfe der Plugins in Grunddaten › Einstellungen (1.804)
// =====================================================================
//  Manche Plugin-Aufgaben braucht man selten (z. B. einmal im Jahr eine
//  neue Liste einlesen). Die sollen nicht ins Zahnrad, sondern zu den
//  Einstellungen unter „Sonstiges“, mit einer eigenen Überschrift.
//  VBA-Vergleich: ein Knopf im Blatt „Grunddaten“ statt im Menüband.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

public static class EinstellungKnoepfe
{
    private static readonly List<(string Gruppe, string Text, string? Tipp, Action Aktion)> _knoepfe = new();

    /// <summary>Knopf anmelden (aus einem Plugin, beim Start). Gleicher Text noch einmal ersetzt den alten.</summary>
    public static void Hinzufuegen(string gruppe, string text, string? tipp, Action aktion)
    {
        _knoepfe.RemoveAll(k => k.Text == text);
        _knoepfe.Add((gruppe, text, tipp, aktion));
    }

    /// <summary>Alle angemeldeten Knöpfe (für den Reiter Einstellungen).</summary>
    public static IReadOnlyList<(string Gruppe, string Text, string? Tipp, Action Aktion)> Alle => _knoepfe;
}
