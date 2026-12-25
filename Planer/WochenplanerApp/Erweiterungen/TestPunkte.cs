// =====================================================================
//  TestPunkte.cs – Knöpfe der Plugins im Strg + X-Fenster (1.692)
// =====================================================================
//  Manche Plugin-Funktionen braucht man nur zum Ausprobieren (z. B. „holt
//  der Abgleich überhaupt etwas?“). Die sollen nicht in die normalen Menüs,
//  sondern ins Strg + X-Fenster, das nur Administratoren sehen.
//  VBA-Vergleich: ein ausgeblendetes Blatt mit Test-Knöpfen.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

public static class TestPunkte
{
    private static readonly List<(string Text, string? Tipp, Action Aktion)> _punkte = new();

    /// <summary>Knopf anmelden (aus einem Plugin, beim Start).</summary>
    public static void Hinzufuegen(string text, string? tipp, Action aktion) => _punkte.Add((text, tipp, aktion));

    /// <summary>Alle angemeldeten Knöpfe (für das Strg + X-Fenster).</summary>
    public static IReadOnlyList<(string Text, string? Tipp, Action Aktion)> Alle => _punkte;
}
