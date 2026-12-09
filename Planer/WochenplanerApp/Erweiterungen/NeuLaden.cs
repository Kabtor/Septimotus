// =====================================================================
//  NeuLaden.cs – Plugins bei F5 mitmachen lassen (Plugin-Schnittstelle 9, 1.495)
// =====================================================================
//  Wunsch 09.12.2026: Mit F5 soll auch ein Plugin etwas auffrischen können
//  (z. B. eine Excel-Quelle sofort abgleichen statt erst beim nächsten Takt).
//  Der Planer ruft alle angemeldeten Aktionen auf, wenn jemand F5 drückt.
//  Ein Fehler in einem Plugin stoppt die anderen nicht.
//  VBA-Vergleich: wie mehrere Makros, die an denselben Knopf gehängt sind.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Erweiterungen;

public static class NeuLaden
{
    private static readonly List<(string Plugin, Action Aktion)> _aktionen = new();

    public static void Hinzufuegen(string plugin, Action aktion) => _aktionen.Add((plugin, aktion));

    /// <summary>Vor dem (Neu-)Start der Plugins leeren, sie melden sich dann neu an.</summary>
    public static void Leeren() => _aktionen.Clear();

    public static int Anzahl => _aktionen.Count;

    /// <summary>F5 gedrückt: alle Aktionen der Plugins ausführen.</summary>
    public static void Ausfuehren()
    {
        foreach (var (plugin, aktion) in _aktionen.ToList())
        {
            try { aktion(); }
            catch (Exception f) { Fehlerprotokoll.Schreiben($"F5 im Plugin {plugin}", f); }
        }
    }
}
