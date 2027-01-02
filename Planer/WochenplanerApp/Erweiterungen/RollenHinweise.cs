// =====================================================================
//  RollenHinweise.cs – Hinweis eines Plugins, wenn sich eine Rolle ändert (1.808)
// =====================================================================
//  Manche Rechte hängen außerhalb des Planers an der Rolle, z. B. eine
//  Gruppe in einem anderen System, die der Planer nicht selbst ändern kann.
//  Damit das beim Vergeben oder Beenden einer Rolle nicht vergessen wird,
//  darf ein Plugin dann einen kurzen Hinweis zeigen, auf Wunsch mit einem
//  Knopf, der eine Adresse öffnet.
//  VBA-Vergleich: nach dem Eintragen in der Liste eine MsgBox „Bitte auch
//  in … eintragen“ mit einem Hyperlink.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>
/// Eine Rollenänderung in den Grunddaten. Art: „neu“ (Rolle hinzugefügt), „beendet“ (letzter Tag gesetzt oder wieder
/// unbefristet, dann Bis = null) oder „austritt“ (Person scheidet aus; je Rolle, die sie gerade hat).
/// </summary>
public sealed record RollenAenderung(int MitarbeiterId, string Name, int RolleId, string Rolle, string Art, DateOnly? Von, DateOnly? Bis);

/// <summary>Was das Plugin dazu sagt. KnopfText + Adresse = ein Knopf, der die Adresse öffnet.</summary>
public sealed record RollenHinweis(string Text, string? KnopfText = null, string? Adresse = null);

public static class RollenHinweise
{
    private static readonly List<Func<RollenAenderung, RollenHinweis?>> _quellen = new();

    public static void Hinzufuegen(Func<RollenAenderung, RollenHinweis?> quelle) => _quellen.Add(quelle);
    public static void Zuruecksetzen() => _quellen.Clear();

    /// <summary>Alle Hinweise zu einer Änderung. Ein Fehler im Plugin lässt nur dessen Hinweis weg.</summary>
    public static List<RollenHinweis> Fuer(RollenAenderung a)
    {
        var liste = new List<RollenHinweis>();
        foreach (var q in _quellen)
        {
            try { if (q(a) is { } h && h.Text.Trim().Length > 0) liste.Add(h); }
            catch (Exception f) { Daten.Fehlerprotokoll.Schreiben("Rollen-Hinweis eines Plugins", f); }
        }
        return liste;
    }
}
