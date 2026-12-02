// =====================================================================
//  PlanerDatenbank.Gruppen.cs – eigene Gruppen für Serientermine
// =====================================================================
//  Im Serienfenster kann man mit "＋" mehrere Personen auswählen. Neben
//  den festen Schnellknöpfen (Alle, Team, NOR, SÜD, WES, SB, Steuerer)
//  gibt es eigene Gruppen, z. B. "Kabelmesswagen" = 4 bestimmte Leute.
//
//  Gespeichert werden sie in der vorhandenen Tabelle einstellung, damit
//  alle Steuerer dieselben Gruppen sehen (keine neue Tabelle nötig):
//      schluessel = 'seriengruppe:Kabelmesswagen'
//      wert       = '12,15,22,31'   (die IDs der Mitarbeiter)
//  VBA-Vergleich: wie ein benannter Bereich, in dem eine Namensliste steht.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Anfang des Schlüssels in der Tabelle einstellung.</summary>
    public const string SerienGruppePrefix = "seriengruppe:";

    /// <summary>Höchstlänge des Gruppennamens (Schlüssel darf 50 Zeichen haben).</summary>
    public const int SerienGruppeNameMax = 50 - 13;

    /// <summary>Alle eigenen Gruppen: Name -> IDs der Mitarbeiter (alphabetisch nach Name).</summary>
    public SortedDictionary<string, List<int>> LadeSerienGruppen()
    {
        var gruppen = new SortedDictionary<string, List<int>>(StringComparer.CurrentCultureIgnoreCase);
        foreach (var (schluessel, wert) in LadeEinstellungswerte())
        {
            if (!schluessel.StartsWith(SerienGruppePrefix, StringComparison.OrdinalIgnoreCase)) continue;
            var ids = (wert ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                                  .Select(t => int.TryParse(t, out int id) ? id : 0)
                                  .Where(id => id > 0).Distinct().ToList();
            gruppen[schluessel[SerienGruppePrefix.Length..]] = ids;
        }
        return gruppen;
    }

    /// <summary>Legt eine Gruppe an oder überschreibt sie (gleicher Name).</summary>
    public void SerienGruppeSpeichern(string name, IEnumerable<int> mitarbeiterIds)
    {
        name = name.Trim();
        if (name.Length == 0 || name.Length > SerienGruppeNameMax)
            throw new ArgumentException($"Der Name muss 1 bis {SerienGruppeNameMax} Zeichen lang sein.");
        string wert = string.Join(",", mitarbeiterIds.Distinct().OrderBy(i => i));
        if (wert.Length > 400)
            throw new ArgumentException("Zu viele Personen für eine Gruppe.");

        Schreiben(s =>
        {
            // Erst löschen, dann neu einfügen: geht gleich in SQLite und SQL Server
            // (ein "INSERT OR REPLACE" gibt es nur in SQLite).
            s.Ausfuehren("DELETE FROM einstellung WHERE schluessel = @s", ("@s", SerienGruppePrefix + name));
            return s.Ausfuehren("INSERT INTO einstellung (schluessel, wert, beschreibung) VALUES (@s, @w, @b)",
                                ("@s", SerienGruppePrefix + name), ("@w", wert),
                                ("@b", "Eigene Gruppe für Serientermine (IDs der Mitarbeiter)"));
        });
    }

    /// <summary>Löscht eine eigene Gruppe.</summary>
    public void SerienGruppeLoeschen(string name) =>
        Schreiben(s => s.Ausfuehren("DELETE FROM einstellung WHERE schluessel = @s", ("@s", SerienGruppePrefix + name)));
}
