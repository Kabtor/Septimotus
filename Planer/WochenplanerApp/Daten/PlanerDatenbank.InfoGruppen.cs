// =====================================================================
//  PlanerDatenbank.InfoGruppen.cs – Infos auch für Gruppen ohne Standort (1.534)
// =====================================================================
//  Wunsch Anwender 13.12.2026: Serientermine (und Infos) nicht nur in den
//  Infozeilen von MM, BIE, SMÜ, sondern auch bei Rollen-Gruppen wie
//  Ausbildung, Steuerung, SB – zeitlich begrenzt, ohne feste Infozeile.
//
//  Infos hängen im Planer an einem Standort (einsatz.standort_id). Darum
//  bekommt jede Gruppe ohne Standort einen eigenen, versteckten
//  „Info-Standort“ (standort.nur_info = 1). Niemand gehört zu ihm, er
//  erscheint nicht bei Mitarbeitern, Fahrzeugen, Anhängern; nur die Gruppe
//  nutzt ihn für ihre Infos. Der Haken „Infozeile“ der Gruppe ist dabei
//  aus: Die Zeile erscheint nur an Tagen, an denen etwas drinsteht.
//  VBA-Vergleich: eine unsichtbare Hilfsspalte, an die man Notizen hängt.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Spalte standort.nur_info anlegen (aus SchemaErgaenzen).</summary>
    private List<string> InfoGruppenSchemaBefehle()
    {
        var neu = new List<string>();
        if (TabelleDa("standort") && !SpaltenVon("standort").Contains("nur_info"))
            neu.Add("ALTER TABLE standort ADD nur_info BIT NOT NULL DEFAULT 0");
        return neu;
    }

    private bool HatInfoStandorte => TabelleDa("standort") && SpaltenVon("standort").Contains("nur_info")
                                     && SpaltenVon("plangruppe").Contains("infozeile");

    /// <summary>
    /// Jede aktive Gruppe ohne Standort bekommt ihren Info-Standort (Name der Gruppe + " (Info)").
    /// Rückgabe: true = etwas angelegt. Nur lesen / alte Datenbank: tut nichts.
    /// </summary>
    public bool InfoStandorteSicherstellen()
    {
        if (_einstellungen.NurLesen || !HatInfoStandorte) return false;
        var ohne = new List<(int Id, string Name)>();
        Abfrage("SELECT id, name FROM plangruppe WHERE abteilung_id = @a AND aktiv = 1 AND standort_id IS NULL",
                r => ohne.Add((Zahl(r, "id")!.Value, Text(r, "name") ?? "")), ("@a", _einstellungen.AbteilungId));
        if (ohne.Count == 0) return false;
        return Schreiben(s =>
        {
            foreach (var (id, name) in ohne)
            {
                string stName = (name.Length > 40 ? name[..40] : name) + " (Info)";
                object? da = s.Wert("SELECT id FROM standort WHERE abteilung_id = @a AND name = @n",
                                    ("@a", _einstellungen.AbteilungId), ("@n", stName));
                int standortId = da is null or DBNull
                    ? Convert.ToInt32(s.Wert($"INSERT INTO standort (abteilung_id, name, nur_info) VALUES (@a, @n, 1); {NeueIdSql}",
                                             ("@a", _einstellungen.AbteilungId), ("@n", stName)))
                    : Convert.ToInt32(da);
                s.Ausfuehren("UPDATE standort SET nur_info = 1, aktiv = 1 WHERE id = @s", ("@s", standortId));
                // Haken „Infozeile“ aus: keine leere Zeile jeden Tag, nur wenn etwas drinsteht
                s.Ausfuehren("UPDATE plangruppe SET standort_id = @s, infozeile = 0 WHERE id = @id", ("@s", standortId), ("@id", id));
            }
            return true;
        });
    }
}
