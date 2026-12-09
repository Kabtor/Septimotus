// =====================================================================
//  PlanerDatenbank.AbteilungEntfernen.cs – ganze Abteilung löschen (1.289)
// =====================================================================
//  Entscheidung Anwender 04.12.2026 ("Ja, mit Sicherungen"): Ein Admin darf
//  eine Abteilung samt Einträgen, Fahrzeugen, Geräten und Mitarbeitern löschen.
//  Sicherungen:
//    * Der Name der Abteilung muss zur Bestätigung eingetippt werden.
//    * Vorher eine Sicherung: alle gelöschten und geänderten Zeilen als
//      .json-Datei, bei SQLite zusätzlich eine Kopie der ganzen Datenbank.
//    * Alles in EINER Transaktion: geht etwas schief, bleibt alles, wie es war.
//    * Wer oder was auch woanders vorkommt, bleibt erhalten:
//        - Fahrzeuge/Geräte/Orgs, die Einträge anderer Abteilungen benutzen:
//          dann wird gar nichts gelöscht, die Meldung nennt sie.
//        - Mitarbeiter verlieren nur Standort und Rollen dieser Abteilung.
//          Wer danach nirgends mehr hingehört, bekommt "Austritt gestern"
//          (verschwindet aus dem Plan; ältere Einträge anderswo behalten den
//          Namen). Ganz gelöscht werden sie später mit der Löschfrist.
//  VBA-Vergleich: vor dem Löschen eines Blatts eine Kopie der Mappe speichern
//  und dann alle Zeilen mit dieser Abteilung in allen Blättern entfernen.
// =====================================================================

using System.IO;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

/// <summary>Ergebnis: wo die Sicherung liegt, wie viele Zeilen gelöscht/geändert wurden.</summary>
public record AbteilungEntfernenErgebnis(string Sicherung, string? DatenbankKopie, int Zeilen);

public partial class PlanerDatenbank
{
    /// <summary>Ordner für Sicherungen vor großen Löschungen (neben dem Fehlerprotokoll).</summary>
    public static string SicherungsOrdner => Path.Combine(Fehlerprotokoll.Ordner, "Sicherungen");

    /// <summary>Siehe oben. bestaetigung = der eingetippte Name, muss genau stimmen.</summary>
    public AbteilungEntfernenErgebnis AbteilungKomplettLoeschen(int id, string bestaetigung, int? benutzerId)
    {
        if (id == _einstellungen.AbteilungId)
            throw new InvalidOperationException("Die gerade gezeigte Abteilung kann man nicht löschen. Erst oben am Namen in eine andere umschalten.");
        if (LadeAbteilungen().Count <= 1) throw new InvalidOperationException("Die letzte Abteilung kann man nicht löschen.");
        string name = AbteilungName(id);
        if (name.Length == 0) throw new InvalidOperationException("Diese Abteilung gibt es nicht mehr.");
        if ((bestaetigung ?? "").Trim() != name)
            throw new InvalidOperationException($"Der eingetippte Name stimmt nicht mit „{name}“ überein. Es wurde nichts gelöscht.");

        const string ST = "(SELECT id FROM standort WHERE abteilung_id = @a)";
        const string PG = "(SELECT id FROM plangruppe WHERE abteilung_id = @a)";
        const string FZ = "(SELECT id FROM fahrzeug WHERE standort_id IN " + ST + ")";
        const string AR = "(SELECT id FROM ausruestung WHERE standort_id IN " + ST + ")";
        const string EIGENE = "(abteilung_id = @a OR standort_id IN " + ST + ")";      // Einträge dieser Abteilung
        const string FREMDE_E = "NOT (e.abteilung_id = @a OR (e.standort_id IS NOT NULL AND e.standort_id IN " + ST + "))";   // Eintrag e einer anderen Abteilung

        // 1) Hängt etwas aus ANDEREN Abteilungen an Fahrzeugen, Geräten oder Orgs von hier? Dann nichts tun.
        var blockiert = new List<string>();
        void Pruefen(string sql, string was) =>
            Abfrage(sql, r => blockiert.Add($"{was}: {Text(r, "name")}"), ("@a", id));
        Pruefen($"SELECT DISTINCT f.bezeichnung AS name FROM fahrzeug f JOIN einsatz e ON e.fahrzeug_id = f.id WHERE f.id IN {FZ} AND {FREMDE_E}", "Fahrzeug");
        Pruefen($"SELECT DISTINCT a.bezeichnung AS name FROM ausruestung a JOIN einsatz_ausruestung x ON x.ausruestung_id = a.id JOIN einsatz e ON e.id = x.einsatz_id WHERE a.id IN {AR} AND {FREMDE_E}", "Anhänger/Gerät");
        if (blockiert.Count > 0)
            throw new InvalidOperationException($"„{name}“ wird nicht gelöscht, weil andere Abteilungen das hier noch benutzen:\n\n" +
                                                string.Join("\n", blockiert.Distinct().Take(20)) +
                                                "\n\nErst dort austragen (oder das Fahrzeug/Gerät in eine andere Abteilung verschieben).");

        // 2) Vorher lesen, was es gibt (nicht mitten im Schreiben lesen)
        var tabellen = TabellenMitSpalten();
        bool Da(string t) => tabellen.Any(x => x.Tabelle.Equals(t, StringComparison.OrdinalIgnoreCase));
        bool Spalte(string t, string sp) => tabellen.FirstOrDefault(x => x.Tabelle.Equals(t, StringComparison.OrdinalIgnoreCase)).Spalten?.Contains(sp) == true;
        string gestern = Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today).AddDays(-1));

        // 3) Bei SQLite: Kopie der ganzen Datenbank (SQLite-Sicherungsfunktion, geht auch bei offener Datei)
        Directory.CreateDirectory(SicherungsOrdner);
        string stempel = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
        string dateiName = string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
        string? kopie = null;
        if (IstSqlite)
        {
            kopie = Path.Combine(SicherungsOrdner, $"vor_Abteilung_{dateiName}_loeschen_{stempel}.db");
            using var quelle = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = _einstellungen.SqliteDateiImBetrieb(), Pooling = false }.ToString());
            using var ziel = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = kopie, Pooling = false }.ToString());
            quelle.Open();
            ziel.Open();
            quelle.BackupDatabase(ziel);
        }

        // 4) Alles in einer Transaktion; jede gelöschte/geänderte Zeile kommt vorher in die Sicherung
        var sicherung = new Dictionary<string, List<Dictionary<string, object?>>>();
        string json = Path.Combine(SicherungsOrdner, $"Abteilung_{dateiName}_geloescht_{stempel}.json");
        int zeilen = 0;
        Schreiben(s =>
        {
            void Merken(string tabelle, string wo)
            {
                var alt = s.Zeilen($"SELECT * FROM {tabelle} WHERE {wo}", ("@a", id), ("@gestern", gestern));
                if (alt.Count == 0) return;
                if (!sicherung.TryGetValue(tabelle, out var liste)) sicherung[tabelle] = liste = new();
                liste.AddRange(alt);
                zeilen += alt.Count;
            }
            void Weg(string tabelle, string wo)
            {
                if (!Da(tabelle)) return;
                Merken(tabelle, wo);
                s.Ausfuehren($"DELETE FROM {tabelle} WHERE {wo}", ("@a", id));
            }
            void Aendern(string tabelle, string setzen, string wo)
            {
                if (!Da(tabelle)) return;
                Merken(tabelle, wo);
                s.Ausfuehren($"UPDATE {tabelle} SET {setzen} WHERE {wo}", ("@a", id), ("@gestern", gestern));
            }

            // Einträge samt Hervorhebungen, Geräten und Verlauf; Serien, die nur hier hingen
            const string EI = "(SELECT id FROM einsatz WHERE " + EIGENE + ")";
            s.Zeitlimit = 900;   // 1.478: große Abteilung auf Azure Basic
            Weg("einsatz_format", $"einsatz_id IN {EI}");
            Weg("einsatz_ausruestung", $"einsatz_id IN {EI} OR ausruestung_id IN {AR}");
            Weg("einsatz_verlauf", $"einsatz_id IN {EI}");
            Weg("uebernahme_zuordnung", "abteilung_id = @a");   // 1.478
            Aendern("einsatz", "vorgaenger_id = NULL", $"vorgaenger_id IN {EI} AND NOT {EIGENE}");
            var serien = s.Zeilen($"SELECT DISTINCT serientermin_id FROM einsatz WHERE {EIGENE} AND serientermin_id IS NOT NULL", ("@a", id))
                          .Select(z => Convert.ToInt32(z["serientermin_id"])).ToList();
            Weg("einsatz", EIGENE);
            if (serien.Count > 0)
                Weg("serientermin", $"id IN ({string.Join(",", serien)}) AND id NOT IN (SELECT serientermin_id FROM einsatz WHERE serientermin_id IS NOT NULL)");
            Weg("serientermin", $"(standort_id IN {ST} OR fahrzeug_id IN {FZ}) AND id NOT IN (SELECT serientermin_id FROM einsatz WHERE serientermin_id IS NOT NULL)");

            // Urlaub, Sperren, Aufträge, Rollen, Automatik dieser Abteilung
            if (Spalte("einsatz", "urlaubsantrag_id"))
                Aendern("einsatz", "urlaubsantrag_id = NULL", "urlaubsantrag_id IN (SELECT id FROM urlaubsantrag WHERE abteilung_id = @a)");
            Weg("urlaubsantrag", "abteilung_id = @a");
            Weg("urlaubssperre", $"abteilung_id = @a OR plangruppe_id IN {PG}");
            Weg("auftrag", "abteilung_id = @a");
            Weg("mitarbeiter_rolle", "abteilung_id = @a");
            Weg("wochen_automatik", "abteilung_id = @a");
            if (Da("aus_team_mitglied") && Da("aus_team"))
                Weg("aus_team_mitglied", "team_id IN (SELECT id FROM aus_team WHERE rotation_id IN (SELECT id FROM aus_rotation WHERE abteilung_id = @a))");
            if (Da("aus_team")) Weg("aus_team", "rotation_id IN (SELECT id FROM aus_rotation WHERE abteilung_id = @a)");
            Weg("aus_rotation", "abteilung_id = @a");
            // Orgs: unbenutzte weg, noch benutzte wandern in die gezeigte Abteilung (Orgs gelten ohnehin für alle)
            Weg("org", "abteilung_id = @a AND id NOT IN (SELECT org_id FROM einsatz WHERE org_id IS NOT NULL) " +
                       "AND id NOT IN (SELECT org_id FROM serientermin WHERE org_id IS NOT NULL)");
            Aendern("org", $"abteilung_id = {_einstellungen.AbteilungId}", "abteilung_id = @a");

            // Fahrzeuge und Geräte (erst inaktiv, sonst verbietet der Trigger das Löschen)
            Weg("fahrzeug_merkmal", $"fahrzeug_id IN {FZ}");
            Weg("ausruestung_fahrzeug", $"fahrzeug_id IN {FZ} OR ausruestung_id IN {AR}");
            var fz = s.Zeilen($"SELECT id FROM fahrzeug WHERE standort_id IN {ST}", ("@a", id)).Select(z => Convert.ToInt32(z["id"])).ToList();
            var ar = s.Zeilen($"SELECT id FROM ausruestung WHERE standort_id IN {ST}", ("@a", id)).Select(z => Convert.ToInt32(z["id"])).ToList();
            if (fz.Count > 0)
            {
                string liste = string.Join(",", fz);
                Merken("fahrzeug", $"id IN ({liste})");
                s.Ausfuehren($"UPDATE fahrzeug SET aktiv = 0 WHERE id IN ({liste})");
                s.Ausfuehren($"DELETE FROM fahrzeug WHERE id IN ({liste})");
            }
            if (ar.Count > 0)
            {
                string liste = string.Join(",", ar);
                Merken("ausruestung", $"id IN ({liste})");
                s.Ausfuehren($"UPDATE ausruestung SET aktiv = 0 WHERE id IN ({liste})");
                s.Ausfuehren($"DELETE FROM ausruestung WHERE id IN ({liste})");
            }

            // Mitarbeiter: Standorte hier weg; wer danach nirgends mehr hingehört, tritt gestern aus
            var leute = s.Zeilen($"SELECT DISTINCT mitarbeiter_id FROM mitarbeiter_standort WHERE standort_id IN {ST}", ("@a", id))
                         .Select(z => Convert.ToInt32(z["mitarbeiter_id"])).ToList();
            Weg("mitarbeiter_standort", $"standort_id IN {ST}");
            if (leute.Count > 0)
                Aendern("mitarbeiter", "gueltig_bis = @gestern",
                        $"id IN ({string.Join(",", leute)}) AND (gueltig_bis IS NULL OR gueltig_bis > @gestern) " +
                        "AND NOT EXISTS (SELECT 1 FROM mitarbeiter_standort ms WHERE ms.mitarbeiter_id = mitarbeiter.id) " +
                        "AND NOT EXISTS (SELECT 1 FROM mitarbeiter_rolle mr WHERE mr.mitarbeiter_id = mitarbeiter.id)");

            // Standorte, Plangruppen, Infozeilen, Zähler, Abteilung
            Aendern("rolle", "plangruppe_id = NULL", $"plangruppe_id IN {PG}");
            Weg("infozeile", $"plangruppe_id IN {PG}");
            Weg("rolle_plangruppe", $"abteilung_id = @a OR plangruppe_id IN {PG}");
            if (Spalte("sitzung", "zeile_standort_id"))
                s.Ausfuehren($"UPDATE sitzung SET zeile_standort_id = NULL WHERE zeile_standort_id IN {ST}", ("@a", id));

            // Zum Schluss: hängt noch irgendetwas dran (z. B. eine Tabelle, die es hier noch nicht gab)? Dann alles zurück.
            var rest = AbteilungBenutzt(tabellen, sql => Convert.ToInt32(s.Wert(sql, ("@a", id))));
            if (rest.Count > 0)
                throw new InvalidOperationException($"„{name}“ wurde nicht gelöscht, weil noch etwas daran hängt:\n\n" + string.Join("\n", rest) +
                                                    "\n\nEs ist nichts verändert.");
            Weg("plangruppe", "abteilung_id = @a");
            Weg("standort", "abteilung_id = @a");
            if (Da("aenderung")) s.Ausfuehren("DELETE FROM aenderung WHERE abteilung_id = @a", ("@a", id));
            Weg("abteilung", "id = @a");

            // Sicherung schreiben, BEVOR bestätigt wird: klappt das nicht, bleibt alles, wie es war
            File.WriteAllText(json, JsonSerializer.Serialize(new
            {
                Abteilung = name, AbteilungId = id, Zeitpunkt = DateTime.Now, Von = benutzerId,
                Hinweis = "Sicherung vor dem Löschen der Abteilung: alle gelöschten und geänderten Zeilen im Zustand VORHER.",
                Tabellen = sicherung
            }, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));   // Umlaute lesbar
            return 0;
        });
        _mehrere = null;
        return new AbteilungEntfernenErgebnis(json, kopie, zeilen);
    }
}
