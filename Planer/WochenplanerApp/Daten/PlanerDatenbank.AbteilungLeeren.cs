// =====================================================================
//  PlanerDatenbank.AbteilungLeeren.cs – Abteilung leeren, Hülle bleibt (1.475)
// =====================================================================
//  Für einen Neuanfang, z. B. vor dem Übernehmen aus Excel: Einträge,
//  Fahrzeuge, Geräte und Mitarbeiter einer Abteilung kommen weg. Die
//  Abteilung selbst bleibt mit Standorten, Plangruppen, Einstellungen,
//  Rollen, Orgs und Plugins.
//  Sicherungen wie bei "Abteilung komplett löschen" (AbteilungEntfernen.cs):
//    * Name der Abteilung zur Bestätigung eintippen.
//    * Vorher JSON-Sicherung aller gelöschten/geänderten Zeilen, bei SQLite
//      zusätzlich eine Kopie der ganzen Datenbank.
//    * Alles in EINER Transaktion.
//  Was stehen bleibt (und im Ergebnis genannt wird):
//    * Mitarbeiter mit Windows-Anmeldung (windows_user) samt Standort,
//      Rollen und Fähigkeiten – sonst wären z. B. die Admin-Rechte weg.
//      Ihre Einträge und Bereitschaften werden trotzdem gelöscht.
//    * Mitarbeiter, Fahrzeuge und Geräte, auf die noch etwas AUSSERHALB
//      dieser Abteilung zeigt (Eintrag einer anderen Abteilung, Standort
//      dort ...): Sie verlieren nur Standort und Rollen hier; wer danach
//      nirgends mehr hingehört, tritt "gestern" aus.
//  VBA-Vergleich: wie alle Zeilen unterhalb der Überschriften in den
//  Blättern löschen, die Blätter und Überschriften aber stehen lassen.
// =====================================================================

using System.IO;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

/// <summary>Ergebnis von AbteilungLeeren: Sicherung, gelöschte Zeilen und was bewusst stehen blieb.</summary>
public record AbteilungLeerenErgebnis(
    string Sicherung, string? DatenbankKopie, int Zeilen,
    int Eintraege, int Mitarbeiter, int Fahrzeuge, int Geraete,
    IReadOnlyList<string> BenutzerBehalten, IReadOnlyList<string> AnderswoBenutzt);

public partial class PlanerDatenbank
{
    /// <summary>Siehe oben. bestaetigung = der eingetippte Name der Abteilung, muss genau stimmen.</summary>
    public AbteilungLeerenErgebnis AbteilungLeeren(int id, string bestaetigung, int? benutzerId)
    {
        string name = AbteilungName(id);
        if (name.Length == 0) throw new InvalidOperationException("Diese Abteilung gibt es nicht mehr.");
        if ((bestaetigung ?? "").Trim() != name)
            throw new InvalidOperationException($"Der eingetippte Name stimmt nicht mit „{name}“ überein. Es wurde nichts gelöscht.");

        const string ST = "(SELECT id FROM standort WHERE abteilung_id = @a)";
        const string EIGENE = "(abteilung_id = @a OR standort_id IN " + ST + ")";      // Einträge dieser Abteilung
        const string EI = "(SELECT id FROM einsatz WHERE " + EIGENE + ")";

        // Vorher lesen (nicht mitten im Schreiben): Tabellen, Spalten und wer auf wen zeigt
        var tabellen = TabellenMitSpalten();
        bool Da(string t) => tabellen.Any(x => x.Tabelle.Equals(t, StringComparison.OrdinalIgnoreCase));
        bool Spalte(string t, string sp) => tabellen.FirstOrDefault(x => x.Tabelle.Equals(t, StringComparison.OrdinalIgnoreCase)).Spalten?.Contains(sp) == true;
        var aufMitarbeiter = VerweiseAuf("mitarbeiter", tabellen);
        var aufFahrzeug = VerweiseAuf("fahrzeug", tabellen);
        var aufGeraet = VerweiseAuf("ausruestung", tabellen);
        string gestern = Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today).AddDays(-1));

        var (json, kopie) = SicherungVorbereiten(name, "leeren");
        var sicherung = new Dictionary<string, List<Dictionary<string, object?>>>();
        int zeilen = 0, eintraege = 0;
        var behalten = new List<string>();
        var anderswo = new List<string>();
        int mitarbeiterWeg = 0, fahrzeugeWeg = 0, geraeteWeg = 0;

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
            int Weg(string tabelle, string wo)
            {
                if (!Da(tabelle)) return 0;
                Merken(tabelle, wo);
                return s.Ausfuehren($"DELETE FROM {tabelle} WHERE {wo}", ("@a", id));
            }
            void Aendern(string tabelle, string setzen, string wo)
            {
                if (!Da(tabelle)) return;
                Merken(tabelle, wo);
                s.Ausfuehren($"UPDATE {tabelle} SET {setzen} WHERE {wo}", ("@a", id), ("@gestern", gestern));
            }
            List<int> Ids(string sql) => s.Zeilen(sql, ("@a", id)).Select(z => Convert.ToInt32(z.Values.First())).ToList();

            // Wer gehört hierher (Standort in dieser Abteilung)? Wer davon meldet sich an (bleibt)?
            var leute = Ids($"SELECT DISTINCT mitarbeiter_id FROM mitarbeiter_standort WHERE standort_id IN {ST}");
            var anmelder = Ids($"""
                SELECT DISTINCT m.id FROM mitarbeiter m
                WHERE m.windows_user IS NOT NULL AND m.windows_user <> ''
                  AND (m.id IN (SELECT mitarbeiter_id FROM mitarbeiter_standort WHERE standort_id IN {ST})
                       OR m.id IN (SELECT mitarbeiter_id FROM mitarbeiter_rolle WHERE abteilung_id = @a))
                """).ToHashSet();
            foreach (var z in s.Zeilen($"SELECT anzeigename FROM mitarbeiter WHERE id IN ({IdListeOderNull(anmelder)}) ORDER BY anzeigename"))
                behalten.Add(Convert.ToString(z["anzeigename"]) ?? "");

            s.Zeitlimit = 900;   // 1.478: zehntausende Einträge löschen dauert auf Azure Basic länger als 30 s
            // 1) Einträge samt Hervorhebungen, Geräten und Verlauf; Serien; Bereitschaft; Urlaubsanträge
            Weg("einsatz_format", $"einsatz_id IN {EI}");
            Weg("einsatz_ausruestung", $"einsatz_id IN {EI}");
            Weg("einsatz_verlauf", $"einsatz_id IN {EI}");
            Weg("uebernahme_zuordnung", "abteilung_id = @a");   // 1.478: Gedächtnis des Abgleichs, sonst kämen gelöschte Einträge nie wieder
            Aendern("einsatz", "vorgaenger_id = NULL", $"vorgaenger_id IN {EI} AND NOT {EIGENE}");
            var serien = Ids($"SELECT DISTINCT serientermin_id FROM einsatz WHERE {EIGENE} AND serientermin_id IS NOT NULL");
            eintraege = Weg("einsatz", EIGENE);
            if (serien.Count > 0)
                Weg("serientermin", $"id IN ({IdListe(serien)}) AND id NOT IN (SELECT serientermin_id FROM einsatz WHERE serientermin_id IS NOT NULL)");
            Weg("serientermin", $"(standort_id IN {ST} OR mitarbeiter_id IN (SELECT mitarbeiter_id FROM mitarbeiter_standort WHERE standort_id IN {ST})) " +
                                "AND id NOT IN (SELECT serientermin_id FROM einsatz WHERE serientermin_id IS NOT NULL)");
            Weg("bereitschaft", $"mitarbeiter_id IN (SELECT mitarbeiter_id FROM mitarbeiter_standort WHERE standort_id IN {ST})");
            if (Spalte("einsatz", "urlaubsantrag_id"))
                Aendern("einsatz", "urlaubsantrag_id = NULL", "urlaubsantrag_id IN (SELECT id FROM urlaubsantrag WHERE abteilung_id = @a)");
            Weg("urlaubsantrag", "abteilung_id = @a");
            Weg("wochen_automatik", "abteilung_id = @a");
            // 1.525: faire Verteilung (Mitglieder, Teamregeln, Nachjustieren); die Einstellungen bleiben wie die Hülle
            Weg("verteilung_mitglied", "abteilung_id = @a");
            Weg("verteilung_regel", "abteilung_id = @a");
            Weg("verteilung_konto", "abteilung_id = @a");

            // 2) Geräte und Fahrzeuge: nur die, auf die sonst nichts mehr zeigt
            //    (erst inaktiv, sonst verbietet der Trigger das Löschen)
            void GeraeteOderFahrzeuge(string tabelle, List<(string Tabelle, string Spalte)> verweise, string[] eigene, ref int anzahl)
            {
                var alle = Ids($"SELECT id FROM {tabelle} WHERE standort_id IN {ST}");
                if (alle.Count == 0) return;
                var benutzt = Benutzt(s, verweise.Where(v => !eigene.Contains(v.Tabelle, StringComparer.OrdinalIgnoreCase)), alle);
                foreach (var z in s.Zeilen($"SELECT bezeichnung FROM {tabelle} WHERE id IN ({IdListeOderNull(benutzt)})"))
                    anderswo.Add((tabelle == "fahrzeug" ? "Fahrzeug: " : "Gerät: ") + z["bezeichnung"]);
                var loeschbar = alle.Where(i => !benutzt.Contains(i)).ToList();
                if (loeschbar.Count == 0) return;
                string liste = IdListe(loeschbar);
                foreach (var t in eigene)
                    foreach (var v in verweise.Where(v => v.Tabelle.Equals(t, StringComparison.OrdinalIgnoreCase)))
                        Weg(v.Tabelle, $"{v.Spalte} IN ({liste})");
                Merken(tabelle, $"id IN ({liste})");
                s.Ausfuehren($"UPDATE {tabelle} SET aktiv = 0 WHERE id IN ({liste})");
                anzahl = s.Ausfuehren($"DELETE FROM {tabelle} WHERE id IN ({liste})");
            }
            GeraeteOderFahrzeuge("ausruestung", aufGeraet, new[] { "ausruestung_fahrzeug" }, ref geraeteWeg);
            GeraeteOderFahrzeuge("fahrzeug", aufFahrzeug, new[] { "fahrzeug_merkmal", "ausruestung_fahrzeug" }, ref fahrzeugeWeg);

            // 3) Mitarbeiter (ohne Anmeldung): Standort und Rollen hier weg; zeigt sonst nichts mehr auf sie, ganz weg
            var weg = leute.Where(m => !anmelder.Contains(m)).ToList();
            Weg("mitarbeiter_rolle", "abteilung_id = @a AND mitarbeiter_id NOT IN " +
                                     "(SELECT id FROM mitarbeiter WHERE windows_user IS NOT NULL AND windows_user <> '')");
            if (weg.Count > 0)
            {
                string liste = IdListe(weg);
                Weg("mitarbeiter_standort", $"standort_id IN {ST} AND mitarbeiter_id IN ({liste})");
                string[] eigene = { "mitarbeiter_qualifikation", "zaehler_korrektur", "aus_team_mitglied" };
                var benutzt = Benutzt(s, aufMitarbeiter.Where(v => !(eigene.Contains(v.Tabelle, StringComparer.OrdinalIgnoreCase) && v.Spalte == "mitarbeiter_id")), weg);
                foreach (var z in s.Zeilen($"SELECT anzeigename FROM mitarbeiter WHERE id IN ({IdListeOderNull(benutzt)}) ORDER BY anzeigename"))
                    anderswo.Add("Mitarbeiter: " + z["anzeigename"]);
                var loeschbar = weg.Where(m => !benutzt.Contains(m)).ToList();
                if (loeschbar.Count > 0)
                {
                    string l = IdListe(loeschbar);
                    foreach (var t in eigene) Weg(t, $"mitarbeiter_id IN ({l})");
                    mitarbeiterWeg = Weg("mitarbeiter", $"id IN ({l})");
                }
                if (benutzt.Count > 0)
                    Aendern("mitarbeiter", "gueltig_bis = @gestern",
                            $"id IN ({IdListe(benutzt)}) AND (gueltig_bis IS NULL OR gueltig_bis > @gestern) " +
                            "AND NOT EXISTS (SELECT 1 FROM mitarbeiter_standort ms WHERE ms.mitarbeiter_id = mitarbeiter.id) " +
                            "AND NOT EXISTS (SELECT 1 FROM mitarbeiter_rolle mr WHERE mr.mitarbeiter_id = mitarbeiter.id)");
            }

            // Sicherung schreiben, BEVOR bestätigt wird: klappt das nicht, bleibt alles, wie es war
            SicherungSchreiben(json, name, id, benutzerId,
                               "Sicherung vor dem Leeren der Abteilung: alle gelöschten und geänderten Zeilen im Zustand VORHER.", sicherung);
            return 0;
        });
        _mehrere = null;
        return new AbteilungLeerenErgebnis(json, kopie, zeilen, eintraege, mitarbeiterWeg, fahrzeugeWeg, geraeteWeg, behalten, anderswo);
    }

    /// <summary>"1,2,3" oder "NULL" (für IN (...) mit leerer Liste).</summary>
    private static string IdListeOderNull(IEnumerable<int> ids)
    {
        string s = IdListe(ids);
        return s.Length == 0 ? "NULL" : s;
    }

    /// <summary>Welche dieser Ids kommen in einer der Spalten vor? (je Spalte und 200 Ids ein Befehl)</summary>
    private static HashSet<int> Benutzt(Schreiber s, IEnumerable<(string Tabelle, string Spalte)> verweise, IReadOnlyList<int> ids)
    {
        var benutzt = new HashSet<int>();
        foreach (var (t, sp) in verweise)
            foreach (var teil in ids.Chunk(Stueck))
                foreach (var z in s.Zeilen($"SELECT DISTINCT {sp} AS id FROM {t} WHERE {sp} IN ({IdListe(teil)})"))
                    if (z["id"] != null) benutzt.Add(Convert.ToInt32(z["id"]));
        return benutzt;
    }

    /// <summary>
    /// Welche Spalten welcher Tabellen zeigen auf diese Tabelle? Aus den Fremdschlüsseln der Datenbank und,
    /// zur Sicherheit, nach dem Namen (mitarbeiter_id, *_von_id ...), falls ein Fremdschlüssel fehlt.
    /// Sitzung und Verlauf zählen nicht (nur Protokoll, ohne Fremdschlüssel).
    /// </summary>
    private List<(string Tabelle, string Spalte)> VerweiseAuf(string ziel, List<(string Tabelle, HashSet<string> Spalten)> tabellen)
    {
        var ergebnis = new HashSet<(string, string)>();
        try
        {
            Abfrage(IstSqlite
                    ? "SELECT m.name AS t, p.\"from\" AS s FROM sqlite_master m JOIN pragma_foreign_key_list(m.name) p " +
                      "WHERE m.type = 'table' AND lower(p.\"table\") = @z"
                    : "SELECT OBJECT_NAME(fk.parent_object_id) AS t, COL_NAME(fk.parent_object_id, fk.parent_column_id) AS s " +
                      "FROM sys.foreign_key_columns fk WHERE fk.referenced_object_id = OBJECT_ID(@z)",
                    r => ergebnis.Add((Text(r, "t") ?? "", Text(r, "s") ?? "")), ("@z", ziel));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        foreach (var (t, spalten) in tabellen)
            foreach (var sp in spalten)
            {
                bool passt = ziel switch
                {
                    "mitarbeiter" => sp == "mitarbeiter_id" || sp.EndsWith("_mitarbeiter_id") || sp.EndsWith("_von_id") || sp == "primaerer_fahrer_id",
                    _ => sp == ziel + "_id"
                };
                if (passt) ergebnis.Add((t, sp));
            }
        var ohne = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ziel, "sitzung", "einsatz_verlauf" };
        var da = tabellen.ToDictionary(x => x.Tabelle, x => x.Spalten, StringComparer.OrdinalIgnoreCase);
        return ergebnis.Where(v => v.Item1.Length > 0 && !ohne.Contains(v.Item1) && da.TryGetValue(v.Item1, out var sp) && sp.Contains(v.Item2))
                       .Select(v => (v.Item1, v.Item2)).Distinct().ToList();
    }

    /// <summary>
    /// Dateinamen der Sicherung festlegen und bei SQLite gleich eine Kopie der ganzen Datenbank anlegen
    /// (SQLite-Sicherungsfunktion, geht auch bei offener Datei). art z. B. "leeren".
    /// </summary>
    private (string Json, string? Kopie) SicherungVorbereiten(string abteilung, string art)
    {
        Directory.CreateDirectory(SicherungsOrdner);
        string stempel = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
        string dateiName = string.Concat(abteilung.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
        string? kopie = null;
        if (IstSqlite)
        {
            kopie = Path.Combine(SicherungsOrdner, $"vor_Abteilung_{dateiName}_{art}_{stempel}.db");
            using var quelle = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = _einstellungen.SqliteDateiImBetrieb(), Pooling = false }.ToString());
            using var ziel = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = kopie, Pooling = false }.ToString());
            quelle.Open();
            ziel.Open();
            quelle.BackupDatabase(ziel);
        }
        return (Path.Combine(SicherungsOrdner, $"Abteilung_{dateiName}_{art}_{stempel}.json"), kopie);
    }

    /// <summary>Gesicherte Zeilen als lesbare JSON-Datei (Umlaute bleiben lesbar).</summary>
    private static void SicherungSchreiben(string json, string abteilung, int id, int? benutzerId, string hinweis,
                                           Dictionary<string, List<Dictionary<string, object?>>> tabellen) =>
        File.WriteAllText(json, JsonSerializer.Serialize(new
        {
            Abteilung = abteilung, AbteilungId = id, Zeitpunkt = DateTime.Now, Von = benutzerId,
            Hinweis = hinweis, Tabellen = tabellen
        }, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
}
