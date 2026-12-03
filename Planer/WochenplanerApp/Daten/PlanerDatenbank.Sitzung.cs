// =====================================================================
//  PlanerDatenbank.Sitzung.cs – wer steht gerade wo? (Mehrnutzer, 1.174)
// =====================================================================
//  Wunsch 30.11.2026: wie in Excel mit mehreren Bearbeitern sehen, in
//  welcher Zelle andere gerade stehen, und Änderungen anderer automatisch
//  nachladen.
//  * Tabelle sitzung: je offenem Planer-Fenster eine Zeile. Das Fenster
//    meldet alle paar Sekunden, wo der Cursor steht (zuletzt = Uhrzeit).
//    Zeilen, die länger als 20 Sekunden nicht gemeldet wurden, gelten als weg.
//  * WochenStand: Anzahl und letzte Änderung der Einträge einer Woche.
//    Ändert sich das, hat jemand etwas geändert -> neu laden.
//  VBA-Vergleich: wie ein Blatt "Wer ist drin", in das jede Mappe alle paar
//  Sekunden ihre aktive Zelle schreibt.
// =====================================================================

using System.IO;

namespace Wochenplaner.Daten;

/// <summary>Wo ein anderer gerade steht.</summary>
public sealed record FremdeSitzung(string Schluessel, int? MitarbeiterId, string Name, DateOnly? Datum, int? EinsatzId,
                                   int? ZeileMitarbeiterId, int? ZeileStandortId, string? Feld, bool Bearbeitet,
                                   string? Entwurf = null);   // 1.241: was er gerade tippt (noch nicht gespeichert)

public partial class PlanerDatenbank
{
    // -----------------------------------------------------------------
    //  1.251: "wer ist wo" in einer eigenen kleinen Datei
    // -----------------------------------------------------------------
    //  Jedes offene Fenster schreibt alle paar Sekunden, wo es steht. Bei
    //  SQLite sperrt jedes Schreiben die GANZE Datei, und alle anderen
    //  müssen danach ihren Lese-Speicher wegwerfen. Auf dem Netzlaufwerk
    //  machte das jede Abfrage 0,3–1,5 s langsam (Messprotokoll 02.12.2026).
    //  Darum liegt die Tabelle sitzung bei SQLite jetzt in einer zweiten
    //  Datei daneben: <name>_anwesend.db. Die eigentlichen Daten bleiben
    //  ungestört. (SQL Server sperrt nur Zeilen, dort bleibt alles in einer
    //  Datenbank.)
    //  VBA-Vergleich: wie ein eigenes kleines Blatt "Wer ist drin" in einer
    //  eigenen Mappe, damit die große Mappe nicht ständig gespeichert wird.
    // -----------------------------------------------------------------
    private readonly AsyncLocal<bool> _inSitzungsdatei = new();
    private static readonly HashSet<string> _sitzungsdateiAngelegt = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Gibt es für diese Datenbank eine eigene Sitzungsdatei? (nur SQLite als Datei)</summary>
    private bool MitSitzungsdatei => IstSqlite;

    /// <summary>Pfad der Sitzungsdatei: neben der Datenbank, Name mit "_anwesend".</summary>
    public string SitzungsdateiPfad
    {
        get
        {
            string db = _einstellungen.SqliteDateiImBetrieb();
            return Path.Combine(Path.GetDirectoryName(db) ?? "", Path.GetFileNameWithoutExtension(db) + "_anwesend.db");
        }
    }

    /// <summary>Alles bis zum Dispose läuft über die Sitzungsdatei (legt sie beim ersten Mal an).</summary>
    private IDisposable? Sitzungsdatei()
    {
        if (!MitSitzungsdatei || _inSitzungsdatei.Value) return null;
        _inSitzungsdatei.Value = true;
        var zurueck = new Zuruecksetzen(() => _inSitzungsdatei.Value = false);
        try
        {
            string pfad = SitzungsdateiPfad;
            bool angelegt;
            lock (_sitzungsdateiAngelegt) angelegt = _sitzungsdateiAngelegt.Contains(pfad);
            if (!angelegt && !_einstellungen.NurLesen)
            {
                Schreiben(s =>
                {
                    s.Ausfuehren(SitzungTabelleSql.Replace("CREATE TABLE sitzung", "CREATE TABLE IF NOT EXISTS sitzung"));
                    return 0;
                });
                lock (_sitzungsdateiAngelegt) _sitzungsdateiAngelegt.Add(pfad);
            }
        }
        catch { zurueck.Dispose(); throw; }
        return zurueck;
    }

    private const string SitzungTabelleSql = """
            CREATE TABLE sitzung (
                schluessel          NVARCHAR(200) NOT NULL PRIMARY KEY,   -- Rechner|Windows-Benutzer|Fenster
                mitarbeiter_id      INT NULL,
                name                NVARCHAR(100) NOT NULL,
                datum               DATE NULL,                           -- Tag der Zeile mit dem Cursor
                einsatz_id          INT NULL,                            -- Eintrag mit dem Cursor (leere Zeile: NULL)
                zeile_mitarbeiter_id INT NULL,                           -- leere Zeile: Person
                zeile_standort_id   INT NULL,                            -- leere Infozeile: Standort
                feld                NVARCHAR(40) NULL,                   -- Spalte (Feldname im Programm)
                bearbeitet          INT NOT NULL DEFAULT 0,              -- 1 = tippt gerade
                zuletzt             DATETIME NOT NULL,
                entwurf             NVARCHAR(500) NULL)                  -- 1.241: was gerade getippt wird
            """;

    /// <summary>Tabelle sitzung anlegen (aus SchemaErgaenzen).</summary>
    private List<string> SitzungSchemaErgaenzen()
    {
        var neu = new List<string>();
        HashSet<string> spalten;
        try { spalten = SpaltenVon("sitzung"); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); spalten = new(); }
        if (spalten.Count > 0)
        {
            // 1.241: Live mitlesen. Ältere Programmversionen lassen die Spalte einfach leer.
            if (!spalten.Contains("entwurf", StringComparer.OrdinalIgnoreCase))
                neu.Add("ALTER TABLE sitzung ADD entwurf NVARCHAR(500) NULL");
            return neu;
        }
        neu.Add(SitzungTabelleSql);
        return neu;
    }

    /// <summary>Gibt es die Tabelle sitzung? (ältere Datenbank nur lesen: nein)</summary>
    public bool HatSitzung
    {
        get
        {
            try { using (Sitzungsdatei()) return SpaltenVon("sitzung").Count > 0; }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
        }
    }

    private bool? _hatEntwurfSpalte;
    /// <summary>1.241: Hat die Tabelle sitzung schon die Spalte entwurf? (einmal nachsehen, dann merken)</summary>
    private bool HatEntwurfSpalte
    {
        get
        {
            if (_hatEntwurfSpalte is bool b) return b;
            try { using (Sitzungsdatei()) _hatEntwurfSpalte = SpaltenVon("sitzung").Contains("entwurf", StringComparer.OrdinalIgnoreCase); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
            return _hatEntwurfSpalte.Value;
        }
    }

    /// <summary>1.241: Einstellung "live_mitlesen" (ja/nein, Standard ja). Wird jede Minute neu gelesen.</summary>
    public bool LiveMitlesen
    {
        get
        {
            if (DateTime.Now - _liveGelesen < TimeSpan.FromMinutes(1)) return _live;
            _liveGelesen = DateTime.Now;
            try
            {
                _live = !LadeEinstellungswerte().TryGetValue("live_mitlesen", out var w)
                        || !((w ?? "").Trim().ToLowerInvariant() is "nein" or "0" or "aus" or "false");
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            return _live;
        }
    }
    private bool _live = true;

    /// <summary>1.280: Einstellung "gleichzeitig_fragen" (ja/nein, Standard ja), siehe HauptFenster.NeuTrotzFremdemEintrag.</summary>
    public bool GleichzeitigFragen
    {
        get
        {
            try
            {
                return !LadeEinstellungswerte().TryGetValue("gleichzeitig_fragen", out var w)
                       || !((w ?? "").Trim().ToLowerInvariant() is "nein" or "0" or "aus" or "false");
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return true; }
        }
    }
    private DateTime _liveGelesen = DateTime.MinValue;

    /// <summary>Eigene Position melden (Zeile anlegen oder aktualisieren).</summary>
    public void SitzungMelden(string schluessel, int? mitarbeiterId, string name, DateOnly? datum, int? einsatzId,
                              int? zeileMitarbeiterId, int? zeileStandortId, string? feld, bool bearbeitet,
                              string? entwurf = null)
    {
        // 1.241: Entwurf nur mitschicken, wenn es die Spalte gibt (Datenbank schon nachgerüstet)
        bool mitEntwurf = HatEntwurfSpalte;
        if (entwurf is { Length: > 500 }) entwurf = entwurf[..500];
        var p = new (string, object?)[]
        {
            ("@s", schluessel), ("@m", mitarbeiterId), ("@n", name),
            ("@d", datum is { } d ? Datumshilfe.FuerDatenbank(d) : null), ("@e", einsatzId),
            ("@zm", zeileMitarbeiterId), ("@zs", zeileStandortId), ("@f", feld), ("@b", bearbeitet ? 1 : 0),
            ("@w", bearbeitet ? entwurf : null)
        };
        string wSetzen = mitEntwurf ? ", entwurf = @w" : "";
        string wSpalte = mitEntwurf ? ", entwurf" : "";
        string wWert = mitEntwurf ? ", @w" : "";
        using var datei = Sitzungsdatei();   // 1.251
        Schreiben(s =>
        {
            int n = s.Ausfuehren($"""
                UPDATE sitzung SET mitarbeiter_id = @m, name = @n, datum = @d, einsatz_id = @e, zeile_mitarbeiter_id = @zm,
                                   zeile_standort_id = @zs, feld = @f, bearbeitet = @b, zuletzt = {DbJetzt}{wSetzen}
                WHERE schluessel = @s
                """, p);
            if (n == 0)
                s.Ausfuehren($"""
                    INSERT INTO sitzung (schluessel, mitarbeiter_id, name, datum, einsatz_id, zeile_mitarbeiter_id,
                                         zeile_standort_id, feld, bearbeitet, zuletzt{wSpalte})
                    VALUES (@s, @m, @n, @d, @e, @zm, @zs, @f, @b, {DbJetzt}{wWert})
                    """, p);
            return 0;
        });
    }

    /// <summary>Fenster zu: eigene Zeile löschen, dazu alte Zeilen (älter als ein Tag) aufräumen.</summary>
    public void SitzungAbmelden(string schluessel)
    {
        using var datei = Sitzungsdatei();   // 1.251
        Schreiben(s =>
        {
            s.Ausfuehren("DELETE FROM sitzung WHERE schluessel = @s", ("@s", schluessel));
            s.Ausfuehren($"DELETE FROM sitzung WHERE zuletzt < {DbVorSekunden(86400)}");
            return 0;
        });
    }

    /// <summary>
    /// 1.247: ALLE, die in den letzten 20 Sekunden gemeldet haben (jede Woche, auch ohne Zelle, auch die
    /// eigenen Fenster). Für die Anzahl "anwesend" und die Liste im Statusfenster. Das Fenster filtert
    /// daraus selbst die anderen in der angezeigten Woche (eine Abfrage statt zwei).
    /// </summary>
    public List<FremdeSitzung> AnwesendeSitzungen()
    {
        var liste = new List<FremdeSitzung>();
        bool mitEntwurf = HatEntwurfSpalte;
        using var datei = Sitzungsdatei();   // 1.251
        Abfrage($"""
            SELECT schluessel, mitarbeiter_id, name, datum, einsatz_id, zeile_mitarbeiter_id, zeile_standort_id, feld, bearbeitet
                   {(mitEntwurf ? ", entwurf" : "")}
            FROM sitzung
            WHERE zuletzt >= {DbVorSekunden(20)}
            """, r => liste.Add(new FremdeSitzung(Text(r, "schluessel") ?? "", Zahl(r, "mitarbeiter_id"), Text(r, "name") ?? "?",
                    r["datum"] is DBNull ? null : AlsDatum(r["datum"]), Zahl(r, "einsatz_id"),
                    Zahl(r, "zeile_mitarbeiter_id"), Zahl(r, "zeile_standort_id"), Text(r, "feld"),
                    Convert.ToInt32(r["bearbeitet"]) == 1,
                    mitEntwurf ? Text(r, "entwurf") : null)));
        return liste;
    }

    /// <summary>
    /// 1.238/1.247: Ist das ein eigenes Fenster? Gleicher Rechner und Windows-Benutzer UND gleicher
    /// Planer-Benutzer (beim Testen mit Strg + X zählt das zweite Fenster als Kollege).
    /// </summary>
    public static bool IstEigeneSitzung(FremdeSitzung s, string eigenerAnfang, string? eigenerName) =>
        s.Schluessel.StartsWith(eigenerAnfang, StringComparison.OrdinalIgnoreCase)
        && (eigenerName == null || string.Equals(s.Name, eigenerName, StringComparison.OrdinalIgnoreCase));

    /// <summary>Die anderen, die in den letzten 20 Sekunden in dieser Woche gemeldet haben.</summary>
    /// <param name="eigenerName">1.238: Planer-Benutzer dieses Fensters. Fenster vom selben Rechner
    /// zählen nur dann als "eigene", wenn dort auch derselbe Benutzer angemeldet ist. So sieht man
    /// beim Testen mit Strg + X (zweites Fenster als Kollege) den anderen trotzdem.</param>
    public List<FremdeSitzung> AndereSitzungen(string eigenerAnfang, DateOnly von, DateOnly bis, string? eigenerName = null)
    {
        var liste = new List<FremdeSitzung>();
        bool mitEntwurf = HatEntwurfSpalte;
        using var datei = Sitzungsdatei();   // 1.251
        Abfrage($"""
            SELECT schluessel, mitarbeiter_id, name, datum, einsatz_id, zeile_mitarbeiter_id, zeile_standort_id, feld, bearbeitet
                   {(mitEntwurf ? ", entwurf" : "")}
            FROM sitzung
            WHERE zuletzt >= {DbVorSekunden(20)} AND datum >= @von AND datum < @bis
            """, r =>
            {
                string schluessel = Text(r, "schluessel") ?? "";
                string fremderName = Text(r, "name") ?? "?";
                if (schluessel.StartsWith(eigenerAnfang, StringComparison.OrdinalIgnoreCase)
                    && (eigenerName == null || string.Equals(fremderName, eigenerName, StringComparison.OrdinalIgnoreCase)))
                    return;   // eigene Fenster (gleicher Rechner, gleicher Benutzer) nicht
                liste.Add(new FremdeSitzung(schluessel, Zahl(r, "mitarbeiter_id"), Text(r, "name") ?? "?",
                    r["datum"] is DBNull ? null : AlsDatum(r["datum"]), Zahl(r, "einsatz_id"),
                    Zahl(r, "zeile_mitarbeiter_id"), Zahl(r, "zeile_standort_id"), Text(r, "feld"),
                    Convert.ToInt32(r["bearbeitet"]) == 1,
                    mitEntwurf ? Text(r, "entwurf") : null));
            },
            ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return liste;
    }

    /// <summary>
    /// Stand der Einträge einer Woche. Anders als vorher = jemand hat geändert.
    /// 1.185 (Prüfbericht H4): Anzahl und größte Versionsnummer statt der Uhrzeit der letzten Änderung
    /// (eine falsch gehende Uhr an einem Rechner fällt so nicht mehr ins Gewicht), dazu die Bereitschaften
    /// der Woche (die änderten den Stand vorher gar nicht).
    /// </summary>
    public string WochenStand(DateOnly von, DateOnly bis)
    {
        string stand = "";
        // 1.251: Mit den Zählertabellen reichen die Zähler allein. Sie gehen bei JEDER Änderung der
        // Woche hoch (Trigger auf einsatz, Anhängern, Format, Bereitschaft) und bei Grunddaten.
        // Das Zählen/MAX über alle Einträge der Woche kostete auf dem Netzlaufwerk über 1 s.
        if (HatZwischenspeicher)
        {
            Abfrage("""
                    SELECT (SELECT MAX(zaehler) FROM grunddaten_stand) AS gd,
                           (SELECT SUM(zaehler + text + format + bereit) FROM tag_stand WHERE datum >= @von AND datum < @bis) AS td
                    """,
                    r => stand = $"z|{(r["gd"] is DBNull ? "" : Convert.ToString(r["gd"]))}|{(r["td"] is DBNull ? "" : Convert.ToString(r["td"]))}",
                    ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
            return stand;
        }
        string neueste = HatVersion ? "MAX(version)" : "MAX(geaendert_am)";
        // 1.245: dazu die Zähler, die die Datenbank selbst führt (PlanerDatenbank.Zwischenspeicher.cs).
        // So fallen auch Änderungen an Hervorhebungen, Anhängern und Grunddaten (Namen, Farben ...) auf.
        string zaehler = HatZwischenspeicher
            ? "(SELECT MAX(zaehler) FROM grunddaten_stand) AS gd, (SELECT SUM(zaehler + text + format + bereit) FROM tag_stand WHERE datum >= @von AND datum < @bis) AS td"
            : "NULL AS gd, NULL AS td";
        Abfrage($"""
                 SELECT COUNT(*) AS n, {neueste} AS g,
                        (SELECT COUNT(*) FROM bereitschaft WHERE datum >= @von AND datum < @bis) AS b,
                        {zaehler}
                 FROM einsatz WHERE datum >= @von AND datum < @bis
                 """,
                r => stand = $"{r["n"]}|{(r["g"] is DBNull ? "" : Convert.ToString(r["g"]))}|{r["b"]}"
                             + $"|{(r["gd"] is DBNull ? "" : Convert.ToString(r["gd"]))}|{(r["td"] is DBNull ? "" : Convert.ToString(r["td"]))}",
                ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return stand;
    }

    // 1.185 (Prüfbericht N7): Die Zeit für "wer steht wo" kommt von der Datenbank, nicht vom eigenen Rechner.
    // Sonst sind Kollegen unsichtbar, deren Uhr mehr als 20 Sekunden anders geht.
    private string DbJetzt => IstSqlite ? "strftime('%Y-%m-%d %H:%M:%f', 'now', 'localtime')" : "SYSDATETIME()";
    private string DbVorSekunden(int sekunden) => IstSqlite
        ? $"strftime('%Y-%m-%d %H:%M:%f', 'now', 'localtime', '-{sekunden} seconds')"
        : $"DATEADD(second, -{sekunden}, SYSDATETIME())";
}
