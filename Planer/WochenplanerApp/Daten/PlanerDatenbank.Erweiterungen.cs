// =====================================================================
//  PlanerDatenbank.Erweiterungen.cs – Plugins und Design-Pakete in der Datenbank
// =====================================================================
//  Umbau-Konzept Etappe 2 (Wunsch 02.12.2026: "Plugin datei in die db"):
//  Die Plugin-Datei selbst steht in der Tabelle erweiterung. Wer das Recht
//  'erweiterungen' hat, spielt sie ein und gibt sie frei. Jeder Planer holt
//  sich beim Start die freigegebenen Plugins (Erweiterungen/PluginLader.cs).
//  Damit braucht es für Plugins keine Verteilung über die .bat mehr, und
//  Abschalten wirkt bei allen.
//  Die Prüfsumme (SHA-256) zeigt, ob eine Datei verändert wurde.
//  VBA-Vergleich: wie ein Add-In, das nicht im Ordner liegt, sondern in
//  einer gemeinsamen Mappe gespeichert ist und von dort geholt wird.
// =====================================================================

using System.IO;
using System.Security.Cryptography;

namespace Wochenplaner.Daten;

/// <summary>Eine Zeile der Tabelle erweiterung (ohne den Dateiinhalt).</summary>
public sealed record Erweiterung(int Id, string Art, string Name, string? Version, string? Herausgeber,
                                 string? Beschreibung, string DateiName, string Pruefsumme, bool Aktiv,
                                 string? EingespieltVon, DateTime? EingespieltAm, string? Signatur = null);

public partial class PlanerDatenbank
{
    /// <summary>Prüfsumme einer Datei (SHA-256, als Hex-Text).</summary>
    public static string Pruefsumme(byte[] inhalt) => Convert.ToHexString(SHA256.HashData(inhalt));

    /// <summary>Gibt es die Tabelle schon? (ältere Datenbank)</summary>
    public bool HatErweiterungen
    {
        get
        {
            try { return SpaltenVon("erweiterung").Count > 0; }
            catch (Exception) { return false; }
        }
    }

    /// <summary>Gibt es schon die Spalte signatur (seit Sicherheit P2)?</summary>
    public bool HatSignaturSpalte
    {
        get
        {
            try { return SpaltenVon("erweiterung").Contains("signatur"); }
            catch (Exception) { return false; }
        }
    }

    /// <summary>Alle Erweiterungen einer Art, ohne Dateiinhalt (für die Liste im Reiter).</summary>
    public List<Erweiterung> LadeErweiterungen(string art = "plugin")
    {
        var liste = new List<Erweiterung>();
        if (!HatErweiterungen) return liste;
        string signatur = HatSignaturSpalte ? "e.signatur" : "NULL AS signatur";
        Abfrage($"""
            SELECT e.id, e.art, e.name, e.version, e.herausgeber, e.beschreibung, e.datei_name, e.pruefsumme, e.aktiv,
                   m.anzeigename, e.eingespielt_am, {signatur}
            FROM erweiterung e LEFT JOIN mitarbeiter m ON m.id = e.eingespielt_von_id
            WHERE e.art = @a
            ORDER BY e.name
            """, r => liste.Add(new Erweiterung(
                Convert.ToInt32(r.GetValue(0)), Convert.ToString(r.GetValue(1))!, Convert.ToString(r.GetValue(2))!,
                r.IsDBNull(3) ? null : Convert.ToString(r.GetValue(3)), r.IsDBNull(4) ? null : Convert.ToString(r.GetValue(4)),
                r.IsDBNull(5) ? null : Convert.ToString(r.GetValue(5)), Convert.ToString(r.GetValue(6))!,
                Convert.ToString(r.GetValue(7))!, Convert.ToInt32(r.GetValue(8)) != 0,
                r.IsDBNull(9) ? null : Convert.ToString(r.GetValue(9)),
                r.IsDBNull(10) ? null : Convert.ToDateTime(r.GetValue(10)),
                r.IsDBNull(11) ? null : Convert.ToString(r.GetValue(11)))),
            ("@a", art));
        return liste;
    }

    /// <summary>Freigegebene Plugins mit Dateiinhalt (für den Start). Leer, wenn die Tabelle fehlt.</summary>
    public List<(Erweiterung Eintrag, byte[] Inhalt)> LadeFreigegebenePlugins() => LadeFreigegebene("plugin");

    /// <summary>Freigegebene Erweiterungen einer Art ("plugin", "design") mit Dateiinhalt.</summary>
    public List<(Erweiterung Eintrag, byte[] Inhalt)> LadeFreigegebene(string art)
    {
        var liste = new List<(Erweiterung, byte[])>();
        if (!HatErweiterungen) return liste;
        var eintraege = LadeErweiterungen(art).Where(e => e.Aktiv).OrderBy(e => e.EingespieltAm).ToList();
        foreach (var e in eintraege)
        {
            // 1.325: erst im Zwischenspeicher auf diesem Rechner nachsehen (gleiche Prüfsumme = gleiche Datei).
            // Nur wenn er fehlt oder nicht passt, den Inhalt aus der Datenbank holen.
            byte[]? inhalt = AusZwischenspeicher(e.Pruefsumme);
            if (inhalt == null)
            {
                Abfrage("SELECT inhalt FROM erweiterung WHERE id = @id", r => inhalt = (byte[])r.GetValue(0), ("@id", e.Id));
                if (inhalt != null) InZwischenspeicher(e.Pruefsumme, inhalt);
            }
            if (inhalt != null) liste.Add((e, inhalt));
        }
        return liste;
    }

    // ---- 1.325: Zwischenspeicher für Plugins und Designpakete ---------------
    //  Messung 04.12.2026 (Azure): Beim Start kostete das Holen der Designpakete aus der Datenbank
    //  bis zu 3 s, weil die Pakete mit ihren Bildern mehrere MB groß sind und jedes Mal über die
    //  Leitung kamen. Jetzt liegt jede Datei einmal unter
    //  %LOCALAPPDATA%\Wochenplaner\Erweiterungen\<Prüfsumme>. Beim Start wird nur noch die kleine
    //  Liste (Name, Prüfsumme) gelesen. Die Datei im Zwischenspeicher wird nur genommen, wenn ihre
    //  Prüfsumme wieder stimmt, eine veränderte Datei auf dem Rechner wird also nie benutzt.
    //  VBA-Vergleich: wie eine Kopie der Vorlage auf C:, die man nur neu holt, wenn sich das
    //  Änderungsdatum auf dem Server geändert hat.

    private static string ZwischenspeicherOrdner =>
        Path.Combine(Fehlerprotokoll.Ordner, "Erweiterungen");

    private static byte[]? AusZwischenspeicher(string pruefsumme)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(pruefsumme) || pruefsumme.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return null;
            string datei = Path.Combine(ZwischenspeicherOrdner, pruefsumme);
            if (!File.Exists(datei)) return null;
            var inhalt = File.ReadAllBytes(datei);
            return string.Equals(Pruefsumme(inhalt), pruefsumme, StringComparison.OrdinalIgnoreCase) ? inhalt : null;
        }
        catch (Exception) { return null; }
    }

    private static void InZwischenspeicher(string pruefsumme, byte[] inhalt)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(pruefsumme) || pruefsumme.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return;
            if (!string.Equals(Pruefsumme(inhalt), pruefsumme, StringComparison.OrdinalIgnoreCase)) return;
            Directory.CreateDirectory(ZwischenspeicherOrdner);
            string ziel = Path.Combine(ZwischenspeicherOrdner, pruefsumme);
            string tmp = ziel + ".tmp" + Environment.ProcessId;   // erst fertig schreiben, dann umbenennen (zwei Fenster gleichzeitig)
            File.WriteAllBytes(tmp, inhalt);
            File.Move(tmp, ziel, overwrite: true);
        }
        catch (Exception) { /* dann eben beim nächsten Start wieder aus der Datenbank */ }
    }

    /// <summary>Dateiinhalt einer Erweiterung (zum Speichern als Datei).</summary>
    public byte[]? ErweiterungInhalt(int id)
    {
        byte[]? inhalt = null;
        Abfrage("SELECT inhalt FROM erweiterung WHERE id = @id", r => inhalt = (byte[])r.GetValue(0), ("@id", id));
        return inhalt;
    }

    /// <summary>
    /// Plugin einspielen. Gibt es schon eins mit diesem Dateinamen, wird es ersetzt (neue Version).
    /// Liefert die id.
    /// Sicherheit P2: Ein Plugin ohne mitgegebene Unterschrift unterschreibt der Planer selbst, wenn es
    /// auf diesem Rechner einen Signierschlüssel gibt (nur beim Administrator). Sonst bleibt es
    /// unsigniert und läuft bei den Kollegen nicht mehr, sobald planer.pluginschluessel.json da ist.
    /// </summary>
    public int ErweiterungEinspielen(string art, string name, string? version, string? herausgeber, string? beschreibung,
                                     string dateiName, byte[] inhalt, bool aktiv, int? vonId, DateTime? am = null,
                                     string? signatur = null)
    {
        if (art == "plugin" && signatur == null)
        {
            using var schluessel = PluginSignatur.EigenerSchluessel();
            if (schluessel != null) signatur = PluginSignatur.Signieren(inhalt, schluessel);
        }
        bool mitSignatur = HatSignaturSpalte;
        // 1.524: große Pakete (Großes Paket ~9 MB) brauchen auf Azure Basic länger als die üblichen 30 s
        return Schreiben(s => { s.Zeitlimit = 300; return EinspielenIn(s, art, name, version, herausgeber, beschreibung, dateiName, inhalt, aktiv, vonId, am,
                                           mitSignatur ? signatur : null, mitSignatur); });
    }

    /// <summary>
    /// 1.524: Nur den Zeitpunkt "eingespielt am" einer Erweiterung neu setzen, ohne den Inhalt zu schicken.
    /// PaketeMitUpdate braucht das für die Reihenfolge (später eingespielt gewinnt), wenn sich ein Paket
    /// nicht geändert hat. VBA-Vergleich: nur die Datumszelle überschreiben statt die ganze Zeile.
    /// </summary>
    public void ErweiterungZeitSetzen(string art, string dateiName, DateTime am) =>
        Schreiben(s => s.Ausfuehren("UPDATE erweiterung SET eingespielt_am = @am WHERE art = @a AND datei_name = @d",
                                    ("@am", am.ToString("yyyy-MM-dd HH:mm:ss")), ("@a", art), ("@d", dateiName)));

    private int EinspielenIn(Schreiber s, string art, string name, string? version, string? herausgeber, string? beschreibung,
                             string dateiName, byte[] inhalt, bool aktiv, int? vonId, DateTime? am, string? signatur, bool mitSignatur)
    {
        string summe = Pruefsumme(inhalt);
        // am: Zeitpunkt vorgeben (PaketeMitUpdate.cs legt so die Reihenfolge fest: später eingespielt gewinnt)
        string jetzt = (am ?? DateTime.Now).ToString("yyyy-MM-dd HH:mm:ss");
        var vorhanden = s.Wert("SELECT id FROM erweiterung WHERE art = @a AND datei_name = @d", ("@a", art), ("@d", dateiName));
        if (vorhanden != null)
        {
            int id = Convert.ToInt32(vorhanden);
            s.Ausfuehren("""
                UPDATE erweiterung SET name = @n, version = @v, herausgeber = @h, beschreibung = @b, inhalt = @i,
                       pruefsumme = @p, aktiv = @ak, eingespielt_von_id = @von, eingespielt_am = @am
                WHERE id = @id
                """, ("@n", name), ("@v", Leer(version)), ("@h", Leer(herausgeber)), ("@b", Leer(beschreibung)),
                ("@i", inhalt), ("@p", summe), ("@ak", aktiv ? 1 : 0), ("@von", vonId), ("@am", jetzt), ("@id", id));
            if (mitSignatur) s.Ausfuehren("UPDATE erweiterung SET signatur = @sig WHERE id = @id", ("@sig", signatur), ("@id", id));
            return id;
        }
        int neueId = Convert.ToInt32(s.Wert($"""
            INSERT INTO erweiterung (art, name, version, herausgeber, beschreibung, datei_name, inhalt, pruefsumme, aktiv,
                                     eingespielt_von_id, eingespielt_am)
            VALUES (@a, @n, @v, @h, @b, @d, @i, @p, @ak, @von, @am);
            {NeueIdSql}
            """, ("@a", art), ("@n", name), ("@v", Leer(version)), ("@h", Leer(herausgeber)), ("@b", Leer(beschreibung)),
            ("@d", dateiName), ("@i", inhalt), ("@p", summe), ("@ak", aktiv ? 1 : 0), ("@von", vonId), ("@am", jetzt)));
        if (mitSignatur) s.Ausfuehren("UPDATE erweiterung SET signatur = @sig WHERE id = @id", ("@sig", signatur), ("@id", neueId));
        return neueId;
    }

    /// <summary>Sicherheit P2: Unterschrift eines eingespielten Plugins setzen (null = entfernen).</summary>
    public void ErweiterungSignaturSetzen(int id, string? signatur) => Schreiben(s =>
        s.Ausfuehren("UPDATE erweiterung SET signatur = @sig WHERE id = @id", ("@sig", signatur), ("@id", id)));

    /// <summary>Für alle freigeben oder sperren (wirkt beim nächsten Start).</summary>
    public void ErweiterungFreigeben(int id, bool aktiv) => Schreiben(s =>
        s.Ausfuehren("UPDATE erweiterung SET aktiv = @a WHERE id = @id", ("@a", aktiv ? 1 : 0), ("@id", id)));

    /// <summary>Ganz aus der Datenbank entfernen.</summary>
    public void ErweiterungEntfernen(int id) => Schreiben(s =>
        s.Ausfuehren("DELETE FROM erweiterung WHERE id = @id", ("@id", id)));

    /// <summary>Tabelle erweiterung und Recht 'erweiterungen' nachrüsten (aus SchemaErgaenzen).</summary>
    private List<string> ErweiterungenSchemaErgaenzen()
    {
        var neu = new List<string>();
        if (HatErweiterungen)
        {
            // Sicherheit P2: Spalte für die Unterschrift nachrüsten
            if (!HatSignaturSpalte) neu.Add("ALTER TABLE erweiterung ADD signatur NVARCHAR(200) NULL");
            return neu;
        }
        string id = IstSqlite ? "id INTEGER PRIMARY KEY" : "id INT IDENTITY(1,1) PRIMARY KEY";
        string datei = IstSqlite ? "BLOB" : "VARBINARY(MAX)";
        string zeit = IstSqlite ? "DATETIME" : "DATETIME2(0)";
        neu.Add($"""
            CREATE TABLE erweiterung (
                {id},
                art                NVARCHAR(20)   NOT NULL,
                name               NVARCHAR(200)  NOT NULL,
                version            NVARCHAR(50)   NULL,
                herausgeber        NVARCHAR(200)  NULL,
                beschreibung       NVARCHAR(1000) NULL,
                datei_name         NVARCHAR(260)  NOT NULL,
                inhalt             {datei}        NOT NULL,
                pruefsumme         NVARCHAR(64)   NOT NULL,
                aktiv              BIT            NOT NULL DEFAULT 1,
                eingespielt_von_id INT            NULL REFERENCES mitarbeiter (id),
                eingespielt_am     {zeit}         NULL,
                signatur           NVARCHAR(200)  NULL)
            """);
        neu.Add("CREATE UNIQUE INDEX ux_erweiterung_datei ON erweiterung (art, datei_name)");
        neu.Add("""
            INSERT INTO recht (code, beschreibung)
            SELECT 'erweiterungen', 'Plugins und Designs für alle einspielen, freigeben und entfernen'
            WHERE NOT EXISTS (SELECT 1 FROM recht WHERE code = 'erweiterungen')
            """);
        neu.Add("""
            INSERT INTO rolle_recht (rolle_id, recht_code)
            SELECT r.id, 'erweiterungen' FROM rolle r
            WHERE r.name = 'Administrator'
              AND NOT EXISTS (SELECT 1 FROM rolle_recht rr WHERE rr.rolle_id = r.id AND rr.recht_code = 'erweiterungen')
            """);
        return neu;
    }
}
