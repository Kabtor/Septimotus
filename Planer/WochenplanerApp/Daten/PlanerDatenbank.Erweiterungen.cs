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

using System.Security.Cryptography;

namespace Wochenplaner.Daten;

/// <summary>Eine Zeile der Tabelle erweiterung (ohne den Dateiinhalt).</summary>
public sealed record Erweiterung(int Id, string Art, string Name, string? Version, string? Herausgeber,
                                 string? Beschreibung, string DateiName, string Pruefsumme, bool Aktiv,
                                 string? EingespieltVon, DateTime? EingespieltAm);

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

    /// <summary>Alle Erweiterungen einer Art, ohne Dateiinhalt (für die Liste im Reiter).</summary>
    public List<Erweiterung> LadeErweiterungen(string art = "plugin")
    {
        var liste = new List<Erweiterung>();
        if (!HatErweiterungen) return liste;
        Abfrage("""
            SELECT e.id, e.art, e.name, e.version, e.herausgeber, e.beschreibung, e.datei_name, e.pruefsumme, e.aktiv,
                   m.anzeigename, e.eingespielt_am
            FROM erweiterung e LEFT JOIN mitarbeiter m ON m.id = e.eingespielt_von_id
            WHERE e.art = @a
            ORDER BY e.name
            """, r => liste.Add(new Erweiterung(
                Convert.ToInt32(r.GetValue(0)), Convert.ToString(r.GetValue(1))!, Convert.ToString(r.GetValue(2))!,
                r.IsDBNull(3) ? null : Convert.ToString(r.GetValue(3)), r.IsDBNull(4) ? null : Convert.ToString(r.GetValue(4)),
                r.IsDBNull(5) ? null : Convert.ToString(r.GetValue(5)), Convert.ToString(r.GetValue(6))!,
                Convert.ToString(r.GetValue(7))!, Convert.ToInt32(r.GetValue(8)) != 0,
                r.IsDBNull(9) ? null : Convert.ToString(r.GetValue(9)),
                r.IsDBNull(10) ? null : Convert.ToDateTime(r.GetValue(10)))),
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
            byte[]? inhalt = null;
            Abfrage("SELECT inhalt FROM erweiterung WHERE id = @id", r => inhalt = (byte[])r.GetValue(0), ("@id", e.Id));
            if (inhalt != null) liste.Add((e, inhalt));
        }
        return liste;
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
    /// </summary>
    public int ErweiterungEinspielen(string art, string name, string? version, string? herausgeber, string? beschreibung,
                                     string dateiName, byte[] inhalt, bool aktiv, int? vonId) => Schreiben(s =>
    {
        string summe = Pruefsumme(inhalt);
        string jetzt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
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
            return id;
        }
        return Convert.ToInt32(s.Wert($"""
            INSERT INTO erweiterung (art, name, version, herausgeber, beschreibung, datei_name, inhalt, pruefsumme, aktiv,
                                     eingespielt_von_id, eingespielt_am)
            VALUES (@a, @n, @v, @h, @b, @d, @i, @p, @ak, @von, @am);
            {NeueIdSql}
            """, ("@a", art), ("@n", name), ("@v", Leer(version)), ("@h", Leer(herausgeber)), ("@b", Leer(beschreibung)),
            ("@d", dateiName), ("@i", inhalt), ("@p", summe), ("@ak", aktiv ? 1 : 0), ("@von", vonId), ("@am", jetzt)));
    });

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
        if (HatErweiterungen) return neu;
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
                eingespielt_am     {zeit}         NULL)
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
