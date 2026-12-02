// =====================================================================
//  PlanerDatenbank.Verfuegbar.cs – "nicht verfügbar": Grund, wer, seit wann
// =====================================================================
//  Wunsch (29.11.2026, Version 1.74): Nimmt man bei einem
//  Fahrzeug oder Anhänger/Gerät den Haken "Verfügbar" raus (Werkstatt,
//  Prüfung ...), soll man einen Grund angeben können, und es soll
//  festgehalten werden, wer das gesetzt hat und wann.
//  Spalten (in fahrzeug und ausruestung): nicht_verfuegbar_grund,
//  nicht_verfuegbar_von_id (Mitarbeiter), nicht_verfuegbar_seit.
//  Seit 1.76 auch ein Zeitraum: nicht_verfuegbar_von / _bis (Datum).
//    von leer = ab dem Tag, an dem es gesetzt wurde; bis leer = unbegrenzt.
//    Ist "bis" vorbei, setzt der Planer beim Start wieder "verfügbar".
//  VBA-Vergleich: wie drei Zusatzspalten neben dem Haken, die ein
//  Worksheet_Change mit Application.UserName und Now füllt.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Grund, wer und seit wann (alles null = verfügbar oder nichts eingetragen); Ab/Bis = Zeitraum (1.76).</summary>
public record NichtVerfuegbar(string? Grund, string? Von, DateTime? Seit, DateOnly? Ab = null, DateOnly? Bis = null)
{
    /// <summary>Kurzer Text für Hinweise: "TÜV (Muster E., 29.11.2026)".</summary>
    public string Text()
    {
        var wer = string.Join(", ", new[] { Von, Seit is { } s ? s.ToString("dd.MM.yyyy") : null }.Where(x => !string.IsNullOrWhiteSpace(x)));
        string grund = string.IsNullOrWhiteSpace(Grund) ? "ohne Grund" : Grund.Trim();
        string zeit = (Ab, Bis) switch
        {
            (null, null) => "",
            (null, { } b) => $" bis {b:dd.MM.yyyy}",
            ({ } a, null) => $" ab {a:dd.MM.yyyy}",
            ({ } a, { } b) => $" {a:dd.MM.yyyy} – {b:dd.MM.yyyy}",
        };
        return (wer.Length > 0 ? $"{grund} ({wer})" : grund) + zeit;
    }
}

/// <summary>Ein Fahrzeug/Gerät, das nicht verfügbar ist: ab Von (immer gesetzt) bis Bis (null = unbegrenzt).</summary>
public record Ausfall(int Id, string Bezeichnung, DateOnly Von, DateOnly? Bis, string Text)
{
    public bool Am(DateOnly tag) => tag >= Von && (Bis == null || tag <= Bis);
}

public partial class PlanerDatenbank
{
    private bool HatAusfallZeitraum(string tabelle) => SpaltenVon(tabelle).Contains("nicht_verfuegbar_bis");

    /// <summary>
    /// Alle nicht verfügbaren (verfuegbar = 0) mit ihrem Zeitraum. Ohne "von" gilt der Tag,
    /// an dem es gesetzt wurde (sonst heute).
    /// </summary>
    public List<Ausfall> LadeAusfaelle(string tabelle)
    {
        if (!VerfuegbarTabellen.Contains(tabelle)) throw new ArgumentException(tabelle);
        var liste = new List<Ausfall>();
        bool grundDa = HatVerfuegbarGrund(tabelle), zeitDa = HatAusfallZeitraum(tabelle);
        var heute = DateOnly.FromDateTime(DateTime.Today);
        Abfrage($"""
            SELECT t.id, t.bezeichnung,
                   {(grundDa ? "t.nicht_verfuegbar_grund, m.anzeigename, t.nicht_verfuegbar_seit" : "NULL AS nicht_verfuegbar_grund, NULL AS anzeigename, NULL AS nicht_verfuegbar_seit")},
                   {(zeitDa ? "t.nicht_verfuegbar_von, t.nicht_verfuegbar_bis" : "NULL AS nicht_verfuegbar_von, NULL AS nicht_verfuegbar_bis")}
            FROM {tabelle} t {(grundDa ? "LEFT JOIN mitarbeiter m ON m.id = t.nicht_verfuegbar_von_id" : "")}
            WHERE t.verfuegbar = 0
            """, r =>
            {
                DateTime? seit = r.IsDBNull(r.GetOrdinal("nicht_verfuegbar_seit")) ? null : ZeitAus(r.GetValue(r.GetOrdinal("nicht_verfuegbar_seit")));
                DateOnly? ab = r.IsDBNull(r.GetOrdinal("nicht_verfuegbar_von")) ? null : Datum(r, "nicht_verfuegbar_von");
                DateOnly? bis = r.IsDBNull(r.GetOrdinal("nicht_verfuegbar_bis")) ? null : Datum(r, "nicht_verfuegbar_bis");
                var nv = new NichtVerfuegbar(Text(r, "nicht_verfuegbar_grund"), Text(r, "anzeigename"), seit, ab, bis);
                DateOnly von = ab ?? (seit is { } s ? DateOnly.FromDateTime(s) : heute);
                liste.Add(new Ausfall(Zahl(r, "id")!.Value, Text(r, "bezeichnung") ?? "", von, bis, nv.Text()));
            });
        return liste;
    }

    /// <summary>
    /// Beim Start: Ist das "bis" vorbei, wieder verfügbar setzen (Grund, wer, Zeitraum weg).
    /// Ergebnis: wie viele wieder verfügbar sind.
    /// </summary>
    public int AbgelaufeneAusfaelleBeenden()
    {
        if (NurLesen) return 0;
        int n = 0;
        foreach (var tabelle in VerfuegbarTabellen)
        {
            if (!HatAusfallZeitraum(tabelle)) continue;
            n += Schreiben(s => s.Ausfuehren($"""
                UPDATE {tabelle}
                SET verfuegbar = 1, nicht_verfuegbar_grund = NULL, nicht_verfuegbar_von_id = NULL,
                    nicht_verfuegbar_seit = NULL, nicht_verfuegbar_von = NULL, nicht_verfuegbar_bis = NULL
                WHERE verfuegbar = 0 AND nicht_verfuegbar_bis IS NOT NULL AND nicht_verfuegbar_bis < @heute
                """, ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today)))));
        }
        return n;
    }
    private static readonly string[] VerfuegbarTabellen = { "fahrzeug", "ausruestung" };

    private bool HatVerfuegbarGrund(string tabelle) => SpaltenVon(tabelle).Contains("nicht_verfuegbar_grund");

    /// <summary>Grund/wer/seit für ein Fahrzeug oder Gerät lesen. tabelle = "fahrzeug" oder "ausruestung".</summary>
    public NichtVerfuegbar VerfuegbarkeitLaden(string tabelle, int id)
    {
        if (!VerfuegbarTabellen.Contains(tabelle)) throw new ArgumentException(tabelle);
        if (!HatVerfuegbarGrund(tabelle)) return new(null, null, null);
        NichtVerfuegbar ergebnis = new(null, null, null);
        bool zeitDa = HatAusfallZeitraum(tabelle);
        Abfrage($"""
            SELECT t.nicht_verfuegbar_grund, m.anzeigename, t.nicht_verfuegbar_seit,
                   {(zeitDa ? "t.nicht_verfuegbar_von, t.nicht_verfuegbar_bis" : "NULL AS nicht_verfuegbar_von, NULL AS nicht_verfuegbar_bis")}
            FROM {tabelle} t LEFT JOIN mitarbeiter m ON m.id = t.nicht_verfuegbar_von_id
            WHERE t.id = @id
            """, r => ergebnis = new NichtVerfuegbar(Text(r, "nicht_verfuegbar_grund"), Text(r, "anzeigename"),
                                                     r.IsDBNull(2) ? null : ZeitAus(r.GetValue(2)),
                                                     r.IsDBNull(3) ? null : Datum(r, "nicht_verfuegbar_von"),
                                                     r.IsDBNull(4) ? null : Datum(r, "nicht_verfuegbar_bis")),
            ("@id", id));
        return ergebnis;
    }

    /// <summary>
    /// Nach dem Speichern aufrufen. Verfügbar: Grund/wer/seit löschen.
    /// Nicht verfügbar: Grund speichern; wer/seit nur neu setzen, wenn es gerade erst
    /// auf "nicht verfügbar" gestellt wurde oder sich der Grund geändert hat.
    /// </summary>
    public void VerfuegbarkeitSpeichern(string tabelle, int id, bool verfuegbar, string? grund, int? benutzerId,
                                        DateOnly? ab = null, DateOnly? bis = null)
    {
        if (!verfuegbar && ab != null && bis != null && bis < ab)
            throw new InvalidOperationException("Bei „nicht verfügbar“ liegt „bis“ vor „ab“.");
        if (!VerfuegbarTabellen.Contains(tabelle)) throw new ArgumentException(tabelle);
        if (!HatVerfuegbarGrund(tabelle)) return;
        grund = string.IsNullOrWhiteSpace(grund) ? null : grund.Trim();
        Schreiben(s =>
        {
            bool zeitDa = HatAusfallZeitraum(tabelle);
            if (zeitDa)
                s.Ausfuehren($"UPDATE {tabelle} SET nicht_verfuegbar_von = @ab, nicht_verfuegbar_bis = @bis WHERE id = @id",
                             ("@ab", verfuegbar || ab == null ? null : Datumshilfe.FuerDatenbank(ab.Value)),
                             ("@bis", verfuegbar || bis == null ? null : Datumshilfe.FuerDatenbank(bis.Value)), ("@id", id));
            if (verfuegbar)
                return s.Ausfuehren($"""
                    UPDATE {tabelle} SET nicht_verfuegbar_grund = NULL, nicht_verfuegbar_von_id = NULL,
                                         nicht_verfuegbar_seit = NULL WHERE id = @id
                    """, ("@id", id));
            return s.Ausfuehren($"""
                UPDATE {tabelle}
                SET nicht_verfuegbar_von_id = CASE WHEN nicht_verfuegbar_seit IS NULL
                                                     OR COALESCE(nicht_verfuegbar_grund, '') <> COALESCE(@grund, '')
                                                   THEN @ich ELSE nicht_verfuegbar_von_id END,
                    nicht_verfuegbar_seit   = CASE WHEN nicht_verfuegbar_seit IS NULL
                                                     OR COALESCE(nicht_verfuegbar_grund, '') <> COALESCE(@grund, '')
                                                   THEN @jetzt ELSE nicht_verfuegbar_seit END,
                    nicht_verfuegbar_grund  = @grund
                WHERE id = @id
                """, ("@grund", grund), ("@ich", benutzerId), ("@jetzt", Jetzt()), ("@id", id));
        });
    }

    /// <summary>Bildausschnitt "zoom;x;y" lesen (1.75). null = ganzes Bild.</summary>
    public string? BildAusschnittLaden(string tabelle, int id)
    {
        if (!VerfuegbarTabellen.Contains(tabelle)) throw new ArgumentException(tabelle);
        if (!SpaltenVon(tabelle).Contains("bild_ausschnitt")) return null;
        string? text = null;
        Abfrage($"SELECT bild_ausschnitt FROM {tabelle} WHERE id = @id", r => text = Text(r, "bild_ausschnitt"), ("@id", id));
        return string.IsNullOrWhiteSpace(text) ? null : text;
    }

    /// <summary>Bildausschnitt speichern (mit „Speichern“ im Grunddaten-Fenster).</summary>
    public void BildAusschnittSpeichern(string tabelle, int id, string? ausschnitt)
    {
        if (!VerfuegbarTabellen.Contains(tabelle)) throw new ArgumentException(tabelle);
        if (!SpaltenVon(tabelle).Contains("bild_ausschnitt")) return;
        Schreiben(s => s.Ausfuehren($"UPDATE {tabelle} SET bild_ausschnitt = @a WHERE id = @id",
                                    ("@a", string.IsNullOrWhiteSpace(ausschnitt) ? null : ausschnitt), ("@id", id)));
    }

    /// <summary>Für die Warnungen im Planer: Bezeichnung -> Grund-Text aller nicht verfügbaren (aktiven).</summary>
    private Dictionary<string, string> NichtVerfuegbarTexte(string tabelle)
    {
        var liste = new Dictionary<string, string>();
        if (!HatVerfuegbarGrund(tabelle)) return liste;
        Abfrage($"""
            SELECT t.bezeichnung, t.nicht_verfuegbar_grund, m.anzeigename, t.nicht_verfuegbar_seit
            FROM {tabelle} t LEFT JOIN mitarbeiter m ON m.id = t.nicht_verfuegbar_von_id
            WHERE t.verfuegbar = 0
            """, r => liste[Text(r, "bezeichnung") ?? ""] = new NichtVerfuegbar(Text(r, "nicht_verfuegbar_grund"),
                         Text(r, "anzeigename"), r.IsDBNull(3) ? null : ZeitAus(r.GetValue(3))).Text());
        return liste;
    }

    /// <summary>Zeitpunkt aus der Datenbank (SQLite: Text, SQL Server: DateTime).</summary>
    private static DateTime? ZeitAus(object wert) => wert switch
    {
        DateTime d => d,
        string t when DateTime.TryParse(t, System.Globalization.CultureInfo.InvariantCulture,
                                        System.Globalization.DateTimeStyles.None, out var d) => d,
        _ => null
    };

    /// <summary>
    /// Fahrzeuge, die an dem Tag des Eintrags nicht verfügbar sind (Zeitraum von–bis, 1.76):
    /// Warnung an der Fahrzeugzelle.
    /// </summary>
    private void FahrzeugNichtVerfuegbarPruefen(DateOnly von, DateOnly bis, Action<int, string> dazu)
    {
        var ausfaelle = LadeAusfaelle("fahrzeug").ToDictionary(a => a.Id);
        if (ausfaelle.Count == 0) return;
        Abfrage("""
            SELECT e.id, e.datum, f.id AS fahrzeug_id, f.bezeichnung FROM einsatz e JOIN fahrzeug f ON f.id = e.fahrzeug_id
            WHERE f.verfuegbar = 0 AND e.datum BETWEEN @von AND @bis
            """, r =>
            {
                if (!ausfaelle.TryGetValue(Zahl(r, "fahrzeug_id")!.Value, out var a) || !a.Am(Datum(r, "datum"))) return;
                dazu(Zahl(r, "id")!.Value, $"Fahrzeug „{a.Bezeichnung}“ ist nicht verfügbar: {a.Text}.");
            },
            ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
    }
}
