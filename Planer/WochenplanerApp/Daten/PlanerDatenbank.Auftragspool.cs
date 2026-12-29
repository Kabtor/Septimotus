// =====================================================================
//  PlanerDatenbank.Auftragspool.cs – Tabelle auftrag (1.199)
// =====================================================================
//  Speichert den Auftragspool (siehe Auftragspool.cs). Eine Zeile je
//  Auftrag mit allem, was der Arbeitsauftrag hergibt.
//
//  Abgleich: Beim Einlesen der Ordner (oder einer Liste aus einem Plugin) wird jeder
//  gefundene Auftrag mit dem Pool verglichen:
//    - neu                      -> Zeile anlegen
//    - schon da                 -> Ablage/Status/Pfad nachziehen; was aus
//                                  dem Arbeitsauftrag kam, bleibt
//    - im Pool, aber nicht mehr -> Status "weg"
//  VBA-Vergleich: wie zwei Listen mit SVERWEIS abgleichen.
// =====================================================================

using System.Data.Common;
using System.Globalization;

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Spalten der Tabelle auftrag und wie sie zu PoolAuftrag gehören (ohne id).</summary>
    private static readonly (string Spalte, string Typ, Func<PoolAuftrag, object?> Holen, Action<PoolAuftrag, object?> Setzen)[] PoolSpalten =
    {
        ("quelle", "NVARCHAR(20)", a => a.Quelle, (a, v) => a.Quelle = T(v) ?? "ordner"),
        ("bereich", "NVARCHAR(50)", a => a.Bereich, (a, v) => a.Bereich = T(v)),
        ("ablage", "NVARCHAR(400)", a => a.Ablage, (a, v) => a.Ablage = T(v)),
        ("status", "NVARCHAR(20)", a => a.Status, (a, v) => a.Status = T(v) ?? "offen"),
        ("ordner_name", "NVARCHAR(400)", a => a.OrdnerName, (a, v) => a.OrdnerName = T(v)),
        ("ordner_pfad", "NVARCHAR(1000)", a => PfadFuerDatenbank(a.OrdnerPfad), (a, v) => a.OrdnerPfad = PfadAusDatenbank(T(v))),
        ("auftrag_nr", "NVARCHAR(50)", a => a.AuftragNr, (a, v) => a.AuftragNr = T(v)),
        ("bestell_nr", "NVARCHAR(50)", a => a.BestellNr, (a, v) => a.BestellNr = T(v)),
        ("aus_nr", "NVARCHAR(50)", a => a.ListenNr, (a, v) => a.ListenNr = T(v)),
        ("ort", "NVARCHAR(200)", a => a.Ort, (a, v) => a.Ort = T(v)),
        ("ort_zusatz", "NVARCHAR(200)", a => a.OrtZusatz, (a, v) => a.OrtZusatz = T(v)),
        ("plz", "NVARCHAR(10)", a => a.Plz, (a, v) => a.Plz = T(v)),
        ("plan_ort", "NVARCHAR(200)", a => a.PlanOrt, (a, v) => a.PlanOrt = T(v)),
        ("taetigkeit", "NVARCHAR(1000)", a => a.Taetigkeit, (a, v) => a.Taetigkeit = T(v)),
        ("beschreibung", "NVARCHAR(1000)", a => a.Beschreibung, (a, v) => a.Beschreibung = T(v)),
        ("leistungsart", "NVARCHAR(200)", a => a.Leistungsart, (a, v) => a.Leistungsart = T(v)),
        ("kunde", "NVARCHAR(200)", a => a.Kunde, (a, v) => a.Kunde = T(v)),
        ("betreiber", "NVARCHAR(100)", a => a.Betreiber, (a, v) => a.Betreiber = T(v)),
        ("betreiber_tel", "NVARCHAR(50)", a => a.BetreiberTel, (a, v) => a.BetreiberTel = T(v)),
        ("ansprechpartner", "NVARCHAR(200)", a => a.Ansprechpartner, (a, v) => a.Ansprechpartner = T(v)),
        ("ansprechpartner_tel", "NVARCHAR(50)", a => a.AnsprechpartnerTel, (a, v) => a.AnsprechpartnerTel = T(v)),
        ("auftrag_datum", "NVARCHAR(30)", a => a.AuftragDatum, (a, v) => a.AuftragDatum = T(v)),
        ("ausfuehrung_von", "DATE", a => D(a.AusfuehrungVon), (a, v) => a.AusfuehrungVon = AlsDatumOderNull(v)),
        ("ausfuehrung_bis", "DATE", a => D(a.AusfuehrungBis), (a, v) => a.AusfuehrungBis = AlsDatumOderNull(v)),
        ("prioritaet", "NVARCHAR(50)", a => a.Prioritaet, (a, v) => a.Prioritaet = T(v)),
        ("firmen", "NVARCHAR(1000)", a => a.Firmen, (a, v) => a.Firmen = T(v)),
        ("bemerkung", "NVARCHAR(4000)", a => a.Bemerkung, (a, v) => a.Bemerkung = T(v)),
        ("weitere_hinweise", "NVARCHAR(4000)", a => a.WeitereHinweise, (a, v) => a.WeitereHinweise = T(v)),
        ("verbundener_auftrag", "NVARCHAR(1000)", a => a.VerbundenerAuftrag, (a, v) => a.VerbundenerAuftrag = T(v)),
        ("unterlagen", "NVARCHAR(1000)", a => a.Unterlagen, (a, v) => a.Unterlagen = T(v)),
        ("arbeitsmethode", "NVARCHAR(1000)", a => a.Arbeitsmethode, (a, v) => a.Arbeitsmethode = T(v)),
        ("notizen", "NVARCHAR(4000)", a => a.Notizen, (a, v) => a.Notizen = T(v)),
        ("leitung", "NVARCHAR(200)", a => a.Leitung, (a, v) => a.Leitung = T(v)),
        ("ort_link", "NVARCHAR(1000)", a => a.OrtLink, (a, v) => a.OrtLink = T(v)),
        ("sap_link", "NVARCHAR(1000)", a => a.SapLink, (a, v) => a.SapLink = T(v)),
        ("steuerer_kuerzel", "NVARCHAR(20)", a => a.SteuererKuerzel, (a, v) => a.SteuererKuerzel = T(v)),
        ("ordner_datum", "DATE", a => D(a.OrdnerDatum), (a, v) => a.OrdnerDatum = AlsDatumOderNull(v)),
        ("ist_aus", "BIT", a => a.Markiert ? 1 : 0, (a, v) => a.Markiert = v != null && Convert.ToInt32(v) == 1),
        ("volltext", "TEXT", a => a.Volltext, (a, v) => a.Volltext = T(v)),
        ("masten", "NVARCHAR(400)", a => a.Masten, (a, v) => a.Masten = T(v)),          // 1.201
        ("stationen", "NVARCHAR(400)", a => a.Stationen, (a, v) => a.Stationen = T(v)),  // 1.201
        // 1.488: Werte aus einer externen Bestellliste (Plugin; werden beim Start als Spalten ergänzt)
        ("extern_phase", "NVARCHAR(100)", a => a.ExternPhase, (a, v) => a.ExternPhase = T(v)),
        ("extern_ungelesen", "BIT", a => a.ExternUngelesen is { } u ? (u ? 1 : 0) : null,
            (a, v) => a.ExternUngelesen = v == null || v is DBNull ? null : Convert.ToInt32(v) == 1),
        ("extern_kuerzel", "NVARCHAR(50)", a => a.ExternKuerzel, (a, v) => a.ExternKuerzel = T(v)),
        // 1.489: Haken "nicht im Auftragspool zeigen" (bleibt beim Neu-Einlesen erhalten)
        ("ausgeblendet", "BIT", a => a.Ausgeblendet ? 1 : null,
            (a, v) => a.Ausgeblendet = v != null && v is not DBNull && Convert.ToInt32(v) == 1),
        ("eingelesen_am", "DATETIME", a => a.EingelesenAm?.ToString("yyyy-MM-dd HH:mm:ss"),
            (a, v) => a.EingelesenAm = DateTime.TryParse(T(v), CultureInfo.InvariantCulture, DateTimeStyles.None, out var z) ? z : null),
    };

    /// <summary>
    /// 1.776 (Anwender 29.12.2026: Pfad mit dem Benutzerordner eines Kollegen im Pool, Ordner ließ sich nicht öffnen):
    /// Der Pool liegt in der gemeinsamen Datenbank, die Ordner aber im eigenen Benutzerordner (OneDrive-Abgleich).
    /// Deshalb speichern wir den Anfang „C:\Users\&lt;ich&gt;“ als {USERPROFILE}, wie in den Einstellungen.
    /// VBA-Vergleich: wie Environ("USERPROFILE") statt eines festen Pfads in eine Tabelle schreiben.
    /// </summary>
    internal static string? PfadFuerDatenbank(string? pfad)
    {
        if (string.IsNullOrEmpty(pfad)) return pfad;
        string ich = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile).TrimEnd('\\');
        return ich.Length > 3 && pfad.StartsWith(ich + "\\", StringComparison.OrdinalIgnoreCase)
            ? "{USERPROFILE}" + pfad[ich.Length..]
            : pfad;
    }

    /// <summary>
    /// 1.776: Gegenstück beim Lesen. {USERPROFILE} wird der eigene Benutzerordner. Ältere Zeilen tragen noch den
    /// Benutzerordner dessen, der den Pool eingelesen hat („C:\Users\&lt;Kennung&gt;\…“); den tauschen wir gegen den eigenen.
    /// </summary>
    internal static string? PfadAusDatenbank(string? pfad)
    {
        if (string.IsNullOrEmpty(pfad)) return pfad;
        string ich = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile).TrimEnd('\\');
        if (pfad.StartsWith("{USERPROFILE}", StringComparison.OrdinalIgnoreCase)) return ich + pfad["{USERPROFILE}".Length..];
        var m = System.Text.RegularExpressions.Regex.Match(pfad, @"^[A-Za-z]:\\Users\\[^\\]+(\\.*)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        return m.Success && ich.Length > 3 && !pfad.StartsWith(ich + "\\", StringComparison.OrdinalIgnoreCase) ? ich + m.Groups[1].Value : pfad;
    }

    private static string? T(object? v) => v == null || v is DBNull ? null : Convert.ToString(v, CultureInfo.InvariantCulture) is { Length: > 0 } s ? s : null;
    private static string? D(DateOnly? d) => d is { } x ? Datumshilfe.FuerDatenbank(x) : null;
    // 1.490: SQL Server liefert DATE als DateTime. Vorher wurde es erst zu Text ("11/27/2026 00:00:00")
    // und dann als "yyyy-MM-dd" gelesen -> Fehler, sobald ein Auftrag ein Datum hatte (Bestellportal: Ausführung bis).
    internal static DateOnly? AlsDatumOderNull(object? v) => v is DateTime or DateOnly ? Datumshilfe.AusDatenbank(v)
                                                           : T(v) is { } s ? Datumshilfe.AusDatenbank(s) : null;

    /// <summary>Tabelle auftrag anlegen (aus SchemaErgaenzen).</summary>
    private List<string> AuftragspoolSchemaErgaenzen()
    {
        var neu = new List<string>();
        HashSet<string> da;
        try { da = SpaltenVon("auftrag"); } catch (Exception) { da = new(); /* Tabelle fehlt: wird angelegt */ }
        string id = IstSqlite ? "id INTEGER PRIMARY KEY" : "id INT IDENTITY(1,1) PRIMARY KEY";
        string Typ(string t) => t switch
        {
            "TEXT" => IstSqlite ? "TEXT" : "NVARCHAR(MAX)",
            "DATETIME" => IstSqlite ? "DATETIME" : "DATETIME2(0)",
            _ => t
        };
        if (da.Count == 0)
        {
            var spalten = PoolSpalten.Select(s => $"    {s.Spalte} {Typ(s.Typ)} NULL")
                                     .Append("    planungsnotiz NVARCHAR(4000) NULL")
                                     .Append($"    planungsnotiz_html {Typ("TEXT")} NULL");   // 1.623
            neu.Add($"CREATE TABLE auftrag (\n    {id},\n    abteilung_id INT NOT NULL DEFAULT 1,\n{string.Join(",\n", spalten)})");
            neu.Add("CREATE INDEX ix_auftrag_auftrag_nr ON auftrag (auftrag_nr)");
            neu.Add("CREATE INDEX ix_auftrag_bestell_nr ON auftrag (bestell_nr)");
            neu.Add("CREATE INDEX ix_auftrag_aus_nr ON auftrag (aus_nr)");
        }
        else
        {
            // 1.201: neue Spalten (Masten, Stationen, Planungsnotiz) bei schon vorhandener Tabelle
            foreach (var sp in PoolSpalten.Where(sp => !da.Contains(sp.Spalte)))
                neu.Add($"ALTER TABLE auftrag ADD {sp.Spalte} {Typ(sp.Typ)} NULL");
            if (!da.Contains("planungsnotiz"))
                neu.Add("ALTER TABLE auftrag ADD planungsnotiz NVARCHAR(4000) NULL");
            // 1.623: Formatierung der Planungsnotiz (HTML wie bei den Einträgen im Plan)
            if (!da.Contains("planungsnotiz_html"))
                neu.Add($"ALTER TABLE auftrag ADD planungsnotiz_html {Typ("TEXT")} NULL");
        }
        // 1.201: Verschiebungen von Aufträgen im Plan (Historie im Pool-Fenster)
        bool verlauf;
        try { verlauf = SpaltenVon("auftrag_verlauf").Count > 0; } catch (Exception) { verlauf = false; /* Tabelle fehlt: wird angelegt */ }
        if (!verlauf)
        {
            neu.Add($"""
                CREATE TABLE auftrag_verlauf (
                    {id},
                    auftrag_nr NVARCHAR(50) NOT NULL,
                    einsatz_id INT NULL,
                    von_datum  DATE NULL,
                    nach_datum DATE NULL,
                    von_wem    NVARCHAR(200) NULL,
                    nach_wem   NVARCHAR(200) NULL,
                    am         {Typ("DATETIME")} NULL,
                    durch_id   INT NULL
                )
                """);
            neu.Add("CREATE INDEX ix_auftrag_verlauf_nr ON auftrag_verlauf (auftrag_nr)");
        }
        return neu;
    }

    /// <summary>Gibt es den Auftragspool schon? (ältere Datenbank nur lesen: nein)</summary>
    public bool HatAuftragspool
    {
        get
        {
            try { return SpaltenVon("auftrag").Count > 0; }
            catch (Exception) { return false; }
        }
    }

    /// <summary>Alle Aufträge der Abteilung, dazu ob/wann sie schon im Plan stehen.</summary>
    public List<PoolAuftrag> PoolLaden() => PoolLaden(mitPlan: true);

    /// <summary>
    /// 1.480: Für Abteilung und Datenbank eindeutig (der vorgeladene Pool gilt nur für diese).
    /// </summary>
    public string PoolSchluessel => $"{DatenbankZiel}|{_einstellungen.AbteilungId}";

    /// <summary>
    /// Aufträge der Abteilung. mitPlan = false (1.480): ohne "Im Plan" (das zählt alle Einträge
    /// mit Auftragsnummer und ist auf Azure der teure Teil); reicht zum Abgleichen von Ordnern/Listen.
    /// VBA-Vergleich: ein optionaler Parameter, der den langsamen Teil überspringt.
    /// </summary>
    public List<PoolAuftrag> PoolLaden(bool mitPlan)
    {
        var liste = new List<PoolAuftrag>();
        Abfrage($"SELECT id, planungsnotiz{NotizHtmlSpalte}, {string.Join(", ", PoolSpalten.Select(s => s.Spalte))} FROM auftrag WHERE abteilung_id = @a",
            r => liste.Add(PoolZeile(r)), ("@a", _einstellungen.AbteilungId));
        PoolAuftrag.ExternBenutzt = liste.Any(a => IstExtern(a) || a.ExternPhase != null);   // 1.488
        ListeErledigtMarkieren(liste);   // 1.496
        if (!mitPlan) return liste;

        // Im Plan: Einträge mit dieser Nummer in "Auftrag" (oder der Listen-Nummer in der Tätigkeit)
        var imPlan = new Dictionary<string, (int N, DateOnly Erster, DateOnly Letzter)>(StringComparer.OrdinalIgnoreCase);
        Abfrage("""
            SELECT auftrag_nr, COUNT(*) AS n, MIN(datum) AS erster, MAX(datum) AS letzter
            FROM einsatz WHERE auftrag_nr IS NOT NULL AND datum IS NOT NULL
            GROUP BY auftrag_nr
            """, r =>
            {
                string nr = (Text(r, "auftrag_nr") ?? "").Trim();
                if (nr.Length > 0)
                    imPlan[nr] = (Convert.ToInt32(r["n"]), AlsDatum(r["erster"]), AlsDatum(r["letzter"]));
            });
        void Dazu(PoolAuftrag a, int n, DateOnly erster, DateOnly letzter)
        {
            a.Eingeplant += n;
            a.ErsterTag = a.ErsterTag is { } e && e < erster ? e : erster;
            a.LetzterTag = a.LetzterTag is { } l && l > letzter ? l : letzter;
        }
        foreach (var a in liste)
            foreach (var nr in new[] { a.AuftragNr, a.BestellNr })
                // 28.12.2026: Platzhalter (z. B. „folgt“) verbinden nichts – sonst bekam jeder Auftrag mit demselben
                // Platzhalter alle Einträge aller anderen (Beispiel: 147× bei vielen Aufträgen ohne Nummer).
                if (!PoolAuftrag.IstPlatzhalter(nr) && imPlan.TryGetValue(nr!.Trim(), out var p)) Dazu(a, p.N, p.Erster, p.Letzter);
        ListenNummerImPlan(liste, Dazu);
        return liste;
    }

    /// <summary>
    /// 1.496 (Anwender: "wenn in der Plugin-Liste Erledigt nicht leer ist, muss der Auftrag nicht mehr auftauchen"):
    /// Ist eine Listen-Zeile (mit Listen-Nummer) erledigt, gelten offene Zeilen mit derselben Auftragsnummer
    /// (Ordner, externe Liste) auch als erledigt. Ordner- und Listen-Zeile bleiben dabei zwei Zeilen.
    /// VBA-Vergleich: SVERWEIS auf die erledigten Nummern, Treffer ausblenden.
    /// </summary>
    private static void ListeErledigtMarkieren(List<PoolAuftrag> liste)
    {
        var erledigt = liste.Where(a => !string.IsNullOrWhiteSpace(a.ListenNr) && a.Status == "fertig" && AuftragKern(a.AuftragNr) != null)
                            .Select(a => AuftragKern(a.AuftragNr)!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        // Offene Listen-Zeilen mit derselben Nummer halten den Auftrag offen (z. B. eine zweite Anfrage)
        foreach (var a in liste.Where(a => !string.IsNullOrWhiteSpace(a.ListenNr) && a.Status == "offen" && AuftragKern(a.AuftragNr) != null))
            erledigt.Remove(AuftragKern(a.AuftragNr)!);
        foreach (var a in liste)
            a.ListeErledigt = erledigt.Count > 0 && string.IsNullOrWhiteSpace(a.ListenNr) && a.Status == "offen"
                              && AuftragKern(a.AuftragNr) is { } k && erledigt.Contains(k);
    }

    private static PoolAuftrag PoolZeile(DbDataReader r)
    {
        var a = new PoolAuftrag { Id = Convert.ToInt32(r["id"]) };
        foreach (var s in PoolSpalten) s.Setzen(a, r[s.Spalte]);
        a.Planungsnotiz = T(r["planungsnotiz"]);
        if (HatSpalte(r, "planungsnotiz_html")) a.PlanungsnotizHtml = T(r["planungsnotiz_html"]);   // 1.623
        // 1.201: Masten/Stationen immer frisch erkennen; weicht es vom Gespeicherten ab, speichert der nächste Abgleich es
        a.AnlagenGespeichert = a.AnlagenSchluessel;
        Auftragspool.AnlagenErkennen(a);
        return a;
    }

    /// <summary>Einen Auftrag speichern (neu: Id = 0). Gibt die Id zurück.</summary>
    public int PoolSpeichern(PoolAuftrag a) => Schreiben(s => PoolSpeichernIn(s, a));

    private int PoolSpeichernIn(Schreiber s, PoolAuftrag a)
    {
        a.EingelesenAm ??= DateTime.Now;
        Auftragspool.AnlagenErkennen(a);
        var werte = PoolSpalten.Select((sp, i) => ($"@p{i}", sp.Holen(a))).ToList();
        if (a.Id == 0)
        {
            werte.Add(("@abt", _einstellungen.AbteilungId));
            a.Id = Convert.ToInt32(s.Wert(
                $"INSERT INTO auftrag (abteilung_id, {string.Join(", ", PoolSpalten.Select(sp => sp.Spalte))}) " +
                $"VALUES (@abt, {string.Join(", ", PoolSpalten.Select((_, i) => $"@p{i}"))}); {NeueIdSql}", werte.ToArray()));
        }
        else
        {
            werte.Add(("@id", a.Id));
            s.Ausfuehren($"UPDATE auftrag SET {string.Join(", ", PoolSpalten.Select((sp, i) => $"{sp.Spalte} = @p{i}"))} WHERE id = @id",
                         werte.ToArray());
        }
        return a.Id;
    }

    /// <summary>
    /// Viele Aufträge auf einmal speichern: je 20 in EINEM Befehl (mehrere INSERT/UPDATE mit ";").
    /// Bei vielen Ordnern deutlich schneller als einzeln (VBA-Vergleich: ein Range-Zugriff statt Zelle für Zelle).
    /// </summary>
    private void PoolSpeichernIn(Schreiber s, IReadOnlyList<PoolAuftrag> liste)
    {
        for (int start = 0; start < liste.Count; start += 20)
        {
            var sql = new System.Text.StringBuilder();
            var werte = new List<(string, object?)> { ("@abt", _einstellungen.AbteilungId) };
            for (int k = start; k < Math.Min(start + 20, liste.Count); k++)
            {
                var a = liste[k];
                a.EingelesenAm ??= DateTime.Now;
                Auftragspool.AnlagenErkennen(a);
                werte.AddRange(PoolSpalten.Select((sp, i) => ($"@p{k}_{i}", sp.Holen(a))));
                if (a.Id == 0)
                    sql.Append($"INSERT INTO auftrag (abteilung_id, {string.Join(", ", PoolSpalten.Select(sp => sp.Spalte))}) ")
                       .Append($"VALUES (@abt, {string.Join(", ", PoolSpalten.Select((_, i) => $"@p{k}_{i}"))});\n");
                else
                {
                    werte.Add(($"@id{k}", a.Id));
                    sql.Append($"UPDATE auftrag SET {string.Join(", ", PoolSpalten.Select((sp, i) => $"{sp.Spalte} = @p{k}_{i}"))} WHERE id = @id{k};\n");
                }
            }
            s.Ausfuehren(sql.ToString(), werte.ToArray());
        }
    }

    /// <summary>Status "weg" für viele auf einmal.</summary>
    private static void PoolWegSetzen(Schreiber s, List<int> ids)
    {
        for (int start = 0; start < ids.Count; start += 200)
            s.Ausfuehren($"UPDATE auftrag SET status = 'weg' WHERE id IN ({string.Join(", ", ids.Skip(start).Take(200))})");
    }

    /// <summary>1.492: Offener Auftrag, den es auch in der externen Liste gibt (Phase bekannt)?</summary>
    private static bool OrdnerWiederExtern(PoolAuftrag a) =>
        PoolAuftrag.ExternQuelle != null && a.ExternPhase != null && a.Status == "offen";

    /// <summary>1.492: Ordner von diesen Zeilen lösen; sie werden wieder Zeilen der externen Liste.</summary>
    private static void PoolOrdnerLoesen(Schreiber s, List<int> ids)
    {
        if (PoolAuftrag.ExternQuelle is not { } q) return;
        for (int start = 0; start < ids.Count; start += 200)
            s.Ausfuehren("UPDATE auftrag SET ordner_pfad = NULL, ordner_name = NULL, ablage = NULL, quelle = @q, bereich = @b " +
                         $"WHERE id IN ({string.Join(", ", ids.Skip(start).Take(200))})",
                         ("@q", q), ("@b", PoolAuftrag.ExternName));
    }

    /// <summary>
    /// 1.492 (Anwender): Der Auftragsordner ist nicht mehr da (z. B. gelöscht). Gleich im Pool nachziehen,
    /// nicht erst beim nächsten Einlesen: Zeile aus der externen Liste -> wieder ohne Ordner, sonst "weg".
    /// Ändert auch die übergebene Zeile, damit die Liste es sofort zeigt.
    /// </summary>
    public void PoolOrdnerFehlt(PoolAuftrag a)
    {
        if (a.Id <= 0 || string.IsNullOrWhiteSpace(a.OrdnerPfad)) return;
        if (OrdnerWiederExtern(a))
        {
            Schreiben(s => { PoolOrdnerLoesen(s, new List<int> { a.Id }); return 0; });
            a.OrdnerPfad = null; a.OrdnerName = null; a.Ablage = null;
            a.Quelle = PoolAuftrag.ExternQuelle!; a.Bereich = PoolAuftrag.ExternName;
        }
        else
        {
            Schreiben(s => { PoolWegSetzen(s, new List<int> { a.Id }); return 0; });
            a.Status = "weg";
        }
    }

    /// <summary>
    /// Ergebnis eines Ordner-Durchlaufs (Ablagen) mit dem Pool abgleichen.
    /// wurzeln = die durchsuchten Bereichsordner: Pool-Zeilen darunter, die nicht mehr gefunden
    /// wurden, bekommen Status "weg". Ergebnis: (neu, geändert, weg).
    /// </summary>
    public (int Neu, int Geaendert, int Weg) PoolOrdnerAbgleichen(List<PoolAuftrag> gefunden, IReadOnlyList<string> wurzeln)
    {
        var vorhanden = PoolLaden(mitPlan: false).Where(a => a.OrdnerPfad != null).ToList();
        var nachPfad = vorhanden.GroupBy(a => a.OrdnerPfad!, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var nachName = vorhanden.Where(a => a.OrdnerName != null)
                                .GroupBy(a => (a.Bereich ?? "") + "|" + a.OrdnerName, StringComparer.OrdinalIgnoreCase)
                                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var gesehen = new HashSet<int>();
        int neu = 0, geaendert = 0, weg = 0;
        // 1.488: reine Zeilen der externen Quelle nach Nummer (für "liegt jetzt auch im OneDrive")
        var extZeilen = PoolAuftrag.ExternQuelle == null ? new List<PoolAuftrag>()
                       : PoolLaden(mitPlan: false).Where(a => IstExtern(a) && a.Status != "weg" && a.OrdnerPfad == null).ToList();
        var extBenutzt = new HashSet<int>();
        PoolAuftrag? ExternZeileFuer(PoolAuftrag f) =>
            extZeilen.FirstOrDefault(z => !extBenutzt.Contains(z.Id)
                                           && Nummern(z).Intersect(Nummern(f), StringComparer.OrdinalIgnoreCase).Any());

        var speichern = new List<PoolAuftrag>();
        var wegIds = new List<int>();
        var zurueck = new List<int>();
        {
            foreach (var f in gefunden)
            {
                if (!nachPfad.TryGetValue(f.OrdnerPfad!, out var alt))
                    nachName.TryGetValue((f.Bereich ?? "") + "|" + f.OrdnerName, out alt);   // verschoben, z. B. nach "2 - Fertig N"
                if (alt != null && !gesehen.Contains(alt.Id))
                {
                    gesehen.Add(alt.Id);
                    if (alt.OrdnerPfad == f.OrdnerPfad && alt.Ablage == f.Ablage && alt.Status == f.Status && alt.OrdnerName == f.OrdnerName
                        && alt.Bereich == f.Bereich && alt.AnlagenGespeichert == alt.AnlagenSchluessel) continue;
                    var n = alt.Kopie();
                    n.OrdnerPfad = f.OrdnerPfad; n.OrdnerName = f.OrdnerName; n.Ablage = f.Ablage; n.Status = f.Status;
                    n.Bereich = f.Bereich;   // 1.264: Name der Ablage immer nachziehen (z. B. "Ablage Test" -> "Ablage", wenn ein Plugin dazukommt)
                    // Aus dem Ordnernamen nur ergänzen, was fehlt (Werte aus dem Arbeitsauftrag bleiben)
                    n.Ort ??= f.Ort; n.OrtZusatz ??= f.OrtZusatz; n.Taetigkeit ??= f.Taetigkeit;
                    n.AuftragNr ??= f.AuftragNr; n.BestellNr ??= f.BestellNr;
                    n.SteuererKuerzel ??= f.SteuererKuerzel; n.OrdnerDatum ??= f.OrdnerDatum;
                    speichern.Add(n);
                    geaendert++;
                }
                else if (ExternZeileFuer(f) is { } ext)
                {
                    // 1.488: Auftrag kam schon aus der externen Liste -> dieselbe Zeile wird jetzt die Ordner-Zeile.
                    // Ordner ist führend, die externe Liste füllt nur Lücken. Id bleibt (Planungsnotiz bleibt dran).
                    gesehen.Add(ext.Id);
                    extBenutzt.Add(ext.Id);
                    f.Id = ext.Id;
                    f.EingelesenAm = ext.EingelesenAm ?? DateTime.Now;
                    f.Markiert |= ext.Markiert;
                    f.Ausgeblendet |= ext.Ausgeblendet;
                    ExternLueckenFuellen(f, ext);
                    speichern.Add(f);
                    geaendert++;
                }
                else
                {
                    f.Id = 0;
                    f.EingelesenAm = DateTime.Now;
                    speichern.Add(f);
                    neu++;
                }
            }
            foreach (var alt in vorhanden)
            {
                if (gesehen.Contains(alt.Id) || alt.Status == "weg") continue;
                // 1.273: \ und / gleich behandeln (Links und Pfade kommen aus verschiedenen Quellen;
                // vorher klappte es unter Windows nur mit \, aufgefallen beim Testlauf auf GitHub)
                string pfad = alt.OrdnerPfad!.Replace('\\', '/');
                if (!wurzeln.Any(w => pfad.StartsWith(w.Replace('\\', '/').TrimEnd('/') + "/", StringComparison.OrdinalIgnoreCase)))
                    continue;   // gehört zu einem Bereich, der diesmal nicht durchsucht wurde
                // 1.492 (Anwender): Ordner eines Auftrags aus der externen Liste gelöscht -> wieder eine reine
                // externe Zeile (ohne Ordner), statt "weg". Dann kommt beim Einplanen wieder die Ordner-Frage.
                if (OrdnerWiederExtern(alt)) zurueck.Add(alt.Id); else wegIds.Add(alt.Id);
                weg++;
            }
        }
        if (speichern.Count + wegIds.Count + zurueck.Count > 0)
            Schreiben(s => { PoolSpeichernIn(s, speichern); PoolWegSetzen(s, wegIds); PoolOrdnerLoesen(s, zurueck); return 0; });
        return (neu, geaendert, weg);
    }

    /// <summary>
    /// Eine Liste (z. B. aus einer Excel-Datei, von einem Plugin gelesen) mit dem Pool abgleichen.
    /// quelle = Wert in der Spalte quelle (nur diese Zeilen zählen), schluessel = woran ein Auftrag
    /// wiedererkannt wird (z. B. eine Listennummer). Bis 1.262 hieß das PoolAusAbgleichen.
    /// Ergebnis: (neu, geändert, weg).
    /// </summary>
    public (int Neu, int Geaendert, int Weg) PoolListeAbgleichen(string quelle, List<PoolAuftrag> gefunden, Func<PoolAuftrag, string?> schluessel)
    {
        foreach (var f in gefunden) f.Quelle = quelle;
        gefunden = gefunden.Where(f => !string.IsNullOrWhiteSpace(schluessel(f))).ToList();
        var vorhanden = PoolLaden(mitPlan: false).Where(a => a.Quelle == quelle && !string.IsNullOrWhiteSpace(schluessel(a)))
                                   .GroupBy(a => schluessel(a)!.Trim(), StringComparer.OrdinalIgnoreCase)
                                   .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var gesehen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int neu = 0, geaendert = 0, weg = 0;
        var speichern = new List<PoolAuftrag>();
        var wegIds = new List<int>();
        {
            foreach (var f in gefunden)
            {
                if (!gesehen.Add(schluessel(f)!.Trim())) continue;   // doppelte Nummer in der Liste: erste zählt
                if (vorhanden.TryGetValue(schluessel(f)!.Trim(), out var alt))
                {
                    f.Id = alt.Id;
                    f.EingelesenAm = alt.EingelesenAm;
                    // 1.489: was nicht aus der Liste kommt, bleibt (Haken "ausgeblendet", Werte der externen Liste)
                    f.Ausgeblendet = alt.Ausgeblendet;
                    f.ExternPhase ??= alt.ExternPhase; f.ExternUngelesen ??= alt.ExternUngelesen; f.ExternKuerzel ??= alt.ExternKuerzel;
                    Auftragspool.AnlagenErkennen(f);
                    if (alt.AnlagenGespeichert == alt.AnlagenSchluessel
                        && PoolSpalten.Where(sp => sp.Spalte != "eingelesen_am").All(sp => Equals(T(sp.Holen(alt)), T(sp.Holen(f))))) continue;
                    speichern.Add(f);
                    geaendert++;
                }
                else { f.Id = 0; f.EingelesenAm = DateTime.Now; speichern.Add(f); neu++; }
            }
            foreach (var (nr, alt) in vorhanden)
                if (!gesehen.Contains(nr) && alt.Status != "weg") { wegIds.Add(alt.Id); weg++; }
        }
        if (speichern.Count + wegIds.Count > 0)
            Schreiben(s => { PoolSpeichernIn(s, speichern); PoolWegSetzen(s, wegIds); return 0; });
        return (neu, geaendert, weg);
    }

    /// <summary>Vor- und Nachnamen aller aktuellen Steuerer (für das Kürzel im Ordnernamen).</summary>
    public List<(int Id, string? Vorname, string? Nachname)> SteuererNamen()
    {
        var liste = new List<(int, string?, string?)>();
        Abfrage("""
            SELECT DISTINCT m.id, m.vorname, m.nachname
            FROM mitarbeiter m
            JOIN mitarbeiter_rolle mr ON mr.mitarbeiter_id = m.id
            JOIN rolle r ON r.id = mr.rolle_id
            WHERE r.name IN ('Steuerer', 'Hilfssteuerer')
              AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @heute)
            """, r => liste.Add((Convert.ToInt32(r["id"]), Text(r, "vorname"), Text(r, "nachname"))),
            ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return liste;
    }

    /// <summary>Vor- und Nachname eines Mitarbeiters.</summary>
    public (string? Vorname, string? Nachname) MitarbeiterName(int id)
    {
        (string?, string?) name = (null, null);
        Abfrage("SELECT vorname, nachname FROM mitarbeiter WHERE id = @id",
                r => name = (Text(r, "vorname"), Text(r, "nachname")), ("@id", id));
        return name;
    }

    /// <summary>
    /// 1.204: Aufträge im Pool mit dieser Auftrags- oder Bestellnummer (ohne "weg").
    /// Damit funktioniert eine Bestellnummer im Planer wie eine Auftragsnummer und umgekehrt.
    /// </summary>
    public List<PoolAuftrag> PoolMitNummer(params string?[] nummern)
    {
        var liste = new List<PoolAuftrag>();
        var nr = nummern.Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n!.Trim()).Distinct().ToList();
        if (nr.Count == 0 || !HatAuftragspool) return liste;
        var par = nr.Select((n, i) => ($"@n{i}", (object?)n)).ToArray();
        string inListe = string.Join(", ", par.Select(p => p.Item1));
        Abfrage($"SELECT id, planungsnotiz{NotizHtmlSpalte}, {string.Join(", ", PoolSpalten.Select(s => s.Spalte))} FROM auftrag " +
                $"WHERE abteilung_id = @a AND (status IS NULL OR status <> 'weg') AND (auftrag_nr IN ({inListe}) OR bestell_nr IN ({inListe}))",
            r => liste.Add(PoolZeile(r)), par.Append(("@a", (object?)_einstellungen.AbteilungId)).ToArray());
        return liste;
    }

    // =================================================================
    //  1.201: Planungsnotiz, Historie, Verschiebungen
    // =================================================================

    // ---- 1.623: Formatierung der Planungsnotiz -------------------------
    // Die Spalte planungsnotiz_html legt die Schema-Prüfung an (wer ALTER darf). Solange sie fehlt
    // (z. B. Kollegen-Zugang ohne ALTER-Recht und noch kein Admin-Start), wird sie weder gelesen noch
    // geschrieben, die Notiz bleibt dann einfacher Text. VBA-Vergleich: If SpalteVorhanden(...) Then ...
    private bool? _hatNotizHtml;
    private bool HatNotizHtml
    {
        get
        {
            if (_hatNotizHtml is { } schon) return schon;
            try { _hatNotizHtml = SpaltenVon("auftrag").Contains("planungsnotiz_html"); }
            catch (Exception) { return false; }   // Tabelle fehlt noch: beim nächsten Mal wieder fragen
            return _hatNotizHtml.Value;
        }
    }
    private string NotizHtmlSpalte => HatNotizHtml ? ", planungsnotiz_html" : "";

    private static bool HatSpalte(DbDataReader r, string name)
    {
        for (int i = 0; i < r.FieldCount; i++)
            if (string.Equals(r.GetName(i), name, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    /// <summary>
    /// 1.623: Notiz mit Formatierung speichern (html = null: keine Formatierung). Ohne Spalte planungsnotiz_html
    /// nur den Text. Die alte Fassung PoolNotizSpeichern(id, notiz) bleibt für Plugins (siehe PluginSchnittstelleTests).
    /// </summary>
    public void PoolNotizMitFormatSpeichern(int id, string? notiz, string? html)
    {
        string? text = string.IsNullOrWhiteSpace(notiz) ? null : notiz.Trim();
        if (!HatNotizHtml) { PoolNotizSpeichern(id, text); return; }
        Schreiben(s => s.Ausfuehren("UPDATE auftrag SET planungsnotiz = @n, planungsnotiz_html = @h WHERE id = @id",
                                    ("@n", text), ("@h", text == null ? null : html), ("@id", id)));
    }

    /// <summary>Notiz zur Planung/Steuerung speichern (leer = löschen).</summary>
    public void PoolNotizSpeichern(int id, string? notiz) =>
        Schreiben(s => s.Ausfuehren("UPDATE auftrag SET planungsnotiz = @n WHERE id = @id",
                                    ("@n", string.IsNullOrWhiteSpace(notiz) ? null : notiz.Trim()), ("@id", id)));

    /// <summary>Ein Tag im Plan mit diesem Auftrag (für die Historie).</summary>
    public sealed record PoolPlanTag(int EinsatzId, DateOnly Datum, string Wer, string? Taetigkeit, string? Status, string? NeuPlanenGrund);

    /// <summary>Eine Verschiebung (Eintrag mit der Maus an einen anderen Tag/zu jemand anderem gezogen).</summary>
    public sealed record PoolVerschiebung(DateTime? Am, DateOnly? VonDatum, DateOnly? NachDatum, string? VonWem, string? NachWem);

    /// <summary>
    /// 28.12.2026: Aufträge mit Listen-Nummer zählen auch Plan-Einträge, in deren Tätigkeit oder Hinweis die Listen-Nummer
    /// steht – nötig, solange es noch keine echte Auftragsnummer gab (dann steht im Eintrag nur ein Platzhalter) und
    /// danach, damit diese alten Einträge bei der echten Nummer mitzählen. Einträge, die schon über die echte Nummer
    /// zählen, nicht doppelt. VBA-Vergleich: zusätzlich ZÄHLENWENN(Tätigkeit; "*" &amp; Listennummer &amp; "*").
    /// </summary>
    private void ListenNummerImPlan(List<PoolAuftrag> liste, Action<PoolAuftrag, int, DateOnly, DateOnly> dazu)
    {
        var jeNr = liste.Where(a => !string.IsNullOrWhiteSpace(a.ListenNr) && a.ListenNr!.Trim().Length >= 3)
                        .GroupBy(a => a.ListenNr!.Trim(), StringComparer.OrdinalIgnoreCase)
                        .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);
        if (jeNr.Count == 0) return;
        // Nur Einträge lesen, die so eine Nummer überhaupt enthalten können (haben alle Nummern einen Bindestrich:
        // nur Texte mit Bindestrich) – spart auf entfernten Datenbanken viel Lesen.
        string filter = jeNr.Keys.All(k => k.Contains('-')) ? "(taetigkeit LIKE '%-%' OR hinweis LIKE '%-%')" : "(taetigkeit IS NOT NULL OR hinweis IS NOT NULL)";
        var treffer = new Dictionary<PoolAuftrag, (int N, DateOnly Erster, DateOnly Letzter)>();
        Abfrage($"SELECT auftrag_nr, datum, taetigkeit, hinweis FROM einsatz WHERE datum IS NOT NULL AND {filter}", r =>
        {
            var woerter = PoolAuftrag.NummernWoerter((Text(r, "taetigkeit") ?? "") + " " + (Text(r, "hinweis") ?? "")).ToList();
            if (woerter.Count == 0) return;
            string? eigene = Text(r, "auftrag_nr")?.Trim();
            var tag = AlsDatum(r["datum"]);
            foreach (var w in woerter)
                if (jeNr.TryGetValue(w, out var auftraege))
                    foreach (var a in auftraege)
                    {
                        // zählt schon über die echte Auftrags-/Bestellnummer
                        if (!PoolAuftrag.IstPlatzhalter(eigene) && (string.Equals(eigene, a.AuftragNr?.Trim(), StringComparison.OrdinalIgnoreCase)
                                                                   || string.Equals(eigene, a.BestellNr?.Trim(), StringComparison.OrdinalIgnoreCase))) continue;
                        var t = treffer.TryGetValue(a, out var alt) ? alt : (N: 0, Erster: tag, Letzter: tag);
                        treffer[a] = (t.N + 1, t.Erster < tag ? t.Erster : tag, t.Letzter > tag ? t.Letzter : tag);
                    }
        });
        foreach (var (a, t) in treffer) dazu(a, t.N, t.Erster, t.Letzter);
    }

    /// <summary>Alle Plan-Einträge mit dieser Auftrags- oder Bestellnummer (oder der Listen-Nummer im Text) und alle gemerkten Verschiebungen.</summary>
    public (List<PoolPlanTag> Tage, List<PoolVerschiebung> Verschoben) PoolHistorie(PoolAuftrag a)
    {
        var tage = new List<PoolPlanTag>();
        var verschoben = new List<PoolVerschiebung>();
        // 28.12.2026: Platzhalter statt Nummer verbinden nichts; dafür zählt die Listen-Nummer in Tätigkeit/Hinweis
        var nummern = new[] { a.AuftragNr, a.BestellNr }.Where(n => !PoolAuftrag.IstPlatzhalter(n)).Select(n => n!.Trim()).Distinct().ToList();
        string? listenNr = a.ListenNr?.Trim() is { Length: >= 3 } ln ? ln : null;
        if (nummern.Count == 0 && listenNr == null) return (tage, verschoben);
        var par = nummern.Select((n, i) => ($"@n{i}", (object?)n)).ToList();
        string liste = par.Count > 0 ? string.Join(", ", par.Select(p => p.Item1)) : "NULL";
        string bedingung = $"e.auftrag_nr IN ({liste})";
        if (listenNr != null)
        {
            bedingung = $"({bedingung} OR e.taetigkeit LIKE @l OR e.hinweis LIKE @l)";
            par.Add(("@l", "%" + listenNr + "%"));   // grob vorfiltern, genau prüft unten NummernWoerter
        }
        var gesehen = new HashSet<int>();
        Abfrage($"""
            SELECT e.id, e.datum, e.auftrag_nr, e.taetigkeit, e.hinweis, e.neu_planen_grund, e.info_titel,
                   m.anzeigename, m.vorname, m.nachname, s.name AS standort, es.symbol, es.beschreibung
            FROM einsatz e
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN standort s ON s.id = e.standort_id
            LEFT JOIN erledigt_status es ON es.id = e.status_id
            WHERE {bedingung} AND e.datum IS NOT NULL   -- 1.281: ohne TRIM, sonst hilft der Index nicht
            ORDER BY e.datum, e.id
            """, r =>
            {
                int id = Convert.ToInt32(r["id"]);
                if (!gesehen.Add(id)) return;
                // Treffer nur über die Listen-Nummer: sie muss als eigenes Wort im Text stehen (nicht „1257-24G“)
                if (listenNr != null && !nummern.Contains((Text(r, "auftrag_nr") ?? "").Trim(), StringComparer.OrdinalIgnoreCase)
                    && !PoolAuftrag.NummernWoerter((Text(r, "taetigkeit") ?? "") + " " + (Text(r, "hinweis") ?? ""))
                                   .Contains(listenNr, StringComparer.OrdinalIgnoreCase)) return;
                string wer = Text(r, "anzeigename") ?? string.Join(" ", new[] { Text(r, "vorname"), Text(r, "nachname") }.Where(x => x != null));
                if (string.IsNullOrWhiteSpace(wer)) wer = "Info " + (Text(r, "info_titel") ?? Text(r, "standort") ?? "");
                tage.Add(new PoolPlanTag(id, AlsDatum(r["datum"]), wer.Trim(), Text(r, "taetigkeit"),
                                         Text(r, "beschreibung") ?? Text(r, "symbol"), Text(r, "neu_planen_grund")));
            }, par.ToArray());
        if (par.Count == 0 || nummern.Count == 0) return (tage, verschoben);
        var nurNummern = par.Where(p => p.Item1 != "@l").ToArray();
        try
        {
            Abfrage($"SELECT am, von_datum, nach_datum, von_wem, nach_wem FROM auftrag_verlauf WHERE auftrag_nr IN ({liste}) ORDER BY am", r =>
                verschoben.Add(new PoolVerschiebung(
                    DateTime.TryParse(T(r["am"]), CultureInfo.InvariantCulture, DateTimeStyles.None, out var z) ? z : null,
                    AlsDatumOderNull(r["von_datum"]), AlsDatumOderNull(r["nach_datum"]), T(r["von_wem"]), T(r["nach_wem"]))), nurNummern);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank ohne Tabelle: nur keine Verschiebungen */ }
        return (tage, verschoben);
    }

    /// <summary>
    /// Nach dem Ziehen eines Eintrags merken, wohin er ging (nur wenn er eine Auftragsnummer hat).
    /// Die Nummer holt sich der Befehl selbst aus dem Eintrag.
    /// </summary>
    public void PoolVerschiebungMerken(int einsatzId, DateOnly von, string vonWem, DateOnly nach, string nachWem, int? durch)
    {
        if (NurLesen) return;
        Schreiben(s => s.Ausfuehren("""
            INSERT INTO auftrag_verlauf (auftrag_nr, einsatz_id, von_datum, nach_datum, von_wem, nach_wem, am, durch_id)
            SELECT TRIM(auftrag_nr), id, @von, @nach, @vw, @nw, @am, @durch FROM einsatz
            WHERE id = @id AND auftrag_nr IS NOT NULL AND TRIM(auftrag_nr) <> ''
            """,
            ("@id", einsatzId), ("@von", Datumshilfe.FuerDatenbank(von)), ("@nach", Datumshilfe.FuerDatenbank(nach)),
            ("@vw", vonWem), ("@nw", nachWem), ("@am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")), ("@durch", durch)));
    }

    // =================================================================
    //  1.488: Bestellungen aus einer externen Liste übernehmen (vom Plugin)
    // =================================================================

    /// <summary>
    /// Bestellungen der externen Quelle (PoolAuftrag.ExternQuelle) in den Pool übernehmen. Wiedererkannt wird eine Bestellung an der
    /// Bestellnummer (2100…) ODER der Auftragsnummer (92…). 1.488: Gibt es den Auftrag schon
    /// aus dem OneDrive-Ordner, kommen die externen Werte in DIESE Zeile (Ordner ist führend, die externe Liste füllt
    /// nur Lücken). Eine frühere reine externe Zeile für denselben Auftrag wird dabei aufgelöst
    /// (Status "weg", Notiz und Markierung wandern mit). Nie wird ein Auftrag "weg", nur weil er in der externen Liste fehlt.
    /// Ergebnis: (neu, geändert, zusammengeführt).
    /// </summary>
    public (int Neu, int Geaendert, int Zusammen) PoolExternUebernehmen(List<PoolAuftrag> gefunden)
    {
        if (PoolAuftrag.ExternQuelle is not { } quelle) return (0, 0, 0);
        // 1.491: Nicht mehr je Seite den ganzen Pool mit allen Spalten (Volltext!) laden - auf Azure
        // dauerte das je Seite spürbar. Erst nur die Nummern aller Zeilen holen, dann ganz nur die Zeilen,
        // die zu dieser Seite passen. VBA-Vergleich: erst nur die Schlüsselspalte durchsuchen, dann die Treffer lesen.
        var alle = PoolKandidatenLaden(gefunden);
        // Wie in VBA ein Dictionary: Nummer -> alle Zeilen mit dieser Nummer
        var nachNummer = new Dictionary<string, List<PoolAuftrag>>(StringComparer.OrdinalIgnoreCase);
        foreach (var a in alle)
            foreach (var nr in Nummern(a))
            {
                if (!nachNummer.TryGetValue(nr, out var l)) nachNummer[nr] = l = new List<PoolAuftrag>();
                l.Add(a);
            }
        var speichern = new List<PoolAuftrag>();
        var wegIds = new List<int>();
        var notizen = new List<(int Id, string Notiz)>();
        var gesehen = new HashSet<string>();
        int neu = 0, geaendert = 0, zusammen = 0;
        foreach (var f in gefunden)
        {
            if (string.IsNullOrWhiteSpace(f.BestellNr) || !gesehen.Add(f.BestellNr.Trim())) continue;
            var treffer = Nummern(f).SelectMany(nr => nachNummer.GetValueOrDefault(nr) ?? new()).Distinct().ToList();
            // 1.489 (Anwender: "Wichtig ist die Auftragsnummer, eine Bestellung kann es mehrfach geben"):
            // Haben beide eine Auftragsnummer und sie ist verschieden, ist es ein anderer Auftrag derselben Bestellung.
            treffer = treffer.Where(a => a.Quelle == quelle || AuftragKern(a.AuftragNr) is not { } x
                                         || AuftragKern(f.AuftragNr) is not { } y || x == y).ToList();
            // Ordner-Zeile (lebend bevorzugt) und reine externe Zeile getrennt suchen
            // Ordner-Zeile zuerst; alle weiteren Zeilen (z. B. aus einer Plugin-Liste) bekommen die Lücken auch gefüllt
            // 1.489: "weg"-Zeilen (Ordner gelöscht) nicht mehr füllen, dann bleibt die externe Zeile sichtbar
            var andere = treffer.Where(a => a.Quelle != quelle && a.Status != "weg")
                                .OrderBy(a => a.Status == "weg" ? 1 : 0).ThenBy(a => a.OrdnerPfad == null ? 1 : 0).ToList();
            var ordner = andere.FirstOrDefault();
            foreach (var weitere in andere.Skip(1).Where(a => a.Status != "weg"))
            {
                var w = weitere.Kopie();
                ExternLueckenFuellen(w, f);
                if (!Gleich(weitere, w)) { speichern.Add(w); geaendert++; }
            }
            var ext = treffer.Where(a => a.Quelle == quelle).OrderBy(a => a.Status == "weg" ? 1 : 0).FirstOrDefault();

            if (ordner == null && ext == null)
            {
                f.Id = 0;
                f.Quelle = quelle;
                f.Bereich ??= PoolAuftrag.ExternName;
                f.EingelesenAm = DateTime.Now;
                speichern.Add(f);
                neu++;
                continue;
            }
            if (ordner != null)
            {
                // Auftrag liegt schon im OneDrive: die externe Liste füllt nur Lücken
                var n = ordner.Kopie();
                ExternLueckenFuellen(n, f);
                if (ext != null && ext.Status != "weg")
                {
                    // Doppelte reine externe Zeile auflösen, Notiz und Markierung mitnehmen
                    n.Markiert |= ext.Markiert;
                    if (string.IsNullOrWhiteSpace(n.Planungsnotiz) && !string.IsNullOrWhiteSpace(ext.Planungsnotiz))
                        notizen.Add((n.Id, ext.Planungsnotiz!));
                    wegIds.Add(ext.Id);
                    zusammen++;
                }
                if (!Gleich(ordner, n)) { speichern.Add(n); geaendert++; }
                continue;
            }
            // Nur in der externen Liste: sie ist führend
            var m = ext!.Kopie();
            m.Taetigkeit = f.Taetigkeit ?? m.Taetigkeit;
            m.Ort = f.Ort ?? m.Ort; m.OrtZusatz = f.OrtZusatz ?? m.OrtZusatz; m.Plz = f.Plz ?? m.Plz;
            m.AusfuehrungVon = f.AusfuehrungVon ?? m.AusfuehrungVon; m.AusfuehrungBis = f.AusfuehrungBis ?? m.AusfuehrungBis;
            m.AuftragDatum = f.AuftragDatum ?? m.AuftragDatum; m.AuftragNr ??= f.AuftragNr;
            m.Status = f.Status;
            m.Volltext = f.Volltext ?? m.Volltext;
            m.Ansprechpartner = f.Ansprechpartner ?? m.Ansprechpartner;
            m.AnsprechpartnerTel = f.AnsprechpartnerTel ?? m.AnsprechpartnerTel;
            m.Beschreibung = f.Beschreibung ?? m.Beschreibung;
            m.OrtLink = f.OrtLink ?? m.OrtLink;
            m.ExternPhase = f.ExternPhase ?? m.ExternPhase;
            m.ExternUngelesen = f.ExternUngelesen ?? m.ExternUngelesen;
            m.ExternKuerzel = f.ExternKuerzel ?? m.ExternKuerzel;
            if (!Gleich(ext, m)) { speichern.Add(m); geaendert++; }
        }
        if (speichern.Count + wegIds.Count > 0)
            Schreiben(s => { PoolSpeichernIn(s, speichern); PoolWegSetzen(s, wegIds); return 0; });
        foreach (var (id, notiz) in notizen) PoolNotizSpeichern(id, notiz);
        return (neu, geaendert, zusammen);
    }

    /// <summary>
    /// 1.491: Zeilen der Abteilung, die über Auftrags-/Bestellnummer zu den gefundenen Bestellungen passen
    /// (gleiche Treffer wie mit dem ganzen Pool). Schritt 1 liest nur id + Nummern, Schritt 2 die Treffer
    /// vollständig in Paketen zu 500 (Grenze für Parameter je Befehl).
    /// </summary>
    private List<PoolAuftrag> PoolKandidatenLaden(List<PoolAuftrag> gefunden)
    {
        var gesucht = gefunden.SelectMany(Nummern).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var ids = new HashSet<int>();
        bool externDa = false;
        Abfrage("SELECT id, quelle, auftrag_nr, bestell_nr, extern_phase FROM auftrag WHERE abteilung_id = @a", r =>
            {
                var k = new PoolAuftrag { AuftragNr = T(r["auftrag_nr"]), BestellNr = T(r["bestell_nr"]) };
                if (PoolAuftrag.ExternQuelle is { } q && T(r["quelle"]) == q || T(r["extern_phase"]) != null) externDa = true;
                if (Nummern(k).Any(gesucht.Contains)) ids.Add(Convert.ToInt32(r["id"]));
            }, ("@a", _einstellungen.AbteilungId));
        PoolAuftrag.ExternBenutzt = externDa || gefunden.Count > 0;   // wie PoolLaden: es gibt externe Zeilen
        var liste = new List<PoolAuftrag>();
        foreach (var paket in ids.Chunk(500))
        {
            var par = paket.Select((id, i) => ($"@i{i}", (object?)id)).ToArray();
            Abfrage($"SELECT id, planungsnotiz{NotizHtmlSpalte}, {string.Join(", ", PoolSpalten.Select(s => s.Spalte))} FROM auftrag " +
                    $"WHERE abteilung_id = @a AND id IN ({string.Join(", ", par.Select(p => p.Item1))})",
                r => liste.Add(PoolZeile(r)), par.Append(("@a", (object?)_einstellungen.AbteilungId)).ToArray());
        }
        return liste;
    }

    /// <summary>
    /// 1.489: Auftragsnummer zum Vergleichen: ohne Leerzeichen/Punkte zwischen Zifferngruppen; passt das
    /// Nummernmuster des Plugins, nur dieser Teil. Leer = null.
    /// </summary>
    private static string? AuftragKern(string? nr)
    {
        if (string.IsNullOrWhiteSpace(nr)) return null;
        string t = System.Text.RegularExpressions.Regex.Replace(nr, @"(?<=\d)[ .](?=\d{3})", "").Trim();
        if (t.EndsWith(".0")) t = t[..^2];
        return Erweiterungen.Auftraege.NummernMuster?.Match(t) is { Success: true } m ? m.Value : t;
    }

    /// <summary>Stammt die Zeile aus der externen Quelle?</summary>
    private static bool IstExtern(PoolAuftrag a) => PoolAuftrag.ExternQuelle is { } q && a.Quelle == q;

    /// <summary>Auftrags- und Bestellnummer einer Zeile (ohne leere).</summary>
    private static IEnumerable<string> Nummern(PoolAuftrag a)
    {
        // 1.488: Nummern auch aus Text mit Leerzeichen/Punkten ("123 456 789", "123456789.0") und
        // aus Feldern mit mehreren Nummern (z. B. Plugin-Listen) herausholen.
        var ergebnis = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var n in new[] { a.BestellNr, a.AuftragNr })
        {
            if (string.IsNullOrWhiteSpace(n)) continue;
            ergebnis.Add(n.Trim());
            string ohne = System.Text.RegularExpressions.Regex.Replace(n, @"(?<=\d)[ .](?=\d{3})", "");
            if (ohne != n.Trim()) ergebnis.Add(ohne.Trim());
            // Muster für Nummern im Text kommt vom Plugin (z. B. feste Ziffernfolgen)
            if (Erweiterungen.Auftraege.NummernMuster is { } muster)
                foreach (System.Text.RegularExpressions.Match m in muster.Matches(ohne))
                    ergebnis.Add(m.Value);
        }
        return ergebnis;
    }

    /// <summary>
    /// 1.488 (Anwender): Auftrag nachträglich mit einer Bestellung der externen Liste verknüpfen
    /// (Bestellnummer von Hand in der Spalte "Bestellung" eingetragen). Gibt es die Bestellung als
    /// reine externe Zeile, kommen deren Werte in diesen Auftrag und die externe Zeile wird aufgelöst.
    /// Ergebnis: true = verknüpft.
    /// </summary>
    public bool PoolMitExternVerknuepfen(PoolAuftrag a)
    {
        var nummern = Nummern(a).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (nummern.Count == 0 || PoolAuftrag.ExternQuelle == null || IstExtern(a)) return false;
        var ext = PoolLaden(mitPlan: false).FirstOrDefault(z => IstExtern(z) && z.Status != "weg" && z.Id != a.Id
                                                               && Nummern(z).Any(nummern.Contains));
        if (ext == null) return false;
        var n = a.Kopie();
        ExternLueckenFuellen(n, ext);
        n.Markiert |= ext.Markiert;
        Schreiben(s => { PoolSpeichernIn(s, new List<PoolAuftrag> { n }); PoolWegSetzen(s, new List<int> { ext.Id }); return 0; });
        if (string.IsNullOrWhiteSpace(a.Planungsnotiz) && !string.IsNullOrWhiteSpace(ext.Planungsnotiz)) PoolNotizSpeichern(a.Id, ext.Planungsnotiz);
        return true;
    }

    /// <summary>Sind zwei Zeilen in allen gespeicherten Spalten gleich? (Dann muss nichts geschrieben werden.)</summary>
    private static bool Gleich(PoolAuftrag a, PoolAuftrag b) =>
        PoolSpalten.Where(sp => sp.Spalte != "eingelesen_am").All(sp => Equals(T(sp.Holen(a)), T(sp.Holen(b))));

    /// <summary>
    /// Werte aus der externen Liste in eine Zeile aus dem OneDrive-Ordner übernehmen: nur was dort fehlt,
    /// dazu immer die externen Spalten (Phase usw.) und deren Text unten im "Ganzen Text".
    /// </summary>
    private static void ExternLueckenFuellen(PoolAuftrag n, PoolAuftrag ext)
    {
        n.BestellNr ??= ext.BestellNr; n.AuftragNr ??= ext.AuftragNr;
        n.Taetigkeit ??= ext.Taetigkeit; n.Ort ??= ext.Ort; n.OrtZusatz ??= ext.OrtZusatz; n.Plz ??= ext.Plz;
        n.AusfuehrungVon ??= ext.AusfuehrungVon; n.AusfuehrungBis ??= ext.AusfuehrungBis;
        n.AuftragDatum ??= ext.AuftragDatum;
        n.Ansprechpartner ??= ext.Ansprechpartner; n.AnsprechpartnerTel ??= ext.AnsprechpartnerTel;
        n.Beschreibung ??= ext.Beschreibung; n.OrtLink ??= ext.OrtLink;
        n.ExternPhase = ext.ExternPhase ?? n.ExternPhase;
        n.ExternUngelesen = ext.ExternUngelesen ?? n.ExternUngelesen;
        n.ExternKuerzel = ext.ExternKuerzel ?? n.ExternKuerzel;
        if (!string.IsNullOrWhiteSpace(ext.Volltext))
        {
            // alten Teil der externen Liste ersetzen, Ordner-Text davor bleibt.
            // Erkannt wird er an seiner ersten Zeile (bis zum ersten Doppelpunkt).
            string text = n.Volltext ?? "";
            string kopf = ext.Volltext.Split('\n', 2)[0].Trim();
            int doppel = kopf.IndexOf(':');
            if (doppel > 0) kopf = kopf[..(doppel + 1)];
            int i = text.IndexOf(kopf, StringComparison.Ordinal);
            if (i >= 0) text = text[..i].TrimEnd();
            n.Volltext = (text.Length > 0 ? text + "\n\n" : "") + ext.Volltext;
        }
    }
}
