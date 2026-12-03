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
        ("ordner_pfad", "NVARCHAR(1000)", a => a.OrdnerPfad, (a, v) => a.OrdnerPfad = T(v)),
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
        ("eingelesen_am", "DATETIME", a => a.EingelesenAm?.ToString("yyyy-MM-dd HH:mm:ss"),
            (a, v) => a.EingelesenAm = DateTime.TryParse(T(v), CultureInfo.InvariantCulture, DateTimeStyles.None, out var z) ? z : null),
    };

    private static string? T(object? v) => v == null || v is DBNull ? null : Convert.ToString(v, CultureInfo.InvariantCulture) is { Length: > 0 } s ? s : null;
    private static string? D(DateOnly? d) => d is { } x ? Datumshilfe.FuerDatenbank(x) : null;
    private static DateOnly? AlsDatumOderNull(object? v) => T(v) is { } s ? Datumshilfe.AusDatenbank(s) : null;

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
                                     .Append("    planungsnotiz NVARCHAR(4000) NULL");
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
    public List<PoolAuftrag> PoolLaden()
    {
        var liste = new List<PoolAuftrag>();
        Abfrage($"SELECT id, planungsnotiz, {string.Join(", ", PoolSpalten.Select(s => s.Spalte))} FROM auftrag WHERE abteilung_id = @a",
            r => liste.Add(PoolZeile(r)), ("@a", _einstellungen.AbteilungId));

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
        foreach (var a in liste)
        {
            foreach (var nr in new[] { a.AuftragNr, a.BestellNr })
                if (nr != null && imPlan.TryGetValue(nr, out var p))
                {
                    a.Eingeplant += p.N;
                    a.ErsterTag = a.ErsterTag is { } e && e < p.Erster ? e : p.Erster;
                    a.LetzterTag = a.LetzterTag is { } l && l > p.Letzter ? l : p.Letzter;
                }
        }
        return liste;
    }

    private static PoolAuftrag PoolZeile(DbDataReader r)
    {
        var a = new PoolAuftrag { Id = Convert.ToInt32(r["id"]) };
        foreach (var s in PoolSpalten) s.Setzen(a, r[s.Spalte]);
        a.Planungsnotiz = T(r["planungsnotiz"]);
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

    /// <summary>
    /// Ergebnis eines Ordner-Durchlaufs (Ablagen) mit dem Pool abgleichen.
    /// wurzeln = die durchsuchten Bereichsordner: Pool-Zeilen darunter, die nicht mehr gefunden
    /// wurden, bekommen Status "weg". Ergebnis: (neu, geändert, weg).
    /// </summary>
    public (int Neu, int Geaendert, int Weg) PoolOrdnerAbgleichen(List<PoolAuftrag> gefunden, IReadOnlyList<string> wurzeln)
    {
        var vorhanden = PoolLaden().Where(a => a.OrdnerPfad != null).ToList();
        var nachPfad = vorhanden.GroupBy(a => a.OrdnerPfad!, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var nachName = vorhanden.Where(a => a.OrdnerName != null)
                                .GroupBy(a => (a.Bereich ?? "") + "|" + a.OrdnerName, StringComparer.OrdinalIgnoreCase)
                                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        var gesehen = new HashSet<int>();
        int neu = 0, geaendert = 0, weg = 0;

        var speichern = new List<PoolAuftrag>();
        var wegIds = new List<int>();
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
                wegIds.Add(alt.Id);
                weg++;
            }
        }
        if (speichern.Count + wegIds.Count > 0)
            Schreiben(s => { PoolSpeichernIn(s, speichern); PoolWegSetzen(s, wegIds); return 0; });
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
        var vorhanden = PoolLaden().Where(a => a.Quelle == quelle && !string.IsNullOrWhiteSpace(schluessel(a)))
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
        Abfrage($"SELECT id, planungsnotiz, {string.Join(", ", PoolSpalten.Select(s => s.Spalte))} FROM auftrag " +
                $"WHERE abteilung_id = @a AND (status IS NULL OR status <> 'weg') AND (auftrag_nr IN ({inListe}) OR bestell_nr IN ({inListe}))",
            r => liste.Add(PoolZeile(r)), par.Append(("@a", (object?)_einstellungen.AbteilungId)).ToArray());
        return liste;
    }

    /// <summary>Wurde diese Bestellnummer schon eingelesen? (Zip im Download-Ordner nicht noch einmal anbieten)</summary>
    public bool PoolHatBestellung(string bestellNr)
    {
        bool da = false;
        Abfrage("SELECT COUNT(*) AS n FROM auftrag WHERE bestell_nr = @b AND quelle = 'zip'",
                r => da = Convert.ToInt32(r["n"]) > 0, ("@b", bestellNr));
        return da;
    }

    // =================================================================
    //  1.201: Planungsnotiz, Historie, Verschiebungen
    // =================================================================

    /// <summary>Notiz zur Planung/Steuerung speichern (leer = löschen).</summary>
    public void PoolNotizSpeichern(int id, string? notiz) =>
        Schreiben(s => s.Ausfuehren("UPDATE auftrag SET planungsnotiz = @n WHERE id = @id",
                                    ("@n", string.IsNullOrWhiteSpace(notiz) ? null : notiz.Trim()), ("@id", id)));

    /// <summary>Ein Tag im Plan mit diesem Auftrag (für die Historie).</summary>
    public sealed record PoolPlanTag(int EinsatzId, DateOnly Datum, string Wer, string? Taetigkeit, string? Status, string? NeuPlanenGrund);

    /// <summary>Eine Verschiebung (Eintrag mit der Maus an einen anderen Tag/zu jemand anderem gezogen).</summary>
    public sealed record PoolVerschiebung(DateTime? Am, DateOnly? VonDatum, DateOnly? NachDatum, string? VonWem, string? NachWem);

    /// <summary>Alle Plan-Einträge mit dieser Auftrags- oder Bestellnummer und alle gemerkten Verschiebungen.</summary>
    public (List<PoolPlanTag> Tage, List<PoolVerschiebung> Verschoben) PoolHistorie(PoolAuftrag a)
    {
        var tage = new List<PoolPlanTag>();
        var verschoben = new List<PoolVerschiebung>();
        var nummern = new[] { a.AuftragNr, a.BestellNr }.Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n!.Trim()).Distinct().ToList();
        if (nummern.Count == 0) return (tage, verschoben);
        var par = nummern.Select((n, i) => ($"@n{i}", (object?)n)).ToArray();
        string liste = string.Join(", ", par.Select(p => p.Item1));
        Abfrage($"""
            SELECT e.id, e.datum, e.taetigkeit, e.neu_planen_grund, e.info_titel,
                   m.anzeigename, m.vorname, m.nachname, s.name AS standort, es.symbol, es.beschreibung
            FROM einsatz e
            LEFT JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
            LEFT JOIN standort s ON s.id = e.standort_id
            LEFT JOIN erledigt_status es ON es.id = e.status_id
            WHERE e.auftrag_nr IN ({liste}) AND e.datum IS NOT NULL   -- 1.281: ohne TRIM, sonst hilft der Index nicht
            ORDER BY e.datum, e.id
            """, r =>
            {
                string wer = Text(r, "anzeigename") ?? string.Join(" ", new[] { Text(r, "vorname"), Text(r, "nachname") }.Where(x => x != null));
                if (string.IsNullOrWhiteSpace(wer)) wer = "Info " + (Text(r, "info_titel") ?? Text(r, "standort") ?? "");
                tage.Add(new PoolPlanTag(Convert.ToInt32(r["id"]), AlsDatum(r["datum"]), wer.Trim(), Text(r, "taetigkeit"),
                                         Text(r, "beschreibung") ?? Text(r, "symbol"), Text(r, "neu_planen_grund")));
            }, par);
        try
        {
            Abfrage($"SELECT am, von_datum, nach_datum, von_wem, nach_wem FROM auftrag_verlauf WHERE auftrag_nr IN ({liste}) ORDER BY am", r =>
                verschoben.Add(new PoolVerschiebung(
                    DateTime.TryParse(T(r["am"]), CultureInfo.InvariantCulture, DateTimeStyles.None, out var z) ? z : null,
                    AlsDatumOderNull(r["von_datum"]), AlsDatumOderNull(r["nach_datum"]), T(r["von_wem"]), T(r["nach_wem"]))), par);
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
}
