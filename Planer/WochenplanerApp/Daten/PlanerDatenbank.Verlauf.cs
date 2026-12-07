// =====================================================================
//  PlanerDatenbank.Verlauf.cs – wer hat was in einer Zeile geändert (1.289)
// =====================================================================
//  Wunsch 04.12.2026: Maus über "Eingetragen von" zeigt alle Änderungen
//  der Zeile mit Name und Datum, Doppelklick öffnet ein Fenster damit.
//
//  So funktioniert es: Jede Bedienhandlung (Handeln) und jedes Strg + Z
//  (ZustaendeSetzen) kennt den Stand eines Eintrags vorher und nachher
//  (für Rückgängig, siehe PlanerDatenbank.Handlung.cs). Den Unterschied
//  schreibt der Planer in derselben Transaktion in die Tabelle
//  einsatz_verlauf: eine Zeile je geändertem Feld, mit Zeitpunkt, Person,
//  altem und neuem Wert (als lesbarer Text, z. B. Fahrzeugname statt Nummer).
//  Der Verlauf beginnt mit dieser Version; ältere Änderungen kennt er nicht.
//
//  VBA-Vergleich: wie ein Worksheet_Change, das jede Änderung mit
//  Application.UserName und Now in ein verstecktes Protokollblatt schreibt.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

/// <summary>Eine Zeile im Verlauf: wann, wer, welches Feld, vorher, nachher.</summary>
public record VerlaufEintrag(DateTime Zeitpunkt, string Wer, string Feld, string? Alt, string? Neu);

public partial class PlanerDatenbank
{
    /// <summary>Diese Spalten eines Eintrags kommen in den Verlauf, mit ihrem Namen im Planer.</summary>
    private static readonly (string Spalte, string Name)[] VerlaufSpalten =
    {
        ("datum", "Tag"), ("mitarbeiter_id", "Person"), ("standort_id", "Infozeile (Standort)"),
        ("org_id", "Org"), ("av_mitarbeiter_id", "Gruppe"), ("fahrzeug_id", "Fahrzeug"),
        ("taetigkeit", "Tätigkeit"), ("ort", "Ort"), ("ort_link", "Ort-Link"), ("hinweis", "Hinweis"),
        ("zeit", "Zeit"), ("auftrag_nr", "Auftrag"), ("auftrag_link", "Auftrag-Link"), ("produkt", "Produkt"),
        ("eingetragen_von_id", "Eingetragen von"), ("status_id", "Erledigt"), ("neu_planen_grund", "Grund neu planen"),
        ("gruende", "Gründe"), ("info_titel", "Name der Infozeile"),
    };

    /// <summary>1.476: Name einer Spalte, wie der Planer ihn zeigt (z. B. "ort" -> "Ort"), für Meldungen.</summary>
    public static string FeldName(string spalte) =>
        VerlaufSpalten.FirstOrDefault(v => v.Spalte == spalte).Name ?? spalte;

    /// <summary>Gibt es die Tabelle schon? (ältere Datenbank ohne Verlauf: nichts schreiben)</summary>
    private bool? _verlaufDa;
    private bool VerlaufDa => _verlaufDa ??= TabelleDa("einsatz_verlauf");

    /// <summary>Tabelle einsatz_verlauf anlegen (SchemaErgaenzen).</summary>
    private List<string> VerlaufSchemaBefehle()
    {
        var neu = new List<string>();
        if (TabelleDa("einsatz_verlauf")) return neu;
        _verlaufDa = null;
        // Kein Fremdschlüssel auf einsatz: Der Verlauf soll auch nach dem Löschen eines Eintrags bleiben.
        neu.Add(IstSqlite
            ? """
              CREATE TABLE einsatz_verlauf (
                  id             INTEGER PRIMARY KEY,
                  einsatz_id     INT NOT NULL,
                  zeitpunkt      DATETIME NOT NULL,
                  mitarbeiter_id INT NULL,
                  feld           NVARCHAR(60) NOT NULL,
                  alt            NVARCHAR(1000) NULL,
                  neu            NVARCHAR(1000) NULL)
              """
            : """
              CREATE TABLE einsatz_verlauf (
                  id             INT IDENTITY(1,1) PRIMARY KEY,
                  einsatz_id     INT NOT NULL,
                  zeitpunkt      DATETIME2(3) NOT NULL,
                  mitarbeiter_id INT NULL,
                  feld           NVARCHAR(60) NOT NULL,
                  alt            NVARCHAR(1000) NULL,
                  neu            NVARCHAR(1000) NULL)
              """);
        neu.Add("CREATE INDEX ix_einsatz_verlauf ON einsatz_verlauf (einsatz_id, zeitpunkt)");
        return neu;
    }

    /// <summary>
    /// Unterschied zwischen vorher und nachher in den Verlauf schreiben (innerhalb der laufenden Transaktion).
    /// vorher null = neu angelegt, nachher null = gelöscht.
    /// </summary>
    private void VerlaufSchreibenIn(Schreiber s, int einsatzId, EinsatzSicherung? vorher, EinsatzSicherung? nachher, int? ich)
    {
        var zeilen = new List<VerlaufZeile>();
        VerlaufZeilenIn(s, einsatzId, vorher, nachher, zeilen);
        VerlaufEinfuegen(s, zeilen, ich, grunddatenMitlesen: false);
    }

    /// <summary>1.476: eine noch nicht geschriebene Verlaufszeile.</summary>
    private sealed record VerlaufZeile(int EinsatzId, string Zeitpunkt, string Feld, string? Alt, string? Neu);

    /// <summary>
    /// 1.476: Verlaufszeilen schreiben. Gebündelt alle in EINEM Befehl (mehrere Zeilen in einem INSERT),
    /// auf Wunsch gleich mit dem Grunddaten-Zähler dahinter (den Schreiben sonst noch einzeln liest).
    /// Vorher war es ein Befehl je geändertem Feld. VBA-Vergleich: statt jede Zeile einzeln ins
    /// Protokollblatt zu schreiben, alle auf einmal als Bereich (Range.Value = Array).
    /// </summary>
    private void VerlaufEinfuegen(Schreiber s, List<VerlaufZeile> zeilen, int? ich, bool grunddatenMitlesen)
    {
        const string Kopf = "INSERT INTO einsatz_verlauf (einsatz_id, zeitpunkt, mitarbeiter_id, feld, alt, neu) VALUES ";
        string gdAbfrage = grunddatenMitlesen && _hatZwischenspeicher == true && !_inSitzungsdatei.Value
            ? "SELECT zaehler FROM grunddaten_stand WHERE id = 1" : "";
        if (!SpeichernGebuendelt || (zeilen.Count == 0 && gdAbfrage.Length == 0))
        {
            foreach (var z in zeilen)
                s.Ausfuehren(Kopf + "(@e, @z, @m, @f, @a, @n)",
                             ("@e", z.EinsatzId), ("@z", z.Zeitpunkt), ("@m", ich), ("@f", z.Feld),
                             ("@a", Kuerzen(z.Alt)), ("@n", Kuerzen(z.Neu)));
            return;
        }
        // Je Befehl höchstens 150 Zeilen (6 Werte je Zeile; SQL Server erlaubt 2100 Werte je Befehl)
        for (int start = 0; start < Math.Max(1, zeilen.Count); start += 150)
        {
            var teil = zeilen.Skip(start).Take(150).ToList();
            bool letzter = start + 150 >= zeilen.Count;
            var p = new List<(string, object?)>();
            string sql = "";
            if (teil.Count > 0)
            {
                sql = Kopf + string.Join(", ", teil.Select((z, i) =>
                {
                    p.Add(($"@e{i}", z.EinsatzId)); p.Add(($"@z{i}", z.Zeitpunkt)); p.Add(($"@m{i}", ich));
                    p.Add(($"@f{i}", z.Feld)); p.Add(($"@a{i}", Kuerzen(z.Alt))); p.Add(($"@n{i}", Kuerzen(z.Neu)));
                    return $"(@e{i}, @z{i}, @m{i}, @f{i}, @a{i}, @n{i})";
                }));
            }
            if (letzter && gdAbfrage.Length > 0)
            {
                // Zähler im selben Weg lesen: wie GrunddatenStandIn, nur ohne eigenen Befehl
                var teile = s.ZeilenMehrfach(sql + (sql.Length > 0 ? ";\n" : "") + gdAbfrage, p.ToArray());
                var wert = teile.Count > 0 && teile[^1].Count > 0 ? teile[^1][0].Values.First() : null;
                s.Grunddaten = wert is null or DBNull ? null : Convert.ToInt64(wert);
                s.GrunddatenGelesen = true;
            }
            else if (sql.Length > 0) s.Ausfuehren(sql, p.ToArray());
        }
    }

    /// <summary>1.476: Unterschied vorher/nachher als Verlaufszeilen sammeln (noch nicht schreiben).</summary>
    private void VerlaufZeilenIn(Schreiber s, int einsatzId, EinsatzSicherung? vorher, EinsatzSicherung? nachher, List<VerlaufZeile> sammlung)
    {
        if (!VerlaufDa || (vorher == null && nachher == null)) return;
        string jetzt = Jetzt();
        void Zeile(string feld, string? alt, string? neu) => sammlung.Add(new VerlaufZeile(einsatzId, jetzt, feld, alt, neu));
        // 1.476: Namen geänderter Felder (und der Geräte) vorab in einem Befehl lesen
        var vorab = new List<(string, object?)>();
        if (nachher == null) vorab.AddRange(new[] { "org_id", "fahrzeug_id" }.Select(sp => (sp, vorher!.Einsatz.GetValueOrDefault(sp))));
        else
        {
            foreach (var (spalte, _) in VerlaufSpalten)
            {
                object? a = vorher?.Einsatz.GetValueOrDefault(spalte), n = nachher.Einsatz.GetValueOrDefault(spalte);
                if (Roh(a) != Roh(n)) { vorab.Add((spalte, a)); vorab.Add((spalte, n)); }
            }
            if (GeraeteRohVon(vorher) != GeraeteRohVon(nachher))
                foreach (var g in (vorher?.Ausruestung ?? new()).Concat(nachher.Ausruestung))
                    vorab.Add(("ausruestung_id", g.GetValueOrDefault("ausruestung_id")));
        }
        NamenVorabLesen(s, vorab);

        if (nachher == null) { Zeile("Eintrag gelöscht", Kurzfassung(s, vorher!), null); return; }
        if (vorher == null) Zeile("Eintrag angelegt", null, null);

        // Felder des Eintrags
        foreach (var (spalte, name) in VerlaufSpalten)
        {
            object? alt = vorher?.Einsatz.GetValueOrDefault(spalte), neu = nachher.Einsatz.GetValueOrDefault(spalte);
            // 1.423 (T3d): Namen (Org, Standort ...) nur nachschlagen, wenn sich der Wert überhaupt geändert hat
            if (Roh(alt) == Roh(neu)) continue;
            string? altText = WertAlsText(s, spalte, alt), neuText = WertAlsText(s, spalte, neu);
            if (altText != neuText) Zeile(name, altText, neuText);
        }
        // Hervorhebungen (fett, Farbe ...): je Feld nur "geändert"
        string Formate(EinsatzSicherung? e, string feld) =>
            e == null ? "" : string.Join("|", e.Formate.Where(f => Convert.ToString(f.GetValueOrDefault("feld")) == feld)
                                                         .SelectMany(f => f.OrderBy(p => p.Key).Where(p => p.Key is not ("einsatz_id" or "feld"))
                                                                           .Select(p => p.Key + "=" + Convert.ToString(p.Value, CultureInfo.InvariantCulture))));
        var formatFelder = (vorher?.Formate ?? new()).Concat(nachher.Formate)
                           .Select(f => Convert.ToString(f.GetValueOrDefault("feld")) ?? "").Distinct();
        foreach (var feld in formatFelder.Where(f => f.Length > 0))
            if (Formate(vorher, feld) != Formate(nachher, feld))
                Zeile("Hervorhebung " + FormatFeldName(feld), null, Formate(nachher, feld).Length == 0 ? "entfernt" : "geändert");
        // Anhänger und Geräte
        string Geraete(EinsatzSicherung? e) => e == null ? "" : string.Join(", ",
            e.Ausruestung.Select(a => WertAlsText(s, "ausruestung_id", a.GetValueOrDefault("ausruestung_id")) ?? "").OrderBy(x => x));
        static string GeraeteRoh(EinsatzSicherung? e) => e == null ? "" : string.Join(",",
            e.Ausruestung.Select(a => Roh(a.GetValueOrDefault("ausruestung_id"))).OrderBy(x => x));
        if (GeraeteRoh(vorher) == GeraeteRoh(nachher)) return;   // 1.423: gleiche Geräte, nichts nachschlagen
        string gAlt = Geraete(vorher), gNeu = Geraete(nachher);
        if (gAlt != gNeu) Zeile("Anhänger/Geräte", gAlt.Length == 0 ? null : gAlt, gNeu.Length == 0 ? null : gNeu);
    }

    private static string GeraeteRohVon(EinsatzSicherung? e) => e == null ? "" : string.Join(",",
        e.Ausruestung.Select(a => Roh(a.GetValueOrDefault("ausruestung_id"))).OrderBy(x => x));

    /// <summary>1.423: Wert als Text ohne Nachschlagen (nur zum Vergleichen vorher/nachher).</summary>
    private static string Roh(object? wert) =>
        wert == null || wert is DBNull ? "" : Convert.ToString(wert, CultureInfo.InvariantCulture) ?? "";

    private static string? Kuerzen(string? text) => text is { Length: > 1000 } ? text[..997] + "…" : text;

    private static string FormatFeldName(string feld) => feld switch
    {
        "org" => "Org", "gruppe" => "Gruppe", "fahrzeug" => "Fahrzeug", "taetigkeit" => "Tätigkeit", "ort" => "Ort",
        "hinweis" => "Hinweis", "zeit" => "Zeit", "auftrag" => "Auftrag", "produkt" => "Produkt", _ => feld
    };

    /// <summary>Ein gelöschter Eintrag in einer Zeile: Tätigkeit, sonst Ort/Hinweis/Auftrag.</summary>
    private string Kurzfassung(Schreiber s, EinsatzSicherung e)
    {
        var teile = new[] { "org_id", "fahrzeug_id", "taetigkeit", "ort", "hinweis", "auftrag_nr" }
            .Select(sp => WertAlsText(s, sp, e.Einsatz.GetValueOrDefault(sp))).Where(t => !string.IsNullOrWhiteSpace(t));
        return string.Join(" · ", teile);
    }

    /// <summary>Wert lesbar machen: Nummern in Namen übersetzen, Datum als TT.MM.JJJJ. Leer = null.</summary>
    private static string? WertAlsText(Schreiber s, string spalte, object? wert)
    {
        if (wert == null || wert is DBNull) return null;
        if (wert is DateTime dt) wert = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        string text = Convert.ToString(wert, CultureInfo.InvariantCulture) ?? "";
        if (text.Trim().Length == 0) return null;
        if (spalte == "datum" && DateOnly.TryParse(text.Length >= 10 ? text[..10] : text, CultureInfo.InvariantCulture, out var tag))
            return tag.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        if (!spalte.EndsWith("_id") || !int.TryParse(text, out int id)) return text;
        string? sql = spalte switch
        {
            "mitarbeiter_id" or "av_mitarbeiter_id" or "eingetragen_von_id" => "SELECT anzeigename FROM mitarbeiter WHERE id = @id",
            "fahrzeug_id" => "SELECT bezeichnung FROM fahrzeug WHERE id = @id",
            "org_id" => "SELECT kuerzel FROM org WHERE id = @id",
            "standort_id" => "SELECT name FROM standort WHERE id = @id",
            "status_id" => "SELECT symbol FROM erledigt_status WHERE id = @id",
            "ausruestung_id" => "SELECT bezeichnung FROM ausruestung WHERE id = @id",
            _ => null
        };
        if (sql == null) return text;
        if (s.Namen.TryGetValue(spalte + "|" + id, out var gemerkt)) return gemerkt ?? text;   // 1.476: schon vorab gelesen
        try { return Convert.ToString(s.Wert(sql, ("@id", id))) is { Length: > 0 } name ? name : text; }
        catch { return text; /* Tabelle/Spalte anders: dann eben die Nummer */ }
    }

    /// <summary>Welche Abfrage übersetzt eine Nummer dieser Spalte in einen Namen? (null = keine)</summary>
    private static string? NamenSql(string spalte) => spalte switch
    {
        "mitarbeiter_id" or "av_mitarbeiter_id" or "eingetragen_von_id" => "SELECT anzeigename FROM mitarbeiter WHERE id = ",
        "fahrzeug_id" => "SELECT bezeichnung FROM fahrzeug WHERE id = ",
        "org_id" => "SELECT kuerzel FROM org WHERE id = ",
        "standort_id" => "SELECT name FROM standort WHERE id = ",
        "status_id" => "SELECT symbol FROM erledigt_status WHERE id = ",
        "ausruestung_id" => "SELECT bezeichnung FROM ausruestung WHERE id = ",
        _ => null
    };

    /// <summary>
    /// 1.476: Alle Namen, die der Verlauf gleich braucht (z. B. Fahrzeug alt und neu, Person), in EINEM Befehl
    /// vorab lesen statt einzeln. Klappt das nicht, schlägt WertAlsText wie bisher einzeln nach.
    /// </summary>
    private static void NamenVorabLesen(Schreiber s, IEnumerable<(string Spalte, object? Wert)> werte)
    {
        if (!SpeichernGebuendelt) return;
        var noetig = new List<(string Schluessel, string Sql)>();
        foreach (var (spalte, wert) in werte)
        {
            if (wert == null || wert is DBNull || NamenSql(spalte) is not { } sql) continue;
            if (!int.TryParse(Convert.ToString(wert, CultureInfo.InvariantCulture), out int id)) continue;
            string schluessel = spalte + "|" + id;
            if (s.Namen.ContainsKey(schluessel) || noetig.Any(n => n.Schluessel == schluessel)) continue;
            noetig.Add((schluessel, sql + id.ToString(CultureInfo.InvariantCulture)));   // Zahl selbst geprüft (int), kein Text von außen
        }
        if (noetig.Count < 2) return;   // eine einzelne Abfrage spart nichts
        try
        {
            var teile = s.ZeilenMehrfach(string.Join(";\n", noetig.Select(n => n.Sql)));
            for (int i = 0; i < noetig.Count && i < teile.Count; i++)
                s.Namen[noetig[i].Schluessel] = teile[i].Count > 0 && Convert.ToString(teile[i][0].Values.First()) is { Length: > 0 } n ? n : null;
        }
        catch (Exception) { /* dann einzeln wie bisher */ }
    }

    /// <summary>
    /// Verlauf eines Eintrags, älteste Änderung zuerst. Steht noch nichts im Verlauf (Eintrag älter als
    /// 1.289), kommt eine Zeile aus "eingetragen am/von" und "zuletzt geändert am/von", soweit bekannt.
    /// </summary>
    /// <param name="vertraulicheZeigen">
    /// Sicherheitsprüfung P5 (06.12.2026): false = für alle ohne Recht 'urlaub'. Dann steht statt einer
    /// vertraulichen Org (Urlaub, Krank: org.nur_steuerer = 1) das Tarn-Kürzel ("Abwesend") im Verlauf,
    /// genau wie im Plan selbst. Vorher sah jeder Leser beim Tooltip z. B. „Abwesend“ → „Krank“.
    /// </param>
    public List<VerlaufEintrag> LadeVerlauf(int einsatzId, bool vertraulicheZeigen)
    {
        var liste = LadeVerlaufRoh(einsatzId);
        return vertraulicheZeigen ? liste : VerlaufTarnen(liste);
    }

    /// <summary>
    /// P5: vertrauliche Org-Kürzel im Verlauf durch das Tarn-Kürzel ersetzen. Betroffen sind die Zeilen
    /// "Org" und die Kurzfassung gelöschter Einträge ("Krank · Ort · …").
    /// VBA-Vergleich: wie Replace() über eine Liste, aber nur ganze Werte, nicht Teile eines Wortes.
    /// </summary>
    private List<VerlaufEintrag> VerlaufTarnen(List<VerlaufEintrag> liste)
    {
        if (liste.Count == 0 || !SpaltenVon("org").Contains("nur_steuerer")) return liste;
        var vertraulich = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Abfrage("SELECT kuerzel FROM org WHERE nur_steuerer = 1", r => { if (Text(r, "kuerzel") is { Length: > 0 } k) vertraulich.Add(k.Trim()); });
        if (vertraulich.Count == 0) return liste;
        string tarn = "Abwesend";
        Abfrage("""
            SELECT kuerzel FROM org
            WHERE id = (SELECT MIN(x.id) FROM org x WHERE x.ist_abwesend = 1 AND x.nur_steuerer = 0 AND x.aktiv = 1)
            """, r => tarn = Text(r, "kuerzel") ?? tarn);

        string? Tarnen(string? wert)
        {
            if (wert == null) return null;
            if (vertraulich.Contains(wert.Trim())) return tarn;
            // Kurzfassung gelöschter Einträge: Teile mit " · " getrennt
            if (!wert.Contains(" · ")) return wert;
            return string.Join(" · ", wert.Split(" · ").Select(t => vertraulich.Contains(t.Trim()) ? tarn : t));
        }
        return liste.Select(v => v.Feld is "Org" or "Eintrag gelöscht"
            ? v with { Alt = Tarnen(v.Alt), Neu = Tarnen(v.Neu) }
            : v).ToList();
    }

    private List<VerlaufEintrag> LadeVerlaufRoh(int einsatzId)
    {
        var liste = new List<VerlaufEintrag>();
        if (VerlaufDa)
            Abfrage("""
                SELECT v.zeitpunkt, v.feld, v.alt, v.neu, m.anzeigename
                FROM einsatz_verlauf v LEFT JOIN mitarbeiter m ON m.id = v.mitarbeiter_id
                WHERE v.einsatz_id = @id
                ORDER BY v.zeitpunkt, v.id
                """, r => liste.Add(new VerlaufEintrag(
                    Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(0)) ?? DateTime.MinValue,
                    Text(r, "anzeigename") ?? "unbekannt", Text(r, "feld") ?? "", Text(r, "alt"), Text(r, "neu"))),
                ("@id", einsatzId));
        if (liste.Count > 0) return liste;
        // Noch kein Verlauf: was der Eintrag selbst weiß
        Abfrage("""
            SELECT e.eingetragen_am, ev.anzeigename AS von, e.geaendert_am, gv.anzeigename AS geaendert
            FROM einsatz e
            LEFT JOIN mitarbeiter ev ON ev.id = e.eingetragen_von_id
            LEFT JOIN mitarbeiter gv ON gv.id = e.geaendert_von_id
            WHERE e.id = @id
            """, r =>
            {
                if (Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(0)) is DateTime am && Text(r, "von") is { } von)
                    liste.Add(new VerlaufEintrag(am, von, "Eingetragen", null, null));
                if (Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(2)) is DateTime g && Text(r, "geaendert") is { } wer)
                    liste.Add(new VerlaufEintrag(g, wer, "Zuletzt geändert (Einzelheiten erst ab Version 1.289)", null, null));
            }, ("@id", einsatzId));
        return liste;
    }
}
