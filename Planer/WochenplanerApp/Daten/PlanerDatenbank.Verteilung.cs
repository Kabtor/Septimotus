// =====================================================================
//  PlanerDatenbank.Verteilung.cs – faire Verteilung: lesen und schreiben
// =====================================================================
//  Regeln: Regeln/ROTATION_REGELN.md. Gerechnet wird in Verteilung.cs,
//  hier stehen nur die Wege zur Datenbank:
//    * Einstellungen je Art (Tabelle einstellung, Schlüssel
//      verteilung_<Abteilung>_<Art>_<Name>), ab Werk alles aus.
//    * Mitglieder mit Springer und Wunschfaktor (verteilung_mitglied),
//      Teamregeln (verteilung_regel), Nachjustieren (verteilung_konto).
//    * Eintragen der festen Wochen (Team/Sonderdienst als normale
//      Einträge mit "Eingetragen von" leer, Dienst in bereitschaft).
//    * Zurücksetzen ab einem Tag.
//  Welche Woche schon verteilt ist, merkt sich wochen_automatik
//  (Team: aus_ms_am, Sonderdienst: set_am, Dienst: dienst_am).
//
//  VBA-Vergleich: das Modul, das die Grunddaten-Blätter liest und die
//  fertige Verteilung in die Wochenblätter schreibt.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

/// <summary>Ein Mitglied mit Kontostand, für das Fenster.</summary>
public sealed record KontoZeile(VerteilungsMitglied Mitglied, Kontostand Konto);

/// <summary>Ergebnis von "Eintragen": was geschrieben wurde und was nicht ging.</summary>
public sealed class VerteilungsErgebnis
{
    public int Eintraege { get; set; }
    public int Wochen { get; set; }
    public List<string> Warnungen { get; } = new();
    /// <summary>Für Rückgängig: die Schritte der Einträge (Team, Sonderdienst).</summary>
    public IReadOnlyList<Zustandsschritt> Rueckgaengig { get; set; } = Array.Empty<Zustandsschritt>();
    /// <summary>Für Rückgängig: angelegte (Ja) bzw. gelöschte (Nein) Dienst-Tage.</summary>
    public List<(DateOnly Tag, int Id, bool Angelegt)> Dienste { get; } = new();
    /// <summary>Für Rückgängig beim Zurücksetzen: Wochen, die vorher als verteilt gemerkt waren.</summary>
    public List<(DateOnly Montag, string? Wert)> Automatik { get; } = new();
    /// <summary>Für Rückgängig beim Eintragen: Wochen, die dabei als verteilt gemerkt wurden.</summary>
    public List<DateOnly> NeuVerteilt { get; } = new();
    public DateOnly? StartVorher { get; set; }
    public bool StartGeaendert { get; set; }
}

public partial class PlanerDatenbank
{
    // =================================================================
    //  Tabellen anlegen (aus SchemaErgaenzen)
    // =================================================================
    private List<string> VerteilungSchemaBefehle()
    {
        var neu = new List<string>();
        string id = IstSqlite ? "id INTEGER PRIMARY KEY" : "id INT IDENTITY(1,1) PRIMARY KEY";
        string zeit = IstSqlite ? "DATETIME" : "DATETIME2(0)";
        if (!TabelleDa("verteilung_mitglied"))
            neu.Add("""
                CREATE TABLE verteilung_mitglied (
                    abteilung_id   INT NOT NULL,
                    art            NVARCHAR(20) NOT NULL,
                    mitarbeiter_id INT NOT NULL,
                    springer       BIT NOT NULL DEFAULT 0,
                    faktor_prozent INT NOT NULL DEFAULT 100,
                    dabei_ab       DATE NULL,
                    PRIMARY KEY (abteilung_id, art, mitarbeiter_id)
                )
                """);
        if (!TabelleDa("verteilung_regel"))
            neu.Add($"""
                CREATE TABLE verteilung_regel (
                    {id},
                    abteilung_id  INT NOT NULL,
                    art           NVARCHAR(20) NOT NULL,
                    mitarbeiter_a INT NOT NULL,
                    mitarbeiter_b INT NOT NULL,
                    mitarbeiter_c INT NULL,
                    typ           NVARCHAR(20) NOT NULL
                )
                """);
        if (!TabelleDa("verteilung_konto"))
            neu.Add($"""
                CREATE TABLE verteilung_konto (
                    {id},
                    abteilung_id       INT NOT NULL,
                    art                NVARCHAR(20) NOT NULL,
                    mitarbeiter_id     INT NOT NULL,
                    typ                NVARCHAR(20) NOT NULL,
                    von                DATE NOT NULL,
                    bis                DATE NULL,
                    hundertstel        INT NOT NULL DEFAULT 0,
                    grund              NVARCHAR(200) NULL,
                    eingetragen_von_id INT NULL,
                    eingetragen_am     {zeit} NULL
                )
                """);
        if (TabelleDa("wochen_automatik") && !SpaltenVon("wochen_automatik").Contains("dienst_am"))
            neu.Add($"ALTER TABLE wochen_automatik ADD dienst_am {zeit} NULL");
        return neu;
    }

    /// <summary>Gibt es die Tabellen der Verteilung schon? (ältere Datenbank nur lesen: nein)</summary>
    public bool HatVerteilung => TabelleDa("verteilung_mitglied") && TabelleDa("verteilung_konto") && TabelleDa("verteilung_regel");

    private static string ArtSchluessel(VerteilungsArt art) => art switch
    {
        VerteilungsArt.Team => "team",
        VerteilungsArt.Sonderdienst => "sonderdienst",
        _ => "dienst",
    };

    private static string AutomatikSpalte(VerteilungsArt art) => art switch
    {
        VerteilungsArt.Team => "aus_ms_am",
        VerteilungsArt.Sonderdienst => "set_am",
        _ => "dienst_am",
    };

    private string EinstellungsSchluessel(VerteilungsArt art, string name) =>
        $"verteilung_{_einstellungen.AbteilungId}_{ArtSchluessel(art)}_{name}";

    // =================================================================
    //  Einstellungen
    // =================================================================

    /// <summary>
    /// 1.598 (Anwender 17.12.2026): Start-Hinweise der Verteilung, die ein Steuerer mit "Ist so gewollt,
    /// nicht mehr zeigen" bestätigt hat. Gilt für ALLE Steuerer der Abteilung (Einstellung
    /// verteilung_<abteilung>_gesehen, ein Hinweis je Zeile). Neue Hinweistexte kommen wieder.
    /// VBA-Vergleich: eine Liste "schon gesehen" in einem gemeinsamen Blatt.
    /// </summary>
    public HashSet<string> VerteilungGesehen()
    {
        string? text = LadeEinstellungswerte().GetValueOrDefault($"verteilung_{_einstellungen.AbteilungId}_gesehen");
        return new HashSet<string>((text ?? "").Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
    }

    /// <summary>1.598: Hinweise als bestätigt dazuschreiben (höchstens die letzten 300).</summary>
    public void VerteilungGesehenMerken(IEnumerable<string> neu)
    {
        var alle = VerteilungGesehen().ToList();
        foreach (var w in neu.Select(VerteilungHinweisKurz)) if (!alle.Contains(w)) alle.Add(w);
        EinstellungenSpeichern(new[] { ($"verteilung_{_einstellungen.AbteilungId}_gesehen", (string?)string.Join("\n", alle.TakeLast(300))) });
    }

    /// <summary>Hinweis als eine Zeile (für den Vergleich mit den bestätigten).</summary>
    public static string VerteilungHinweisKurz(string w) => w.Replace("\r", " ").Replace("\n", " ").Trim();

    /// <summary>Einstellungen einer Art, fehlende Werte ab Werk (alles aus).</summary>
    public VerteilungsEinstellung LadeVerteilungsEinstellung(VerteilungsArt art)
    {
        var werte = LadeEinstellungswerte();
        string? W(string name) => werte.GetValueOrDefault(EinstellungsSchluessel(art, name)) is { } v && v.Trim() != "" ? v.Trim() : null;
        int Z(string name, int sonst) => int.TryParse(W(name), out var z) && z > 0 ? z : sonst;
        bool J(string name, bool sonst) => W(name) is { } v ? v.Equals("ja", StringComparison.OrdinalIgnoreCase) : sonst;

        var e = new VerteilungsEinstellung
        {
            Art = art,
            An = J("an", false),
            Start = W("start") is { } s && DateOnly.TryParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null,
            Teamgroesse = Z("teamgroesse", 3),
            Planungsfenster = Z("fenster", 20),
            FesteWochen = Z("fest", art == VerteilungsArt.Dienst ? 52 : 6),
            PersonenJeBlock = Z("personen", 2),
            MontagFeiertagDazu = J("mo_feiertag", true),
            DonnerstagFeiertagDazu = J("do_feiertag", true),
            AndereFeiertageEigenerDienst = J("andere_feiertage", false),
            RegionenBevorzugen = J("regionen_bevorzugen", true),
        };
        switch (art)
        {
            case VerteilungsArt.Team:
                e.Org = W("org") ?? TeamName;
                e.Faehigkeit = W("faehigkeit") ?? TeamQualifikation ?? TeamName;
                break;
            case VerteilungsArt.Sonderdienst:
                e.Org = W("org") ?? SonderdienstVorgabe().Org;
                e.Faehigkeit = W("faehigkeit") ?? e.Org;
                break;
            default:
                e.Faehigkeit = W("faehigkeit") ?? Erweiterungen.Dienst.Name;
                break;
        }
        e.Regionen = W("regionen") ?? RegionenVorgabe();
        if (W("blocktage") is { } bt)
            e.Blocktage = bt.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                            .Select(x => int.TryParse(x, out var t) ? t : 0).Where(t => t is >= 1 and <= 7).ToHashSet();
        return e;
    }

    /// <summary>Speichert die Einstellungen einer Art (nur die geänderten Schlüssel werden neu geschrieben).</summary>
    public void SpeichereVerteilungsEinstellung(VerteilungsEinstellung e)
    {
        string J(bool b) => b ? "ja" : "nein";
        var werte = new List<(string, string?)>
        {
            (EinstellungsSchluessel(e.Art, "an"), J(e.An)),
            (EinstellungsSchluessel(e.Art, "start"), e.Start is { } s ? Datumshilfe.FuerDatenbank(s) : ""),
            (EinstellungsSchluessel(e.Art, "faehigkeit"), e.Faehigkeit),
            (EinstellungsSchluessel(e.Art, "fest"), e.FesteWochen.ToString(CultureInfo.InvariantCulture)),
            (EinstellungsSchluessel(e.Art, "regionen"), e.Regionen),
        };
        if (e.Art != VerteilungsArt.Dienst)
        {
            werte.Add((EinstellungsSchluessel(e.Art, "org"), e.Org));
            werte.Add((EinstellungsSchluessel(e.Art, "fenster"), e.Planungsfenster.ToString(CultureInfo.InvariantCulture)));
        }
        if (e.Art == VerteilungsArt.Team)
            werte.Add((EinstellungsSchluessel(e.Art, "teamgroesse"), e.Teamgroesse.ToString(CultureInfo.InvariantCulture)));
        if (e.Art == VerteilungsArt.Dienst)
        {
            werte.Add((EinstellungsSchluessel(e.Art, "blocktage"), string.Join(",", e.Blocktage.OrderBy(x => x))));
            werte.Add((EinstellungsSchluessel(e.Art, "mo_feiertag"), J(e.MontagFeiertagDazu)));
            werte.Add((EinstellungsSchluessel(e.Art, "do_feiertag"), J(e.DonnerstagFeiertagDazu)));
            werte.Add((EinstellungsSchluessel(e.Art, "andere_feiertage"), J(e.AndereFeiertageEigenerDienst)));
            werte.Add((EinstellungsSchluessel(e.Art, "personen"), e.PersonenJeBlock.ToString(CultureInfo.InvariantCulture)));
            werte.Add((EinstellungsSchluessel(e.Art, "regionen_bevorzugen"), J(e.RegionenBevorzugen)));
        }
        Schreiben(s =>
        {
            foreach (var (schluessel, wert) in werte)
            {
                int n = s.Ausfuehren("UPDATE einstellung SET wert = @w WHERE schluessel = @s", ("@w", wert), ("@s", schluessel));
                if (n == 0)
                    s.Ausfuehren("INSERT INTO einstellung (schluessel, wert, beschreibung) VALUES (@s, @w, @b)",
                                 ("@s", schluessel), ("@w", wert), ("@b", "Faire Verteilung (Fenster „Faire Verteilung …“)"));
            }
            return 0;
        });
        // Neu lesen ist nicht nötig: Eine Änderung in "einstellung" bewegt den Grunddaten-Zähler,
        // damit vergisst Schreiben() alles Gemerkte von selbst.
    }

    /// <summary>Org mit Zähler, die nicht das Team ist (Sonderdienst). Leer, wenn es keine gibt.</summary>
    private (string Org, string? Zaehler) SonderdienstVorgabe()
    {
        string team = TeamName;
        string? org = null;
        Abfrage("""
            SELECT kuerzel FROM org
            WHERE aktiv = 1 AND zaehler_art IS NOT NULL AND zaehler_art <> ''
              AND (abteilung_id IS NULL OR abteilung_id = @a)
            ORDER BY sortierung DESC
            """, r => { var k = Text(r, "kuerzel"); if (k != null && !k.Equals(team, StringComparison.OrdinalIgnoreCase)) org ??= k; },
            ("@a", _einstellungen.AbteilungId));
        return (org ?? "", null);
    }

    /// <summary>Regionen aus den Standorten (Spalte set_region), z. B. "Ost=HAF,SÜD; West=NOR".</summary>
    private string RegionenVorgabe()
    {
        var regionen = new SortedDictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        Abfrage("SELECT kurzname, name, set_region FROM standort WHERE abteilung_id = @a AND aktiv = 1 AND set_region IS NOT NULL",
            r =>
            {
                string region = Text(r, "set_region") ?? "";
                string kurz = Text(r, "kurzname") ?? Text(r, "name") ?? "";
                if (region == "" || kurz == "") return;
                if (!regionen.TryGetValue(region, out var l)) regionen[region] = l = new();
                l.Add(kurz);
            }, ("@a", _einstellungen.AbteilungId));
        return string.Join("; ", regionen.Select(p => p.Key + "=" + string.Join(",", p.Value.OrderBy(x => x))));
    }

    // =================================================================
    //  Daten für den Rechenkern
    // =================================================================

    /// <summary>
    /// Holt alles, was der Rechenkern für eine Art braucht: Mitglieder, Regeln, Konto-Einträge,
    /// was im Plan steht, Feiertage. Neue Leute mit der Fähigkeit werden dabei als Mitglied
    /// gemerkt ("dabei ab heute"), damit sie mit Konto 0 starten.
    /// </summary>
    public VerteilungsDaten LadeVerteilung(VerteilungsArt art, DateOnly heute, bool neueMerken = true)
    {
        var e = LadeVerteilungsEinstellung(art);
        var mitglieder = LadeVerteilungsMitglieder(e, heute, neueMerken);
        var erster = VerteilungsRechner.ErsterMontag(heute);
        int wochen = Math.Max(e.FesteWochen, e.Planungsfenster) + 2;
        var von = Datumshilfe.Montag(e.Start ?? heute).AddDays(-7);
        var bis = erster.AddDays(7 * wochen + 7);

        var daten = new VerteilungsDaten
        {
            Einstellung = e,
            Mitglieder = mitglieder,
            Heute = heute,
        };
        string a = ArtSchluessel(art);
        if (HatVerteilung)
        {
            Abfrage("SELECT id, mitarbeiter_a, mitarbeiter_b, mitarbeiter_c, typ FROM verteilung_regel WHERE abteilung_id = @ab AND art = @art",
                r => daten.Regeln.Add(new VerteilungsRegel(Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_a")!.Value, Zahl(r, "mitarbeiter_b")!.Value,
                                                           Zahl(r, "mitarbeiter_c"), Text(r, "typ") ?? "")),
                ("@ab", _einstellungen.AbteilungId), ("@art", a));
            daten.Konto.AddRange(LadeKontoEintraege(art));
        }
        foreach (var f in LadeFeiertage(von, bis).Values.Where(f => f.IstFrei)) daten.Feiertage.Add(f.Datum);

        // Was steht im Plan? (alle Abteilungen: wer woanders Urlaub hat, ist auch hier weg)
        var ids = mitglieder.Select(m => m.Id).ToHashSet();
        string team = LadeVerteilungsEinstellung(VerteilungsArt.Team).Org;
        Abfrage("""
            SELECT e.mitarbeiter_id, e.datum, o.kuerzel, o.ist_abwesend, o.zaehler_art, e.urlaubsantrag_id
            FROM einsatz e
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.datum BETWEEN @von AND @bis AND e.mitarbeiter_id IS NOT NULL
            """, r =>
            {
                int id = Zahl(r, "mitarbeiter_id")!.Value;
                if (!ids.Contains(id)) return;
                var tag = Datum(r, "datum");
                if (!daten.Tage.TryGetValue((id, tag), out var st)) daten.Tage[(id, tag)] = st = new Tagstatus();
                string? kuerzel = Text(r, "kuerzel");
                if (JaNein(r, "ist_abwesend") || Zahl(r, "urlaubsantrag_id") != null) st.Abwesend = true;
                if (kuerzel == null) return;
                bool unsere = e.Org != "" && kuerzel.Equals(e.Org, StringComparison.OrdinalIgnoreCase);
                if (unsere) st.HatOrg = true;
                else if (Text(r, "zaehler_art") is { Length: > 0 }) st.AndereZaehlOrg = true;
                if (kuerzel.Equals(team, StringComparison.OrdinalIgnoreCase)) st.HatTeamOrg = true;
            }, ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        foreach (var (tag, id) in LadeBereitschaft(von, bis))
        {
            if (!ids.Contains(id)) continue;
            if (!daten.Tage.TryGetValue((id, tag), out var st)) daten.Tage[(id, tag)] = st = new Tagstatus();
            st.HatDienst = true;
        }
        if (TabelleDa("wochen_automatik") && SpaltenVon("wochen_automatik").Contains(AutomatikSpalte(art)))
            Abfrage($"SELECT montag FROM wochen_automatik WHERE abteilung_id = @ab AND {AutomatikSpalte(art)} IS NOT NULL AND montag >= @von",
                r => daten.SchonBearbeitet.Add(Datum(r, "montag")),
                ("@ab", _einstellungen.AbteilungId), ("@von", Datumshilfe.FuerDatenbank(von)));
        return daten;
    }

    /// <summary>
    /// Mitglieder: alle mit der Fähigkeit, die in dieser Abteilung eine Rolle haben und noch nicht
    /// ausgetreten sind. Springer und Wunschfaktor aus verteilung_mitglied; wer dort fehlt, wird
    /// (wenn erlaubt) mit "dabei ab" = Zählbeginn bzw. heute eingetragen.
    /// </summary>
    private List<VerteilungsMitglied> LadeVerteilungsMitglieder(VerteilungsEinstellung e, DateOnly heute, bool neueMerken)
    {
        var liste = new List<VerteilungsMitglied>();
        var tag = Datumshilfe.FuerDatenbank(heute);
        var regionen = e.RegionenListe();
        Abfrage("""
            SELECT m.id, m.anzeigename, m.gueltig_bis,
                   (SELECT st.kurzname FROM mitarbeiter_standort ms JOIN standort st ON st.id = ms.standort_id
                     WHERE ms.mitarbeiter_id = m.id
                       AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @tag)
                       AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @tag)
                     ORDER BY ms.prioritaet, st.id LIMIT_1) AS kurzname,
                   (SELECT st.set_region FROM mitarbeiter_standort ms JOIN standort st ON st.id = ms.standort_id
                     WHERE ms.mitarbeiter_id = m.id
                       AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= @tag)
                       AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @tag)
                     ORDER BY ms.prioritaet, st.id LIMIT_1) AS set_region
            FROM mitarbeiter m
            WHERE (m.gueltig_bis IS NULL OR m.gueltig_bis >= @tag)
              AND EXISTS (SELECT 1 FROM mitarbeiter_qualifikation mq JOIN qualifikation q ON q.id = mq.qualifikation_id
                          WHERE mq.mitarbeiter_id = m.id AND LOWER(q.name) = LOWER(@q))
              AND EXISTS (SELECT 1 FROM mitarbeiter_rolle mr
                          WHERE mr.mitarbeiter_id = m.id AND mr.abteilung_id = @ab
                            AND (mr.gueltig_bis IS NULL OR mr.gueltig_bis >= @tag))
            ORDER BY m.anzeigename
            """.Replace("SELECT st.kurzname", IstSqlite ? "SELECT st.kurzname" : "SELECT TOP 1 st.kurzname")
               .Replace("SELECT st.set_region", IstSqlite ? "SELECT st.set_region" : "SELECT TOP 1 st.set_region")
               .Replace("LIMIT_1", IstSqlite ? "LIMIT 1" : ""),
            r =>
            {
                string? kurz = Text(r, "kurzname");
                string? region = regionen.FirstOrDefault(x => kurz != null && x.Standorte.Contains(kurz)).Name ?? Text(r, "set_region");
                liste.Add(new VerteilungsMitglied
                {
                    Id = Zahl(r, "id")!.Value,
                    Name = Text(r, "anzeigename") ?? "",
                    Region = region,
                    GueltigBis = r["gueltig_bis"] is DBNull ? null : Datum(r, "gueltig_bis"),
                    DabeiAb = e.Start ?? heute,
                });
            }, ("@tag", tag), ("@q", e.Faehigkeit), ("@ab", _einstellungen.AbteilungId));

        if (!HatVerteilung) return liste;
        var gespeichert = new Dictionary<int, (bool Springer, int Faktor, DateOnly? DabeiAb)>();
        Abfrage("SELECT mitarbeiter_id, springer, faktor_prozent, dabei_ab FROM verteilung_mitglied WHERE abteilung_id = @ab AND art = @art",
            r => gespeichert[Zahl(r, "mitarbeiter_id")!.Value] = (JaNein(r, "springer"), Zahl(r, "faktor_prozent") ?? 100,
                                                                  r["dabei_ab"] is DBNull ? null : Datum(r, "dabei_ab")),
            ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(e.Art)));
        var neu = new List<VerteilungsMitglied>();
        foreach (var m in liste)
        {
            if (gespeichert.TryGetValue(m.Id, out var g))
            {
                m.Springer = g.Springer;
                m.FaktorProzent = g.Faktor;
                m.DabeiAb = g.DabeiAb ?? e.Start ?? heute;
            }
            else
            {
                // Neu dazugekommen: zählt ab heute (vor dem Einschalten: ab dem Zählbeginn)
                m.DabeiAb = e.Start is { } s && (s > heute || !e.An) ? s : heute;
                neu.Add(m);
            }
        }
        if (neueMerken && neu.Count > 0 && !NurLesen && e.Start != null)
            Schreiben(s =>
            {
                foreach (var m in neu)
                    s.Ausfuehren("""
                        INSERT INTO verteilung_mitglied (abteilung_id, art, mitarbeiter_id, springer, faktor_prozent, dabei_ab)
                        VALUES (@ab, @art, @m, 0, 100, @d)
                        """, ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(e.Art)), ("@m", m.Id),
                        ("@d", Datumshilfe.FuerDatenbank(m.DabeiAb)));
                return 0;
            });
        return liste;
    }

    /// <summary>Springer und Wunschfaktor einer Person speichern.</summary>
    public void SpeichereVerteilungsMitglied(VerteilungsArt art, VerteilungsMitglied m) => Schreiben(s =>
    {
        int n = s.Ausfuehren("""
            UPDATE verteilung_mitglied SET springer = @sp, faktor_prozent = @f
            WHERE abteilung_id = @ab AND art = @art AND mitarbeiter_id = @m
            """, ("@sp", m.Springer ? 1 : 0), ("@f", m.FaktorProzent), ("@ab", _einstellungen.AbteilungId),
            ("@art", ArtSchluessel(art)), ("@m", m.Id));
        if (n == 0)
            s.Ausfuehren("""
                INSERT INTO verteilung_mitglied (abteilung_id, art, mitarbeiter_id, springer, faktor_prozent, dabei_ab)
                VALUES (@ab, @art, @m, @sp, @f, @d)
                """, ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(art)), ("@m", m.Id),
                ("@sp", m.Springer ? 1 : 0), ("@f", m.FaktorProzent), ("@d", Datumshilfe.FuerDatenbank(m.DabeiAb)));
        return 0;
    });

    /// <summary>
    /// Einschalten mit Nullstart: Zählbeginn = heute, alle jetzigen Mitglieder "dabei ab heute".
    /// Schon gespeicherte Springer und Faktoren bleiben.
    /// </summary>
    public void VerteilungEinschalten(VerteilungsArt art, DateOnly heute)
    {
        var e = LadeVerteilungsEinstellung(art);
        e.An = true;
        e.Start ??= heute;
        SpeichereVerteilungsEinstellung(e);
        LadeVerteilungsMitglieder(e, heute, neueMerken: true);
    }

    // -----------------------------------------------------------------
    //  Teamregeln und Nachjustieren
    // -----------------------------------------------------------------

    public void VerteilungsRegelHinzufuegen(VerteilungsArt art, int a, int b, int? c, string typ) => Schreiben(s =>
        s.Ausfuehren("""
            INSERT INTO verteilung_regel (abteilung_id, art, mitarbeiter_a, mitarbeiter_b, mitarbeiter_c, typ)
            VALUES (@ab, @art, @a, @b, @c, @t)
            """, ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(art)), ("@a", a), ("@b", b), ("@c", c), ("@t", typ)));

    public void VerteilungsRegelLoeschen(int id) => Schreiben(s =>
        s.Ausfuehren("DELETE FROM verteilung_regel WHERE id = @id AND abteilung_id = @ab", ("@id", id), ("@ab", _einstellungen.AbteilungId)));

    public List<KontoEintrag> LadeKontoEintraege(VerteilungsArt art)
    {
        var liste = new List<KontoEintrag>();
        if (!HatVerteilung) return liste;
        Abfrage("""
            SELECT k.id, k.mitarbeiter_id, k.typ, k.von, k.bis, k.hundertstel, k.grund, k.eingetragen_am, m.anzeigename AS von_wem
            FROM verteilung_konto k
            LEFT JOIN mitarbeiter m ON m.id = k.eingetragen_von_id
            WHERE k.abteilung_id = @ab AND k.art = @art
            ORDER BY k.von
            """, r => liste.Add(new KontoEintrag(Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_id")!.Value, Text(r, "typ") ?? "",
                                                 Datum(r, "von"), r["bis"] is DBNull ? null : Datum(r, "bis"),
                                                 Zahl(r, "hundertstel") ?? 0, Text(r, "grund"), Text(r, "von_wem"),
                                                 Datumshilfe.ZeitpunktAusDatenbank(r["eingetragen_am"]))),
            ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(art)));
        return liste;
    }

    /// <summary>Nachjustieren: typ = pause (von–bis), korrektur (± Hundertstel Wochen) oder null (Konto auf 0 ab von).</summary>
    public void KontoEintragHinzufuegen(VerteilungsArt art, int mitarbeiterId, string typ, DateOnly von, DateOnly? bis,
                                        int hundertstel, string? grund, int? ich) => Schreiben(s =>
        s.Ausfuehren("""
            INSERT INTO verteilung_konto (abteilung_id, art, mitarbeiter_id, typ, von, bis, hundertstel, grund, eingetragen_von_id, eingetragen_am)
            VALUES (@ab, @art, @m, @t, @von, @bis, @h, @g, @ich, @jetzt)
            """, ("@ab", _einstellungen.AbteilungId), ("@art", ArtSchluessel(art)), ("@m", mitarbeiterId), ("@t", typ),
            ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", bis is { } b ? Datumshilfe.FuerDatenbank(b) : null),
            ("@h", hundertstel), ("@g", grund), ("@ich", ich), ("@jetzt", Jetzt())));

    public void KontoEintragLoeschen(int id) => Schreiben(s =>
        s.Ausfuehren("DELETE FROM verteilung_konto WHERE id = @id AND abteilung_id = @ab", ("@id", id), ("@ab", _einstellungen.AbteilungId)));

    // =================================================================
    //  Eintragen
    // =================================================================

    private int? OrgId(string kuerzel)
    {
        int? id = null;
        Abfrage("""
            SELECT id, abteilung_id FROM org
            WHERE aktiv = 1 AND LOWER(kuerzel) = LOWER(@k) AND (abteilung_id IS NULL OR abteilung_id = @ab)
            ORDER BY CASE WHEN abteilung_id IS NULL THEN 1 ELSE 0 END
            """, r => id ??= Zahl(r, "id"), ("@k", kuerzel), ("@ab", _einstellungen.AbteilungId));
        return id;
    }

    /// <summary>
    /// Trägt die festen Wochen ein, die noch nicht verteilt sind, und füllt Lücken in festen Wochen
    /// (jemand fällt nachträglich aus) mit einer Alternative. Eine Woche, die schon verteilt ist
    /// (wochen_automatik), wird nie ein zweites Mal verteilt.
    /// </summary>
    public VerteilungsErgebnis VerteilungEintragen(VerteilungsDaten d, List<Planwoche> plan, int? ich, DateOnly? nurWoche = null)
    {
        var ergebnis = new VerteilungsErgebnis();
        var e = d.Einstellung;
        if (NurLesen) return ergebnis;
        var konten = VerteilungsRechner.Konten(d, VerteilungsRechner.ErsterMontag(d.Heute));
        string Name(int id) => d.Mitglieder.FirstOrDefault(m => m.Id == id)?.Name ?? $"#{id}";
        string spalte = AutomatikSpalte(e.Art);
        bool automatikDa = TabelleDa("wochen_automatik") && SpaltenVon("wochen_automatik").Contains(spalte);

        if (e.Art == VerteilungsArt.Dienst)
        {
            // Je Block (Montag der Woche) die Tage und Personen; ein Block kann bis zum Montag
            // der Folgewoche reichen (Montag-Feiertag), gehört aber zu seiner Woche.
            var bloecke = new List<Planwoche>();
            foreach (var b in plan.Where(b => b.Fest && !b.Vorhanden && (nurWoche == null || b.Montag == nurWoche)))
            {
                foreach (var w in b.Hinweise) ergebnis.Warnungen.Add($"{Woche(b.Montag)}: {w}");
                if (b.Personen.Count > 0) bloecke.Add(b);
            }
            if (bloecke.Count == 0) return ergebnis;
            Schreiben(s =>
            {
                foreach (var block in bloecke.OrderBy(x => x.Montag))
                {
                    var montag = block.Montag;
                    if (automatikDa)
                    {
                        // Schon verteilt (z. B. gleichzeitig von einem Kollegen)? Dann diese Woche auslassen.
                        bool schon = Convert.ToInt32(s.Wert($"SELECT COUNT(*) FROM wochen_automatik WHERE abteilung_id = @ab AND montag = @m AND {spalte} IS NOT NULL",
                                                            ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)))) > 0;
                        if (schon) continue;
                        AutomatikMerkenIn(s, montag, spalte);
                        ergebnis.NeuVerteilt.Add(montag);
                    }
                    foreach (var id in block.Personen)
                    foreach (var tag in block.Tage)
                    {
                        int n = s.Ausfuehren("""
                            INSERT INTO bereitschaft (datum, mitarbeiter_id, automatisch, eingetragen_von_id, eingetragen_am)
                            SELECT @d, @m, 1, NULL, @jetzt
                            WHERE NOT EXISTS (SELECT 1 FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m)
                            """, ("@d", Datumshilfe.FuerDatenbank(tag)), ("@m", id), ("@jetzt", Jetzt()));
                        if (n > 0) { ergebnis.Dienste.Add((tag, id, true)); ergebnis.Eintraege++; }
                    }
                    ergebnis.Wochen++;
                }
                return 0;
            });
            return ergebnis;
        }

        int? orgId = OrgId(e.Org);
        if (orgId == null)
        {
            ergebnis.Warnungen.Add($"Die Org „{e.Org}“ gibt es nicht (Grunddaten › Org). Es wurde nichts eingetragen.");
            return ergebnis;
        }
        int sollJeTag = e.Art == VerteilungsArt.Team ? e.Teamgroesse
                       : d.Mitglieder.Select(m => m.Region).Where(r => r != null).Distinct().Count();

        // Was ist zu tun? (Tag, Person) für neue Wochen und für Lücken in festen Wochen
        var auftraege = new List<(DateOnly Montag, bool NeueWoche, DateOnly Tag, int Id)>();
        foreach (var w in plan.Where(w => w.Fest && (nurWoche == null || w.Montag == nurWoche)))
        {
            if (!w.Vorhanden)
            {
                foreach (var h in w.Hinweise) ergebnis.Warnungen.Add($"{Woche(w.Montag)}: {h}");
                if (w.Personen.Count == 0) continue;
            }
            foreach (var tag in w.Tage)
            {
                if (tag <= d.Heute) continue;
                // Wer bleibt an dem Tag? (Vorhandene Woche: wer die Org hat und nicht abwesend ist)
                var team = w.Vorhanden
                    ? d.Mitglieder.Where(m => d.Status(m.Id, tag).HatOrg).Select(m => m.Id).ToList()
                    : w.Personen.ToList();
                var bleiben = team.Where(id => !d.Status(id, tag).Blockiert && !d.InPause(id, tag)
                                               && (!w.Vorhanden || !d.Status(id, tag).Abwesend)).ToList();
                var ausfall = team.Except(bleiben).ToList();
                if (w.Vorhanden)
                {
                    // Nur Lücken füllen, wenn wirklich jemand ausgefallen ist und zu wenige da sind
                    if (ausfall.Count == 0 || bleiben.Count >= sollJeTag) continue;
                    ausfall = ausfall.Take(sollJeTag - bleiben.Count).ToList();
                }
                else
                    foreach (var id in bleiben) auftraege.Add((w.Montag, true, tag, id));
                foreach (var fehlt in ausfall)
                {
                    var alt = VerteilungsRechner.Alternative(d, konten, tag, fehlt, bleiben);
                    if (alt is { } a)
                    {
                        bleiben.Add(a);
                        auftraege.Add((w.Montag, !w.Vorhanden, tag, a));
                        // Damit dieselbe Person am selben Tag nicht noch einmal gewählt wird
                        if (!d.Tage.TryGetValue((a, tag), out var st)) d.Tage[(a, tag)] = st = new Tagstatus();
                        st.HatOrg = true;
                    }
                    else ergebnis.Warnungen.Add($"{Datumshilfe.AnzeigeMitWochentag(tag)}: kein Ersatz für {Name(fehlt)} möglich");
                }
            }
        }
        if (auftraege.Count == 0) return ergebnis;

        var neueWochen = auftraege.Where(x => x.NeueWoche).Select(x => x.Montag).Distinct().ToList();
        // Ohne Benutzer: "Eingetragen von" bleibt leer, so sieht man, dass es die Automatik war.
        var handlung = Handeln(null, h =>
        {
            // Bei einer Wiederholung (Deadlock auf SQL Server) beginnt alles von vorn
            ergebnis.Eintraege = 0; ergebnis.NeuVerteilt.Clear();
            var auslassen = new HashSet<DateOnly>();
            foreach (var montag in neueWochen)
            {
                if (!automatikDa) continue;
                bool schon = Convert.ToInt32(h.SqlWert($"SELECT COUNT(*) FROM wochen_automatik WHERE abteilung_id = @ab AND montag = @m AND {spalte} IS NOT NULL",
                                                       ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)))) > 0;
                if (schon) { auslassen.Add(montag); continue; }
                int n = h.SqlAusfuehren($"UPDATE wochen_automatik SET {spalte} = @jetzt WHERE abteilung_id = @ab AND montag = @m",
                                        ("@jetzt", Jetzt()), ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)));
                if (n == 0)
                    h.SqlAusfuehren($"INSERT INTO wochen_automatik (abteilung_id, montag, {spalte}) VALUES (@ab, @m, @jetzt)",
                                    ("@jetzt", Jetzt()), ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)));
                ergebnis.NeuVerteilt.Add(montag);
            }
            foreach (var (montag, neueWoche, tag, id) in auftraege)
            {
                if (neueWoche && auslassen.Contains(montag)) continue;
                h.Neu(tag, id, null, ("org_id", orgId), ("automatisch", 1));
                ergebnis.Eintraege++;
            }
            ergebnis.Wochen = neueWochen.Count - auslassen.Count;
        });
        ergebnis.Rueckgaengig = handlung.Rueckgaengig;
        if (!handlung.Gespeichert) ergebnis.Warnungen.Add("Speichern ging nicht, ein Kollege hat gleichzeitig geändert. Bitte noch einmal versuchen.");
        return ergebnis;
    }

    private static string Woche(DateOnly montag)
    {
        var (kw, jahr) = Datumshilfe.Kalenderwoche(montag);
        return $"KW {kw}/{jahr}";
    }

    private void AutomatikMerkenIn(Schreiber s, DateOnly montag, string spalte)
    {
        int n = s.Ausfuehren($"UPDATE wochen_automatik SET {spalte} = @jetzt WHERE abteilung_id = @ab AND montag = @m",
                             ("@jetzt", Jetzt()), ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)));
        if (n == 0)
            s.Ausfuehren($"INSERT INTO wochen_automatik (abteilung_id, montag, {spalte}) VALUES (@ab, @m, @jetzt)",
                         ("@jetzt", Jetzt()), ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)));
    }

    /// <summary>
    /// Automatik beim Start eines Steuerer-Planers: jede eingeschaltete Art einmal rechnen und die
    /// festen Wochen eintragen. Ergebnis: Texte für eine Meldung (leer = nichts Besonderes).
    /// </summary>
    public (int Eintraege, List<string> Warnungen) VerteilungAutomatik(DateOnly heute)
    {
        int eintraege = 0;
        var warnungen = new List<string>();
        if (NurLesen || !HatVerteilung) return (0, warnungen);
        foreach (var art in new[] { VerteilungsArt.Team, VerteilungsArt.Sonderdienst, VerteilungsArt.Dienst })
        {
            try
            {
                var e = LadeVerteilungsEinstellung(art);
                if (!e.An || e.Start == null) continue;
                var d = LadeVerteilung(art, heute);
                var (plan, _) = VerteilungsRechner.Planen(d);
                var r = VerteilungEintragen(d, plan, null);
                eintraege += r.Eintraege;
                warnungen.AddRange(r.Warnungen.Select(w => $"{VerteilungsName(art)}: {w}"));
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Faire Verteilung (" + art + ")", fehler); }
        }
        return (eintraege, warnungen);
    }

    /// <summary>
    /// Für den Skill Tree (Regeln 1.6): je eingeschalteter Art, in der die Person dabei ist,
    /// der Name (z. B. "Spezialteam") und der Wunschfaktor in Prozent. Leer, wenn alles aus ist.
    /// </summary>
    public List<(string Name, int FaktorProzent, bool Springer)> LadeVerteilungsWunsch(int mitarbeiterId, DateOnly heute)
    {
        var liste = new List<(string, int, bool)>();
        if (!HatVerteilung) return liste;
        foreach (var art in new[] { VerteilungsArt.Team, VerteilungsArt.Sonderdienst, VerteilungsArt.Dienst })
        {
            var e = LadeVerteilungsEinstellung(art);
            if (!e.An) continue;
            var m = LadeVerteilungsMitglieder(e, heute, neueMerken: false).FirstOrDefault(x => x.Id == mitarbeiterId);
            if (m != null) liste.Add((VerteilungsName(art), m.FaktorProzent, m.Springer));
        }
        return liste;
    }

    // =================================================================
    //  Urlaub (Regeln 2.5 und 4.5)
    // =================================================================

    /// <summary>
    /// Dienst-Tage (Bereitschaft) der Person in den Wochen des Urlaubs. Gilt für jede
    /// eingetragene Bereitschaft, auch von Hand (Regel 4.5: Hinweis beim Genehmigen und rot in der Mail).
    /// VBA-Vergleich: alle Zeilen der Bereitschaftstabelle, deren KW auch im Urlaub vorkommt.
    /// </summary>
    public List<DateOnly> DienstInUrlaubswochen(int mitarbeiterId, IEnumerable<DateOnly> urlaubstage)
    {
        var wochen = urlaubstage.Select(Datumshilfe.Montag).ToHashSet();
        if (wochen.Count == 0) return new();
        // Ein Block kann bis zum Montag danach gehen (Montag-Feiertag): eine Woche weiter lesen
        return LadeBereitschaft(wochen.Min(), wochen.Max().AddDays(7))
            .Where(b => b.MitarbeiterId == mitarbeiterId && wochen.Contains(Datumshilfe.Montag(b.Datum)))
            .Select(b => b.Datum).Distinct().OrderBy(t => t).ToList();
    }

    /// <summary>
    /// Regel 2.5: Tage, an denen mit diesem Urlaub weniger feste Mitglieder der Team-Rotation
    /// verfügbar sind als die Teamgröße. Springer zählen nicht; abwesend ist, wer Urlaub, Krank,
    /// Abwesend oder beantragten Urlaub hat. Nur wenn die Team-Verteilung eingeschaltet ist und
    /// die Person fest in der Rotation ist. Leer = alles gut.
    /// </summary>
    public List<(DateOnly Tag, int Verfuegbar, int Soll)> TeamEngpassDurchUrlaub(int mitarbeiterId, IReadOnlyCollection<DateOnly> urlaubstage, DateOnly heute)
    {
        var ergebnis = new List<(DateOnly, int, int)>();
        if (!HatVerteilung || urlaubstage.Count == 0) return ergebnis;
        var e = LadeVerteilungsEinstellung(VerteilungsArt.Team);
        if (!e.An) return ergebnis;
        var fest = LadeVerteilungsMitglieder(e, heute, neueMerken: false).Where(m => !m.Springer).ToList();
        if (!fest.Any(m => m.Id == mitarbeiterId)) return ergebnis;
        var von = urlaubstage.Min();
        var bis = urlaubstage.Max();
        var frei = LadeFeiertage(von, bis).Values.Where(f => f.IstFrei).Select(f => f.Datum).ToHashSet();
        var ids = fest.Select(m => m.Id).ToHashSet();
        var weg = new HashSet<(int, DateOnly)>();
        Abfrage("""
            SELECT e.mitarbeiter_id, e.datum
            FROM einsatz e
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.datum BETWEEN @von AND @bis AND e.mitarbeiter_id IS NOT NULL
              AND (o.ist_abwesend = 1 OR e.urlaubsantrag_id IS NOT NULL)
            """, r =>
            {
                int id = Zahl(r, "mitarbeiter_id")!.Value;
                if (ids.Contains(id)) weg.Add((id, Datum(r, "datum")));
            }, ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        var pausen = LadeKontoEintraege(VerteilungsArt.Team).Where(k => k.Typ == "pause").ToList();
        foreach (var tag in urlaubstage.Distinct().OrderBy(t => t))
        {
            if (tag.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday || frei.Contains(tag)) continue;
            int da = fest.Count(m => m.Id != mitarbeiterId && !weg.Contains((m.Id, tag))
                                     && (m.GueltigBis == null || m.GueltigBis >= tag)
                                     && !pausen.Any(p => p.MitarbeiterId == m.Id && p.Von <= tag && (p.Bis == null || p.Bis >= tag)));
            if (da < e.Teamgroesse) ergebnis.Add((tag, da, e.Teamgroesse));
        }
        return ergebnis;
    }

    /// <summary>
    /// Für den Abwesenheitsplaner (Regel 2.5): je Arbeitstag, wie viele feste Mitglieder der
    /// Team-Rotation verfügbar sind. null = Team-Verteilung aus (dann gibt es die Zeile nicht).
    /// </summary>
    public (string Name, int Soll, int Mitglieder, Dictionary<DateOnly, int> Verfuegbar)? TeamVerfuegbarkeit(DateOnly von, DateOnly bis, DateOnly heute)
    {
        if (!HatVerteilung) return null;
        var e = LadeVerteilungsEinstellung(VerteilungsArt.Team);
        if (!e.An) return null;
        var fest = LadeVerteilungsMitglieder(e, heute, neueMerken: false).Where(m => !m.Springer).ToList();
        var ids = fest.Select(m => m.Id).ToHashSet();
        var weg = new HashSet<(int, DateOnly)>();
        Abfrage("""
            SELECT e.mitarbeiter_id, e.datum
            FROM einsatz e
            LEFT JOIN org o ON o.id = e.org_id
            WHERE e.datum BETWEEN @von AND @bis AND e.mitarbeiter_id IS NOT NULL
              AND (o.ist_abwesend = 1 OR e.urlaubsantrag_id IS NOT NULL)
            """, r =>
            {
                int id = Zahl(r, "mitarbeiter_id")!.Value;
                if (ids.Contains(id)) weg.Add((id, Datum(r, "datum")));
            }, ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        var pausen = LadeKontoEintraege(VerteilungsArt.Team).Where(k => k.Typ == "pause").ToList();
        var verfuegbar = new Dictionary<DateOnly, int>();
        for (var tag = von; tag <= bis; tag = tag.AddDays(1))
            verfuegbar[tag] = fest.Count(m => !weg.Contains((m.Id, tag)) && (m.GueltigBis == null || m.GueltigBis >= tag)
                                              && !pausen.Any(p => p.MitarbeiterId == m.Id && p.Von <= tag && (p.Bis == null || p.Bis >= tag)));
        return (VerteilungsName(VerteilungsArt.Team), e.Teamgroesse, fest.Count, verfuegbar);
    }

    /// <summary>
    /// Text für die Meldungen beim Urlaubsantrag und beim Genehmigen (leer = nichts zu sagen):
    /// Engpass in der Team-Rotation (2.5) und, mit mitDienst, eingetragene Bereitschaft (4.5).
    /// </summary>
    public string UrlaubVerteilungsHinweis(int mitarbeiterId, string name, IReadOnlyCollection<DateOnly> urlaubstage, DateOnly heute, bool mitDienst)
    {
        var teile = new List<string>();
        try
        {
            var eng = TeamEngpassDurchUrlaub(mitarbeiterId, urlaubstage, heute);
            if (eng.Count > 0)
            {
                string team = VerteilungsName(VerteilungsArt.Team);
                var tage = eng.Take(6).Select(x => $"{Datumshilfe.Wochentag(x.Tag)[..2]} {Datumshilfe.Anzeige(x.Tag)} (nur {x.Verfuegbar} von {x.Soll})");
                teile.Add($"⚠ {team}-Rotation: An diesen Tagen sind mit diesem Urlaub weniger als {eng[0].Soll} Leute verfügbar:\n   " +
                          string.Join("\n   ", tage) + (eng.Count > 6 ? $"\n   … und {eng.Count - 6} weitere" : ""));
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (mitDienst)
            try
            {
                var dienst = DienstInUrlaubswochen(mitarbeiterId, urlaubstage);
                if (dienst.Count > 0)
                    teile.Add($"⚠ {name} hat in dieser Zeit {Erweiterungen.Dienst.Name} ({Zeitspanne(dienst)}). " +
                              "In der Genehmigungsmail steht in Rot: selbst um Ersatz kümmern und den Ersatz den Einteilern mitteilen. " +
                              $"Die {Erweiterungen.Dienst.Name} bleibt eingetragen, bis der Ersatz feststeht.");
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return string.Join("\n\n", teile);
    }

    /// <summary>"Fr 12.03.2027 bis So 14.03.2027" bzw. ein Tag.</summary>
    public static string Zeitspanne(List<DateOnly> tage)
    {
        static string T(DateOnly t) => $"{Datumshilfe.Wochentag(t)[..2]} {Datumshilfe.Anzeige(t)}";
        return tage.Count == 1 ? T(tage[0]) : $"{T(tage.Min())} bis {T(tage.Max())}";
    }

    /// <summary>Anzeigename einer Art: die Org (Spezialteam, Sonderdienst) bzw. der Name des Dienstes (Bereitschaft).</summary>
    public string VerteilungsName(VerteilungsArt art)
    {
        var e = LadeVerteilungsEinstellung(art);
        return art == VerteilungsArt.Dienst ? Erweiterungen.Dienst.Name : (e.Org != "" ? e.Org : art.ToString());
    }

    // =================================================================
    //  Zurücksetzen ab Tag X und Rückgängig
    // =================================================================

    /// <summary>Wie viele Einträge würde "Ab Datum zurücksetzen" treffen? (für die Rückfrage)</summary>
    public (int Eintraege, int Wochen) VerteilungZuruecksetzenVorschau(VerteilungsArt art, DateOnly ab, DateOnly heute)
    {
        int eintraege = 0;
        var wochen = new HashSet<DateOnly>();
        void Zaehlen(System.Data.Common.DbDataReader r) { eintraege++; wochen.Add(Datumshilfe.Montag(Datum(r, "datum"))); }
        if (art == VerteilungsArt.Dienst)
        {
            var ids = LadeVerteilung(art, heute, neueMerken: false).Mitglieder.Select(m => m.Id).ToHashSet();
            Abfrage("SELECT datum, mitarbeiter_id FROM bereitschaft WHERE datum >= @d",
                r => { if (ids.Contains(Zahl(r, "mitarbeiter_id")!.Value)) Zaehlen(r); }, ("@d", Datumshilfe.FuerDatenbank(ab)));
        }
        else if (OrgId(LadeVerteilungsEinstellung(art).Org) is { } org)
            Abfrage("SELECT datum FROM einsatz WHERE abteilung_id = @ab AND datum >= @d AND org_id = @o",
                Zaehlen, ("@ab", _einstellungen.AbteilungId), ("@d", Datumshilfe.FuerDatenbank(ab)), ("@o", org));
        return (eintraege, wochen.Count);
    }

    /// <summary>
    /// Ab dem Tag die Org aus allen Einträgen nehmen (leere Zeilen fallen weg) bzw. die Dienste löschen,
    /// die Wochen wieder freigeben und auf Wunsch den Zählbeginn auf den Tag setzen.
    /// </summary>
    public VerteilungsErgebnis VerteilungZuruecksetzen(VerteilungsArt art, DateOnly ab, bool startSetzen, int? ich, DateOnly heute)
    {
        var ergebnis = new VerteilungsErgebnis();
        if (NurLesen) return ergebnis;
        var e = LadeVerteilungsEinstellung(art);
        string spalte = AutomatikSpalte(art);
        bool automatikDa = TabelleDa("wochen_automatik") && SpaltenVon("wochen_automatik").Contains(spalte);
        var abMontag = Datumshilfe.Montag(ab);
        if (automatikDa)
            Abfrage($"SELECT montag, {spalte} AS wert FROM wochen_automatik WHERE abteilung_id = @ab AND montag >= @m AND {spalte} IS NOT NULL",
                r => ergebnis.Automatik.Add((Datum(r, "montag"), r["wert"]?.ToString())),
                ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(abMontag)));

        if (art == VerteilungsArt.Dienst)
        {
            var ids = LadeVerteilung(art, heute, neueMerken: false).Mitglieder.Select(m => m.Id).ToHashSet();
            var weg = new List<(DateOnly, int)>();
            Abfrage("SELECT datum, mitarbeiter_id FROM bereitschaft WHERE datum >= @d",
                r => { int id = Zahl(r, "mitarbeiter_id")!.Value; if (ids.Contains(id)) weg.Add((Datum(r, "datum"), id)); },
                ("@d", Datumshilfe.FuerDatenbank(ab)));
            Schreiben(s =>
            {
                foreach (var (tag, id) in weg)
                {
                    s.Ausfuehren("DELETE FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m", ("@d", Datumshilfe.FuerDatenbank(tag)), ("@m", id));
                    ergebnis.Dienste.Add((tag, id, false));
                }
                if (automatikDa)
                    s.Ausfuehren($"UPDATE wochen_automatik SET {spalte} = NULL WHERE abteilung_id = @ab AND montag >= @m",
                                 ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(abMontag)));
                return 0;
            });
            ergebnis.Eintraege = weg.Count;
        }
        else if (OrgId(e.Org) is { } org)
        {
            var ids = new List<int>();
            Abfrage("SELECT id FROM einsatz WHERE abteilung_id = @ab AND datum >= @d AND org_id = @o",
                r => ids.Add(Zahl(r, "id")!.Value), ("@ab", _einstellungen.AbteilungId), ("@d", Datumshilfe.FuerDatenbank(ab)), ("@o", org));
            var h = Handeln(ich, h =>
            {
                foreach (var id in ids)
                {
                    h.Aendern(id, null, ("org_id", null));
                    h.LeerEntfernen(id);
                }
                if (automatikDa)
                    h.SqlAusfuehren($"UPDATE wochen_automatik SET {spalte} = NULL WHERE abteilung_id = @ab AND montag >= @m",
                                    ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(abMontag)));
            });
            ergebnis.Rueckgaengig = h.Rueckgaengig;
            ergebnis.Eintraege = ids.Count;
            if (!h.Gespeichert) ergebnis.Warnungen.Add("Speichern ging nicht, ein Kollege hat gleichzeitig geändert. Bitte noch einmal versuchen.");
        }
        if (startSetzen)
        {
            ergebnis.StartVorher = e.Start;
            ergebnis.StartGeaendert = true;
            e.Start = ab;
            SpeichereVerteilungsEinstellung(e);
        }
        return ergebnis;
    }

    /// <summary>Macht "Eintragen" oder "Zurücksetzen" rückgängig (Fenster „Faire Verteilung“, Strg+Z).</summary>
    public bool VerteilungRueckgaengig(VerteilungsArt art, VerteilungsErgebnis r, int? ich)
    {
        if (NurLesen) return false;
        bool ok = true;
        if (r.Rueckgaengig.Count > 0)
            ok = ZustaendeSetzen(r.Rueckgaengig, ich).Gespeichert;
        if (!ok) return false;
        string spalte = AutomatikSpalte(art);
        bool automatikDa = TabelleDa("wochen_automatik") && SpaltenVon("wochen_automatik").Contains(spalte);
        Schreiben(s =>
        {
            foreach (var (tag, id, angelegt) in r.Dienste)
            {
                if (angelegt)
                    s.Ausfuehren("DELETE FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m AND automatisch = 1",
                                 ("@d", Datumshilfe.FuerDatenbank(tag)), ("@m", id));
                else
                    s.Ausfuehren("""
                        INSERT INTO bereitschaft (datum, mitarbeiter_id, automatisch, eingetragen_von_id, eingetragen_am)
                        SELECT @d, @m, 0, @ich, @jetzt WHERE NOT EXISTS (SELECT 1 FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m)
                        """, ("@d", Datumshilfe.FuerDatenbank(tag)), ("@m", id), ("@ich", ich), ("@jetzt", Jetzt()));
            }
            if (automatikDa)
            {
                // Eintragen rückgängig: die Wochen wieder freigeben; Zurücksetzen rückgängig: wieder als verteilt merken
                foreach (var (montag, _) in r.Automatik) AutomatikMerkenIn(s, montag, spalte);
                foreach (var montag in r.NeuVerteilt)
                    s.Ausfuehren($"UPDATE wochen_automatik SET {spalte} = NULL WHERE abteilung_id = @ab AND montag = @m",
                                 ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(montag)));
            }
            return 0;
        });
        if (r.StartGeaendert)
        {
            var e = LadeVerteilungsEinstellung(art);
            e.Start = r.StartVorher;
            SpeichereVerteilungsEinstellung(e);
        }
        return true;
    }

    /// <summary>Nach "Eintragen" rückgängig: die eingetragenen Wochen wieder als offen markieren.</summary>
    public void VerteilungWochenFreigeben(VerteilungsArt art, IEnumerable<DateOnly> wochen)
    {
        string spalte = AutomatikSpalte(art);
        if (NurLesen || !TabelleDa("wochen_automatik") || !SpaltenVon("wochen_automatik").Contains(spalte)) return;
        Schreiben(s =>
        {
            foreach (var m in wochen)
                s.Ausfuehren($"UPDATE wochen_automatik SET {spalte} = NULL WHERE abteilung_id = @ab AND montag = @m",
                             ("@ab", _einstellungen.AbteilungId), ("@m", Datumshilfe.FuerDatenbank(m)));
            return 0;
        });
    }
}
