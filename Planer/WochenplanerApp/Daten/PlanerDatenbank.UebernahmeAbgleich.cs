// =====================================================================
//  PlanerDatenbank.UebernahmeAbgleich.cs – laufender Abgleich aus einer Quelle (1.478)
// =====================================================================
//  Für Plugins, die einen anderen Plan (z. B. eine Excel-Datei) laufend
//  nachziehen. Neutral: Diese Datei kennt die Quelle nicht, sie bekommt
//  fertige Einträge (UebernahmeEintrag) und einen Namen der Quelle.
//
//  Gedächtnis: Tabelle uebernahme_zuordnung. Je Zeile der Quelle steht dort,
//  welcher Eintrag im Planer zu ihr gehört und wie die Zeile beim letzten
//  Lesen aussah (inhalt). Damit erkennt der Abgleich:
//    * Zeile in der Quelle unverändert      -> nichts tun (auch wenn der
//                                              Eintrag im Planer geändert wurde)
//    * Zeile in der Quelle geändert         -> nur die geänderten Felder setzen
//    * Zeile neu in der Quelle              -> Eintrag anlegen
//    * Zeile in der Quelle weg              -> Eintrag löschen
//  Einträge, die im Planer angelegt wurden, stehen nicht im Gedächtnis und
//  werden NIE angefasst.
//  Konflikt = dasselbe Feld wurde in der Quelle UND im Planer geändert.
//  quelleFuehrend = true: die Quelle gewinnt, sonst bleibt der Planer-Wert.
//
//  Zeilen zuordnen (je Tag und Person bzw. Standort):
//    1. gleicher Inhalt wie beim letzten Lesen  (unverändert)
//    2. gleiche Tätigkeit                        (geändert)
//    3. der Reihe nach                           (geändert)
//  So verschiebt eine in der Quelle eingefügte Zeile nichts.
//
//  Ändert sich nichts, schreibt der Abgleich NICHTS (nicht einmal die
//  Schreibsperre): Kollegen laden dann auch nichts neu.
//  VBA-Vergleich: wie ein Vergleich "alte Kopie des Blatts" gegen "Blatt
//  jetzt", Zelle für Zelle, und nur die Unterschiede werden übertragen.
// =====================================================================

using System.Globalization;
using System.Text.Json;

namespace Wochenplaner.Daten;

/// <summary>Was ein laufender Abgleich gemacht hat.</summary>
public sealed record UebernahmeAbgleichErgebnis(int Neu, int Geaendert, int Geloescht, int Unveraendert,
                                                 int Konflikte, int DienstNeu, int DienstWeg, int Befehle)
{
    public bool NichtsGeaendert => Neu + Geaendert + Geloescht + DienstNeu + DienstWeg == 0;
}

public partial class PlanerDatenbank
{
    /// <summary>Name der Gedächtnis-Tabelle.</summary>
    public const string ZuordnungTabelle = "uebernahme_zuordnung";

    /// <summary>Die Felder, die der Abgleich vergleicht und setzt (Spalte, höchste Länge oder 0 = Zahl).</summary>
    private static readonly (string Spalte, int Laenge)[] AbgleichSpalten =
    {
        ("org_id", 0), ("av_mitarbeiter_id", 0), ("fahrzeug_id", 0), ("taetigkeit", 1000), ("ort", 200), ("ort_link", 1000),
        ("hinweis", 1000), ("zeit", 50), ("auftrag_nr", 50), ("auftrag_link", 1000), ("produkt", 50), ("betriebsstelle", 10),
        ("status_id", 0), ("gruende", 1000)
    };

    /// <summary>Tabelle uebernahme_zuordnung anlegen (SchemaErgaenzen).</summary>
    private List<string> ZuordnungSchemaBefehle()
    {
        var neu = new List<string>();
        if (TabelleDa(ZuordnungTabelle)) return neu;
        // Kein Fremdschlüssel auf einsatz: im Planer gelöschte Einträge sollen hier stehen bleiben dürfen
        neu.Add(IstSqlite
            ? """
              CREATE TABLE uebernahme_zuordnung (
                  id             INTEGER PRIMARY KEY,
                  abteilung_id   INT NOT NULL,
                  quelle         NVARCHAR(40) NOT NULL,
                  datum          NVARCHAR(10) NOT NULL,
                  art            NVARCHAR(10) NOT NULL,
                  mitarbeiter_id INT NULL,
                  standort_id    INT NULL,
                  einsatz_id     INT NULL,
                  inhalt         TEXT NULL)
              """
            : """
              CREATE TABLE uebernahme_zuordnung (
                  id             INT IDENTITY(1,1) PRIMARY KEY,
                  abteilung_id   INT NOT NULL,
                  quelle         NVARCHAR(40) NOT NULL,
                  datum          NVARCHAR(10) NOT NULL,
                  art            NVARCHAR(10) NOT NULL,
                  mitarbeiter_id INT NULL,
                  standort_id    INT NULL,
                  einsatz_id     INT NULL,
                  inhalt         NVARCHAR(MAX) NULL)
              """);
        neu.Add("CREATE INDEX ix_uebernahme_zuordnung ON uebernahme_zuordnung (abteilung_id, quelle, datum)");
        return neu;
    }

    /// <summary>Hat die Abteilung für diese Quelle schon ein Gedächtnis (also einmal einen vollen Sync)?</summary>
    public bool HatUebernahmeZuordnung(int abteilungId, string quelle)
    {
        if (!TabelleDa(ZuordnungTabelle)) return false;
        bool da = false;
        Abfrage("SELECT COUNT(*) AS n FROM uebernahme_zuordnung WHERE abteilung_id = @a AND quelle = @q",
                r => da = Convert.ToInt32(r.GetValue(0)) > 0, ("@a", abteilungId), ("@q", quelle));
        return da;
    }

    // -----------------------------------------------------------------
    //  Werte vergleichen
    // -----------------------------------------------------------------
    /// <summary>Die verglichenen Felder eines Eintrags der Quelle (wie TageErsetzen sie schreibt).</summary>
    private static Dictionary<string, string?> AbgleichWerte(UebernahmeEintrag e) => new()
    {
        ["org_id"] = Zahl(e.OrgId), ["av_mitarbeiter_id"] = Zahl(e.AvId), ["fahrzeug_id"] = Zahl(e.FahrzeugId),
        ["taetigkeit"] = Leer(Kuerzen(e.Taetigkeit, 1000)), ["ort"] = Leer(Kuerzen(e.Ort, 200)), ["ort_link"] = Leer(Kuerzen(e.OrtLink, 1000)),
        ["hinweis"] = Leer(Kuerzen(e.Hinweis, 1000)), ["zeit"] = Leer(Kuerzen(e.Zeit, 50)), ["auftrag_nr"] = Leer(Kuerzen(e.AuftragNr?.Trim(), 50)),
        ["auftrag_link"] = Leer(Kuerzen(e.AuftragLink, 1000)), ["produkt"] = Leer(Kuerzen(e.Produkt, 50)),
        ["betriebsstelle"] = Leer(Kuerzen(e.Betriebsstelle, 10)), ["status_id"] = Zahl(e.StatusId), ["gruende"] = Leer(Kuerzen(e.Gruende, 1000))
    };

    private static string? Zahl(int? n) => n?.ToString(CultureInfo.InvariantCulture);
    private static string? Leer(string? t) => string.IsNullOrEmpty(t) ? null : t;

    /// <summary>Werte einer Datenbankzeile von einsatz zum Vergleichen.</summary>
    private static Dictionary<string, string?> AbgleichWerte(Dictionary<string, object?> zeile) =>
        AbgleichSpalten.ToDictionary(x => x.Spalte, x => Leer(VergleichsText(zeile.GetValueOrDefault(x.Spalte))));

    private static string InhaltText(Dictionary<string, string?> werte) => JsonSerializer.Serialize(werte);

    private static Dictionary<string, string?> InhaltLesen(object? text)
    {
        try
        {
            if (text is string s && s.Length > 0)
                return JsonSerializer.Deserialize<Dictionary<string, string?>>(s) ?? new();
        }
        catch (JsonException stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return new();
    }

    /// <summary>Wert für die Datenbank: Zahlspalten als int, sonst Text.</summary>
    private static object? AbgleichDbWert(string spalte, string? wert) =>
        wert == null ? null : AbgleichSpalten.First(x => x.Spalte == spalte).Laenge == 0 ? int.Parse(wert, CultureInfo.InvariantCulture) : wert;

    // -----------------------------------------------------------------
    //  Gedächtnis nach einem vollen Sync neu aufbauen (aus TageErsetzen)
    // -----------------------------------------------------------------
    /// <summary>
    /// Nach TageErsetzen in derselben Transaktion: das Gedächtnis dieser Tage neu schreiben. Alle Einträge der Abteilung
    /// an diesen Tagen sind gerade frisch aus der Quelle angelegt, erkannt an Tag, Person/Standort und Reihenfolge.
    /// </summary>
    private void ZuordnungNachErsetzen(Schreiber s, int abteilungId, string quelle, IReadOnlyCollection<DateOnly> tage,
                                       IReadOnlyList<UebernahmeEintrag> eintraege, IEnumerable<(DateOnly Tag, int MitarbeiterId)> bereitschaft)
    {
        const string ST = "(SELECT id FROM standort WHERE abteilung_id = @a)";
        var ids = new Dictionary<(DateOnly, int?, int?, int), int>();
        foreach (var teil in tage.Distinct().Chunk(Stueck))
        {
            var p = new List<(string, object?)> { ("@a", abteilungId), ("@q", quelle) };
            string liste = string.Join(", ", teil.Select((t, i) => { p.Add(($"@d{i}", Datumshilfe.FuerDatenbank(t))); return $"@d{i}"; }));
            s.Ausfuehren($"DELETE FROM uebernahme_zuordnung WHERE abteilung_id = @a AND quelle = @q AND datum IN ({liste})", p.ToArray());
            foreach (var z in s.Zeilen($"""
                         SELECT id, datum, mitarbeiter_id, standort_id, reihenfolge FROM einsatz
                         WHERE (abteilung_id = @a OR standort_id IN {ST}) AND datum IN ({liste})
                         """, p.ToArray()))
                ids[(Datumshilfe.AusDatenbank(z["datum"]!), NullInt(z["mitarbeiter_id"]), NullInt(z["standort_id"]),
                     Convert.ToInt32(z["reihenfolge"] ?? 0))] = Convert.ToInt32(z["id"]);
        }
        var zeilen = new List<Dictionary<string, object?>>();
        foreach (var e in eintraege)
        {
            ids.TryGetValue((e.Datum, e.MitarbeiterId, e.StandortId, e.Reihenfolge), out int id);
            zeilen.Add(ZuordnungZeile(abteilungId, quelle, e.Datum, "eintrag", e.MitarbeiterId, e.StandortId, id == 0 ? null : id,
                                      InhaltText(AbgleichWerte(e))));
        }
        foreach (var (tag, m) in bereitschaft.Distinct())
            zeilen.Add(ZuordnungZeile(abteilungId, quelle, tag, "dienst", m, null, null, null));
        ZeilenEinfuegen(s, ZuordnungTabelle, zeilen);
    }

    private static Dictionary<string, object?> ZuordnungZeile(int abteilungId, string quelle, DateOnly tag, string art,
                                                              int? mitarbeiter, int? standort, int? einsatz, string? inhalt) => new()
    {
        ["abteilung_id"] = abteilungId, ["quelle"] = quelle, ["datum"] = Datumshilfe.FuerDatenbank(tag), ["art"] = art,
        ["mitarbeiter_id"] = mitarbeiter, ["standort_id"] = standort, ["einsatz_id"] = einsatz, ["inhalt"] = inhalt
    };

    private static int? NullInt(object? wert) => wert == null || wert is DBNull ? null : Convert.ToInt32(wert);

    // -----------------------------------------------------------------
    //  Laufender Abgleich
    // -----------------------------------------------------------------
    /// <summary>Ein geplanter Schritt des Abgleichs.</summary>
    private sealed record AbgleichSchritt(string Art, Dictionary<string, object?>? Zuordnung, UebernahmeEintrag? Eintrag,
                                          Dictionary<string, object?>? Setzen, int? EinsatzId);

    /// <summary>
    /// Die Tage aus der Quelle mit dem Gedächtnis vergleichen und nur die Unterschiede übernehmen (siehe oben).
    /// tage = alle Tage, die die Quelle abdeckt (auch leere: dort verschwinden die zugeordneten Einträge).
    /// </summary>
    public UebernahmeAbgleichErgebnis UebernahmeAbgleichen(int abteilungId, string quelle, IReadOnlyCollection<DateOnly> tage,
                                                         IReadOnlyList<UebernahmeEintrag> eintraege,
                                                         IReadOnlyCollection<(DateOnly Tag, int MitarbeiterId)> bereitschaft,
                                                         bool quelleFuehrend, int? benutzerId)
    {
        foreach (var e in eintraege)
        {
            if ((e.MitarbeiterId == null) == (e.StandortId == null))
                throw new ArgumentException($"Eintrag am {e.Datum:dd.MM.yyyy}: genau eine Person ODER ein Standort.");
            if (!tage.Contains(e.Datum))
                throw new ArgumentException($"Eintrag am {e.Datum:dd.MM.yyyy} liegt nicht in den abgeglichenen Tagen.");
        }
        if (!TabelleDa(ZuordnungTabelle)) throw new InvalidOperationException("Die Datenbank hat noch keine Zuordnungstabelle. Bitte den Planer neu starten.");
        long befehleVorher = SchreibBefehle;

        // 1. Ohne Sperre planen. Gibt es nichts zu tun, bleibt es dabei (kein Schreiben, kein Neuladen bei Kollegen).
        var (plan, zahlen) = AbgleichPlanen(LeseZeilen, abteilungId, quelle, tage, eintraege, bereitschaft, quelleFuehrend);
        if (plan.Count == 0)
            return new UebernahmeAbgleichErgebnis(0, 0, 0, zahlen.Unveraendert, zahlen.Konflikte, 0, 0, 0);

        // 2. Unter Sperre neu planen (ein Kollege kann inzwischen geändert haben) und ausführen
        MitDeadlockWiederholung(() => Schreiben(s =>
        {
            long stand = s.Stand;
            (plan, zahlen) = AbgleichPlanen((sql, p) => s.Zeilen(sql, p), abteilungId, quelle, tage, eintraege, bereitschaft, quelleFuehrend);
            AbgleichAusfuehren(s, plan, abteilungId, quelle, stand, benutzerId);
            return 0;
        }, abteilungId: abteilungId));
        return new UebernahmeAbgleichErgebnis(zahlen.Neu, zahlen.Geaendert, zahlen.Geloescht, zahlen.Unveraendert, zahlen.Konflikte,
                                              zahlen.DienstNeu, zahlen.DienstWeg, (int)(SchreibBefehle - befehleVorher));
    }

    /// <summary>Lesen ohne Transaktion (für die Planung ohne Sperre).</summary>
    private List<Dictionary<string, object?>> LeseZeilen(string sql, (string, object?)[] parameter)
    {
        var liste = new List<Dictionary<string, object?>>();
        Abfrage(sql, r =>
        {
            var zeile = new Dictionary<string, object?>();
            for (int i = 0; i < r.FieldCount; i++) zeile[r.GetName(i)] = r.IsDBNull(i) ? null : r.GetValue(i);
            liste.Add(zeile);
        }, parameter);
        return liste;
    }

    private sealed class AbgleichZahlen
    {
        public int Neu, Geaendert, Geloescht, Unveraendert, Konflikte, DienstNeu, DienstWeg;
    }

    private (List<AbgleichSchritt>, AbgleichZahlen) AbgleichPlanen(
        Func<string, (string, object?)[], List<Dictionary<string, object?>>> lesen, int abteilungId, string quelle,
        IReadOnlyCollection<DateOnly> tage, IReadOnlyList<UebernahmeEintrag> eintraege,
        IReadOnlyCollection<(DateOnly Tag, int MitarbeiterId)> bereitschaft, bool quelleFuehrend)
    {
        var plan = new List<AbgleichSchritt>();
        var n = new AbgleichZahlen();

        // Gedächtnis dieser Tage
        var gedaechtnis = new List<Dictionary<string, object?>>();
        foreach (var teil in tage.Distinct().Chunk(Stueck))
        {
            var p = new List<(string, object?)> { ("@a", abteilungId), ("@q", quelle) };
            string liste = string.Join(", ", teil.Select((t, i) => { p.Add(($"@d{i}", Datumshilfe.FuerDatenbank(t))); return $"@d{i}"; }));
            gedaechtnis.AddRange(lesen($"SELECT * FROM uebernahme_zuordnung WHERE abteilung_id = @a AND quelle = @q AND datum IN ({liste}) ORDER BY id",
                                       p.ToArray()));
        }
        // Die zugeordneten Einträge, wie sie jetzt im Planer stehen
        var jetzt = new Dictionary<int, Dictionary<string, object?>>();
        var einsatzIds = gedaechtnis.Select(z => NullInt(z["einsatz_id"])).OfType<int>().Distinct().ToList();
        foreach (var teil in einsatzIds.Chunk(Stueck))
            foreach (var z in lesen($"SELECT id, {string.Join(", ", AbgleichSpalten.Select(x => x.Spalte))} FROM einsatz WHERE id IN ({IdListe(teil)})",
                                    Array.Empty<(string, object?)>()))
                jetzt[Convert.ToInt32(z["id"])] = z;

        // ---- Einträge, je Tag und Person bzw. Standort ----------------
        string Gruppe(DateOnly d, int? m, int? s) => $"{Datumshilfe.FuerDatenbank(d)}|{m}|{s}";
        var altJeGruppe = gedaechtnis.Where(z => (string?)z["art"] == "eintrag")
                                     .GroupBy(z => Gruppe(Datumshilfe.AusDatenbank(z["datum"]!), NullInt(z["mitarbeiter_id"]), NullInt(z["standort_id"])))
                                     .ToDictionary(g => g.Key, g => g.ToList());
        var neuJeGruppe = eintraege.GroupBy(e => Gruppe(e.Datum, e.MitarbeiterId, e.StandortId)).ToDictionary(g => g.Key, g => g.ToList());

        foreach (var gruppe in altJeGruppe.Keys.Union(neuJeGruppe.Keys).ToList())
        {
            var alt = altJeGruppe.GetValueOrDefault(gruppe) ?? new();
            var neu = (neuJeGruppe.GetValueOrDefault(gruppe) ?? new()).Select(e => (Eintrag: e, Werte: AbgleichWerte(e))).ToList();
            var paare = new List<(Dictionary<string, object?> Alt, UebernahmeEintrag Neu, Dictionary<string, string?> Werte)>();
            var altFrei = alt.ToList();

            // 1. gleicher Inhalt  2. gleiche Tätigkeit  3. der Reihe nach
            foreach (var stufe in new[] { 1, 2, 3 })
                foreach (var x in neu.ToList())
                {
                    var treffer = altFrei.FirstOrDefault(a =>
                    {
                        var vorher = InhaltLesen(a["inhalt"]);
                        return stufe switch
                        {
                            1 => InhaltText(vorher) == InhaltText(x.Werte),
                            2 => x.Werte["taetigkeit"] != null && vorher.GetValueOrDefault("taetigkeit") == x.Werte["taetigkeit"],
                            _ => true
                        };
                    });
                    if (treffer == null) continue;
                    paare.Add((treffer, x.Eintrag, x.Werte));
                    altFrei.Remove(treffer);
                    neu.Remove(x);
                }

            foreach (var (a, e, werte) in paare)
            {
                var vorher = InhaltLesen(a["inhalt"]);
                if (InhaltText(vorher) == InhaltText(werte)) { n.Unveraendert++; continue; }
                int? id = NullInt(a["einsatz_id"]);
                if (id == null || !jetzt.TryGetValue(id.Value, out var zeile))
                {
                    // Im Planer gelöscht, in der Quelle geändert
                    if (quelleFuehrend) { plan.Add(new("neu", a, e, null, null)); n.Neu++; }
                    else { plan.Add(new("merken", a, e, null, null)); n.Konflikte++; }
                    continue;
                }
                var imPlaner = AbgleichWerte(zeile);
                var setzen = new Dictionary<string, object?>();
                foreach (var (spalte, _) in AbgleichSpalten)
                {
                    if (vorher.GetValueOrDefault(spalte) == werte[spalte]) continue;          // in der Quelle nicht geändert
                    if (imPlaner[spalte] == werte[spalte]) continue;                           // steht schon so da
                    if (imPlaner[spalte] != vorher.GetValueOrDefault(spalte) && !quelleFuehrend) { n.Konflikte++; continue; }
                    setzen[spalte] = AbgleichDbWert(spalte, werte[spalte]);
                }
                plan.Add(new(setzen.Count > 0 ? "aendern" : "merken", a, e, setzen, id));
                if (setzen.Count > 0) n.Geaendert++;
            }
            foreach (var x in neu) { plan.Add(new("neu", null, x.Eintrag, null, null)); n.Neu++; }
            foreach (var a in altFrei)
            {
                int? id = NullInt(a["einsatz_id"]);
                if (id != null && jetzt.TryGetValue(id.Value, out var zeile))
                {
                    bool imPlanerGeaendert = InhaltText(AbgleichWerte(zeile)) != InhaltText(InhaltLesen(a["inhalt"]));
                    if (imPlanerGeaendert && !quelleFuehrend) { plan.Add(new("vergessen", a, null, null, null)); n.Konflikte++; continue; }
                    plan.Add(new("loeschen", a, null, null, id)); n.Geloescht++;
                }
                else plan.Add(new("vergessen", a, null, null, null));
            }
        }

        // ---- Dienst (Tagesmarkierung) ---------------------------------
        var dienstAlt = gedaechtnis.Where(z => (string?)z["art"] == "dienst" && NullInt(z["mitarbeiter_id"]) != null)
                                   .GroupBy(z => (Datumshilfe.AusDatenbank(z["datum"]!), NullInt(z["mitarbeiter_id"])!.Value))
                                   .ToDictionary(g => g.Key, g => g.ToList());
        var dienstNeu = bereitschaft.Distinct().ToHashSet();
        foreach (var d in dienstNeu.Where(d => !dienstAlt.ContainsKey(d)))
        {
            plan.Add(new("dienst_neu", null, new UebernahmeEintrag(d.Tag, d.MitarbeiterId, null, 0), null, null));
            n.DienstNeu++;
        }
        foreach (var (d, zeilen) in dienstAlt)
        {
            if (dienstNeu.Contains(d)) { foreach (var z in zeilen.Skip(1)) plan.Add(new("vergessen", z, null, null, null)); continue; }
            plan.Add(new("dienst_weg", zeilen[0], new UebernahmeEintrag(d.Item1, d.Item2, null, 0), null, null));
            foreach (var z in zeilen.Skip(1)) plan.Add(new("vergessen", z, null, null, null));
            n.DienstWeg++;
        }
        // Nur "merken" ohne Änderung im Planer: Gedächtnis nachziehen ist auch Arbeit, sonst wäre der Konflikt beim
        // nächsten Mal wieder da. Unverändertes kommt gar nicht in den Plan.
        return (plan, n);
    }

    private void AbgleichAusfuehren(Schreiber s, List<AbgleichSchritt> plan, int abteilungId, string quelle, long stand, int? benutzerId)
    {
        string jetzt = Jetzt();
        var reihen = new Dictionary<string, int>();
        foreach (var schritt in plan)
        {
            var e = schritt.Eintrag;
            int? zuordnungId = schritt.Zuordnung == null ? null : Convert.ToInt32(schritt.Zuordnung["id"]);
            switch (schritt.Art)
            {
                case "neu":
                {
                    int id = AbgleichNeuerEintrag(s, e!, abteilungId, stand, jetzt, benutzerId, reihen);
                    string inhalt = InhaltText(AbgleichWerte(e!));
                    if (zuordnungId != null)
                        s.Ausfuehren("UPDATE uebernahme_zuordnung SET einsatz_id = @e, inhalt = @i WHERE id = @id", ("@e", id), ("@i", inhalt), ("@id", zuordnungId));
                    else
                        ZeilenEinfuegen(s, ZuordnungTabelle, new[] { ZuordnungZeile(abteilungId, quelle, e!.Datum, "eintrag", e.MitarbeiterId, e.StandortId, id, inhalt) });
                    break;
                }
                case "aendern":
                {
                    var p = schritt.Setzen!.Select((x, i) => ($"@w{i}", x.Value)).ToList();
                    p.AddRange(new (string, object?)[] { ("@id", schritt.EinsatzId), ("@jetzt", jetzt), ("@ich", benutzerId) });
                    string setzen = string.Join(", ", schritt.Setzen!.Keys.Select((k, i) => $"{k} = @w{i}"));
                    // Die neue Versionsnummer hängt der Schreiber bei "UPDATE einsatz SET" selbst an
                    s.Ausfuehren($"UPDATE einsatz SET {setzen}, geaendert_am = @jetzt, geaendert_von_id = @ich WHERE id = @id", p.ToArray());
                    s.Ausfuehren("UPDATE uebernahme_zuordnung SET inhalt = @i WHERE id = @id", ("@i", InhaltText(AbgleichWerte(e!))), ("@id", zuordnungId));
                    break;
                }
                case "merken":
                    s.Ausfuehren("UPDATE uebernahme_zuordnung SET inhalt = @i WHERE id = @id", ("@i", InhaltText(AbgleichWerte(e!))), ("@id", zuordnungId));
                    break;
                case "loeschen":
                    s.Ausfuehren("""
                        DELETE FROM einsatz_format WHERE einsatz_id = @id;
                        DELETE FROM einsatz_ausruestung WHERE einsatz_id = @id;
                        UPDATE einsatz SET vorgaenger_id = NULL WHERE vorgaenger_id = @id;
                        DELETE FROM einsatz WHERE id = @id;
                        """, ("@id", schritt.EinsatzId));
                    s.Ausfuehren("DELETE FROM uebernahme_zuordnung WHERE id = @id", ("@id", zuordnungId));
                    break;
                case "vergessen":
                    s.Ausfuehren("DELETE FROM uebernahme_zuordnung WHERE id = @id", ("@id", zuordnungId));
                    break;
                case "dienst_neu":
                    s.Ausfuehren("""
                        INSERT INTO bereitschaft (datum, mitarbeiter_id, automatisch, eingetragen_von_id, eingetragen_am)
                        SELECT @d, @m, 0, @ich, @jetzt WHERE NOT EXISTS (SELECT 1 FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m)
                        """, ("@d", Datumshilfe.FuerDatenbank(e!.Datum)), ("@m", e.MitarbeiterId), ("@ich", benutzerId), ("@jetzt", jetzt));
                    ZeilenEinfuegen(s, ZuordnungTabelle, new[] { ZuordnungZeile(abteilungId, quelle, e.Datum, "dienst", e.MitarbeiterId, null, null, null) });
                    break;
                case "dienst_weg":
                    s.Ausfuehren("DELETE FROM bereitschaft WHERE datum = @d AND mitarbeiter_id = @m",
                                 ("@d", Datumshilfe.FuerDatenbank(e!.Datum)), ("@m", e.MitarbeiterId));
                    s.Ausfuehren("DELETE FROM uebernahme_zuordnung WHERE id = @id", ("@id", zuordnungId));
                    break;
            }
        }
    }

    /// <summary>Einen Eintrag aus der Quelle anlegen, hinten an die Einträge der Person/des Standorts an dem Tag.</summary>
    private int AbgleichNeuerEintrag(Schreiber s, UebernahmeEintrag e, int abteilungId, long stand, string jetzt, int? benutzerId,
                                     Dictionary<string, int> reihen)
    {
        string d = Datumshilfe.FuerDatenbank(e.Datum);
        string schluessel = $"{d}|{e.MitarbeiterId}|{e.StandortId}";
        if (!reihen.TryGetValue(schluessel, out int reihe))
        {
            string wer = e.MitarbeiterId != null ? "mitarbeiter_id = @m" : "mitarbeiter_id IS NULL AND standort_id = @s";
            reihe = Convert.ToInt32(s.Wert($"SELECT COALESCE(MAX(reihenfolge), 0) FROM einsatz WHERE datum = @d AND {wer}",
                                           ("@d", d), ("@m", e.MitarbeiterId), ("@s", e.StandortId)) ?? 0);
        }
        reihen[schluessel] = ++reihe;
        var w = AbgleichWerte(e);
        var p = new List<(string, object?)>
        {
            ("@abt", abteilungId), ("@d", d), ("@m", e.MitarbeiterId), ("@s", e.StandortId), ("@r", reihe),
            ("@von", e.EingetragenVonId), ("@am", e.EingetragenAm?.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)),
            ("@jetzt", jetzt), ("@ich", benutzerId), ("@v", stand)
        };
        foreach (var (spalte, _) in AbgleichSpalten) p.Add(($"@{spalte}", AbgleichDbWert(spalte, w[spalte])));
        string spalten = string.Join(", ", AbgleichSpalten.Select(x => x.Spalte));
        string werte = string.Join(", ", AbgleichSpalten.Select(x => "@" + x.Spalte));
        string neueId = IstSqlite ? "SELECT last_insert_rowid();" : "SELECT CAST(SCOPE_IDENTITY() AS INT);";
        return Convert.ToInt32(s.Wert($"""
            INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, standort_id, reihenfolge, {spalten},
                                 eingetragen_von_id, eingetragen_am, erstellt_am, geaendert_am, geaendert_von_id, version)
            VALUES (@abt, @d, @m, @s, @r, {werte}, @von, @am, @jetzt, @jetzt, @ich, @v);
            {neueId}
            """, p.ToArray()));
    }
}
