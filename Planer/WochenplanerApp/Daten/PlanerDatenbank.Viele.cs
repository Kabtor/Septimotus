// =====================================================================
//  PlanerDatenbank.Viele.cs – viele Einträge auf einmal (Serien)
// =====================================================================
//  1.470 (Anwender 07.12.2026): Serien schickten je Tag eigene Befehle an
//  die Datenbank (prüfen, einfügen, Formatierung; beim Entfernen sichern +
//  vier Löschbefehle). Auf Azure kostet jeder Weg ~35 ms, eine werktägliche
//  Serie über ein Jahr also 10 s und mehr, und so lange warteten alle
//  Kollegen auf die Schreibsperre. Hier dieselbe Arbeit für bis zu 200
//  Einträge in EINEM Befehl.
//  VBA-Vergleich: statt For Each Zelle ... Range.Value = x einmal
//  Range("A1:A200").Value = Feld (ein Zugriff statt 200).
//
//  Ergebnis ist genau dasselbe wie vorher (Test SerienGebuendeltTests
//  vergleicht beide Wege). Gebuendelt = false schaltet für Tests auf den
//  alten Weg zurück.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>1.470: true = viele Einträge in einem Befehl; false = alter Weg (je Eintrag), nur für Vergleichstests.</summary>
    public static bool Gebuendelt = true;

    /// <summary>
    /// Einträge je Befehl. SQL Server erlaubt höchstens 2100 Parameter und 1000 Zeilen in einem VALUES,
    /// das bleibt mit 200 weit darunter.
    /// </summary>
    private const int Stueck = 200;

    /// <summary>Ids als Text "1,2,3" für IN (...). Nur ganze Zahlen, daher sicher ohne Parameter.</summary>
    private static string IdListe(IEnumerable<int> ids) =>
        string.Join(",", ids.Select(i => i.ToString(CultureInfo.InvariantCulture)));

    /// <summary>Wie SichernIn, für viele Einträge. Reihenfolge wie in ids; nicht (mehr) vorhandene fehlen.</summary>
    private static List<EinsatzSicherung> SichernViele(Schreiber s, IReadOnlyList<int> ids)
    {
        if (!Gebuendelt) return ids.Select(id => SichernIn(s, id)).OfType<EinsatzSicherung>().ToList();
        var ergebnis = new List<EinsatzSicherung>();
        foreach (var teil in ids.Chunk(Stueck))
        {
            string liste = IdListe(teil);
            var t = s.ZeilenMehrfach($"""
                SELECT * FROM einsatz WHERE id IN ({liste});
                SELECT * FROM einsatz_format WHERE einsatz_id IN ({liste});
                SELECT * FROM einsatz_ausruestung WHERE einsatz_id IN ({liste})
                """);
            var einsatz = t[0].ToDictionary(z => Convert.ToInt32(z["id"]));
            var formate = t[1].ToLookup(z => Convert.ToInt32(z["einsatz_id"]));
            var geraete = t[2].ToLookup(z => Convert.ToInt32(z["einsatz_id"]));
            foreach (int id in teil)
                if (einsatz.TryGetValue(id, out var e))
                    ergebnis.Add(new EinsatzSicherung(e, formate[id].ToList(), geraete[id].ToList()));
        }
        return ergebnis;
    }

    /// <summary>Wie LoeschenIn, für viele Einträge (je 200 ein Befehl mit allen vier Schritten).</summary>
    private static void LoeschenViele(Schreiber s, IReadOnlyList<int> ids)
    {
        if (!Gebuendelt) { foreach (int id in ids) LoeschenIn(s, id); return; }
        foreach (var teil in ids.Chunk(Stueck))
        {
            string liste = IdListe(teil);
            s.Ausfuehren($"""
                DELETE FROM einsatz_format WHERE einsatz_id IN ({liste});
                DELETE FROM einsatz_ausruestung WHERE einsatz_id IN ({liste});
                UPDATE einsatz SET vorgaenger_id = NULL WHERE vorgaenger_id IN ({liste});
                DELETE FROM einsatz WHERE id IN ({liste});
                """);
        }
    }

    /// <summary>Wie WiederherstellenIn, für viele gesicherte Einträge (gleiche IDs wie vorher).</summary>
    private void WiederherstellenViele(Schreiber s, IReadOnlyList<EinsatzSicherung> sicherungen)
    {
        if (!Gebuendelt) { foreach (var x in sicherungen) WiederherstellenIn(s, x); return; }
        if (sicherungen.Count == 0) return;
        long stand = s.Stand;
        var zeilen = sicherungen.Select(x => new Dictionary<string, object?>(x.Einsatz) { ["version"] = stand }).ToList();
        // SQL Server vergibt IDs selbst; mit IDENTITY_INSERT darf man die alten IDs wieder setzen
        if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT einsatz ON");
        ZeilenEinfuegen(s, "einsatz", zeilen);
        if (!IstSqlite) s.Ausfuehren("SET IDENTITY_INSERT einsatz OFF");
        ZeilenEinfuegen(s, "einsatz_format", sicherungen.SelectMany(x => x.Formate).ToList());
        ZeilenEinfuegen(s, "einsatz_ausruestung", sicherungen.SelectMany(x => x.Ausruestung).ToList());
    }

    /// <summary>
    /// Viele Zeilen in eine Tabelle, ein INSERT je Gruppe gleicher Spalten (höchstens 1800 Parameter je Befehl).
    /// Die Spaltennamen kommen aus der Datenbank selbst (SELECT *), nicht vom Benutzer.
    /// </summary>
    private static void ZeilenEinfuegen(Schreiber s, string tabelle, IReadOnlyList<Dictionary<string, object?>> zeilen)
    {
        foreach (var gruppe in zeilen.GroupBy(z => string.Join("|", z.Keys)))
        {
            var namen = gruppe.First().Keys.ToList();
            int jeBefehl = Math.Max(1, Math.Min(Stueck, 1800 / Math.Max(1, namen.Count)));
            foreach (var teil in gruppe.Chunk(jeBefehl))
            {
                var parameter = new List<(string, object?)>();
                var werte = teil.Select((z, r) =>
                {
                    var p = namen.Select((n, i) => { string name = $"@p{r}_{i}"; parameter.Add((name, z[n])); return name; });
                    return "(" + string.Join(", ", p) + ")";
                }).ToList();
                s.Ausfuehren($"INSERT INTO {tabelle} ({string.Join(", ", namen)}) VALUES {string.Join(", ", werte)}",
                             parameter.ToArray());
            }
        }
    }

    /// <summary>Einträge einer anderen Serie zuordnen (ein Befehl je 200).</summary>
    private static void UmhaengenViele(Schreiber s, IReadOnlyList<int> ids, int serienId)
    {
        if (!Gebuendelt)
        {
            foreach (int id in ids)
                s.Ausfuehren("UPDATE einsatz SET serientermin_id = @s WHERE id = @id", ("@s", serienId), ("@id", id));
            return;
        }
        foreach (var teil in ids.Chunk(Stueck))
            s.Ausfuehren($"UPDATE einsatz SET serientermin_id = @s WHERE id IN ({IdListe(teil)})", ("@s", serienId));
    }

    /// <summary>An welchen dieser Tage steht bei der Person/am Standort schon etwas? (ein Befehl je 200 Tage)</summary>
    private static HashSet<DateOnly> SchonBelegtViele(Schreiber s, IReadOnlyList<DateOnly> tage, int? mitarbeiterId, int? standortId)
    {
        var belegt = new HashSet<DateOnly>();
        foreach (var teil in tage.Distinct().Chunk(Stueck))
        {
            var parameter = new List<(string, object?)> { ("@ma", mitarbeiterId), ("@st", standortId) };
            parameter.AddRange(teil.Select((t, i) => ($"@d{i}", (object?)Datumshilfe.FuerDatenbank(t))));
            foreach (var z in s.Zeilen($"""
                SELECT DISTINCT datum FROM einsatz
                WHERE datum IN ({string.Join(", ", teil.Select((_, i) => $"@d{i}"))})
                  AND ((@ma IS NOT NULL AND mitarbeiter_id = @ma) OR (@st IS NOT NULL AND standort_id = @st))
                """, parameter.ToArray()))
                belegt.Add(Datumshilfe.AusDatenbank(z["datum"]!));
        }
        return belegt;
    }

    /// <summary>
    /// Die Einträge einer NEUEN Serie anlegen: ein INSERT für bis zu 200 Tage, danach die IDs in einem Befehl
    /// (alle Einträge mit dieser Serien-Nummer sind gerade eben hier entstanden). Ergebnis: IDs in der Reihenfolge
    /// von tage. Jeder Tag darf nur einmal vorkommen (sonst macht der Aufrufer es einzeln).
    /// </summary>
    private List<int> SerienEintraegeEinfuegen(Schreiber s, IReadOnlyList<DateOnly> tage, int? mitarbeiterId, int? standortId,
                                               int? benutzerId, int serienId, (string Spalte, object? Wert)[] werte,
                                               List<(string Feld, string Html)> formate)
    {
        var spalten = werte.Select(w => PruefeSpalte(w.Spalte)).ToList();
        LaengenPruefen(werte);
        string zusatzSpalten = string.Concat(spalten.Select(x => ", " + x));
        string zusatzWerte = string.Concat(werte.Select((_, i) => $", @w{i}"));
        long stand = s.Stand;
        foreach (var teil in tage.Chunk(Stueck))
        {
            var parameter = werte.Select((w, i) => ($"@w{i}", Leer(w.Wert))).ToList();
            parameter.Add(("@abteilung", _einstellungen.AbteilungId));
            parameter.Add(("@mitarbeiter", mitarbeiterId));
            parameter.Add(("@standort", standortId));
            parameter.Add(("@jetzt", Jetzt()));
            parameter.Add(("@ich", benutzerId));
            parameter.Add(("@serie", serienId));
            parameter.Add(("@neueversion_i", stand));
            // Reihenfolge wie bei EinsatzEinfuegen: hinter alles, was an dem Tag schon bei der Person steht.
            // Die Tage als kleine Tabelle (UNION ALL), damit die Datenbank den Befehl nur einmal planen muss.
            string tageTabelle = string.Join("\n UNION ALL ", teil.Select((t, i) =>
            {
                parameter.Add(($"@d{i}", Datumshilfe.FuerDatenbank(t)));
                return $"SELECT @d{i} AS d";
            }));
            s.Ausfuehren($"""
                INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, standort_id, reihenfolge,
                                     erstellt_am, geaendert_am, geaendert_von_id, serientermin_id, version{zusatzSpalten})
                SELECT @abteilung, v.d, @mitarbeiter, @standort,
                       (SELECT COALESCE(MAX(e.reihenfolge), 0) + 1 FROM einsatz e
                        WHERE e.datum = v.d
                          AND ((@mitarbeiter IS NOT NULL AND e.mitarbeiter_id = @mitarbeiter)
                            OR (@standort IS NOT NULL AND e.standort_id = @standort))),
                       @jetzt, @jetzt, @ich, @serie, @neueversion_i{zusatzWerte}
                FROM ({tageTabelle}) AS v
                """, parameter.ToArray());
        }
        var idJeTag = s.Zeilen("SELECT id, datum FROM einsatz WHERE serientermin_id = @s", ("@s", serienId))
                       .ToDictionary(z => Datumshilfe.AusDatenbank(z["datum"]!), z => Convert.ToInt32(z["id"]));
        var ids = tage.Select(t => idJeTag[t]).ToList();

        // Formatierung (fett, Farbe ...) wie bei einer Zelle im Planer, für alle neuen Einträge in einem Befehl
        if (formate.Count > 0)
            ZeilenEinfuegen(s, "einsatz_format", ids.SelectMany(id => formate.Select(f => new Dictionary<string, object?>
            {
                ["einsatz_id"] = id, ["feld"] = f.Feld, ["text_html"] = f.Html
            })).ToList());
        return ids;
    }
}
