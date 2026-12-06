// =====================================================================
//  PlanerDatenbank.Geraetekalender.cs – Termine aus dem Outlook-Kalender
//  eines Geräts (z. B. Hebebühne) in die Infozeile übernehmen (1.165)
// =====================================================================
//  Wunsch 30.11.2026: "Termine der Hebebühne abrufen. Ist sie an diesem
//  Tag bei noch keinem Mitarbeiter eingeplant, dann in die Infozeile bei SÜD
//  der Outlook-Eintrag für alle sichtbar. Ist schon ein Eintrag drin, eine
//  neue Zeile. Auch als Fahrzeug soll die Hebebühne eingetragen werden."
//
//  Regeln:
//  * Einstellung "geraetekalender": Kalender=Fahrzeug, mehrere mit ;
//    z. B. "hebebuehne@example.org=Süd | Hebebühne".
//    Die Infozeile ist die des Standorts dieses Fahrzeugs.
//  * Jeder übernommene Termin bekommt in einsatz.outlook_id einen Schlüssel
//    (Kalender + Outlook-Termin + Tag). Daran erkennt der Abgleich ihn wieder:
//      - Termin geändert (Zeit, Betreff, Ort)  -> Infozeile wird angepasst
//      - Termin gelöscht oder auf anderen Tag  -> Infozeile an dem Tag fällt weg
//        (am neuen Tag kommt eine neue)
//      - Gerät am Tag bei einer Person eingeplant -> Infozeile fällt weg
//  * Nur ab heute minus "geraetekalender_tage_zurueck" (Wunsch 30.11.2026: 14 Tage, zum Testen);
//    ältere Tage bleiben, wie sie sind.
//  * Einträge, die schon bei einer Person stehen (z. B. von der Infozeile zu
//    jemandem gezogen), fasst der Abgleich nie an.
//  VBA-Vergleich: wie ein Makro, das beim Öffnen der Woche einen Kalender
//  durchgeht und die passenden Zeilen im Blatt ergänzt oder löscht.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Ein Termin aus einem Gerätekalender an einem Tag.</summary>
public sealed record GeraeteTermin(string Schluessel, DateOnly Tag, string Betreff, string Zeit, string? Ort);

/// <summary>Was der Abgleich getan hat.</summary>
public sealed record GeraeteAbgleich(int Neu, int Geaendert, int Entfernt, int Belegt = 0);

public partial class PlanerDatenbank
{
    /// <summary>Gibt es einsatz.outlook_id? (ältere Datenbank nur lesen: nein)</summary>
    public bool HatOutlookId
    {
        get
        {
            try { return SpaltenVon("einsatz").Contains("outlook_id"); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
        }
    }

    /// <summary>Einstellung "geraetekalender" zerlegen: (Kalenderadresse, Fahrzeugname).</summary>
    public static List<(string Kalender, string Fahrzeug)> GeraeteKalenderAus(string? wert)
    {
        var liste = new List<(string, string)>();
        foreach (var teil in (wert ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            int gleich = teil.IndexOf('=');
            if (gleich <= 0 || gleich == teil.Length - 1) continue;
            liste.Add((teil[..gleich].Trim(), teil[(gleich + 1)..].Trim()));
        }
        return liste;
    }

    /// <summary>Aktives Fahrzeug mit genau dieser Bezeichnung (z. B. "SÜD | Hebebühne"), sonst null.</summary>
    public int? AktivesFahrzeug(string bezeichnung)
    {
        int? id = null;
        Abfrage("SELECT id FROM fahrzeug WHERE bezeichnung = @b AND aktiv = 1",
                r => id = Convert.ToInt32(r.GetValue(0)), ("@b", bezeichnung));
        return id;
    }

    /// <summary>Anfang des Schlüssels in einsatz.outlook_id für einen Kalender.</summary>
    public static string GeraeteSchluesselAnfang(string kalender) => "kal:" + kalender.Trim().ToLowerInvariant() + ":";

    /// <summary>
    /// Gleicht die Infozeilen der Tage von..bis (bis ausschließlich, frühestens heute)
    /// mit den Terminen des Gerätekalenders ab. Alles in einer Transaktion.
    /// </summary>
    public GeraeteAbgleich GeraeteKalenderAbgleichen(string kalender, int fahrzeugId, DateOnly von, DateOnly bis,
                                                    IReadOnlyList<GeraeteTermin> termine, int? benutzerId)
    {
        var ab = GeraeteAbTag();
        if (von < ab) von = ab;
        if (von >= bis) return new GeraeteAbgleich(0, 0, 0);
        string anfang = GeraeteSchluesselAnfang(kalender);

        return Schreiben(s =>
        {
            int neu = 0, geaendert = 0, entfernt = 0, belegt = 0;
            var fz = s.Zeilen("SELECT standort_id, bezeichnung FROM fahrzeug WHERE id = @f", ("@f", fahrzeugId));
            if (fz.Count == 0 || fz[0]["standort_id"] == null) return new GeraeteAbgleich(0, 0, 0);
            int standort = Convert.ToInt32(fz[0]["standort_id"]);
            // Gleichnamiger Anhänger/Gerät zählt auch als "eingeplant" ("SÜD | Hebebühne" -> "Hebebühne")
            string bez = Convert.ToString(fz[0]["bezeichnung"]) ?? "";
            string geraet = bez.Contains('|') ? bez[(bez.IndexOf('|') + 1)..].Trim() : bez.Trim();

            // Schon übernommene Termine dieses Kalenders in dem Zeitraum
            var vorhanden = s.Zeilen("""
                SELECT id, datum, mitarbeiter_id, outlook_id, taetigkeit, zeit, ort
                FROM einsatz
                WHERE outlook_id LIKE @anfang AND datum >= @von AND datum < @bis
                """, ("@anfang", anfang + "%"), ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));

            for (var tag = von; tag < bis; tag = tag.AddDays(1))
            {
                string datum = Datumshilfe.FuerDatenbank(tag);
                var amTag = vorhanden.Where(v => AlsDatum(v["datum"]) == tag).ToList();
                var info = amTag.Where(v => v["mitarbeiter_id"] == null).ToList();
                var beiPerson = amTag.Where(v => v["mitarbeiter_id"] != null)
                                     .Select(v => Convert.ToString(v["outlook_id"])).ToHashSet();
                var heutige = termine.Where(t => t.Tag == tag).ToList();

                // Ist das Gerät an dem Tag schon bei einer Person eingeplant?
                bool eingeplant = Convert.ToInt32(s.Wert("""
                    SELECT COUNT(*) FROM einsatz e
                    WHERE e.datum = @d AND e.mitarbeiter_id IS NOT NULL
                      AND (e.fahrzeug_id = @f
                           OR EXISTS (SELECT 1 FROM einsatz_ausruestung ea
                                      JOIN ausruestung a ON a.id = ea.ausruestung_id
                                      WHERE ea.einsatz_id = e.id AND a.bezeichnung = @g))
                    """, ("@d", datum), ("@f", fahrzeugId), ("@g", geraet)) ?? 0) > 0;

                var gesehen = new HashSet<string>();
                foreach (var v in info)
                {
                    string schluessel = Convert.ToString(v["outlook_id"]) ?? "";
                    var termin = heutige.FirstOrDefault(t => t.Schluessel == schluessel);
                    int id = Convert.ToInt32(v["id"]);
                    // doppelt (zwei Rechner haben gleichzeitig abgeglichen): zweiten weg
                    if (eingeplant || termin == null || !gesehen.Add(schluessel))
                    {
                        // gelöscht, verschoben oder jetzt bei jemandem eingeplant: Infozeile weg
                        LoeschenIn(s, id);
                        entfernt++;
                        continue;
                    }
                    if (Convert.ToString(v["taetigkeit"]) != termin.Betreff || Convert.ToString(v["zeit"]) != termin.Zeit
                        || (Convert.ToString(v["ort"]) ?? "") != (termin.Ort ?? ""))
                    {
                        s.Ausfuehren("""
                            UPDATE einsatz SET taetigkeit = @t, zeit = @z, ort = @o, geaendert_am = @jetzt, geaendert_von_id = @ich
                            WHERE id = @id
                            """, ("@t", Leer(termin.Betreff)), ("@z", Leer(termin.Zeit)), ("@o", Leer(termin.Ort)),
                                 ("@jetzt", Jetzt()), ("@ich", benutzerId), ("@id", id));
                        geaendert++;
                    }
                }
                if (eingeplant) { belegt += heutige.Count(t => !beiPerson.Contains(t.Schluessel)); continue; }

                // Neue Termine: eigene Infozeile (steht schon etwas in der Infozeile, kommt eine neue Zeile dazu)
                var schonDa = info.Select(v => Convert.ToString(v["outlook_id"])).ToHashSet();
                foreach (var t in heutige)
                {
                    if (schonDa.Contains(t.Schluessel) || beiPerson.Contains(t.Schluessel)) continue;
                    EinsatzEinfuegen(s, tag, null, standort, benutzerId, null, new (string, object?)[]
                    {
                        ("fahrzeug_id", fahrzeugId), ("taetigkeit", t.Betreff), ("zeit", t.Zeit), ("ort", t.Ort),
                        ("outlook_id", t.Schluessel),
                        ("eingetragen_von_id", benutzerId), ("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
                    });
                    neu++;
                }
            }
            return new GeraeteAbgleich(neu, geaendert, entfernt, belegt);
        });
    }

    /// <summary>
    /// 1.171 (Wunsch): Gerät einer Person zugewiesen -> die Outlook-Infozeile für dieses
    /// Fahrzeug an dem Tag sofort entfernen (nicht erst beim nächsten Abgleich), sonst wird
    /// das Fahrzeug als doppelt belegt rot. Ergebnis: wie viele entfernt wurden.
    /// </summary>
    public int GeraeteInfozeilenAufraeumen(DateOnly von, DateOnly bis)
    {
        if (_einstellungen.NurLesen) return 0;   // 1.427: beim Schreiben gibt es outlook_id immer (Schema-Prüfung)
        var ab = GeraeteAbTag();
        if (von < ab) von = ab;
        if (von >= bis) return 0;
        const string sql = """
                SELECT i.id FROM einsatz i
                WHERE i.outlook_id IS NOT NULL AND i.mitarbeiter_id IS NULL
                  AND i.datum >= @von AND i.datum < @bis AND i.fahrzeug_id IS NOT NULL
                  AND EXISTS (SELECT 1 FROM einsatz p
                              WHERE p.datum = i.datum AND p.mitarbeiter_id IS NOT NULL
                                AND p.fahrzeug_id = i.fahrzeug_id)
                """;
        // 1.250: erst nur nachsehen (lesen ist billig). Meist gibt es nichts aufzuräumen, dann gar
        // nicht schreiben: Schreiben sperrt auf dem Netzlaufwerk die Datei für alle.
        bool gibtEtwas = false;
        Abfrage(sql, _ => gibtEtwas = true, ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        if (!gibtEtwas) return 0;
        return Schreiben(s =>
        {
            var ids = s.Zeilen(sql, ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
            foreach (var z in ids) LoeschenIn(s, Convert.ToInt32(z["id"]));
            return ids.Count;
        });
    }

    /// <summary>Erster Tag, der abgeglichen wird: heute minus Einstellung "geraetekalender_tage_zurueck" (Standard 14).</summary>
    public DateOnly GeraeteAbTag()
    {
        int tage = 14;
        try
        {
            if (LadeEinstellungswerte().TryGetValue("geraetekalender_tage_zurueck", out var w) && int.TryParse(w, out var t) && t >= 0) tage = t;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return DateOnly.FromDateTime(DateTime.Today).AddDays(-tage);
    }

    /// <summary>Datum aus der Datenbank (SQLite: Text 'JJJJ-MM-TT', SQL Server: DATE).</summary>
    private static DateOnly AlsDatum(object? wert) => Datumshilfe.AusDatenbank(wert ?? "");   // 1.186 (N6): eine Stelle für alle
}
