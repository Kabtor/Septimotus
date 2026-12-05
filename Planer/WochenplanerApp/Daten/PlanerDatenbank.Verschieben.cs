// =====================================================================
//  PlanerDatenbank.Verschieben.cs – einen Eintrag mit der Maus verschieben
// =====================================================================
//  Packt man im Planer einen Eintrag am Namen und lässt ihn bei einer
//  anderen Person los (anderer Tag, auch im anderen Fenster), dann
//  bekommt derselbe Eintrag hier nur einen neuen Tag und eine neue
//  Person (oder einen Standort, wenn man ihn auf eine Infozeile zieht).
//  Alles andere (Tätigkeit, Fahrzeug, Anhänger, Hervorhebungen) bleibt.
//  VBA-Vergleich: Zeile ausschneiden und woanders einfügen.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Wo ein Eintrag stand (für Rückgängig).</summary>
public record EinsatzPlatz(DateOnly Datum, int? MitarbeiterId, int? StandortId, int Reihenfolge, int SerieGeaendert,
                           object? EingetragenVonId = null, object? EingetragenAm = null,
                           object? OrgId = null, object? AvMitarbeiterId = null);

public partial class PlanerDatenbank
{
    /// <summary>
    /// Verschiebt einen Eintrag zu einer Person (mitarbeiterId) ODER in die Infozeile eines Standorts.
    /// version = geaendert_am beim Laden (null = nicht prüfen). Ergebnis: alter Platz (für Rückgängig) oder null,
    /// wenn ihn inzwischen jemand anderes geändert oder gelöscht hat.
    /// </summary>
    public EinsatzPlatz? EinsatzVerschieben(int einsatzId, long? version, DateOnly datum, int? mitarbeiterId, int? standortId,
                                            int? benutzerId)
    {
        if ((mitarbeiterId == null) == (standortId == null))
            throw new ArgumentException("Ein Eintrag gehört entweder zu einer Person oder zu einem Standort.");
        return Schreiben(s => VerschiebenIn(s, einsatzId, version, datum, mitarbeiterId, standortId, benutzerId));
    }

    /// <summary>Wie EinsatzVerschieben, in einer schon laufenden Transaktion.</summary>
    private EinsatzPlatz? VerschiebenIn(Schreiber s, int einsatzId, long? version, DateOnly datum, int? mitarbeiterId, int? standortId,
                                        int? benutzerId)
    {
        if ((mitarbeiterId == null) == (standortId == null))
            throw new ArgumentException("Ein Eintrag gehört entweder zu einer Person oder zu einem Standort.");
        {
            var alt = s.Zeilen($"SELECT datum, mitarbeiter_id, standort_id, reihenfolge, serie_geaendert, {(HatVersion ? "version" : "0 AS version")}, eingetragen_von_id, eingetragen_am, org_id, av_mitarbeiter_id FROM einsatz WHERE id = @id",
                               ("@id", einsatzId));
            if (alt.Count == 0) return null;
            var a = alt[0];
            if (version != null && Convert.ToInt64(a["version"]) != version) return null;

            var platz = new EinsatzPlatz(
                Datumshilfe.AusDatenbank(a["datum"]!),   // 1.186 (N6): unabhängig von der Spracheinstellung
                a["mitarbeiter_id"] is { } m ? Convert.ToInt32(m) : null,
                a["standort_id"] is { } st ? Convert.ToInt32(st) : null,
                a["reihenfolge"] is { } r ? Convert.ToInt32(r) : 1,
                a["serie_geaendert"] is { } sg ? Convert.ToInt32(sg) : 0,
                a["eingetragen_von_id"], a["eingetragen_am"], a["org_id"], a["av_mitarbeiter_id"]);

            string tag = Datumshilfe.FuerDatenbank(datum);
            // Hinten anstellen: hinter die Einträge, die das Ziel an dem Tag schon hat.
            // Infozeile: keine Gruppe (AV-Zuteilung gilt nur für Personen) und keine Org
            // (Wunsch 28.11.2026: kein Abwesend, AV ... in der Infozeile).
            s.Ausfuehren("""
                UPDATE einsatz
                SET datum = @datum, mitarbeiter_id = @m, standort_id = @s,
                    reihenfolge = (SELECT COALESCE(MAX(reihenfolge), 0) + 1 FROM einsatz
                                   WHERE id <> @id AND datum = @datum
                                     AND ((@m IS NOT NULL AND mitarbeiter_id = @m) OR (@s IS NOT NULL AND standort_id = @s))),
                    -- 1.293: ein AV-Eintrag (AV = die Person selbst) bleibt AV-Eintrag der neuen Person.
                    -- Vorher zeigte er weiter auf die alte Person: neue Person "ohne AV", orange umrandet.
                    av_mitarbeiter_id = CASE WHEN @m IS NULL THEN NULL
                                             WHEN av_mitarbeiter_id = mitarbeiter_id THEN @m
                                             ELSE av_mitarbeiter_id END,
                    org_id = CASE WHEN @m IS NULL THEN NULL ELSE org_id END,
                    serie_geaendert = CASE WHEN serientermin_id IS NULL THEN 0 ELSE 1 END,
                    geaendert_am = @jetzt, geaendert_von_id = @ich,
                    -- "Eingetragen von": wer verschoben hat, mit Uhrzeit (Wunsch 28.11.2026)
                    eingetragen_von_id = COALESCE(@ich, eingetragen_von_id),
                    eingetragen_am = CASE WHEN @ich IS NULL THEN eingetragen_am ELSE @jetzt END
                WHERE id = @id
                """,
                ("@datum", tag), ("@m", mitarbeiterId), ("@s", standortId), ("@id", einsatzId),
                ("@jetzt", Jetzt()), ("@ich", benutzerId));
            return platz;
        }
    }

    /// <summary>
    /// Serie für mehrere Personen: die Einträge der "Geschwister"-Serien an einem Tag
    /// (z. B. alle Kollegen, die dieselbe Serie am 03.12. haben). Ergebnis: Eintrag-ID und Person.
    /// </summary>
    public List<(int EinsatzId, int? MitarbeiterId, int? StandortId)> SerienEintraegeAm(IEnumerable<int> serienIds, DateOnly datum)
    {
        var ids = serienIds.Distinct().ToList();
        var liste = new List<(int, int?, int?)>();
        if (ids.Count == 0) return liste;
        string namen = string.Join(", ", ids.Select((_, i) => "@s" + i));
        var parameter = ids.Select((id, i) => ("@s" + i, (object?)id)).Append(("@d", Datumshilfe.FuerDatenbank(datum))).ToArray();
        Abfrage($"SELECT id, mitarbeiter_id, standort_id FROM einsatz WHERE datum = @d AND serientermin_id IN ({namen})",
                r => liste.Add((Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_id"), Zahl(r, "standort_id"))), parameter);
        return liste;
    }

    /// <summary>Rückgängig: den Eintrag genau an seinen alten Platz zurücklegen.</summary>
    public void EinsatzZuruecklegen(int einsatzId, EinsatzPlatz platz, int? benutzerId) => Schreiben(s =>
        s.Ausfuehren("""
            UPDATE einsatz
            SET datum = @datum, mitarbeiter_id = @m, standort_id = @s, reihenfolge = @r, serie_geaendert = @sg,
                eingetragen_von_id = @ev, eingetragen_am = @ea, org_id = @org, av_mitarbeiter_id = @av,
                geaendert_am = @jetzt, geaendert_von_id = @ich
            WHERE id = @id
            """,
            ("@ev", platz.EingetragenVonId), ("@ea", platz.EingetragenAm),
            ("@org", platz.OrgId), ("@av", platz.AvMitarbeiterId),
            ("@datum", Datumshilfe.FuerDatenbank(platz.Datum)), ("@m", platz.MitarbeiterId), ("@s", platz.StandortId),
            ("@r", platz.Reihenfolge), ("@sg", platz.SerieGeaendert), ("@id", einsatzId),
            ("@jetzt", Jetzt()), ("@ich", benutzerId)));
}
