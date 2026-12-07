// =====================================================================
//  PlanerDatenbank.Stresstest.cs – NUR ZUM TESTEN (1.464, Wunsch 06.12.2026):
//  Hilfen für den Stresstest "7 Steuerer, Woche in einem Jahr".
// =====================================================================
namespace Wochenplaner.Daten;

/// <summary>Ein Eintrag einer Woche, so knapp wie der Stresstest ihn braucht.</summary>
public record StresstestEintrag(int Id, DateOnly Datum, int? MitarbeiterId, int? SerienId, string? Taetigkeit);

public partial class PlanerDatenbank
{
    /// <summary>
    /// Alle Einträge eines Zeitraums (Personen UND Infozeilen), ohne Ausnahme.
    /// VBA-Vergleich: ein Recordset über alle Zeilen der Woche.
    /// </summary>
    public List<StresstestEintrag> StresstestEintraege(DateOnly von, DateOnly bis)
    {
        var liste = new List<StresstestEintrag>();
        Abfrage("""
                SELECT id, datum, mitarbeiter_id, serientermin_id, taetigkeit
                FROM einsatz WHERE datum >= @von AND datum <= @bis
                """,
                r => liste.Add(new StresstestEintrag(
                    Convert.ToInt32(r.GetValue(0)),
                    Datumshilfe.AusDatenbank(r.GetValue(1)),
                    r.IsDBNull(2) ? null : Convert.ToInt32(r.GetValue(2)),
                    r.IsDBNull(3) ? null : Convert.ToInt32(r.GetValue(3)),
                    r.IsDBNull(4) ? null : r.GetValue(4).ToString())),
                ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return liste;
    }

    /// <summary>
    /// Vorlage einer Serie löschen, aber nur, wenn kein Eintrag mehr dazu gehört.
    /// Ergebnis: true = gelöscht. (SerieEntfernen lässt die Vorlage absichtlich stehen.)
    /// </summary>
    public bool StresstestSerieLoeschen(int serienId) =>
        Schreiben(s => s.Ausfuehren("""
            DELETE FROM serientermin
            WHERE id = @s AND NOT EXISTS (SELECT 1 FROM einsatz WHERE serientermin_id = @s)
            """, ("@s", serienId))) > 0;

    // ---- 1.474 (Anwender 07.12.2026: Aufräumen dauerte sehr lange) ------------------------
    // Vorher je Eintrag eigene Befehle (bei 2.000 Einträgen und 35 ms je Befehl mehrere Minuten),
    // jetzt je 200 Einträge ein Befehl (PlanerDatenbank.Viele.cs).
    // VBA-Vergleich: statt Zeile für Zeile Delete in einer Schleife ein Range.Delete auf einmal.

    /// <summary>Stand vieler Einträge auf einmal lesen (für die Prüfung am Ende). Fehlende sind nicht in der Liste.</summary>
    public List<EinsatzSicherung> StresstestSichernViele(IReadOnlyList<int> ids) =>
        ids.Count == 0 ? new() : Schreiben(s => SichernViele(s, ids));

    /// <summary>Viele Einträge auf einmal löschen (samt Hervorhebungen und Geräten).</summary>
    public void StresstestLoeschenViele(IReadOnlyList<int> ids)
    {
        if (ids.Count > 0) Schreiben(s => { LoeschenViele(s, ids); return 0; });
    }

    /// <summary>Viele Serien-Vorlagen auf einmal löschen, nur die ohne Einträge. Ergebnis: wie viele.</summary>
    public int StresstestSerienLoeschen(IReadOnlyList<int> serienIds) =>
        serienIds.Count == 0 ? 0 : Schreiben(s => serienIds.Chunk(Stueck).Sum(teil => s.Ausfuehren($"""
            DELETE FROM serientermin
            WHERE id IN ({IdListe(teil)}) AND NOT EXISTS (SELECT 1 FROM einsatz e WHERE e.serientermin_id = serientermin.id)
            """)));
}
