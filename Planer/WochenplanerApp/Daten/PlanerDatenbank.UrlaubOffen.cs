// =====================================================================
//  PlanerDatenbank.UrlaubOffen.cs – offene Urlaubsanträge (1.499)
// =====================================================================
//  Wunsch Anwender 09.12.2026:
//  * Steuerer sollen am Knopf "Urlaub" sehen, dass neue Anträge warten
//    (Zahl der offenen Anträge, siehe OffeneUrlaubsantraege).
//  * Jeder sieht seine eigenen noch nicht entschiedenen Anträge und kann
//    sie ändern (andere Tage) oder zurückziehen, solange kein Steuerer
//    entschieden hat.
//  VBA-Vergleich: ein COUNTIF über die Antragsliste und ein "Zeile
//  ändern, wenn Status noch leer ist".
// =====================================================================

using Wochenplaner.Plan;

namespace Wochenplaner.Daten;

/// <summary>Ein offener Antrag in Kurzform (für die Liste "Deine offenen Anträge").</summary>
public record OffenerUrlaubsantrag(int Id, DateOnly Von, DateOnly Bis, int Tage, DateTime? BeantragtAm);

public partial class PlanerDatenbank
{
    /// <summary>
    /// Wie viele Anträge dieser Abteilung warten noch auf eine Entscheidung?
    /// Gezählt werden nur Anträge, die noch mindestens einen Tag haben.
    /// hoechstensAlt: 1.605 (zweite Tempo-Prüfung N3) – ein Ergebnis, das ein anderes Fenster vor
    /// höchstens so langer Zeit gezählt hat, gilt auch hier. Vorher zählte jedes Fenster jede Minute
    /// selbst. null = immer frisch zählen (das Ergebnis gilt dann auch für die anderen Fenster).
    /// VBA-Vergleich: eine öffentliche Variable im Modul mit Wert und Uhrzeit, die alle Formulare lesen.
    /// </summary>
    public int OffeneUrlaubsantraege(TimeSpan? hoechstensAlt = null)
    {
        if (!HatUrlaub) return 0;
        string schluessel = $"{DatenbankZiel}|{_einstellungen.AbteilungId}";
        if (hoechstensAlt is { } alt)
            lock (OffeneGemerkt)
                if (OffeneGemerkt.TryGetValue(schluessel, out var g) && DateTime.UtcNow - g.Um < alt) return g.Anzahl;
        int anzahl = 0;
        Abfrage("""
            SELECT COUNT(*) AS anzahl FROM urlaubsantrag a
            WHERE a.status = 'beantragt' AND a.abteilung_id = @abteilung
              AND EXISTS (SELECT 1 FROM einsatz e WHERE e.urlaubsantrag_id = a.id)
            """, r => anzahl = Zahl(r, "anzahl") ?? 0, ("@abteilung", _einstellungen.AbteilungId));
        lock (OffeneGemerkt) OffeneGemerkt[schluessel] = (DateTime.UtcNow, anzahl);
        return anzahl;
    }

    /// <summary>1.605: zuletzt gezählte offene Anträge je Datenbank und Abteilung (für alle Fenster).</summary>
    private static readonly Dictionary<string, (DateTime Um, int Anzahl)> OffeneGemerkt = new();

    /// <summary>Der früheste Tag eines offenen Antrags (zum Hinspringen im Abwesenheitsplaner). null = keiner.</summary>
    public DateOnly? ErsterOffenerUrlaubstag()
    {
        if (!HatUrlaub) return null;
        DateOnly? erster = null;
        Abfrage("""
            SELECT MIN(e.datum) AS tag FROM einsatz e
            JOIN urlaubsantrag a ON a.id = e.urlaubsantrag_id
            WHERE a.status = 'beantragt' AND a.abteilung_id = @abteilung
            """, r => { if (Text(r, "tag") != null) erster = Datum(r, "tag"); }, ("@abteilung", _einstellungen.AbteilungId));
        return erster;
    }

    /// <summary>Die eigenen Anträge, über die noch nicht entschieden ist (nach Datum).</summary>
    public List<OffenerUrlaubsantrag> MeineOffenenUrlaubsantraege(int mitarbeiterId)
    {
        var liste = new List<OffenerUrlaubsantrag>();
        if (!HatUrlaub) return liste;
        Abfrage("""
            SELECT a.id, MIN(e.datum) AS von, MAX(e.datum) AS bis, COUNT(e.id) AS tage, a.beantragt_am
            FROM urlaubsantrag a JOIN einsatz e ON e.urlaubsantrag_id = a.id
            WHERE a.mitarbeiter_id = @m AND a.status = 'beantragt'
            GROUP BY a.id, a.beantragt_am
            ORDER BY MIN(e.datum)
            """, r =>
            {
                DateTime? am = DateTime.TryParse(Text(r, "beantragt_am"), System.Globalization.CultureInfo.InvariantCulture,
                                                 System.Globalization.DateTimeStyles.None, out var p) ? p : null;
                liste.Add(new OffenerUrlaubsantrag(Zahl(r, "id")!.Value, Datum(r, "von"), Datum(r, "bis"),
                                                   Zahl(r, "tage") ?? 0, am));
            }, ("@m", mitarbeiterId));
        return liste;
    }

    /// <summary>
    /// Zurückziehen (vom Antragsteller): wie UrlaubsantragEntfernen, aber nur, solange der Antrag
    /// noch "beantragt" ist. Hat schon ein Steuerer entschieden: UrlaubSchonEntschiedenException.
    /// </summary>
    public UrlaubsantragSicherung UrlaubsantragZurueckziehen(int antragId)
    {
        return Schreiben(s =>
        {
            StatusNochBeantragt(s, antragId);
            var sicherung = AntragTageLoeschenIn(s, antragId);
            s.Ausfuehren("DELETE FROM urlaubsantrag WHERE id = @a", ("@a", antragId));
            return sicherung;
        });
    }

    /// <summary>
    /// Ändern (vom Antragsteller): Der Antrag behält seine Nummer, bekommt aber neue Tage.
    /// Alles in einer Transaktion: alte Tage weg, neue Tage rein. Geht nur, solange der Antrag
    /// noch "beantragt" ist. Ergebnis: Sicherung des alten Stands (für Strg + Z).
    /// VBA-Vergleich: die alten Zeilen löschen und die neuen einfügen, mit Application.Undo-Ersatz.
    /// </summary>
    public UrlaubsantragSicherung UrlaubsantragAendern(int antragId, int mitarbeiterId, int? plangruppeId,
                                                       IReadOnlyList<DateOnly> tage, int? benutzerId)
    {
        if (tage.Count == 0) throw new ArgumentException("Keine Tage ausgewählt.");
        int org = UrlaubOrgId() ?? throw new InvalidOperationException("Es gibt keine Org „Abwesend“ (org.ist_abwesend = 1).");
        var sortiert = tage.Distinct().OrderBy(t => t).ToList();
        // Tage, an denen die Person schon anders abwesend ist, nicht noch einmal (die eigenen Tage dieses Antrags zählen nicht)
        var schonDa = SchonAbwesend(mitarbeiterId, sortiert[0], sortiert[^1], ohneAntrag: antragId);
        sortiert = sortiert.Where(t => !schonDa.Contains(t)).ToList();
        if (sortiert.Count == 0) throw new InvalidOperationException("An diesen Tagen bist du schon abwesend eingetragen oder hast schon Urlaub beantragt.");
        var sperren = LadeUrlaubssperren(sortiert[0], sortiert[^1]);

        return Schreiben(s =>
        {
            foreach (var t in sortiert)
                if (sperren.Any(x => t >= x.Von && t <= x.Bis && x.GiltFuer(plangruppeId, mitarbeiterId)))
                    throw new InvalidOperationException($"Am {Datumshilfe.Anzeige(t)} ist Urlaubssperre.");
            StatusNochBeantragt(s, antragId);
            var alt = AntragTageLoeschenIn(s, antragId);
            s.Ausfuehren("UPDATE urlaubsantrag SET von = @von, bis = @bis WHERE id = @a",
                         ("@von", Datumshilfe.FuerDatenbank(sortiert[0])), ("@bis", Datumshilfe.FuerDatenbank(sortiert[^1])),
                         ("@a", antragId));
            UrlaubTageEinfuegenIn(s, antragId, mitarbeiterId, org, sortiert, benutzerId);
            return alt;
        });
    }

    /// <summary>Bricht die Transaktion ab, wenn der Antrag nicht mehr "beantragt" ist (oder fehlt).</summary>
    private static void StatusNochBeantragt(Schreiber s, int antragId)
    {
        var status = s.Wert("SELECT status FROM urlaubsantrag WHERE id = @a", ("@a", antragId)) as string;
        if (status != UrlaubBeantragt) throw new UrlaubSchonEntschiedenException();
    }
}
