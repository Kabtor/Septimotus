// =====================================================================
//  Abwesenheit.cs – wer fehlt wann? (für "Urlaub" und den Abwesenheitsplaner)
// =====================================================================
//  Rechnet, ohne etwas anzuzeigen (darum testbar ohne Fenster):
//    * Für einen Zeitraum und eine Person: an jedem Tag, wie viele aus
//      ihrer Gruppe schon abwesend sind, und welche Farbstufe das ergibt.
//    * Für den Abwesenheitsplaner: alle Personen wie im Wochenplan und für
//      jeden Tag, ob sie abwesend sind (oder Urlaub beantragt haben).
//
//  Regeln (Wunsch, 25.11.2026):
//    * Basis ist die Plangruppe der Person: der Standort (NOR, SÜD, WES),
//      bei Steuerern die Steuerer (SB und Azubis ebenso ihre Gruppe).
//    * Gezählt wird jede Abwesenheit (Org mit ist_abwesend, krank und Urlaub
//      werden nicht unterschieden), auch beantragter Urlaub.
//    * Standort: bis 20 % grün, bis 30 % hellgrün, bis 45 % gelb,
//      bis 70 % orange, darüber dunkelrot (Grenzen in einstellung
//      'urlaub_stufen'). Bleiben weniger als 2 da ('urlaub_mindestens_da'),
//      wird der Tag auch dunkelrot.
//    * Steuerer: alle da = grün, einer fehlt = gelb, zwei oder mehr = orange,
//      bliebe keiner mehr da = dunkelrot.
//    * Urlaubssperre: hellrot (nur dafür, Wunsch 26.11.2026), an diesen
//      Tagen geht kein Antrag. Sperre = Tabelle urlaubssperre (für alle,
//      eine Plangruppe oder das Team) ODER das Wort "Urlaubssperre"
//      im Hinweis eines Eintrags an dem Tag (Infozeile: Standort,
//      Personenzeile: nur diese Person).
//    * Samstag, Sonntag und freie Feiertage zählen nicht.
//
//  VBA-Vergleich: wie ZÄHLENWENNS über das Wochenblatt, Tag für Tag.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Plan;

/// <summary>Farbstufe eines Tages (von gut bis schlecht).</summary>
public enum UrlaubStufe { Gruen, Hellgruen, Gelb, Orange, Dunkelrot, Hellrot, KeinArbeitstag }

/// <summary>Ein Tag im Urlaubsfenster.</summary>
/// <param name="Gesamt">so viele gehören an dem Tag zur Gruppe (mit der Person selbst)</param>
/// <param name="Abwesend">so viele andere sind schon abwesend</param>
/// <param name="SelbstAbwesend">die Person ist an dem Tag schon abwesend (wird nicht noch einmal beantragt)</param>
public record TagesLage(DateOnly Tag, bool Arbeitstag, string? Feiertag, string Gruppe, int Gesamt, int Abwesend,
                        bool SelbstAbwesend, Urlaubssperre? Sperre, UrlaubStufe Stufe)
{
    public int Prozent => Gesamt == 0 ? 0 : (int)Math.Round(100.0 * Abwesend / Gesamt);
    /// <summary>So viele wären noch da, wenn die Person auch fehlt.</summary>
    public int DanachDa => Gesamt - Abwesend - (SelbstAbwesend ? 0 : 1);
}

/// <summary>Einstellungen für die Farbstufen (aus der Tabelle einstellung).</summary>
public record UrlaubRegeln(int[] Grenzen, int MindestensDa)
{
    public static readonly UrlaubRegeln Standard = new(new[] { 20, 30, 45, 70 }, 2);

    public static UrlaubRegeln AusEinstellungen(Dictionary<string, string?> werte)
    {
        int[] grenzen = Standard.Grenzen;
        if (werte.TryGetValue("urlaub_stufen", out var text) && text != null)
        {
            var zahlen = text.Split(';', ',').Select(t => int.TryParse(t.Trim(), out int z) ? z : -1).ToArray();
            if (zahlen.Length == 4 && zahlen.All(z => z >= 0)) grenzen = zahlen;
        }
        int mindestens = werte.TryGetValue("urlaub_mindestens_da", out var m) && int.TryParse(m, out int mz) ? mz : Standard.MindestensDa;
        return new UrlaubRegeln(grenzen, mindestens);
    }
}

/// <summary>Was an einem Tag bei einer Person im Abwesenheitsplaner steht.</summary>
/// <param name="AntragId">gefüllt = beantragter Urlaub (noch nicht genehmigt)</param>
public record PlanerTag(bool Abwesend, int? AntragId);

/// <summary>Eine Zeile im Abwesenheitsplaner: Gruppe oder Person.</summary>
public record PlanerZeile(string Text, bool IstGruppe, int? MitarbeiterId, int PlangruppeId, string? Farbe,
                          Dictionary<DateOnly, PlanerTag> Tage);

public static class Abwesenheit
{
    /// <summary>Name der Plangruppe der Steuerer (dort gilt die Regel "mindestens einer da").</summary>
    public const string SteuererGruppe = "Steuerung";

    public static bool IstArbeitstag(DateOnly tag, Dictionary<DateOnly, Feiertag> feiertage) =>
        tag.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday)
        && !(feiertage.TryGetValue(tag, out var f) && f.IstFrei);

    /// <summary>Die Sperre an diesem Tag für diese Person (mitarbeiterId leer = Gruppenzeile), sonst null.</summary>
    public static Urlaubssperre? SperreAm(DateOnly tag, int? plangruppeId, int? mitarbeiterId, List<Urlaubssperre> sperren) =>
        sperren.FirstOrDefault(s => tag >= s.Von && tag <= s.Bis && s.GiltFuer(plangruppeId, mitarbeiterId));

    /// <summary>Farbstufe aus den Zahlen.</summary>
    public static UrlaubStufe Stufe(bool steuerer, int abwesend, int prozent, int danachDa, bool gesperrt, UrlaubRegeln regeln)
    {
        if (gesperrt) return UrlaubStufe.Hellrot;
        if (steuerer)
        {
            if (danachDa < 1) return UrlaubStufe.Dunkelrot;
            return abwesend switch { 0 => UrlaubStufe.Gruen, 1 => UrlaubStufe.Gelb, _ => UrlaubStufe.Orange };
        }
        if (danachDa < regeln.MindestensDa) return UrlaubStufe.Dunkelrot;
        var g = regeln.Grenzen;
        return prozent <= g[0] ? UrlaubStufe.Gruen
             : prozent <= g[1] ? UrlaubStufe.Hellgruen
             : prozent <= g[2] ? UrlaubStufe.Gelb
             : prozent <= g[3] ? UrlaubStufe.Orange
             : UrlaubStufe.Dunkelrot;
    }

    /// <summary>
    /// Für jeden Tag von "von" bis "bis": wie sieht es in der Gruppe der Person aus?
    /// Höchstens 366 Tage. ohneAntrag (1.499): die Tage dieses Antrags nicht mitzählen
    /// (beim Ändern des eigenen Antrags sind das ja die Tage, die neu gewählt werden).
    /// </summary>
    public static List<TagesLage> Berechnen(PlanerDatenbank db, int mitarbeiterId, DateOnly von, DateOnly bis, UrlaubRegeln regeln,
                                            int? ohneAntrag = null)
    {
        if (bis < von || bis.DayNumber - von.DayNumber > 366) return new();
        var feiertage = db.LadeFeiertage(von, bis);
        var sperren = db.LadeUrlaubssperren(von, bis);
        // ALLE Einträge (auch beantragter Urlaub zählt), ohne Rücksicht auf die Sicht
        var abwesend = db.LadeEinsaetze(von, bis).Where(e => e.IstAbwesend && e.MitarbeiterId != null
                                                             && (ohneAntrag == null || e.UrlaubsantragId != ohneAntrag))
                         .Select(e => (e.Datum, e.MitarbeiterId!.Value)).ToHashSet();

        var liste = new List<TagesLage>();
        PlanPerson? zuletzt = null;
        for (var tag = von; tag <= bis; tag = tag.AddDays(1))
        {
            bool arbeitstag = IstArbeitstag(tag, feiertage);
            string? feiertag = feiertage.TryGetValue(tag, out var f) ? f.Name : null;
            if (!arbeitstag)
            {
                liste.Add(new TagesLage(tag, false, feiertag, zuletzt?.Plangruppe ?? "", 0, 0, false, null, UrlaubStufe.KeinArbeitstag));
                continue;
            }
            var personen = db.LadePersonen(tag);
            var ich = personen.FirstOrDefault(p => p.MitarbeiterId == mitarbeiterId) ?? zuletzt;
            zuletzt = ich;
            if (ich == null)
            {
                var sp = SperreAm(tag, null, mitarbeiterId, sperren);
                liste.Add(new TagesLage(tag, true, feiertag, "", 0, 0, false, sp, sp != null ? UrlaubStufe.Hellrot : UrlaubStufe.KeinArbeitstag));
                continue;
            }
            var gruppe = personen.Where(p => p.PlangruppeId == ich.PlangruppeId).Select(p => p.MitarbeiterId).ToList();
            if (!gruppe.Contains(mitarbeiterId)) gruppe.Add(mitarbeiterId);
            int andere = gruppe.Count(id => id != mitarbeiterId && abwesend.Contains((tag, id)));
            bool selbst = abwesend.Contains((tag, mitarbeiterId));
            var sperre = SperreAm(tag, ich.PlangruppeId, mitarbeiterId, sperren);
            bool steuerer = ich.Plangruppe.Equals(SteuererGruppe, StringComparison.OrdinalIgnoreCase);
            int prozent = (int)Math.Round(100.0 * andere / gruppe.Count);
            int danachDa = gruppe.Count - andere - (selbst ? 0 : 1);
            liste.Add(new TagesLage(tag, true, feiertag, ich.Plangruppe, gruppe.Count, andere, selbst, sperre,
                                    Stufe(steuerer, andere, prozent, danachDa, sperre != null, regeln)));
        }
        return liste;
    }

    /// <summary>
    /// Alle Personen wie im Wochenplan (nach Plangruppe), mit ihren Abwesenheiten von "von" bis "bis".
    /// Beantragter Urlaub erscheint nur, wenn "sicht" ihn zeigen darf (wie im Wochenplan).
    /// </summary>
    public static List<PlanerZeile> PlanerLaden(PlanerDatenbank db, DateOnly von, DateOnly bis, UrlaubSicht sicht)
    {
        var plangruppen = db.LadePlangruppen();
        var einsaetze = Wochenplan.UrlaubAnpassen(db.LadeEinsaetze(von, bis), sicht)
                                  .Where(e => e.IstAbwesend && e.MitarbeiterId != null).ToList();

        // Wer gehört im Zeitraum dazu? Jeden Montag fragen (Ein- und Austritte, Wechsel der Gruppe)
        var personen = new Dictionary<int, PlanPerson>();
        var stichtage = new List<DateOnly>();
        for (var tag = von; tag <= bis; tag = tag.AddDays(7)) stichtage.Add(tag);
        stichtage.Add(bis);
        // 1.423: alle Stichtage in einer Abfrage (je höchstens 60, damit der Befehl nicht riesig wird)
        foreach (var teil in stichtage.Chunk(60))
            foreach (var liste in db.LadePersonenTage(teil))
                foreach (var p in liste)
                    personen.TryAdd(p.MitarbeiterId, p);

        var zeilen = new List<PlanerZeile>();
        foreach (var gruppe in plangruppen.OrderBy(g => g.Sortierung))
        {
            var leute = personen.Values.Where(p => p.PlangruppeId == gruppe.Id).ToList();
            if (leute.Count == 0) continue;
            zeilen.Add(new PlanerZeile(gruppe.Name, true, null, gruppe.Id, gruppe.Farbe, new()));
            // Reihenfolge wie LadePersonen (Sortierung, Name): Reihenfolge des ersten Auftretens beibehalten
            foreach (var p in leute)
            {
                var tage = new Dictionary<DateOnly, PlanerTag>();
                foreach (var e in einsaetze.Where(e => e.MitarbeiterId == p.MitarbeiterId))
                {
                    // Genehmigt/normal schlägt beantragt (falls beides an einem Tag steht)
                    var neu = new PlanerTag(true, e.UrlaubBeantragt ? e.UrlaubsantragId : null);
                    if (!tage.TryGetValue(e.Datum, out var alt) || alt.AntragId != null) tage[e.Datum] = neu;
                }
                zeilen.Add(new PlanerZeile(p.Name, false, p.MitarbeiterId, gruppe.Id, p.Farbe ?? gruppe.Farbe, tage));
            }
        }
        return zeilen;
    }
}
