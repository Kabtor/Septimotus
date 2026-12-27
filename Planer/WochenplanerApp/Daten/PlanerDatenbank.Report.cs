// =====================================================================
//  PlanerDatenbank.Report.cs – Auswertungen für einen Zeitraum (1.128)
// =====================================================================
//  die Regeln (29.11.2026), seit 1.262 für jede Team-Org (Haken
//  "Team" bei der Org, z. B. Team):
//    * Gearbeiteter Tag = ein Tag, an dem mindestens ein Eintrag mit der
//      Team-Org steht, der wirklich gearbeitet wurde.
//    * Nicht gearbeitet (zählt nicht) ist ein Eintrag mit
//        - Erledigt "x",
//        - "neu planen", außer mit Grund "nicht fertig" (dann wurde ja gearbeitet);
//          also auch "neu planen" ohne Grund (alte Excel-Einträge),
//        - neuem Termin ("Termin✓"), immer.
//      (Wunsch 02.12.2026, 1.248; vorher zählten "neu planen" ohne Grund und
//      "Termin✓" ohne vorheriges "ausgefallen" noch als gearbeitet.)
//      Ein Tag fällt also nur weg, wenn ALLE seine Einträge so aussehen.
//    * Eintrag ohne Tätigkeit und ohne Hinweis = keine Arbeit (1.134).
//    * Tage ohne Arbeit: nur Montag bis Freitag, ohne Feiertage.
//    * Fahrzeuge: je Fahrzeug die Tage im Einsatz, gleiche Regeln.
//  Was genau gearbeitet wurde (z. B. Team-Arbeiten aus der Auftragsliste),
//  hängt ein Plugin an (Erweiterungen/ReportErweiterung.cs).
//
//  VBA-Vergleich: wie ZÄHLENWENNS über alle Wochenblätter, nur hier mit
//  einer Abfrage und einer Schleife statt vieler Formeln.
// =====================================================================

using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Daten;

/// <summary>Ergebnis des Reports für einen Zeitraum.</summary>
/// <summary>
/// 1.742 (Wunsch 27.12.2026): Varianten einer Team-Org (Kürzel + Ziffer, z. B. „Team2“, „Team3“) zählen zur Grund-Org „Team“,
/// wenn es die Grund-Org gibt. Gleiche Regel wie bei den Haken in „Anzeigen“.
/// VBA-Vergleich: Left(Kürzel, Len(Kürzel) - Anzahl Ziffern am Ende) nachschlagen.
/// </summary>
public static class TeamOrgGruppe
{
    public static string Grund(string kuerzel, IEnumerable<string> alle)
    {
        string ohne = kuerzel.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        if (ohne.Length == 0 || ohne.Length == kuerzel.Length) return kuerzel;
        return alle.FirstOrDefault(t => t.Equals(ohne, StringComparison.OrdinalIgnoreCase)) ?? kuerzel;
    }

    /// <summary>Nur die Grund-Orgs (ohne Varianten), Reihenfolge bleibt.</summary>
    public static List<string> NurGrund(IReadOnlyCollection<string> alle) =>
        alle.Where(o => Grund(o, alle).Equals(o, StringComparison.OrdinalIgnoreCase)).ToList();
}

public record ReportErgebnis(
    DateOnly Von, DateOnly Bis,
    int Werktage,                             // Mo–Fr ohne Feiertage im Zeitraum
    IReadOnlyList<TeamReport> Teams,          // je Team-Org (z. B. Team)
    IReadOnlyList<(string Fahrzeug, int Tage)> Fahrzeuge)
{
    /// <summary>1.134: je Fahrzeug die Tage mit Mitarbeiter und Text (Klick auf den Balken).</summary>
    public IReadOnlyDictionary<string, IReadOnlyList<ReportTreffer>> FahrzeugTreffer { get; init; } =
        new Dictionary<string, IReadOnlyList<ReportTreffer>>();
}

/// <summary>Report einer Team-Org (1.262, vorher fest Team).</summary>
/// <param name="Tage">Tage mit Arbeit</param>
/// <param name="TageOhne">Mo–Fr ohne Feiertage, an denen keine Arbeit war</param>
/// <param name="Eintraege">die gezählten Einträge (für die Abschnitte der Plugins)</param>
/// <param name="OhnePruefen">1.137: Prüfliste je Werktag ohne Arbeit (was stand drin, warum zählt es nicht)</param>
public record TeamReport(string Org, IReadOnlyList<DateOnly> Tage, IReadOnlyList<DateOnly> TageOhne,
                         IReadOnlyList<ReportEintrag> Eintraege, IReadOnlyList<ReportTreffer> OhnePruefen);

/// <summary>1.133: ein gefundener Tag (für die Liste beim Klick auf eine Zahl oder einen Balken).</summary>
public record ReportTreffer(DateOnly Datum, string Namen, string Text, string Grund = "");

public partial class PlanerDatenbank
{
    /// <summary>Zählt ein Eintrag als "gearbeitet"? (Regeln oben)</summary>
    public static bool ZaehltAlsGearbeitet(string? symbol, bool istNeuPlanen, string? grund)
    {
        string s = (symbol ?? "").Trim();
        if (s.Equals("x", StringComparison.OrdinalIgnoreCase)) return false;
        // 1.248: neuer Termin zählt nie (die Arbeit findet an einem anderen Tag statt)
        if (s.StartsWith("Termin", StringComparison.OrdinalIgnoreCase)) return false;
        // 1.248: "neu planen" zählt nur mit Grund "nicht fertig"; ohne Grund oder "ausgefallen" nicht
        if (istNeuPlanen && !string.Equals(grund, NeuPlanenNichtFertig, StringComparison.OrdinalIgnoreCase)) return false;
        return true;
    }

    /// <summary>Report für den Zeitraum: je Team-Org (teamOrgs, z. B. aus LadeTeamOrgs) und je Fahrzeug.</summary>
    public ReportErgebnis LadeReport(DateOnly von, DateOnly bis, IReadOnlyList<string> teamOrgs)
    {
        string grund = HatNeuPlanenGrund ? "e.neu_planen_grund" : "NULL";
        var orgs = teamOrgs.Select(o => o.Trim()).Where(o => o != "").Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        // Team-Orgs als Parameter (@o0, @o1 ...); keine: nur Fahrzeuge
        string inListe = orgs.Count == 0 ? "1 = 0" : "o.kuerzel IN (" + string.Join(", ", orgs.Select((_, i) => "@o" + i)) + ")";
        string sql = $"""
            SELECT e.datum,
                   CASE WHEN {inListe} THEN o.kuerzel ELSE NULL END AS team_org,
                   f.bezeichnung      AS fahrzeug,
                   s.symbol,
                   s.ist_neu_planen,
                   {grund}            AS grund,
                   e.taetigkeit, e.hinweis,
                   m.anzeigename AS mitarbeiter,
                   CASE WHEN e.abteilung_id = @abteilung OR f.standort_id IS NULL OR fs.abteilung_id = @abteilung
                        THEN 0 ELSE 1 END AS fremd
            FROM einsatz e
            LEFT JOIN mitarbeiter     m ON m.id = e.mitarbeiter_id
            LEFT JOIN org             o ON o.id = e.org_id
            LEFT JOIN fahrzeug        f ON f.id = e.fahrzeug_id
            LEFT JOIN standort       fs ON fs.id = f.standort_id
            LEFT JOIN erledigt_status s ON s.id = e.status_id
            WHERE (e.abteilung_id = @abteilung{EigeneLeuteWoanders()})
              AND e.datum BETWEEN @von AND @bis
              AND e.mitarbeiter_id IS NOT NULL
              AND ({inListe} OR e.fahrzeug_id IS NOT NULL)
            """;
        // 1.285 (Wunsch 04.12.2026): Einträge EIGENER Leute in einer anderen Abteilung zählen mit:
        // bei den Team-Orgs immer, bei den Fahrzeugtagen nur mit einem Fahrzeug dieser Abteilung
        // (Spalte "fremd" = Fahrzeug einer anderen Abteilung in einem Eintrag dort)
        string EigeneLeuteWoanders() => !MehrereAbteilungen ? "" : $"""

                   OR (EXISTS (SELECT 1 FROM mitarbeiter_standort ms JOIN standort st ON st.id = ms.standort_id
                                     WHERE ms.mitarbeiter_id = e.mitarbeiter_id AND st.abteilung_id = @abteilung
                                       AND (ms.gueltig_von IS NULL OR ms.gueltig_von <= e.datum)
                                       AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= e.datum)))
            """;

        // je Team-Org: Tage, Einträge, nicht gezählte Einträge je Tag (1.137, für die Prüfliste)
        var tage = orgs.ToDictionary(o => o, _ => new HashSet<DateOnly>(), StringComparer.OrdinalIgnoreCase);
        var eintraege = orgs.ToDictionary(o => o, _ => new List<ReportEintrag>(), StringComparer.OrdinalIgnoreCase);
        var nichtGezaehlt = orgs.ToDictionary(o => o, _ => new Dictionary<DateOnly, List<(string Name, string Text, string Warum)>>(),
                                              StringComparer.OrdinalIgnoreCase);
        var fahrzeugTage = new Dictionary<string, HashSet<DateOnly>>(StringComparer.OrdinalIgnoreCase);
        var fzTexte = new Dictionary<(string, DateOnly), (List<string> Namen, List<string> Texte)>();
        void NichtGezaehlt(string org, DateOnly tag, System.Data.Common.DbDataReader r, string warum)
        {
            if (!nichtGezaehlt[org].TryGetValue(tag, out var l)) nichtGezaehlt[org][tag] = l = new();
            string text = string.Join(" | ", new[] { Text(r, "taetigkeit"), Text(r, "hinweis") }.Where(x => !string.IsNullOrWhiteSpace(x)));
            l.Add((Text(r, "mitarbeiter") ?? "", text, warum));
        }
        var parameter = new List<(string, object?)>
        {
            ("@abteilung", _einstellungen.AbteilungId),
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)),
        };
        parameter.AddRange(orgs.Select((o, i) => ("@o" + i, (object?)o)));
        Abfrage(sql, r =>
            {
                var tag = Datum(r, "datum");
                string sym = (Text(r, "symbol") ?? "").Trim();
                string? org = Text(r, "team_org")?.Trim() is { } k ? orgs.FirstOrDefault(o => o.Equals(k, StringComparison.OrdinalIgnoreCase)) : null;
                if (org != null) org = TeamOrgGruppe.Grund(org, orgs);   // 1.742: „Team2“/„Team3“ zählen bei „Team“
                if (!ZaehltAlsGearbeitet(sym, JaNein(r, "ist_neu_planen"), Text(r, "grund")))
                {
                    if (org != null)
                        NichtGezaehlt(org, tag, r, sym.Equals("x", StringComparison.OrdinalIgnoreCase) ? "Erledigt „x“"
                                         : sym.StartsWith("Termin", StringComparison.OrdinalIgnoreCase) ? "neuer Termin"
                                         : Text(r, "grund") is { } g ? $"neu planen ({g})" : "neu planen");
                    return;
                }
                string text = (Text(r, "taetigkeit") ?? "") + (Text(r, "hinweis") ?? "");
                // 1.134: Eintrag ohne Tätigkeit und ohne Hinweis = keine Arbeit
                if (org != null && !string.IsNullOrWhiteSpace(text))
                {
                    tage[org].Add(tag);
                    eintraege[org].Add(new ReportEintrag(tag, Text(r, "mitarbeiter") ?? "",
                                                         (Text(r, "taetigkeit") ?? "") + "\n" + (Text(r, "hinweis") ?? "")));
                }
                else if (org != null) NichtGezaehlt(org, tag, r, org + " eingetragen, aber Tätigkeit und Hinweis leer");
                if (Text(r, "fahrzeug") is { } fz && Zahl(r, "fremd") != 1)
                {
                    if (!fahrzeugTage.TryGetValue(fz, out var ft0)) fahrzeugTage[fz] = ft0 = new HashSet<DateOnly>();
                    ft0.Add(tag);
                    if (!fzTexte.TryGetValue((fz, tag), out var ft)) fzTexte[(fz, tag)] = ft = (new List<string>(), new List<string>());
                    if (Text(r, "mitarbeiter") is { } mn && !ft.Namen.Contains(mn)) ft.Namen.Add(mn);
                    foreach (var z in ((Text(r, "taetigkeit") ?? "") + "\n" + (Text(r, "hinweis") ?? "")).Split('\n').Select(x => x.Trim()))
                        if (z != "" && !ft.Texte.Contains(z)) ft.Texte.Add(z);
                }
            }, parameter.ToArray());

        // Werktage: Montag bis Freitag, ohne freie Feiertage
        var feiertage = LadeFeiertage(von, bis);
        var werktageListe = new List<DateOnly>();
        for (var t = von; t <= bis; t = t.AddDays(1))
        {
            if (t.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday) continue;
            if (feiertage.TryGetValue(t, out var f) && f.IstFrei) continue;
            werktageListe.Add(t);
        }

        var teams = TeamOrgGruppe.NurGrund(orgs).Select(org =>
        {
            var ohne = werktageListe.Where(t => !tage[org].Contains(t)).ToList();
            var pruefen = ohne.Select(t =>
            {
                if (!nichtGezaehlt[org].TryGetValue(t, out var l)) return new ReportTreffer(t, "", "", $"kein {org}-Eintrag");
                return new ReportTreffer(t, string.Join(", ", l.Select(x => x.Name).Where(x => x != "").Distinct()),
                                         string.Join(" | ", l.Select(x => x.Text).Where(x => x != "").Distinct()),
                                         string.Join(", ", l.Select(x => x.Warum).Distinct()));
            }).ToList();
            return new TeamReport(org, tage[org].OrderBy(t => t).ToList(), ohne, eintraege[org], pruefen);
        }).ToList();

        return new ReportErgebnis(von, bis, werktageListe.Count, teams,
            fahrzeugTage.Select(x => (x.Key, x.Value.Count))
                        .OrderByDescending(x => x.Count).ThenBy(x => x.Key, StringComparer.CurrentCultureIgnoreCase)
                        .ToList())
        {
            FahrzeugTreffer = fahrzeugTage.ToDictionary(x => x.Key, x => (IReadOnlyList<ReportTreffer>)x.Value.OrderBy(t => t)
                .Select(t => fzTexte.TryGetValue((x.Key, t), out var ft)
                    ? new ReportTreffer(t, string.Join(", ", ft.Namen), string.Join(" | ", ft.Texte))
                    : new ReportTreffer(t, "", "")).ToList(), StringComparer.OrdinalIgnoreCase)
        };
    }
}
