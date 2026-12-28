// =====================================================================
//  Verteilung.cs – faire Verteilung (Team, Sonderdienst, Dienst): der Rechenkern
// =====================================================================
//  Regeln: Regeln/ROTATION_REGELN.md (Stand 14.12.2026). Bei uns heißt
//    Team         = Spezialteam (3 Leute pro Woche, "jeder mit jedem"),
//    Sonderdienst = eigene Org (je Region einer, ganze Woche),
//    Dienst       = Bereitschaft (Blöcke Fr–So, 2 Personen).
//  Der Kern bleibt neutral; die Namen kommen aus den Einstellungen.
//
//  Diese Datei rechnet nur, sie liest und schreibt keine Datenbank.
//  Die Daten holt PlanerDatenbank.Verteilung.cs, das Fenster zeigt sie.
//
//  Grundidee "Konto" (wie ein Stundenkonto, nur für Einsätze):
//    Soll  = jede Woche bekommt jeder, der dabei und da ist, seinen
//            Anteil an den Plätzen gutgeschrieben (nach Wunschfaktor).
//    Ist   = was er wirklich gemacht hat (aus dem Plan).
//    Rückstand = Soll − Ist. Wer am meisten "im Minus" ist, ist dran.
//  So ist auch jemand Neues mit Zähler 0 sofort fair eingereiht.
//
//  VBA-Vergleich: wie ein Modul mit reinen Rechen-Funktionen, das nur
//  mit Arrays arbeitet und nie auf ein Tabellenblatt zugreift.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Die drei Arten der Verteilung. Schlüssel in der Datenbank: team, sonderdienst, dienst.</summary>
public enum VerteilungsArt { Team, Sonderdienst, Dienst }

/// <summary>Einstellungen einer Art (aus der Tabelle einstellung, Schlüssel verteilung_…).</summary>
public sealed class VerteilungsEinstellung
{
    public VerteilungsArt Art { get; init; }
    public bool An { get; set; }
    /// <summary>Zählbeginn (Nullstart). null = noch nie eingeschaltet.</summary>
    public DateOnly? Start { get; set; }
    /// <summary>Kürzel der Org, die eingetragen wird (Team, Sonderdienst). Beim Dienst leer.</summary>
    public string Org { get; set; } = "";
    /// <summary>Fähigkeit, die man dafür braucht (Qualifikation).</summary>
    public string Faehigkeit { get; set; } = "";
    public int Teamgroesse { get; set; } = 3;
    public int Planungsfenster { get; set; } = 20;
    public int FesteWochen { get; set; } = 6;
    /// <summary>Regionen, z. B. "West=NOR; Ost=SÜD,HAF" (Kurznamen der Standorte).</summary>
    public string Regionen { get; set; } = "";
    /// <summary>Dienst: Tage eines Blocks (Mo = 1 … So = 7).</summary>
    public HashSet<int> Blocktage { get; set; } = new() { 5, 6, 7 };
    public bool MontagFeiertagDazu { get; set; } = true;
    public bool DonnerstagFeiertagDazu { get; set; } = true;
    public bool AndereFeiertageEigenerDienst { get; set; }
    public int PersonenJeBlock { get; set; } = 2;
    public bool RegionenBevorzugen { get; set; } = true;

    /// <summary>Regionen als Liste (Name, Kurznamen der Standorte).</summary>
    public List<(string Name, HashSet<string> Standorte)> RegionenListe()
    {
        var liste = new List<(string, HashSet<string>)>();
        foreach (var teil in (Regionen ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var p = teil.Split('=', 2, StringSplitOptions.TrimEntries);
            if (p.Length != 2 || p[0] == "") continue;
            liste.Add((p[0], new HashSet<string>(p[1].Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries),
                                                 StringComparer.OrdinalIgnoreCase)));
        }
        return liste;
    }
}

/// <summary>Eine Person in der Verteilung.</summary>
public sealed class VerteilungsMitglied
{
    public int Id { get; init; }
    public string Name { get; init; } = "";
    public string? Region { get; set; }
    public bool Springer { get; set; }
    /// <summary>Wunschfaktor in Prozent: 100 = normal, 80 = seltener, 110 = öfter.</summary>
    public int FaktorProzent { get; set; } = 100;
    /// <summary>Ab wann die Person dabei ist (Neue: der Tag, an dem der Planer sie zum ersten Mal sah).</summary>
    public DateOnly DabeiAb { get; set; }
    public DateOnly? GueltigBis { get; init; }
    public double Faktor => Math.Max(0.05, FaktorProzent / 100.0);

    /// <summary>
    /// Wunschfaktor als Text für den Skill Tree (Regeln 1.6): jeder sieht seinen eigenen Wunsch
    /// als Wort, nicht als Zahl. VBA-Vergleich: Select Case Faktor … Case Is < 0.8 …
    /// </summary>
    public static string WunschText(int faktorProzent) => faktorProzent switch
    {
        < 80 => "verringert – du wirst seltener eingeteilt",
        < 100 => "leicht verringert – du wirst etwas seltener eingeteilt",
        100 => "normal",
        <= 120 => "leicht erhöht – du wirst etwas öfter eingeteilt",
        _ => "erhöht – du wirst öfter eingeteilt",
    };

    public bool DabeiIn(DateOnly montag) => DabeiAb <= montag.AddDays(4) && (GueltigBis == null || GueltigBis >= montag);
}

/// <summary>Teamregel (nur Team): 2 oder 3 Personen, Typ verboten / bevorzugt / vermeiden.</summary>
public sealed record VerteilungsRegel(int Id, int A, int B, int? C, string Typ);

/// <summary>Nachjustieren: Pause von–bis, Korrektur ± Wochen (in Hundertstel) oder Konto auf 0 ab Datum.</summary>
public sealed record KontoEintrag(int Id, int MitarbeiterId, string Typ, DateOnly Von, DateOnly? Bis, int Hundertstel,
                                  string? Grund, string? VonWem, DateTime? Am);

/// <summary>Was an einem Tag bei einer Person schon im Plan steht.</summary>
public sealed class Tagstatus
{
    /// <summary>Abwesend (Urlaub, Krank, Abwesend, beantragter Urlaub).</summary>
    public bool Abwesend { get; set; }
    /// <summary>Hat an dem Tag die Org dieser Verteilung (z. B. Spezialteam).</summary>
    public bool HatOrg { get; set; }
    /// <summary>Hat an dem Tag eine andere Org, die selbst gezählt wird (z. B. Sonderdienst, wenn wir das Team planen).</summary>
    public bool AndereZaehlOrg { get; set; }
    /// <summary>Hat an dem Tag die Team-Org (für Sonderdienst: wer im Team ist, bekommt keinen Sonderdienst).</summary>
    public bool HatTeamOrg { get; set; }
    /// <summary>Hat an dem Tag einen Dienst (Bereitschaft).</summary>
    public bool HatDienst { get; set; }

    public bool Blockiert => Abwesend || AndereZaehlOrg;
}

/// <summary>Alles, was der Rechenkern für eine Art braucht.</summary>
public sealed class VerteilungsDaten
{
    public required VerteilungsEinstellung Einstellung { get; init; }
    public required List<VerteilungsMitglied> Mitglieder { get; init; }
    public List<VerteilungsRegel> Regeln { get; init; } = new();
    public List<KontoEintrag> Konto { get; init; } = new();
    /// <summary>(Mitarbeiter, Tag) -> was dort steht. Fehlt = nichts.</summary>
    public Dictionary<(int, DateOnly), Tagstatus> Tage { get; init; } = new();
    /// <summary>Freie Feiertage.</summary>
    public HashSet<DateOnly> Feiertage { get; init; } = new();
    /// <summary>Wochen (Montag), die die Automatik schon bearbeitet hat (wochen_automatik).</summary>
    public HashSet<DateOnly> SchonBearbeitet { get; init; } = new();
    public required DateOnly Heute { get; init; }

    /// <summary>Zwischenspeicher für "in der Woche verfügbar?" (die Daten ändern sich beim Rechnen nicht).</summary>
    internal Dictionary<(int, DateOnly), bool> VerfuegbarGemerkt { get; } = new();

    public Tagstatus Status(int id, DateOnly tag) => Tage.TryGetValue((id, tag), out var s) ? s : Leer;
    private static readonly Tagstatus Leer = new();

    public bool IstFeiertag(DateOnly tag) => Feiertage.Contains(tag);

    /// <summary>Arbeitstage einer Woche: Mo–Fr ohne freie Feiertage.</summary>
    public List<DateOnly> Arbeitstage(DateOnly montag) =>
        Enumerable.Range(0, 5).Select(montag.AddDays).Where(t => !IstFeiertag(t)).ToList();

    public bool InPause(int id, DateOnly tag) =>
        Konto.Any(k => k.MitarbeiterId == id && k.Typ == "pause" && k.Von <= tag && (k.Bis == null || k.Bis >= tag));

    /// <summary>Konto auf 0: ab diesem Tag zählt die Person neu (spätester Eintrag gewinnt).</summary>
    public DateOnly? NullAb(int id) =>
        Konto.Where(k => k.MitarbeiterId == id && k.Typ == "null").Select(k => (DateOnly?)k.Von).DefaultIfEmpty(null).Max();
}

/// <summary>Kontostand einer Person (in Wochen bzw. Blöcken).</summary>
public sealed class Kontostand
{
    public double Soll, Ist, Korrektur;
    /// <summary>Nur Dienst: Konto für Feiertage (in Tagen).</summary>
    public double FeiertagSoll, FeiertagIst;
    /// <summary>Letzte Woche (Montag), in der die Person dran war.</summary>
    public DateOnly? Zuletzt;
    public double Rueckstand => Soll + Korrektur - Ist;
    public double FeiertagRueckstand => FeiertagSoll - FeiertagIst;
    public Kontostand Kopie() => (Kontostand)MemberwiseClone();
}

/// <summary>Eine geplante Woche (Team, Sonderdienst) bzw. ein Block (Dienst).</summary>
public sealed class Planwoche
{
    public DateOnly Montag { get; init; }
    /// <summary>Dienst: die Tage des Blocks. Sonst die Arbeitstage.</summary>
    public List<DateOnly> Tage { get; init; } = new();
    /// <summary>Die Personen (Team: alle, Sonderdienst: je Region eine, Dienst: je Block).</summary>
    public List<int> Personen { get; set; } = new();
    /// <summary>Stand schon im Plan (nichts zu tun).</summary>
    public bool Vorhanden { get; set; }
    /// <summary>Liegt in den festen Wochen: wird eingetragen.</summary>
    public bool Fest { get; set; }
    public List<string> Hinweise { get; } = new();
}

public static class VerteilungsRechner
{
    // =================================================================
    //  Konten aus der Historie (vom Zählbeginn bis vor "bisMontag")
    // =================================================================

    /// <summary>
    /// Rechnet für jedes Mitglied Soll und Ist vom Zählbeginn bis vor bisMontag.
    /// VBA-Vergleich: eine Schleife über alle Wochen, die zwei Spalten aufsummiert.
    /// </summary>
    public static Dictionary<int, Kontostand> Konten(VerteilungsDaten d, DateOnly bisMontag)
    {
        var konten = d.Mitglieder.ToDictionary(m => m.Id, _ => new Kontostand());
        foreach (var k in d.Konto.Where(k => k.Typ == "korrektur"))
            if (konten.TryGetValue(k.MitarbeiterId, out var kt) && (d.NullAb(k.MitarbeiterId) is not { } n || k.Von >= n))
                kt.Korrektur += k.Hundertstel / 100.0;
        if (d.Einstellung.Start is not { } start) return konten;
        for (var montag = Datumshilfe.Montag(start); montag < bisMontag; montag = montag.AddDays(7))
            WocheBuchen(d, konten, montag, null);
        return konten;
    }

    /// <summary>
    /// Bucht eine Woche: Soll für alle Verfügbaren, Ist aus dem Plan (geplant == null)
    /// oder aus einer geplanten Besetzung (geplant = Personen je Block/Woche).
    /// </summary>
    internal static void WocheBuchen(VerteilungsDaten d, Dictionary<int, Kontostand> konten, DateOnly montag,
                                     IReadOnlyList<Planwoche>? geplant)
    {
        var e = d.Einstellung;
        if (e.Start is { } start && montag.AddDays(6) < start) return;
        if (e.Art == VerteilungsArt.Dienst)
        {
            foreach (var block in DienstBloecke(d, montag))
            {
                var verfuegbar = d.Mitglieder.Where(m => DienstVerfuegbar(d, m, block)).ToList();
                double summe = verfuegbar.Sum(m => m.Faktor);
                int feiertage = block.Count(d.IstFeiertag);
                foreach (var m in verfuegbar)
                {
                    if (!Zaehlt(d, m.Id, block[0])) continue;
                    konten[m.Id].Soll += e.PersonenJeBlock * m.Faktor / summe;
                    konten[m.Id].FeiertagSoll += feiertage * e.PersonenJeBlock * m.Faktor / summe;
                }
                var besetzt = geplant?.FirstOrDefault(p => p.Tage.Count > 0 && p.Tage[0] == block[0])?.Personen
                              ?? d.Mitglieder.Where(m => block.Any(t => d.Status(m.Id, t).HatDienst)).Select(m => m.Id).ToList();
                foreach (var id in besetzt)
                {
                    if (!konten.TryGetValue(id, out var k) || !Zaehlt(d, id, block[0])) continue;
                    k.Ist += 1;
                    k.FeiertagIst += geplant != null ? feiertage : block.Count(t => d.IstFeiertag(t) && d.Status(id, t).HatDienst);
                    k.Zuletzt = montag;
                }
            }
            return;
        }

        var tage = d.Arbeitstage(montag);
        if (tage.Count == 0) return;
        if (e.Art == VerteilungsArt.Team)
        {
            var verfuegbar = d.Mitglieder.Where(m => WocheVerfuegbar(d, m, montag)).ToList();
            double summe = verfuegbar.Sum(m => m.Faktor);
            foreach (var m in verfuegbar)
                if (Zaehlt(d, m.Id, montag)) konten[m.Id].Soll += e.Teamgroesse * m.Faktor / summe;
        }
        else
        {
            // Sonderdienst: je Region ein Platz
            foreach (var gruppe in d.Mitglieder.Where(m => WocheVerfuegbar(d, m, montag) && m.Region != null).GroupBy(m => m.Region))
            {
                double summe = gruppe.Sum(m => m.Faktor);
                foreach (var m in gruppe)
                    if (Zaehlt(d, m.Id, montag)) konten[m.Id].Soll += m.Faktor / summe;
            }
        }
        var woche = geplant?.FirstOrDefault(p => p.Montag == montag);
        foreach (var m in d.Mitglieder)
        {
            if (!Zaehlt(d, m.Id, montag)) continue;
            double anteil = woche != null
                ? (woche.Personen.Contains(m.Id) ? 1.0 : 0.0)
                : tage.Count(t => d.Status(m.Id, t) is { HatOrg: true, Abwesend: false }) / (double)tage.Count;
            if (anteil <= 0) continue;
            konten[m.Id].Ist += anteil;
            konten[m.Id].Zuletzt = montag;
        }
    }

    /// <summary>Zählt diese Woche für die Person (nicht vor "Konto auf 0")?</summary>
    private static bool Zaehlt(VerteilungsDaten d, int id, DateOnly tag) => d.NullAb(id) is not { } n || tag.AddDays(6) >= n;

    /// <summary>Team/Sonderdienst: in der Woche dabei, kein Springer, keine Pause, weniger als 2 Fehltage.</summary>
    internal static bool WocheVerfuegbar(VerteilungsDaten d, VerteilungsMitglied m, DateOnly montag)
    {
        if (m.Springer || !m.DabeiIn(montag)) return false;
        if (d.VerfuegbarGemerkt.TryGetValue((m.Id, montag), out var gemerkt)) return gemerkt;
        var tage = d.Arbeitstage(montag);
        int fehlt = tage.Count(t => d.Status(m.Id, t).Abwesend || d.InPause(m.Id, t));
        return d.VerfuegbarGemerkt[(m.Id, montag)] = fehlt < 2 && fehlt < tage.Count;
    }

    /// <summary>Dienst: dabei, kein Springer, keine Pause, an keinem Tag des Blocks abwesend.</summary>
    internal static bool DienstVerfuegbar(VerteilungsDaten d, VerteilungsMitglied m, IReadOnlyList<DateOnly> block) =>
        !m.Springer && m.DabeiIn(Datumshilfe.Montag(block[0])) &&
        block.All(t => !d.Status(m.Id, t).Abwesend && !d.InPause(m.Id, t));

    // =================================================================
    //  Dienst: welche Blöcke hat eine Woche?
    // =================================================================

    /// <summary>
    /// Blöcke der Woche ab montag: die eingestellten Blocktage (ab Werk Fr–So), dazu ein
    /// Feiertag am Montag danach bzw. am Donnerstag davor. Andere Feiertage: eigener Block
    /// (nur wenn eingestellt).
    /// </summary>
    public static List<List<DateOnly>> DienstBloecke(VerteilungsDaten d, DateOnly montag)
    {
        var e = d.Einstellung;
        var bloecke = new List<List<DateOnly>>();
        var block = e.Blocktage.OrderBy(x => x).Select(x => montag.AddDays(x - 1)).ToList();
        if (block.Count > 0)
        {
            var letzter = block[^1];
            if (e.MontagFeiertagDazu && letzter.DayOfWeek == DayOfWeek.Sunday && d.IstFeiertag(letzter.AddDays(1)))
                block.Add(letzter.AddDays(1));
            var erster = block[0];
            if (e.DonnerstagFeiertagDazu && erster.DayOfWeek == DayOfWeek.Friday && d.IstFeiertag(erster.AddDays(-1)))
                block.Insert(0, erster.AddDays(-1));
            bloecke.Add(block);
        }
        if (e.AndereFeiertageEigenerDienst)
        {
            // Feiertage dieser Woche, die in keinem Block stecken (auch nicht im Block der Vorwoche als Montag)
            for (int i = 0; i < 7; i++)
            {
                var tag = montag.AddDays(i);
                if (!d.IstFeiertag(tag) || block.Contains(tag)) continue;
                if (i == 0 && e.MontagFeiertagDazu && e.Blocktage.Contains(7)) continue;   // gehört zum Block der Vorwoche
                bloecke.Add(new List<DateOnly> { tag });
            }
        }
        return bloecke;
    }

    // =================================================================
    //  Planen
    // =================================================================

    /// <summary>Erster Montag, der geplant wird: der nächste Montag nach heute.</summary>
    public static DateOnly ErsterMontag(DateOnly heute) => Datumshilfe.Montag(heute).AddDays(7);

    /// <summary>Plant je nach Art (Team, Sonderdienst, Dienst) das ganze Planungsfenster.</summary>
    public static (List<Planwoche> Plan, Dictionary<int, Kontostand> KontenVorher) Planen(VerteilungsDaten d)
    {
        var erster = ErsterMontag(d.Heute);
        var konten = Konten(d, erster);
        var vorher = konten.ToDictionary(p => p.Key, p => p.Value.Kopie());
        var plan = d.Einstellung.Art switch
        {
            VerteilungsArt.Team => TeamPlanen(d, konten, erster),
            VerteilungsArt.Sonderdienst => SonderdienstPlanen(d, konten, erster),
            _ => DienstPlanen(d, konten, erster),
        };
        return (plan, vorher);
    }

    private static int Wochen(VerteilungsDaten d) => d.Einstellung.Art == VerteilungsArt.Dienst
        ? Math.Max(1, d.Einstellung.FesteWochen)
        : Math.Max(Math.Max(1, d.Einstellung.FesteWochen), d.Einstellung.Planungsfenster);

    // -----------------------------------------------------------------
    //  Team: ganzes Fenster auf einmal (wie des Anwenders Excel-Tabelle)
    // -----------------------------------------------------------------
    //  Für jede freie Woche wird ein Team gewählt. Bewertet wird der ganze
    //  Plan: Rückstände je Person (jede Woche), Paare am Ende, Abwechslung.
    //  Gesucht wird mit "simuliertem Abkühlen": zufällig eine Woche ändern,
    //  besser behalten, schlechter manchmal auch (am Anfang öfter), damit
    //  die Suche nicht in einer Sackgasse hängen bleibt. Der Zufall hat
    //  einen festen Startwert: gleiche Daten = gleicher Plan.
    // -----------------------------------------------------------------
    private static List<Planwoche> TeamPlanen(VerteilungsDaten d, Dictionary<int, Kontostand> konten, DateOnly erster)
    {
        var e = d.Einstellung;
        int n = Wochen(d);
        var wochen = new List<Planwoche>();
        var moeglich = new List<List<int[]>>();
        for (int w = 0; w < n; w++)
        {
            var montag = erster.AddDays(7 * w);
            var tage = d.Arbeitstage(montag);
            var pw = new Planwoche { Montag = montag, Tage = tage, Fest = w < e.FesteWochen };
            var schon = d.Mitglieder.Where(m => tage.Any(t => d.Status(m.Id, t).HatOrg)).Select(m => m.Id).ToList();
            if (tage.Count == 0) { pw.Vorhanden = true; pw.Hinweise.Add("keine Arbeitstage"); }
            else if (schon.Count > 0 || (pw.Fest && d.SchonBearbeitet.Contains(montag)))
            {
                pw.Vorhanden = true;
                pw.Personen = schon;
            }
            wochen.Add(pw);
            var verfuegbar = d.Mitglieder.Where(m => WocheVerfuegbar(d, m, montag)).Select(m => m.Id).ToList();
            var liste = new List<int[]>();
            if (!pw.Vorhanden)
            {
                int k = Math.Min(e.Teamgroesse, verfuegbar.Count);
                if (k < e.Teamgroesse) pw.Hinweise.Add($"nur {verfuegbar.Count} von {e.Teamgroesse} verfügbar");
                foreach (var c in Kombinationen(verfuegbar, k))
                    if (!Verboten(d.Regeln, c)) liste.Add(c);
                if (liste.Count == 0 && k > 0) { pw.Hinweise.Add("kein erlaubtes Team möglich"); }
            }
            moeglich.Add(liste);
        }

        var zufall = new Random(erster.DayNumber);
        var paareVorher = PaarKonten(d, erster);
        var wahl = new int[n];
        for (int w = 0; w < n; w++) wahl[w] = moeglich[w].Count > 0 ? zufall.Next(moeglich[w].Count) : -1;
        var frei = Enumerable.Range(0, n).Where(w => moeglich[w].Count > 0).ToList();

        double Kosten(int[] x)
        {
            for (int w = 0; w < n; w++) if (moeglich[w].Count > 0) wochen[w].Personen = moeglich[w][x[w]].ToList();
            var k = konten.ToDictionary(p => p.Key, p => p.Value.Kopie());
            var paare = paareVorher.ToDictionary(p => p.Key, p => new Paar { Soll = p.Value.Soll, Ist = p.Value.Ist });
            double summe = 0;
            int[]? vorige = null;
            foreach (var pw in wochen)
            {
                WocheBuchen(d, k, pw.Montag, wochen);
                PaarWocheBuchen(d, paare, pw.Montag, pw.Personen);
                foreach (var kt in k.Values) summe += 4 * kt.Rueckstand * kt.Rueckstand;
                var jetzt = pw.Personen.OrderBy(i => i).ToArray();
                if (vorige != null && jetzt.Length > 0)
                {
                    int gleich = jetzt.Intersect(vorige).Count();
                    summe += 0.3 * gleich;
                    if (gleich == jetzt.Length) summe += 3;
                }
                vorige = jetzt;
            }
            foreach (var p in paare.Values) summe += (p.Soll - p.Ist) * (p.Soll - p.Ist);
            return summe;
        }

        if (frei.Count > 0)
        {
            double jetzt = Kosten(wahl), bester = jetzt;
            var besteWahl = (int[])wahl.Clone();
            int schritte = Math.Min(20000, 1500 * frei.Count);
            for (int i = 0; i < schritte; i++)
            {
                double temperatur = 5.0 * (1 - i / (double)schritte) + 0.01;
                int w = frei[zufall.Next(frei.Count)];
                int alt = wahl[w];
                wahl[w] = zufall.Next(moeglich[w].Count);
                double neu = Kosten(wahl);
                if (neu <= jetzt || zufall.NextDouble() < Math.Exp((jetzt - neu) / temperatur))
                {
                    jetzt = neu;
                    if (neu < bester) { bester = neu; besteWahl = (int[])wahl.Clone(); }
                }
                else wahl[w] = alt;
            }
            Kosten(besteWahl);   // setzt die Personen der besten Wahl
        }
        return wochen;
    }

    /// <summary>Paar-Konto (nur Team).</summary>
    public sealed class Paar { public double Soll, Ist; }

    /// <summary>Paar-Konten aus der Historie bis vor bisMontag.</summary>
    public static Dictionary<(int, int), Paar> PaarKonten(VerteilungsDaten d, DateOnly bisMontag)
    {
        var paare = new Dictionary<(int, int), Paar>();
        var ids = d.Mitglieder.Select(m => m.Id).OrderBy(i => i).ToList();
        for (int i = 0; i < ids.Count; i++)
            for (int j = i + 1; j < ids.Count; j++)
                paare[(ids[i], ids[j])] = new Paar();
        if (d.Einstellung.Start is not { } start) return paare;
        for (var montag = Datumshilfe.Montag(start); montag < bisMontag; montag = montag.AddDays(7))
            PaarWocheBuchen(d, paare, montag, null);
        return paare;
    }

    /// <summary>Paar-Gewicht: Faktoren mal Regel (bevorzugt 1,5, vermeiden 0,5, verboten 0).</summary>
    private static double PaarGewicht(VerteilungsDaten d, VerteilungsMitglied a, VerteilungsMitglied b)
    {
        double g = a.Faktor * b.Faktor;
        foreach (var r in d.Regeln.Where(r => r.C == null && ((r.A == a.Id && r.B == b.Id) || (r.A == b.Id && r.B == a.Id))))
            g *= r.Typ switch { "verboten" => 0, "bevorzugt" => 1.5, "vermeiden" => 0.5, _ => 1 };
        return g;
    }

    private static void PaarWocheBuchen(VerteilungsDaten d, Dictionary<(int, int), Paar> paare, DateOnly montag, IReadOnlyList<int>? geplant)
    {
        var tage = d.Arbeitstage(montag);
        if (tage.Count == 0) return;
        var verfuegbar = d.Mitglieder.Where(m => WocheVerfuegbar(d, m, montag)).OrderBy(m => m.Id).ToList();
        var gewichte = new List<((int, int), double)>();
        for (int i = 0; i < verfuegbar.Count; i++)
            for (int j = i + 1; j < verfuegbar.Count; j++)
                gewichte.Add(((verfuegbar[i].Id, verfuegbar[j].Id), PaarGewicht(d, verfuegbar[i], verfuegbar[j])));
        double summe = gewichte.Sum(g => g.Item2);
        int k = d.Einstellung.Teamgroesse;
        double plaetze = k * (k - 1) / 2.0;
        if (summe > 0)
            foreach (var (p, g) in gewichte)
                if (paare.TryGetValue(p, out var pk)) pk.Soll += plaetze * g / summe;
        // Ist: gemeinsame Tage / Arbeitstage
        var dabei = geplant?.ToList() ?? d.Mitglieder.Where(m => tage.Any(t => d.Status(m.Id, t).HatOrg)).Select(m => m.Id).ToList();
        dabei.Sort();
        for (int i = 0; i < dabei.Count; i++)
            for (int j = i + 1; j < dabei.Count; j++)
            {
                if (!paare.TryGetValue((dabei[i], dabei[j]), out var pk)) continue;
                pk.Ist += geplant != null ? 1.0
                    : tage.Count(t => d.Status(dabei[i], t) is { HatOrg: true, Abwesend: false }
                                   && d.Status(dabei[j], t) is { HatOrg: true, Abwesend: false }) / (double)tage.Count;
            }
    }

    /// <summary>Enthält das Team eine verbotene Kombination (Paar oder Dreier)?</summary>
    public static bool Verboten(IEnumerable<VerteilungsRegel> regeln, IReadOnlyCollection<int> team) =>
        regeln.Any(r => r.Typ == "verboten" && team.Contains(r.A) && team.Contains(r.B) && (r.C == null || team.Contains(r.C.Value)));

    private static IEnumerable<int[]> Kombinationen(IReadOnlyList<int> ids, int k)
    {
        if (k <= 0) { yield return Array.Empty<int>(); yield break; }
        var idx = Enumerable.Range(0, k).ToArray();
        if (k > ids.Count) yield break;
        while (true)
        {
            yield return idx.Select(i => ids[i]).ToArray();
            int p = k - 1;
            while (p >= 0 && idx[p] == ids.Count - k + p) p--;
            if (p < 0) yield break;
            idx[p]++;
            for (int q = p + 1; q < k; q++) idx[q] = idx[q - 1] + 1;
        }
    }

    // -----------------------------------------------------------------
    //  Sonderdienst: Woche für Woche, je Region einer
    // -----------------------------------------------------------------
    private static List<Planwoche> SonderdienstPlanen(VerteilungsDaten d, Dictionary<int, Kontostand> konten, DateOnly erster)
    {
        var e = d.Einstellung;
        int n = Wochen(d);
        var zufall = new Random(erster.DayNumber + 7);
        var wochen = new List<Planwoche>();
        var regionen = d.Mitglieder.Select(m => m.Region).Where(r => r != null).Distinct().OrderBy(r => r).ToList();
        for (int w = 0; w < n; w++)
        {
            var montag = erster.AddDays(7 * w);
            var tage = d.Arbeitstage(montag);
            var pw = new Planwoche { Montag = montag, Tage = tage, Fest = w < e.FesteWochen };
            var schon = d.Mitglieder.Where(m => tage.Any(t => d.Status(m.Id, t).HatOrg)).Select(m => m.Id).ToList();
            if (tage.Count == 0) { pw.Vorhanden = true; pw.Hinweise.Add("keine Arbeitstage"); }
            else if (schon.Count > 0 || (pw.Fest && d.SchonBearbeitet.Contains(montag))) { pw.Vorhanden = true; pw.Personen = schon; }
            else
            {
                foreach (var region in regionen)
                {
                    var kandidaten = d.Mitglieder.Where(m => m.Region == region && WocheVerfuegbar(d, m, montag)
                            && !tage.Any(t => d.Status(m.Id, t).HatTeamOrg)
                            && !tage.All(t => d.Status(m.Id, t).Blockiert)).ToList();
                    if (kandidaten.Count == 0) { pw.Hinweise.Add($"{region}: niemand frei"); continue; }
                    var vorwoche = wochen.LastOrDefault()?.Personen ?? new List<int>();
                    var reihe = kandidaten
                        .OrderBy(m => vorwoche.Contains(m.Id) ? 1 : 0)            // nicht zwei Wochen hintereinander, wenn es anders geht
                        .ThenByDescending(m => Math.Round(konten[m.Id].Rueckstand, 6))
                        .ThenBy(m => konten[m.Id].Zuletzt ?? DateOnly.MinValue)    // am längsten nicht dran
                        .ThenBy(_ => zufall.Next())
                        .ToList();
                    pw.Personen.Add(reihe[0].Id);
                }
            }
            wochen.Add(pw);
            WocheBuchen(d, konten, montag, pw.Vorhanden ? null : wochen);
        }
        return wochen;
    }

    // -----------------------------------------------------------------
    //  Dienst: Block für Block (52 Wochen)
    // -----------------------------------------------------------------
    private static List<Planwoche> DienstPlanen(VerteilungsDaten d, Dictionary<int, Kontostand> konten, DateOnly erster)
    {
        var e = d.Einstellung;
        int n = Wochen(d);
        var zufall = new Random(erster.DayNumber + 13);
        var bloecke = new List<Planwoche>();
        var regionen = e.RegionenBevorzugen
            ? d.Mitglieder.Select(m => m.Region).Where(r => r != null).Distinct().OrderBy(r => r).Cast<string?>().ToList()
            : new List<string?>();
        List<int> vorige = new();
        for (int w = 0; w < n; w++)
        {
            var montag = erster.AddDays(7 * w);
            var dieseWoche = new List<Planwoche>();
            foreach (var tage in DienstBloecke(d, montag))
            {
                var pw = new Planwoche { Montag = montag, Tage = tage, Fest = true };
                var schon = d.Mitglieder.Where(m => tage.Any(t => d.Status(m.Id, t).HatDienst)).Select(m => m.Id).ToList();
                if (schon.Count > 0 || d.SchonBearbeitet.Contains(montag)) { pw.Vorhanden = true; pw.Personen = schon; }
                else
                {
                    bool mitFeiertag = tage.Any(d.IstFeiertag);
                    var frei = d.Mitglieder.Where(m => DienstVerfuegbar(d, m, tage)).ToList();
                    IOrderedEnumerable<VerteilungsMitglied> Reihe(IEnumerable<VerteilungsMitglied> liste) => liste
                        .OrderBy(m => vorige.Contains(m.Id) ? 1 : 0)
                        .ThenByDescending(m => mitFeiertag ? Math.Round(konten[m.Id].FeiertagRueckstand, 6) : 0)
                        .ThenByDescending(m => Math.Round(konten[m.Id].Rueckstand, 6))
                        .ThenBy(m => konten[m.Id].Zuletzt ?? DateOnly.MinValue)
                        .ThenBy(_ => zufall.Next());
                    for (int platz = 0; platz < e.PersonenJeBlock; platz++)
                    {
                        string? region = regionen.Count > 0 ? regionen[platz % regionen.Count] : null;
                        var rest = frei.Where(m => !pw.Personen.Contains(m.Id)).ToList();
                        var wahl = Reihe(rest.Where(m => region == null || m.Region == region)).FirstOrDefault()
                                   ?? Reihe(rest).FirstOrDefault();
                        if (wahl == null) { pw.Hinweise.Add($"nur {pw.Personen.Count} von {e.PersonenJeBlock} frei"); break; }
                        if (region != null && wahl.Region != region) pw.Hinweise.Add($"{region}: niemand frei, Ersatz aus {wahl.Region}");
                        pw.Personen.Add(wahl.Id);
                    }
                }
                dieseWoche.Add(pw);
            }
            bloecke.AddRange(dieseWoche);
            WocheBuchen(d, konten, montag, dieseWoche.All(b => b.Vorhanden) ? null : dieseWoche);
            vorige = dieseWoche.SelectMany(b => b.Personen).ToList();
        }
        return bloecke;
    }

    // =================================================================
    //  Alternative für einen Tag (Team, Sonderdienst)
    // =================================================================

    /// <summary>
    /// Wer springt an einem Tag für "fuer" ein? Zuerst ein freies Mitglied mit dem größten
    /// Rückstand (beim Sonderdienst zuerst aus derselben Region), ohne verbotene Kombination;
    /// nie ein Springer (1.598). null = niemand (dann gibt es eine Warnung).
    /// </summary>
    public static int? Alternative(VerteilungsDaten d, Dictionary<int, Kontostand> konten, DateOnly tag,
                                   int fuer, IReadOnlyCollection<int> bleiben)
    {
        var region = d.Mitglieder.FirstOrDefault(m => m.Id == fuer)?.Region;
        bool Frei(VerteilungsMitglied m) => !bleiben.Contains(m.Id) && m.Id != fuer && m.DabeiIn(Datumshilfe.Montag(tag))
            && !d.InPause(m.Id, tag) && d.Status(m.Id, tag) is { Blockiert: false, HatOrg: false }
            && (d.Einstellung.Art != VerteilungsArt.Sonderdienst || !d.Status(m.Id, tag).HatTeamOrg)
            && !Verboten(d.Regeln, bleiben.Append(m.Id).ToList());
        var mitglieder = d.Mitglieder.Where(m => !m.Springer && Frei(m))
            .OrderBy(m => d.Einstellung.Art == VerteilungsArt.Sonderdienst && m.Region != region ? 1 : 0)
            .ThenByDescending(m => konten.TryGetValue(m.Id, out var k) ? k.Rueckstand : 0)
            .ThenBy(m => m.Name);
        // 1.598 (Anwender 17.12.2026): wer nicht in der Rotation ist (Springer), wird NIE automatisch
        // eingeteilt, auch nicht als letzte Alternative. Dann lieber Lücke + Warnung, der Steuerer entscheidet.
        return mitglieder.FirstOrDefault()?.Id;
    }
}
