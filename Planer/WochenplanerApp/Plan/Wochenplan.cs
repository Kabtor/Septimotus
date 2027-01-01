// =====================================================================
//  Wochenplan.cs – baut aus den Daten die Zeilen einer Woche
// =====================================================================
//  Ablauf (für jeden der 7 Tage):
//    0. Eine Kopfzeile mit Wochentag und Datum in der Farbe des Wochentags
//       (Feiertage stehen als rotes Schild dahinter)
//    1. Wer steht heute im Plan, in welcher Gruppe? (Rolle + Standort)
//    2. Für jede Plangruppe in fester Reihenfolge:
//         - Standort-Gruppe: zuerst die Infozeile(n) des Standorts
//         - dann jede Person der Gruppe: ihre Einträge, oder eine
//           leere Zeile, wenn sie keinen hat
//    3. Einträge von Personen, die heute laut Rolle/Standort nicht im
//       Plan stehen (z. B. schon ausgetreten), kommen ans Ende des Tages,
//       damit nichts unbemerkt verschwindet.
//
//  Farben der Zeilen (wie die bedingte Formatierung in Excel):
//    * ganze Zeile in der Farbe der Plangruppe
//    * Name: je nach Org des Eintrags (Tabelle org, Spalten name_...),
//      bei Abwesend blasser, bei Bereitschaft rot und fett
//    * Fahrzeug rot, wenn es am selben Tag bei jemand anderem steht
//    * Hervorhebungen von Hand (fett, rot ...) aus der Tabelle einsatz_format
//
//  VBA-Vergleich: Früher stand das alles fertig im Wochenblatt. Jetzt
//  wird das "Blatt" bei jedem Aufruf frisch aus der Datenbank gebaut.
//  Eine Woche braucht dafür nur Millisekunden.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Plan;

/// <summary>Ergebnis: die Zeilen der Woche und ein paar Zahlen für die Statusleiste.</summary>
public record WochenplanErgebnis(
    DateOnly Montag,
    List<PlanZeile> Zeilen,
    int AnzahlEinsaetze,
    TimeSpan Ladezeit,
    string Art = "voll");   // 1.245: "voll", "gemerkt" oder welche Tage nachgeladen wurden

/// <summary>
/// Wer schaut auf den Plan? Beantragter Urlaub ist nur für Steuerer (Recht 'urlaub')
/// und den Antragsteller selbst sichtbar, alle anderen sehen ihn erst nach dem Genehmigen.
/// </summary>
public record UrlaubSicht(int? BenutzerId, bool DarfUrlaub);

/// <summary>Eine zusätzliche leere Zeile für eine Person (oder eine Infozeile) an einem Tag.</summary>
public record ExtraZeile(DateOnly Datum, int? MitarbeiterId, int? StandortId);

public static class Wochenplan
{
    // Farben des Feiertags-Schilds in der Tagesüberschrift
    private const string KopfFeiertag     = "#C00000";   // rot (gesetzlicher Feiertag)
    private const string KopfBesondererTag = "#F4B084";  // orange (Fasching, Heiligabend ... nur Hinweis)

    // Gilt, wenn in der Tabelle einstellung nichts steht (Werte wie im alten Planer)
    private static readonly Dictionary<DayOfWeek, (string Schluessel, string Farbe)> Wochentagsfarben = new()
    {
        [DayOfWeek.Monday]    = ("farbe_montag",     "#7030A0"),
        [DayOfWeek.Tuesday]   = ("farbe_dienstag",   "#BF5710"),
        [DayOfWeek.Wednesday] = ("farbe_mittwoch",   "#348460"),
        [DayOfWeek.Thursday]  = ("farbe_donnerstag", "#088386"),
        [DayOfWeek.Friday]    = ("farbe_freitag",    "#D426A3"),
        [DayOfWeek.Saturday]  = ("farbe_samstag",    "#817648"),
        [DayOfWeek.Sunday]    = ("farbe_sonntag",    "#404040"),
    };
    private static readonly string[] TagKurzNamen = { "So", "Mo", "Di", "Mi", "Do", "Fr", "Sa" };

    /// <summary>
    /// Die Farben aus der Tabelle einstellung, die im Plan gelten (Wochentage Mo-So, Bereitschaft,
    /// Doppelbelegung): Schlüssel -> Wert aus der Datenbank, sonst Standard. Für „Eigene Einstellungen“.
    /// </summary>
    public static Dictionary<string, string> PlanFarben(Dictionary<string, string?> werte)
    {
        var f = FarbenAusEinstellungen(werte);
        var d = new Dictionary<string, string>();
        foreach (var tag in new[] { DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday,
                                    DayOfWeek.Friday, DayOfWeek.Saturday, DayOfWeek.Sunday })
            d[Wochentagsfarben[tag].Schluessel] = f.Wochentag[tag];
        d["farbe_bereitschaft_name"] = f.BereitschaftName;
        d["farbe_doppelbelegung"] = f.Doppelbelegung;
        return d;
    }

    /// <summary>Farben, die für die ganze Woche gelten (aus der Tabelle einstellung).</summary>
    private record Farben(
        Dictionary<DayOfWeek, string> Wochentag,
        string BereitschaftName,
        string Doppelbelegung,
        string? TagSchrift = null);   // feste Schriftfarbe für alle Wochentage (z. B. Old Robert: weiß)

    /// <summary>
    /// 1.451 (Wunsch 06.12.2026): Einträge einer Person am selben Tag nach Uhrzeit ordnen.
    /// Einträge ohne erkannte Uhrzeit (Tagestermine) bleiben vorne in ihrer bisherigen Reihenfolge,
    /// danach die mit Uhrzeit nach Beginn (Plan/Zeittext.cs erkennt "7:00 - 12:00", "13 Uhr" ...).
    /// VBA-Vergleich: Range.Sort mit erster Taste "hat Uhrzeit", zweiter Taste Beginn.
    /// </summary>
    private static double UhrzeitSchluessel(Einsatz e) =>
        Zeittext.Erkennen(e.Zeit) is { } z ? z.Von.TotalMinutes : -1;

    /// <summary>Baut die ganze Woche, in der "irgendeinTag" liegt.</summary>
    /// <param name="extraZeilen">Zusätzliche leere Zeilen (Doppelklick auf den Namen), die
    /// noch nicht gespeichert sind. Sie verschwinden, sobald man die Woche wechselt.</param>
    public static WochenplanErgebnis Laden(PlanerDatenbank db, DateOnly irgendeinTag,
                                           IReadOnlyCollection<ExtraZeile>? extraZeilen = null,
                                           UrlaubSicht? sicht = null,
                                           IReadOnlyDictionary<string, string>? eigeneFarben = null)
    {
        // Stoppuhr, damit wir sehen, wie schnell es ist
        var uhr = System.Diagnostics.Stopwatch.StartNew();

        DateOnly montag  = Datumshilfe.Montag(irgendeinTag);

        // 1.245: Was schon geladen war, merkt sich die Datenbank-Klasse; neu geholt wird nur, was sich
        // seitdem geändert hat (PlanerDatenbank.Zwischenspeicher.cs).
        var daten = db.WochendatenLaden(montag);

        // Alles, was für die ganze Woche gilt, nur EINMAL holen
        var plangruppen = daten.Plangruppen;
        var einsaetze   = UrlaubAnpassen(daten.Einsaetze, sicht);
        // Eigene Farben (Zahnrad › Designs › Eigene Einstellungen, 1.83): nur für dieses Fenster/diesen
        // Rechner, die Datenbank bleibt, wie sie ist. Schlüssel siehe EigeneFarbe.
        var gruppenFarbeAlt = plangruppen.ToDictionary(g => g.Id, g => g.Farbe);
        if (eigeneFarben is { Count: > 0 })
        {
            plangruppen = plangruppen.Select(g => eigeneFarben.TryGetValue(EigeneFarbe.Plangruppe(g.Name), out var f) ? g with { Farbe = f } : g).ToList();
            einsaetze = einsaetze.Select(e => e.Org != null && eigeneFarben.TryGetValue(EigeneFarbe.Org(e.Org), out var f) ? e with { OrgFarbe = f } : e).ToList();
            // 1.541 (Anwender 13.12.2026, Design Kabelgraben): ein Design kann einer Org eine feste Farbe geben
            // ("orgfest:AV", wird nicht umgefärbt) und sie fett oder normal schreiben ("orgfett:AV" = "ja"/"nein").
            // VBA-Vergleich: wie eine bedingte Formatierung nur für diesen einen Org-Text.
            einsaetze = einsaetze.Select(e =>
            {
                if (e.Org == null) return e;
                if (eigeneFarben.TryGetValue(EigeneFarbe.OrgFest(e.Org), out var fest)) e = e with { OrgFarbe = fest };
                if (eigeneFarben.TryGetValue(EigeneFarbe.OrgFett(e.Org), out var fett)) e = e with { OrgFett = fett.Trim().ToLowerInvariant() is "ja" or "1" or "true" };
                return e;
            }).ToList();
            // 1.101: Fahrzeugfarbe tauschen ("fahrzeug:#ALT" -> neu), z. B. Old Robert wie im Excel
            einsaetze = einsaetze.Select(e => e.FahrzeugFarbe != null
                && eigeneFarben.TryGetValue("fahrzeug:" + e.FahrzeugFarbe.Trim().ToUpperInvariant(), out var f) ? e with { FahrzeugFarbe = f } : e).ToList();
        }
        var ausruestung = daten.Ausruestung;
        var bereitschaft = daten.Bereitschaft;
        var feiertage   = daten.Feiertage;
        var hervorhebungen = daten.Hervorhebungen;
        var warnungen   = daten.Warnungen;
        var werte = daten.Werte;
        if (eigeneFarben != null)
            foreach (var (k, v) in eigeneFarben) if (k.StartsWith("farbe_")) werte[k] = v;
        var farben = FarbenAusEinstellungen(werte);

        // 1.285: Mehrere Abteilungen in einer Datenbank. Einträge der ANDEREN Abteilungen, die uns
        // betreffen (eigene Leute dort eingeteilt, fremde AVs unserer Leute, fremde Leute bei unseren
        // AVs), kommen dazu und sind markiert (FremdeAbteilung). Bei nur einer Abteilung: nichts.
        var fremdePersonen = new Dictionary<int, FremdePerson>();
        if (db.MehrereAbteilungen)
        {
            try
            {
                var eigeneLeute = daten.Personen.SelectMany(p => p).Select(p => p.MitarbeiterId).ToHashSet();
                var gesucht = eigeneLeute.Concat(einsaetze.Where(e => e.AvMitarbeiterId != null).Select(e => e.AvMitarbeiterId!.Value))
                                         .Concat(einsaetze.Where(e => e.MitarbeiterId != null).Select(e => e.MitarbeiterId!.Value))
                                         .ToHashSet();
                // Fremde Einträge zeigen Urlaub/Krank nie echt (Datenschutz: nur Steuerer DER Abteilung)
                var fremde = UrlaubAnpassen(db.LadeFremdeEinsaetze(montag, montag.AddDays(6), gesucht), null);
                einsaetze = einsaetze.Concat(fremde).ToList();
                var nichtImPlan = einsaetze.Where(e => e.MitarbeiterId is int m && !eigeneLeute.Contains(m))
                                           .Select(e => e.MitarbeiterId!.Value).ToHashSet();
                // 1.290: auch fremde AVs (ohne eigenen Eintrag hier), damit "Gruppe" sie als fremd erkennt
                nichtImPlan.UnionWith(einsaetze.Where(e => e.AvMitarbeiterId is int av && !eigeneLeute.Contains(av))
                                               .Select(e => e.AvMitarbeiterId!.Value));
                fremdePersonen = db.LadeFremdePersonen(nichtImPlan, montag);
                // nur wer wirklich zu einer anderen Abteilung gehört (Ausgeschiedene bleiben "nicht im Plan")
                foreach (var k in fremdePersonen.Keys.ToList())
                    if (fremdePersonen[k].AbteilungId is not int ab || ab == db.AbteilungId) fremdePersonen.Remove(k);
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* dann eben ohne fremde Einträge */ }
        }
        // Feste Infozeilen je Plangruppe (Grunddaten › Standorte und Gruppen), 1.285
        List<Infozeile> infozeilen;
        try { infozeilen = db.LadeInfozeilen(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); infozeilen = new List<Infozeile>(); }

        var zeilen = new List<PlanZeile>();

        for (int i = 0; i < 7; i++)
        {
            DateOnly tag = montag.AddDays(i);
            var personen = daten.Personen[i];   // hängt vom Tag ab (Zeiträume!)
            if (eigeneFarben is { Count: > 0 })
            {
                // Personen tragen die Farbe ihrer Plangruppe (sonst eine Rollenfarbe): nur die Gruppenfarbe tauschen
                var neu = plangruppen.ToDictionary(g => g.Id, g => g.Farbe);
                personen = personen.Select(p => gruppenFarbeAlt.TryGetValue(p.PlangruppeId, out var alt)
                                                && string.Equals(p.Farbe, alt, StringComparison.OrdinalIgnoreCase)
                                                && neu.TryGetValue(p.PlangruppeId, out var f)
                                                ? p with { Farbe = f } : p).ToList();
            }
            zeilen.AddRange(BaueTag(tag, plangruppen, personen,
                                    einsaetze.Where(e => e.Datum == tag).ToList(),
                                    ausruestung, bereitschaft, feiertage, hervorhebungen, warnungen, farben,
                                    extraZeilen ?? Array.Empty<ExtraZeile>(), fremdePersonen, infozeilen));
        }

        // Jeder Tageskopf kennt die Farbe des Vortags (Schlusszeile im Design "Old Robert")
        PlanZeile? vorTag = null;
        for (int i = 0; i < zeilen.Count; i++)
            if (zeilen[i].Art == Zeilenart.Tageskopf)
            {
                var kopf = zeilen[i];
                if (vorTag != null)
                    zeilen[i] = kopf with { VorTagFarbe = vorTag.TagFarbe, VorTagLang = vorTag.TagLang, VorTagSchrift = vorTag.TagSchrift };
                vorTag = kopf;
                // Die Zeile davor ist die letzte des Vortags
                if (i > 0 && zeilen[i - 1].Art != Zeilenart.Tageskopf)
                    zeilen[i - 1] = zeilen[i - 1] with { TagLetzte = true };
            }
        if (zeilen.Count > 0 && zeilen[^1].Art != Zeilenart.Tageskopf)
            zeilen[^1] = zeilen[^1] with { TagLetzte = true };

        // 1.641 (Anwender 22.12.2026): Adresse im Ort („Ort, Straße Nr“) ohne eigenen Link wird zum
        // Karten-Link (nur beim Anzeigen, gespeichert wird nichts). Damit gibt es auch QR-Code und Outlook-Link.
        werte.TryGetValue("adresse_link_zusatz", out var adressZusatz);
        for (int i = 0; i < zeilen.Count; i++)
            // 1.803: zuerst der Vorschlag eines Plugins (z. B. genauer Punkt aus einer Punktliste), dann die Adresse
            if (zeilen[i].OrtLink == null && zeilen[i].Ort != null
                && (Erweiterungen.Auftraege.OrtLinkVorschlag(zeilen[i]) ?? Daten.Adresse.KartenLink(zeilen[i].Ort, adressZusatz)) is { } karte)
                zeilen[i] = zeilen[i] with { OrtLink = karte, OrtLinkAutomatisch = true };

        uhr.Stop();
        return new WochenplanErgebnis(montag, zeilen, einsaetze.Count, uhr.Elapsed, daten.Art);
    }

    /// <summary>
    /// "U-beantragt" in Org: mittleres Blau, heller als Abwesend (#305496), aber kräftiger
    /// als das Blau der Zeilen (Wunsch 27.11.2026: "das Blau könnte etwas dunkler sein").
    /// </summary>
    public const string BeantragtFarbe = "#9DC3E6", BeantragtSchrift = "#1F3864", BeantragtText = "U-beantragt";

    /// <summary>
    /// Was darf wer sehen? (Datenschutz, Wunsch 25.11. und 28.11.2026)
    ///  * Urlaub/Krank (vertrauliche Org): nur mit Recht 'urlaub' (Steuerer) echt, alle anderen
    ///    sehen "Abwesend" (auch Hilfssteuerer und der Mitarbeiter selbst).
    ///  * Beantragter Urlaub: nur Steuerer und der Antragsteller sehen ihn, Org "U-beantragt".
    ///    Steuerer sehen im Hinweis zusätzlich "beantragt am: TT.MM.JJJJ".
    ///  * Genehmigter Urlaub steht als Org "Urlaub" (für alle anderen "Abwesend").
    /// sicht = null (z. B. ein Test) heißt: so wenig wie möglich zeigen.
    /// </summary>
    public static List<Einsatz> UrlaubAnpassen(List<Einsatz> einsaetze, UrlaubSicht? sicht)
    {
        bool steuerer = sicht?.DarfUrlaub == true;
        var liste = new List<Einsatz>(einsaetze.Count);
        foreach (var roh in einsaetze)
        {
            var e = roh;
            // Urlaub/Krank tarnen: Text und Farben wie "Abwesend"
            if (e.Tarnung is { } t && !steuerer)
                e = e with { Org = t.Org, OrgFarbe = t.Farbe, OrgSchrift = t.Schrift, OrgFett = t.Fett,
                             NameSchrift = t.NameSchrift, NameHintergrund = t.NameHintergrund, NameFett = t.NameFett,
                             Tarnung = null };
            if (!e.UrlaubBeantragt) { liste.Add(e); continue; }
            bool sichtbar = sicht != null && (steuerer || (sicht.BenutzerId != null && sicht.BenutzerId == e.MitarbeiterId));
            if (!sichtbar) continue;
            e = e with { Org = BeantragtText, OrgFarbe = BeantragtFarbe, OrgSchrift = BeantragtSchrift, OrgFett = false };
            // Nur Steuerer: wann beantragt (steht nur in der Anzeige, nicht in der Datenbank)
            if (steuerer && e.BeantragtAm is DateTime am)
                e = e with { Hinweis = "beantragt am: " + Datumshilfe.Anzeige(DateOnly.FromDateTime(am))
                                       + (string.IsNullOrWhiteSpace(e.Hinweis) ? "" : "\n" + e.Hinweis) };
            liste.Add(e);
        }
        return liste;
    }

    /// <summary>Baut die Zeilen eines einzelnen Tages.</summary>
    private static List<PlanZeile> BaueTag(
        DateOnly tag,
        List<Plangruppe> plangruppen,
        List<PlanPerson> personen,
        List<Einsatz> einsaetzeDesTages,
        Dictionary<int, List<string>> ausruestung,
        HashSet<(DateOnly, int)> bereitschaft,
        Dictionary<DateOnly, Feiertag> feiertage,
        Dictionary<int, Dictionary<string, Hervorhebung>> hervorhebungen,
        Dictionary<int, List<string>> warnungen,
        Farben farben,
        IReadOnlyCollection<ExtraZeile> extraZeilen,
        IReadOnlyDictionary<int, FremdePerson>? fremdePersonen = null,
        IReadOnlyList<Infozeile>? infozeilen = null)
    {
        fremdePersonen ??= new Dictionary<int, FremdePerson>();
        infozeilen ??= Array.Empty<Infozeile>();
        var zeilen = new List<PlanZeile>();

        // Wie viele zusätzliche leere Zeilen wurden für diese Person/Infozeile angefordert?
        int Extra(DateOnly datum, int? mitarbeiterId, int? standortId) =>
            extraZeilen.Count(x => x.Datum == datum && x.MitarbeiterId == mitarbeiterId && x.StandortId == standortId);

        // ---- Wochentag: Farbe und Kurzname für den Streifen links -------
        string tagFarbe = farben.Wochentag[tag.DayOfWeek];
        string tagSchrift = farben.TagSchrift ?? (IstHell(tagFarbe) ? "#000000" : "#FFFFFF");
        string tagKurz = TagKurzNamen[(int)tag.DayOfWeek];
        string tagName = Datumshilfe.Wochentag(tag);

        // ---- Tagesüberschrift festlegen -----------------------------
        string kopf = Datumshilfe.Anzeige(tag);        // der Wochentag steht links davor (TagName)
        string? feiertagText = null;                  // Name des Feiertags, sonst leer
        string kopfFarbe = KopfFeiertag;
        string kopfSchrift = "#FFFFFF";

        if (feiertage.TryGetValue(tag, out var feiertag))
        {
            feiertagText = feiertag.Name;
            if (!feiertag.IstFrei) { kopfFarbe = KopfBesondererTag; kopfSchrift = "#000000"; }
        }

        // ---- Einträge nach Person und nach Standort sortieren ---------
        // ToLookup = "zu jedem Schlüssel alle passenden Einträge".
        // VBA-Vergleich: ein Dictionary, dessen Werte Collections sind.
        var nachPerson = einsaetzeDesTages
            .Where(e => e.MitarbeiterId != null)
            .ToLookup(e => e.MitarbeiterId!.Value);
        var nachStandort = einsaetzeDesTages
            .Where(e => e.StandortId != null && e.FremdeAbteilung == null)   // Infos anderer Abteilungen nicht
            .ToLookup(e => e.StandortId!.Value);
        // Wer ist heute welchem AV als Gruppe zugeteilt? (für den Tooltip beim AV)
        var nachAv = einsaetzeDesTages
            .Where(e => e.AvMitarbeiterId != null)
            .ToLookup(e => e.AvMitarbeiterId!.Value);
        var nachFahrzeug = einsaetzeDesTages
            .Where(e => e.FahrzeugId != null)
            .ToLookup(e => e.FahrzeugId!.Value);

        // Ist das Fahrzeug dieses Eintrags heute noch bei jemand ANDEREM eingetragen?
        // (Mehrere Zeilen derselben Person mit demselben Fahrzeug sind in Ordnung.)
        // Ergebnis: die Namen der anderen, oder eine leere Liste.
        List<string> AndereMitGleichemFahrzeug(Einsatz e)
        {
            if (e.FahrzeugId == null) return new List<string>();
            return nachFahrzeug[e.FahrzeugId.Value]
                .Where(x => x.Id != e.Id
                            && !(x.MitarbeiterId == e.MitarbeiterId && x.StandortId == e.StandortId))
                .Select(x => x.Name ?? "Info")
                .Distinct()
                .ToList();
        }

        // "Name  –  Fahrzeug" (mehrere Fahrzeuge durch Komma)
        static string MitFahrzeug(string name, IEnumerable<Einsatz> eintraege)
        {
            var fahrzeuge = eintraege.Select(x => x.Fahrzeug)
                                     .Where(f => !string.IsNullOrWhiteSpace(f))
                                     .Distinct().ToList();
            return fahrzeuge.Count == 0 ? name : $"{name}  –  {string.Join(", ", fahrzeuge)}";
        }

        // Tooltip beim AV: ganz oben er selbst (fett), darunter die Leute, die heute
        // ihm zugeteilt sind. "**" am Zeilenanfang = fett (macht PlanSpalte.Tipp daraus).
        string GruppeDesAv(int avId)
        {
            var avEintraege = nachPerson[avId].ToList();
            string kopf = "**" + MitFahrzeug(avEintraege.FirstOrDefault()?.Name ?? "AV", avEintraege);
            var leute = nachAv[avId].Where(x => x.MitarbeiterId != avId).ToList();
            // 1.482 (Meldung 08.12.2026): Steht beim AV selbst in "Gruppe" die Nummer eines anderen (aus Excel,
            // eigentlich andersherum gemeint), gehört dieser andere zu seiner Gruppe.
            foreach (var x in avEintraege.Where(x => x.AvMitarbeiterId is int anderer && anderer != avId))
            {
                var seine = nachPerson[x.AvMitarbeiterId!.Value].ToList();
                if (seine.Count > 0) leute.AddRange(seine.Where(s => !leute.Any(l => l.Id == s.Id)));
                else if (!string.IsNullOrWhiteSpace(x.GruppeAv)) leute.Add(x with { Name = x.GruppeAv, Fahrzeug = null });
            }
            var namen = leute.GroupBy(x => x.Name ?? "?")
                             .Select(g => "• " + MitFahrzeug(g.Key, g))
                             .ToList();
            return namen.Count == 0
                ? kopf + "\nNoch niemand zugeteilt"
                : kopf + "\n" + string.Join("\n", namen);
        }

        // Tooltip über eine Team-Org (Haken "Team", z. B. "Team"): das ganze Team des Tages mit Fahrzeugen
        string? TeamDerOrg(Einsatz? e)
        {
            if (e is not { IstTeam: true, Org: { } org }) return null;
            var namen = einsaetzeDesTages.Where(x => x.MitarbeiterId != null
                                                     && string.Equals(x.Org, org, StringComparison.OrdinalIgnoreCase))
                                         .GroupBy(x => x.Name ?? "?")
                                         .Select(g => "• " + MitFahrzeug(g.Key, g));
            return "**" + org + "-Team\n" + string.Join("\n", namen);
        }

        // Kleine Hilfsfunktion innerhalb der Funktion: erzeugt eine Zeile.
        // "e" darf null sein (Person ohne Eintrag).
        PlanZeile NeueZeile(Zeilenart art, string name, string? nameFarbe, int? mitarbeiterId,
                            string plangruppe, string? zeilenFarbe, string? idNummer,
                            Einsatz? e, bool ersteZeileDerPerson, int laufnummer = 0, int? standortId = null,
                            int? personStandortId = null)
        {
            bool hatBereitschaft = mitarbeiterId != null
                                   && ersteZeileDerPerson
                                   && bereitschaft.Contains((tag, mitarbeiterId.Value));

            // ---- Wie sieht der Name aus? (Excel: bedingte Formatierung C:D) ----
            // Reihenfolge: Grundfarbe -> Org des Eintrags -> Bereitschaft (gewinnt).
            // Infozeile mit Inhalt: etwas kräftiger und "erhöht" (3D-Rand macht das Fenster),
            // damit man sofort sieht, dass an dem Standort etwas los ist. Leer bleibt sie normal.
            bool erhoeht = art == Zeilenart.Info && e != null;
            if (erhoeht)
            {
                nameFarbe = Kraeftiger(nameFarbe);
                zeilenFarbe = Kraeftiger(zeilenFarbe);
            }

            string? nameHintergrund = nameFarbe;
            string? nameSchrift = null;
            bool nameFett = false;                           // Infozeilen sind kursiv, nicht fett (siehe NameKursiv)
            if (e != null)
            {
                if (e.NameHintergrund != null) nameHintergrund = e.NameHintergrund;
                else if (e.IstAbwesend)        nameHintergrund = Blasser(nameFarbe);
                if (e.NameSchrift != null) nameSchrift = e.NameSchrift;
                if (e.NameFett) nameFett = true;
            }
            if (hatBereitschaft)
            {
                nameSchrift = farben.BereitschaftName;
                nameFett = true;
            }

            // ---- Fahrzeug doppelt belegt? --------------------------------
            var andere = e == null ? new List<string>() : AndereMitGleichemFahrzeug(e);
            bool doppelt = andere.Count > 0;

            // ---- Führerschein oder Kran-/Bühnenschein fehlt? (nur Warnung) ----
            var fehlt = e != null && warnungen.TryGetValue(e.Id, out var w) ? w : new List<string>();
            var hinweise = new List<string>();
            if (doppelt) hinweise.Add("Doppelt belegt, auch bei: " + string.Join(", ", andere));
            hinweise.AddRange(fehlt);

            // ---- Hervorhebungen von Hand für diesen Eintrag ---------------
            // TryGetValue: gibt es welche? Sonst eine leere Liste.
            var hv = e != null && hervorhebungen.TryGetValue(e.Id, out var gefunden)
                         ? gefunden
                         : new Dictionary<string, Hervorhebung>();
            Hervorhebung Format(string feld) => hv.TryGetValue(feld, out var h) ? h : Hervorhebung.Keine;

            return new PlanZeile
            {
                Datum = tag,
                TagKopf = kopf,
                TagKopfFarbe = kopfFarbe,
                TagKopfSchrift = kopfSchrift,
                Feiertag = feiertagText,
                TagKurz = tagKurz,
                TagName = tagName,
                TagFarbe = tagFarbe,
                TagSchrift = tagSchrift,
                Art = art,
                MitarbeiterId = mitarbeiterId,
                EinsatzId = e?.Id,                // "?." = nur wenn e nicht null ist
                Abwesend = e?.IstAbwesend == true,
                StandortId = e?.StandortId ?? standortId,
                Laufnummer = laufnummer,
                IstAv = e?.IstAv ?? false,
                IstTeamOrg = e?.IstTeam ?? false,
                Version = e?.Version,
                SerienterminId = e?.SerienterminId,
                UrlaubsantragId = e?.UrlaubsantragId,
                UrlaubBeantragt = e?.UrlaubBeantragt == true,
                Plangruppe = plangruppe,
                ZeilenFarbe = zeilenFarbe,
                Erhoeht = erhoeht,
                Bereitschaft = hatBereitschaft ? Erweiterungen.Dienst.Kurz : "",   // Tagesmarkierung "Dienst" (Erweiterungen/Dienst.cs)
                HatDienst = hatBereitschaft,
                Name = name,
                NameFarbe = nameHintergrund,
                NameSchrift = nameSchrift,
                NameFett = nameFett,
                NameKursiv = art is Zeilenart.Info or Zeilenart.NichtImPlan,   // Info der Orte kursiv
                IdNummer = idNummer,
                Org = e?.Org,
                OrgFarbe = e?.OrgFarbe,
                OrgSchrift = e?.OrgSchrift,
                OrgFett = e?.OrgFett ?? false,
                // Wie in Excel die ID des AV; hat er keine, sein Name
                Gruppe = e?.GruppeAvId ?? e?.GruppeAv,
                AvMitarbeiterId = e?.AvMitarbeiterId,
                GruppeFremd = e?.AvMitarbeiterId is int avFremd && fremdePersonen.ContainsKey(avFremd),
                // Zugeteilt, aber der AV ist heute gar nicht (mehr) AV: orange umranden (Plan/Anordnung.cs)
                // 1.482: nicht beim AV selbst (steht dort die Nummer eines anderen, ist das seine Gruppe, siehe GruppeDesAv)
                OhneAv = e is { AvMitarbeiterId: int zugeteilt, IstAv: false } && zugeteilt != e.MitarbeiterId
                         && !nachPerson[zugeteilt].Any(x => x.IstAv),
                // Maus über "Gruppe": beim Mitarbeiter der Name seines AV,
                // beim AV selbst die Liste seiner Leute an diesem Tag
                GruppeName = e is { IstAv: true, MitarbeiterId: int avId } ? GruppeDesAv(avId) : e?.GruppeAv,
                TeamTipp = TeamDerOrg(e),
                // Maus über "Org" beim Mitarbeiter: die ganze Gruppe seines AV (wie beim AV selbst)
                AvGruppeTipp = e is { IstAv: false, AvMitarbeiterId: int seinAv } && seinAv != e.MitarbeiterId
                               ? GruppeDesAv(seinAv) : null,
                Fahrzeug = e == null ? null : FahrzeugText(e, ausruestung),
                FahrzeugFarbe = doppelt ? farben.Doppelbelegung : e?.FahrzeugFarbe,
                FahrzeugDoppelt = doppelt,
                // rote Schrift bei Doppelbelegung oder fehlender Berechtigung, Erklärung im Tooltip
                FahrzeugSchrift = doppelt ? "#660000" : fehlt.Count > 0 ? "#C00000" : null,   // Nachttest 28.12.2026: #660000 = 5,9 : 1 auf #FF8A8A
                FahrzeugHinweis = hinweise.Count > 0 ? string.Join(Environment.NewLine, hinweise) : null,
                FahrzeugWarnung = fehlt.Count > 0,
                PersonStandortId = personStandortId,
                Taetigkeit = e?.Taetigkeit,
                Ort = e?.Ort,
                OrtLink = e?.OrtLink,
                Hinweis = e?.Hinweis,
                Zeit = e?.Zeit,
                Auftrag = e?.AuftragNr,
                AuftragLink = e?.AuftragLink,
                Produkt = e?.Produkt,
                EingetragenVon = e == null ? null : EingetragenText(e),
                Erledigt = e?.Erledigt,
                ErledigtFarbe = e?.ErledigtFarbe,
                // 1.723 (Bericht Bedienbarkeit, Punkt 12): alte Zeichen lesbar (x weiß auf Rot, i/o schwarz, fett);
                // nur die Anzeige, die Tabelle erledigt_status bleibt, wie sie ist
                ErledigtSchrift = e == null ? null : ErledigtLesbar(e.Erledigt, e.ErledigtFarbe, e.ErledigtSchrift),
                ErledigtFett = (e?.ErledigtFett ?? false) || e?.Erledigt is "x" or "i" or "o",
                ErledigtTipp = e?.NeuPlanenGrund is not { } grund ? null
                             : e.ErledigtNeuPlanen ? $"Neu planen: {grund}" : $"Vorher: neu planen ({grund})",
                Gruende = e?.Gruende,
                OrgFormat = Format("org"),
                GruppeFormat = Format("gruppe"),
                FahrzeugFormat = Format("fahrzeug"),
                TaetigkeitFormat = Format("taetigkeit"),
                OrtFormat = Format("ort"),
                HinweisFormat = Format("hinweis"),
                ZeitFormat = Format("zeit"),
                AuftragFormat = Format("auftrag"),
                ProduktFormat = Format("produkt"),
                EingetragenVonFormat = Format("eingetragen"),
                GruendeFormat = Format("gruende")
            };
        }

        // ---- Tagesüberschrift als eigene Zeile ganz oben ---------------
        // (Das Fenster zeichnet diese Zeile über die ganze Breite.)
        zeilen.Add(new PlanZeile
        {
            Datum = tag,
            TagKopf = kopf,
            TagKopfFarbe = kopfFarbe,
            TagKopfSchrift = kopfSchrift,
            Feiertag = feiertagText,
            TagKurz = tagKurz,
            TagName = tagName,
            TagFarbe = tagFarbe,
            TagSchrift = tagSchrift,
            Art = Zeilenart.Tageskopf
        });

        // ---- Gruppen in fester Reihenfolge ---------------------------
        foreach (var gruppe in plangruppen)
        {
            // Standort-Gruppe: Infozeile(n) ganz oben
            if (gruppe.StandortId != null)
            {
                int standort = gruppe.StandortId.Value;
                var infos = nachStandort[standort].ToList();
                string infoName = "Info " + gruppe.Name;
                int n = 0;
                // 1.285: feste Infozeilen dieser Gruppe zuerst, jede mit ihren Einträgen (gleicher info_titel),
                // ohne Eintrag als leere Zeile mit ihrem Namen. VBA-Vergleich: feste Zeilen mit Überschrift.
                // 1.533: Haken „Infozeile“ aus = keine leeren Infozeilen; Einträge darin stehen trotzdem da (geht nichts verloren)
                var feste = gruppe.Infozeile ? infozeilen.Where(f => f.PlangruppeId == gruppe.Id).ToList() : new();
                foreach (var fest in feste)
                {
                    var passend = infos.Where(x => string.Equals(x.InfoTitel?.Trim(), fest.Name, StringComparison.OrdinalIgnoreCase)).ToList();
                    foreach (var info in passend)
                        zeilen.Add(NeueZeile(Zeilenart.Info, fest.Name, gruppe.Farbe, null, gruppe.Name,
                                             gruppe.Farbe, null, info, false, n++, standort) with { InfoTitelFest = fest.Name });
                    if (passend.Count == 0)
                        zeilen.Add(NeueZeile(Zeilenart.Info, fest.Name, gruppe.Farbe, null, gruppe.Name,
                                             gruppe.Farbe, null, null, false, n++, standort) with { InfoTitelFest = fest.Name });
                    infos.RemoveAll(passend.Contains);
                }
                foreach (var info in infos)
                    zeilen.Add(NeueZeile(Zeilenart.Info,
                                         string.IsNullOrWhiteSpace(info.InfoTitel) ? infoName : info.InfoTitel!,   // eigener Titel
                                         gruppe.Farbe, null, gruppe.Name,
                                         gruppe.Farbe, null, info, false, n++, standort));
                // keine Info da: eine leere Zeile; dazu die "weiteren Zeilen", die man angefordert hat
                int leere = (infos.Count == 0 && feste.Count == 0 && gruppe.Infozeile ? 1 : 0) + Extra(tag, null, standort);
                for (int k = 0; k < leere; k++)
                    zeilen.Add(NeueZeile(Zeilenart.Info, infoName, gruppe.Farbe, null, gruppe.Name,
                                         gruppe.Farbe, null, null, false, n++, standort));
            }

            // Personen dieser Gruppe (Reihenfolge kommt schon richtig aus der Abfrage)
            foreach (var person in personen.Where(p => p.PlangruppeId == gruppe.Id))
            {
                // Eigene Einträge zuerst, dann die der anderen Abteilungen (orange, nur lesen; 1.285)
                var alle = nachPerson[person.MitarbeiterId].OrderBy(e => e.FremdeAbteilung != null).ThenBy(UhrzeitSchluessel).ThenBy(e => e.Reihenfolge).ToList();
                for (int n = 0; n < alle.Count; n++)
                    zeilen.Add(FremdMarkieren(NeueZeile(Zeilenart.Person, person.Name, person.Farbe,
                                         person.MitarbeiterId, gruppe.Name, gruppe.Farbe, person.IdNummer,
                                         alle[n], n == 0, n, personStandortId: person.StandortId), alle[n], false));
                var eigene = alle.Where(e => e.FremdeAbteilung == null).ToList();

                // Leere Zeile(n): werden nur angezeigt, nicht gespeichert. Eine, wenn die
                // Person nichts hat, dazu die "weiteren Zeilen" (Doppelklick auf den Namen).
                int leere = (eigene.Count == 0 ? 1 : 0) + Extra(tag, person.MitarbeiterId, null);
                for (int k = 0; k < leere; k++)
                    zeilen.Add(NeueZeile(Zeilenart.Person, person.Name, person.Farbe,
                                         person.MitarbeiterId, gruppe.Name, gruppe.Farbe, person.IdNummer,
                                         null, alle.Count == 0 && k == 0, alle.Count + k,
                                         personStandortId: person.StandortId));
            }
        }

        // ---- Einträge, die keiner Gruppe zugeordnet werden konnten ----
        var imPlan = personen.Select(p => p.MitarbeiterId).ToHashSet();
        var bekannteStandorte = plangruppen.Where(g => g.StandortId != null)
                                           .Select(g => g.StandortId!.Value).ToHashSet();

        // 1.285: Leute anderer Abteilungen: eigene Gruppe "Andere Abteilungen" ganz unten. Haben sie nur
        // Einträge DORT (z. B. fremder AV eines unserer Leute), stehen sie nur im Gruppen- und Me-Modus.
        foreach (var grp in einsaetzeDesTages.Where(e => e.MitarbeiterId is int m && !imPlan.Contains(m) && fremdePersonen.ContainsKey(m))
                                             .GroupBy(e => e.MitarbeiterId!.Value))
        {
            var fp = fremdePersonen[grp.Key];
            var liste = grp.OrderBy(e => e.FremdeAbteilung != null).ThenBy(UhrzeitSchluessel).ThenBy(e => e.Reihenfolge).ToList();
            bool nurDort = liste.All(e => e.FremdeAbteilung != null);
            string gruppeName = "Abteilung " + (fp.Abteilung ?? "?");
            for (int n = 0; n < liste.Count; n++)
                zeilen.Add(FremdMarkieren(NeueZeile(Zeilenart.Person, fp.Name, "#FFFFFF", fp.Id, gruppeName, "#FFFFFF",
                                                    fp.IdNummer, liste[n], n == 0, n), liste[n], true)
                           with { NurInGruppen = nurDort });
            imPlan.Add(fp.Id);
        }

        foreach (var e in einsaetzeDesTages)
        {
            if (e.FremdeAbteilung != null) continue;   // Einträge anderer Abteilungen nie als "nicht im Plan"
            bool personFehlt   = e.MitarbeiterId != null && !imPlan.Contains(e.MitarbeiterId.Value);
            bool standortFehlt = e.StandortId != null && !bekannteStandorte.Contains(e.StandortId.Value);
            if (personFehlt || standortFehlt)
            {
                string name = (e.Name ?? "Standort " + e.StandortId) + " (nicht im Plan)";
                zeilen.Add(NeueZeile(Zeilenart.NichtImPlan, name, "#FFFFFF", e.MitarbeiterId,
                                     "nicht im Plan", "#FFFFFF", null, e, true));
            }
        }

        return zeilen;
    }

    /// <summary>
    /// 1.285: Zeile mit einem Eintrag einer anderen Abteilung markieren (Name kursiv in der Fremd-Farbe,
    /// nur lesen). personFremd = die Person selbst gehört zu einer anderen Abteilung (dann ist der Name
    /// immer markiert, auch bei Einträgen in unserer Abteilung).
    /// </summary>
    private static PlanZeile FremdMarkieren(PlanZeile z, Einsatz e, bool personFremd) =>
        e.FremdeAbteilung == null && !personFremd ? z
        : z with
        {
            FremdeAbteilung = e.FremdeAbteilung,
            FremdVonId = e.FremdVonId,
            NameFremd = true,
            NameKursiv = true,
            Hinweis = e.FremdeAbteilung == null ? z.Hinweis
                      : $"Abteilung {e.FremdeAbteilung}" + (string.IsNullOrWhiteSpace(z.Hinweis) ? "" : "\n" + z.Hinweis)
        };

    /// <summary>"Eingetragen von" in zwei Zeilen: Name, darunter Datum und Uhrzeit.</summary>
    private static string? EingetragenText(Einsatz e)
    {
        string? wann = e.EingetragenAm == null ? null : Datumshilfe.KurzMitZeit(e.EingetragenAm.Value);
        if (e.EingetragenVon == null) return wann;
        if (wann == null) return e.EingetragenVon;
        return e.EingetragenVon + Environment.NewLine + wann;
    }

    /// <summary>Liest die Farben aus der Tabelle einstellung. Fehlt ein Wert, gilt der Standard.</summary>
    private static Farben FarbenAusEinstellungen(Dictionary<string, string?> werte)
    {
        string Wert(string schluessel, string standard) =>
            werte.TryGetValue(schluessel, out var w) && !string.IsNullOrWhiteSpace(w) ? w.Trim() : standard;

        var wochentag = Wochentagsfarben.ToDictionary(p => p.Key, p => Wert(p.Value.Schluessel, p.Value.Farbe));
        return new Farben(wochentag,
                          Wert("farbe_bereitschaft_name", "#9E0000"),
                          Wert("farbe_doppelbelegung", "#FF8A8A"),
                          werte.TryGetValue("farbe_tag_schrift", out var ts) && !string.IsNullOrWhiteSpace(ts) ? ts.Trim() : null);
    }

    // -----------------------------------------------------------------
    //  Kleine Farbrechnungen. Farben sind Text "#RRGGBB":
    //  RR, GG, BB = Rot, Grün, Blau als Hex-Zahl von 00 bis FF.
    //  VBA-Vergleich: RGB(r, g, b) und die Umkehrung davon.
    // -----------------------------------------------------------------
    private static bool LiesFarbe(string? text, out int r, out int g, out int b)
    {
        r = g = b = 0;
        if (text == null || text.Length != 7 || text[0] != '#') return false;
        return int.TryParse(text.AsSpan(1, 2), System.Globalization.NumberStyles.HexNumber, null, out r)
            && int.TryParse(text.AsSpan(3, 2), System.Globalization.NumberStyles.HexNumber, null, out g)
            && int.TryParse(text.AsSpan(5, 2), System.Globalization.NumberStyles.HexNumber, null, out b);
    }

    /// <summary>Ist die Farbe so hell, dass schwarze Schrift besser lesbar ist?</summary>
    private static bool IstHell(string farbe) =>
        LiesFarbe(farbe, out int r, out int g, out int b) && (0.299 * r + 0.587 * g + 0.114 * b) > 150;

    /// <summary>Macht eine Farbe blasser (halb mit Weiß gemischt), z. B. für Abwesende.</summary>
    private static string? Blasser(string? farbe)
    {
        if (!LiesFarbe(farbe, out int r, out int g, out int b)) return "#F2F2F2";
        static int Halb(int wert) => wert + (255 - wert) * 3 / 5;
        return $"#{Halb(r):X2}{Halb(g):X2}{Halb(b):X2}";
    }

    /// <summary>
    /// Macht eine Farbe kräftiger, ohne sie "schmutzig" zu machen: Farbton und
    /// Sättigung bleiben, nur die Helligkeit geht etwas zurück. So liegt z. B.
    /// das Blau der Infozeile Westbrück (#DDEBF7) zwischen dem Zeilenblau und
    /// dem Blau der Fahrzeuge (#BDD7EE). Grau mischen (wie vorher) machte sie trüb.
    /// VBA-Vergleich: in Excel bei "Designfarben" eine Stufe dunkler wählen.
    /// </summary>
    internal static string? Kraeftiger(string? farbe)
    {
        if (!LiesFarbe(farbe, out int r, out int g, out int b)) return "#E0E0E0";

        // 1) RGB -> HSL (Farbton h, Sättigung s, Helligkeit l, alles 0..1)
        double rr = r / 255.0, gg = g / 255.0, bb = b / 255.0;
        double max = Math.Max(rr, Math.Max(gg, bb)), min = Math.Min(rr, Math.Min(gg, bb));
        double l = (max + min) / 2, h = 0, s = 0;
        if (max > min)
        {
            double d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == rr)      h = (gg - bb) / d + (gg < bb ? 6 : 0);
            else if (max == gg) h = (bb - rr) / d + 2;
            else                h = (rr - gg) / d + 4;
            h /= 6;
        }

        // 2) Helligkeit um 7 Punkte senken (z. B. 92 % -> 85 %). 1.213 (Wunsch): vorher 5, "einen Tick kräftiger"
        l = Math.Max(0, l - 0.07);

        // 3) HSL -> RGB zurück
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
        static double Kanal(double p, double q, double t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            if (t < 1.0 / 6) return p + (q - p) * 6 * t;
            if (t < 1.0 / 2) return q;
            if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
            return p;
        }
        int R = (int)Math.Round(Kanal(p, q, h + 1.0 / 3) * 255);
        int G = (int)Math.Round(Kanal(p, q, h) * 255);
        int B = (int)Math.Round(Kanal(p, q, h - 1.0 / 3) * 255);
        return $"#{R:X2}{G:X2}{B:X2}";
    }

    /// <summary>Fahrzeug und darunter die Anhänger/Geräte, je in einer eigenen Zeile.</summary>
    /// <summary>
    /// 1.723 (Bericht Bedienbarkeit, Punkt 12): Schriftfarbe der Spalte Erledigt so wählen, dass sie auf dem
    /// Hintergrund lesbar ist. „x“ immer weiß (auf Rot), „i“ und „o“ schwarz; sonst die eingestellte Farbe, außer
    /// sie hebt sich kaum ab (Kontrast unter 3), dann schwarz oder weiß, je nachdem, was besser passt.
    /// VBA-Vergleich: If Font.Color = Interior.Color Then Font.Color = vbBlack.
    /// </summary>
    internal static string? ErledigtLesbar(string? symbol, string? hintergrund, string? schrift)
    {
        if (symbol == "x") return "#FFFFFF";
        if (symbol is "i" or "o") return "#000000";
        if (Leuchte(hintergrund) is not double lh) return schrift;
        double ls = Leuchte(schrift) ?? 0;   // keine Farbe = schwarz
        double kontrast = (Math.Max(lh, ls) + 0.05) / (Math.Min(lh, ls) + 0.05);
        if (kontrast >= 3) return schrift;
        return (lh + 0.05) / 0.05 >= 1.05 / (lh + 0.05) ? "#000000" : "#FFFFFF";
    }

    /// <summary>Relative Leuchtdichte einer Farbe „#RRGGBB“ (wie in den Barrierefreiheits-Regeln), null = keine Farbe.</summary>
    private static double? Leuchte(string? farbe)
    {
        if (farbe is not { Length: 7 } || farbe[0] != '#' || !int.TryParse(farbe.AsSpan(1), System.Globalization.NumberStyles.HexNumber, null, out int w)) return null;
        static double K(int v) { double x = v / 255.0; return x <= 0.03928 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4); }
        return 0.2126 * K((w >> 16) & 255) + 0.7152 * K((w >> 8) & 255) + 0.0722 * K(w & 255);
    }

    private static string? FahrzeugText(Einsatz e, Dictionary<int, List<string>> ausruestung)
    {
        var teile = new List<string>();
        if (!string.IsNullOrWhiteSpace(e.Fahrzeug)) teile.Add(e.Fahrzeug);
        if (ausruestung.TryGetValue(e.Id, out var geraete))
            teile.AddRange(geraete.Select(g => "+ " + g));
        return teile.Count == 0 ? null : string.Join(Environment.NewLine, teile);
    }
}
