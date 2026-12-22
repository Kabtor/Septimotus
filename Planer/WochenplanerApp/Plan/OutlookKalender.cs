// =====================================================================
//  OutlookKalender.cs – was soll im Outlook-Kalender eines Mitarbeiters
//  stehen, und was muss dafür geändert werden? (1.303, ohne Outlook)
// =====================================================================
//  Wunsch 04.12.2026 (früher wurden einige Mitarbeiter über Outlook
//  geplant): Die Planer-Termine erscheinen im Outlook-Kalender.
//   * Nur Planer -> Outlook. Der Plan gewinnt immer: wird ein Termin in
//     Outlook versehentlich verschoben oder geändert, setzt der nächste
//     Abgleich ihn still zurück (keine Meldung, Wunsch Anwender).
//   * Abwesend (Urlaub, Krank ...) steht nur als "Abwesend" drin.
//   * Jeder Outlook-Termin trägt unsichtbar die Nummer des Eintrags
//     (WochenplanerId) und einen Stand (Prüfsumme aller Felder). Daran
//     erkennt der Abgleich ihn wieder, auch wenn er verschoben wurde.
//  Diese Datei kennt kein Outlook: sie rechnet nur "Soll" und "Schritte".
//  So lässt sie sich testen. Das Schreiben in Outlook steht in
//  Oberflaeche/HauptFenster.OutlookKalender.cs.
//  VBA-Vergleich: zwei Listen vergleichen (SVERWEIS) und daraus eine
//  Liste "neu / ändern / löschen" machen.
// =====================================================================

using System.Security.Cryptography;
using System.Text;

namespace Wochenplaner.Plan;

/// <summary>So soll ein Termin im Outlook-Kalender aussehen.</summary>
public sealed record KalenderSoll(int EinsatzId, DateOnly Tag, string Betreff, string Ort, string Text,
                                  TimeSpan? Von, TimeSpan? Bis, bool Abwesend, int? Erinnerung = null)
{
    public bool Ganztag => Von == null || Bis == null;
    public DateTime Start => Tag.ToDateTime(TimeOnly.MinValue) + (Ganztag ? TimeSpan.Zero : Von!.Value);
    public DateTime Ende => Ganztag ? Tag.AddDays(1).ToDateTime(TimeOnly.MinValue) : Tag.ToDateTime(TimeOnly.MinValue) + Bis!.Value;

    /// <summary>Prüfsumme über alles, was in Outlook landet (ändert sich etwas im Plan, ändert sie sich).</summary>
    public string Stand
    {
        get
        {
            string alles = $"{EinsatzId}|{Start:yyyyMMddHHmm}|{Ende:yyyyMMddHHmm}|{Ganztag}|{Betreff}|{Ort}|{Text}|{Abwesend}"
                           + (Erinnerung is int min ? "|Erinnerung" + min : "");   // 1.608/1.609: ohne Erinnerung wie bisher, alte Termine bleiben unangetastet
            return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(alles)))[..16];
        }
    }
}

/// <summary>So steht ein (vom Planer angelegter) Termin gerade in Outlook.</summary>
public sealed record KalenderIst(string EntryId, int? EinsatzId, string? Stand, DateTime Start, DateTime Ende,
                                 bool Ganztag, string Betreff, string Ort);

public enum KalenderArt { Neu, Aendern, Loeschen }

/// <summary>Ein Schritt für den Abgleich: neu anlegen, ändern (EntryId + Soll) oder löschen (EntryId).</summary>
public sealed record KalenderSchritt(KalenderArt Art, KalenderSoll? Soll, string? EntryId);

public static class OutlookKalender
{
    /// <summary>
    /// 1.609: Auswahl "Erinnerung" wie in Outlook (Minuten vorher, Text). Standard 18 Stunden (Anwender 18.12.2026).
    /// </summary>
    public static readonly IReadOnlyList<(int Minuten, string Text)> ErinnerungsListe = new[]
    {
        (0, "0 Minuten"), (5, "5 Minuten"), (10, "10 Minuten"), (15, "15 Minuten"), (30, "30 Minuten"),
        (60, "1 Stunde"), (120, "2 Stunden"), (180, "3 Stunden"), (240, "4 Stunden"), (300, "5 Stunden"),
        (360, "6 Stunden"), (420, "7 Stunden"), (480, "8 Stunden"), (540, "9 Stunden"), (600, "10 Stunden"),
        (660, "11 Stunden"), (720, "0,5 Tage"), (1080, "18 Stunden"), (1440, "1 Tag"), (2880, "2 Tage"),
        (4320, "3 Tage"), (5760, "4 Tage"), (10080, "1 Woche"), (20160, "2 Wochen"),
    };

    /// <summary>1.609: Standard-Erinnerung in Minuten (18 Stunden vorher).</summary>
    public const int ErinnerungStandard = 1080;

    /// <summary>Text zu Minuten ("18 Stunden"), auch für Werte außerhalb der Liste.</summary>
    public static string ErinnerungText(int minuten) =>
        ErinnerungsListe.FirstOrDefault(e => e.Minuten == minuten).Text ?? $"{minuten} Minuten";

    /// <summary>Wert für Spalte outlook_kalender.an: 1 = ohne Erinnerung, 100 + Minuten = mit.
    /// VBA-Vergleich: wie zwei Angaben in einer Zelle, z. B. 100 + Minuten statt eigener Spalte.</summary>
    public static int StufeAusErinnerung(int? minuten) => minuten is int m ? 100 + Math.Clamp(m, 0, 20160) : 1;

    /// <summary>Umkehrung: Minuten vorher oder null (ohne). 2 = so hat 1.608 "mit Erinnerung" gespeichert.</summary>
    public static int? ErinnerungAusStufe(int stufe) => stufe >= 100 ? stufe - 100 : stufe == 2 ? ErinnerungStandard : null;

    /// <summary>Kategorie, an der die Planer-Termine in Outlook zu erkennen sind.</summary>
    public const string Kategorie = "Wochenplaner";

    /// <summary>
    /// Soll-Termine einer Person von "von" bis "bis" (je einschließlich) aus den Zeilen des Plans.
    /// Die Zeilen müssen OHNE Urlaubsrecht geladen sein (dann steht Urlaub/Krank als "Abwesend" drin
    /// und beantragter Urlaub gar nicht). Eigene Outlook-Zeilen und Leerzeilen zählen nicht.
    /// </summary>
    public static List<KalenderSoll> SollAus(IReadOnlyList<PlanZeile> zeilen, int personId, DateOnly von, DateOnly bis, int? erinnerung = null)
    {
        var liste = new List<KalenderSoll>();
        var eintraege = zeilen.Where(z => z.MitarbeiterId == personId && z.EinsatzId != null && !z.IstOutlook && !z.UrlaubBeantragt
                                          && z.Datum >= von && z.Datum <= bis && z.Art != Zeilenart.Tageskopf)
                              .GroupBy(z => z.EinsatzId).Select(g => g.First());
        foreach (var z in eintraege)
        {
            string org = ErsteZeile(z.Org);
            var zeit = Zeittext.Erkennen(z.Zeit);
            // Abwesend (auch Urlaub/Krank, die Nicht-Steuerer nur als "Abwesend" sehen): nur dieses Wort
            if (org.Equals("Abwesend", StringComparison.OrdinalIgnoreCase))
            {
                liste.Add(new KalenderSoll(z.EinsatzId!.Value, z.Datum, "Abwesend", "", Fusszeile, zeit?.Von, zeit?.Bis, true, erinnerung));
                continue;
            }
            var (av, leute) = Team(zeilen, z);
            var kopf = new StringBuilder(org);
            if (av != null) kopf.Append(' ').Append(av);
            if (leute.Count > 0) kopf.Append(av != null ? " + " : " ").Append(string.Join(", ", leute));
            string taetigkeit = ErsteZeile(z.Taetigkeit);
            string betreff = kopf.Length > 0 && taetigkeit.Length > 0 ? $"{kopf} – {taetigkeit}"
                           : kopf.Length > 0 ? kopf.ToString() : taetigkeit.Length > 0 ? taetigkeit : "Planer-Eintrag";
            var text = new StringBuilder();
            void Zeile(string name, string? wert)
            {
                if (!string.IsNullOrWhiteSpace(wert)) text.Append(name).Append(": ").AppendLine(wert.Trim().Replace("\n", "\r\n"));
            }
            Zeile("Org", z.Org); Zeile("Tätigkeit", z.Taetigkeit); Zeile("Ort", z.Ort); Zeile("Hinweis", z.Hinweis);
            Zeile("Zeit", z.Zeit); Zeile("Fahrzeug", z.Fahrzeug?.Replace("\n", ", ")); Zeile("Auftrag", z.Auftrag);
            if (av != null || leute.Count > 0) Zeile("Team", (av != null ? av + " (AV)" + (leute.Count > 0 ? ", " : "") : "") + string.Join(", ", leute));
            LinksAnhaengen(text, z);
            text.AppendLine().Append(Fusszeile);
            liste.Add(new KalenderSoll(z.EinsatzId!.Value, z.Datum, betreff, ErsteZeile(z.Ort), text.ToString(), zeit?.Von, zeit?.Bis, z.Abwesend, erinnerung));
        }
        return liste;
    }

    private const string Fusszeile = "Vom Wochenplaner eingetragen. Bitte im Planer ändern: Änderungen hier werden beim nächsten Abgleich überschrieben.";

    /// <summary>Team des Tages: bei Zugeteilten (AV, andere Leute), beim AV (null, seine Leute). Wie die Karte im My-Planer.</summary>
    public static (string? Av, List<string> Leute) Team(IReadOnlyList<PlanZeile> zeilen, PlanZeile z)
    {
        if (z.MitarbeiterId is not int ich) return (null, new());
        int? av = z.IstAv ? ich : z.AvMitarbeiterId;
        if (av is not int avId) return (null, new());
        var leute = zeilen.Where(x => x.Datum == z.Datum && x.EinsatzId != null && x.AvMitarbeiterId == avId
                                      && x.MitarbeiterId != ich && x.MitarbeiterId != avId)
                          .Select(x => x.Name).Distinct().ToList();
        if (z.IstAv) return (null, leute);
        string? name = zeilen.FirstOrDefault(x => x.MitarbeiterId == avId && x.Datum == z.Datum)?.Name
                       ?? zeilen.FirstOrDefault(x => x.MitarbeiterId == avId)?.Name;
        return (name, leute);
    }

    /// <summary>
    /// Was ist zu tun, damit Outlook (ist) wie der Plan (soll) aussieht?
    ///  * Soll ohne Outlook-Termin: neu.
    ///  * Outlook-Termin mit anderem Stand oder verschoben/geändert: ändern (setzt still zurück).
    ///  * Doppelte zur selben Nummer und Termine ohne passenden Eintrag: löschen.
    /// ist enthält nur Termine mit der Kategorie Wochenplaner (Vergangenheit wird nicht angefasst).
    /// </summary>
    public static List<KalenderSchritt> Abgleichen(IReadOnlyList<KalenderSoll> soll, IReadOnlyList<KalenderIst> ist)
    {
        var schritte = new List<KalenderSchritt>();
        var nachId = ist.Where(i => i.EinsatzId != null).GroupBy(i => i.EinsatzId!.Value).ToDictionary(g => g.Key, g => g.ToList());
        var sollIds = soll.Select(s => s.EinsatzId).ToHashSet();
        foreach (var s in soll)
        {
            if (!nachId.TryGetValue(s.EinsatzId, out var da)) { schritte.Add(new(KalenderArt.Neu, s, null)); continue; }
            var erster = da[0];
            foreach (var doppelt in da.Skip(1)) schritte.Add(new(KalenderArt.Loeschen, null, doppelt.EntryId));
            bool gleich = erster.Stand == s.Stand && erster.Ganztag == s.Ganztag && erster.Start == s.Start && erster.Ende == s.Ende
                          && erster.Betreff == s.Betreff && erster.Ort == s.Ort;
            if (!gleich) schritte.Add(new(KalenderArt.Aendern, s, erster.EntryId));
        }
        // Eintrag gelöscht, zu einer anderen Person verschoben oder aus dem Zeitraum: Termin weg
        foreach (var i in ist)
            if (i.EinsatzId == null || !sollIds.Contains(i.EinsatzId.Value)) schritte.Add(new(KalenderArt.Loeschen, null, i.EntryId));
        return schritte;
    }

    /// <summary>
    /// 1.636 (Anwender 22.12.2026): Die Links des Eintrags kommen mit in den Termin, damit man sie
    /// in Outlook (PC und Handy) anklicken kann. Outlook macht Web-, Mail- und tel:-Adressen im
    /// Text von selbst zu Links. Nur Web, Telefon und Mail: Ordner auf dem PC nützen dort nichts.
    /// Reihenfolge: Ort-Link, Auftrag-Link, dann Links mitten im Text (Tätigkeit, Ort, Hinweis …).
    /// VBA-Vergleich: wie .Body = .Body &amp; vbCrLf &amp; "Ort-Link: " &amp; link.
    /// </summary>
    internal static void LinksAnhaengen(StringBuilder text, PlanZeile z)
    {
        var schonDa = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var zeilen = new List<string>();
        void Link(string name, string? adresse)
        {
            adresse = adresse?.Trim();
            if (!Wochenplaner.Daten.QrCode.FuersHandy(adresse) || !schonDa.Add(adresse!)) return;
            zeilen.Add(name + ": " + adresse);
        }
        Link("Ort-Link", z.OrtLink);
        Link("Auftrag-Link", z.AuftragLink);
        foreach (var (spalte, format) in new[] { ("Tätigkeit", z.TaetigkeitFormat), ("Ort", z.OrtFormat), ("Hinweis", z.HinweisFormat),
                                                 ("Auftrag", z.AuftragFormat), ("Produkt", z.ProduktFormat) })
        {
            if (format.Html == null) continue;
            foreach (var a in Wochenplaner.Daten.Textformat.Lesen(format.Html))
                if (a.Link != null) Link($"Link ({spalte} „{a.Text.Trim()}“)", a.Link);
        }
        if (zeilen.Count == 0) return;
        text.AppendLine();
        foreach (var zeile in zeilen) text.AppendLine(zeile);
    }

    private static string ErsteZeile(string? text) => Wochenplaner.Daten.Texte.ErsteZeile(text) ?? "";
}
