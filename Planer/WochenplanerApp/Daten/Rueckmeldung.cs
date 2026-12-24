// =====================================================================
//  Rueckmeldung.cs – fehlt bei einem Eintrag die Rückmeldung? (1.671)
// =====================================================================
//  Wunsch 24.12.2026: Wer einen Auftrag gemacht hat, meldet am selben Tag
//  in der Spalte „Erledigt“ zurück (Tag erledigt, nicht möglich …).
//  Fehlt das ab dem nächsten Arbeitstag, wird die Zelle hellrot – für alle.
//  Beim Verantwortlichen (der zugeteilte AV, sonst die Person selbst)
//  kommt ein roter Rand dazu, und die Zelle blinkt:
//    1. Arbeitstag danach langsam (1 s), 2. Tag 0,5 s, ab dem 3. Tag schnell.
//  Gilt erst ab einem Stichtag (Einstellung rueckmeldung_ab), ältere
//  Einträge bleiben, wie sie sind. Leer = ganz aus.
//
//  Diese Klasse rechnet nur (kein WPF, keine Datenbank) und lässt sich
//  deshalb ohne Fenster prüfen (WochenplanerTests/RueckmeldungTests.cs).
//  VBA-Vergleich: ein Modul mit Functions, die eine bedingte Formatierung
//  ausrechnen.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

public static class Rueckmeldung
{
    /// <summary>Schlüssel der Einstellung: ab welchem Tag die Rückmeldung Pflicht ist (TT.MM.JJJJ oder JJJJ-MM-TT, leer = aus).</summary>
    public const string StichtagSchluessel = "rueckmeldung_ab";

    /// <summary>Recht: eigenen Status und Grund in der eigenen Zeile setzen, auch ohne Recht „planen“.</summary>
    public const string RechtEigenerStatus = "eigenen_status";

    /// <summary>Hellrot wie die bedingte Formatierung „Schlecht“ in Excel.</summary>
    public const string FarbeFehlt = "#FFC7CE";
    public const string SchriftFehlt = "#9C0006";

    /// <summary>
    /// Plugins können sagen, dass ein Eintrag auch ohne Auftragsnummer eine Rückmeldung braucht
    /// (z. B. eine Nummer im Text). Wird beim Laden des Plans gefragt, Fehler zählen als „nein“.
    /// </summary>
    public static Func<PlanZeileDaten, bool>? ZusatzPflicht { get; set; }

    /// <summary>Was die Rechnung von einem Eintrag braucht (ohne WPF und ohne PlanZeile).</summary>
    public record PlanZeileDaten(DateOnly Datum, int? MitarbeiterId, int? AvMitarbeiterId, string? Auftrag,
                                 string? Taetigkeit, string? Hinweis, string? Org);

    /// <summary>Stichtag aus dem Einstellungswert lesen (TT.MM.JJJJ oder JJJJ-MM-TT); sonst null = aus.</summary>
    public static DateOnly? Ab(string? wert)
    {
        wert = wert?.Trim();
        if (string.IsNullOrEmpty(wert)) return null;
        foreach (var format in new[] { "dd.MM.yyyy", "d.M.yyyy", "yyyy-MM-dd" })
            if (DateOnly.TryParseExact(wert, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)) return d;
        return null;
    }

    /// <summary>
    /// Wer muss zurückmelden? Der zugeteilte AV, sonst die Person selbst.
    /// Zeilen, die einem anderen AV zugeteilt sind, brauchen keine eigene Rückmeldung (das macht ihr AV).
    /// </summary>
    public static int? Verantwortlich(int? mitarbeiterId, int? avMitarbeiterId) => avMitarbeiterId ?? mitarbeiterId;

    /// <summary>
    /// Braucht dieser Eintrag eine Rückmeldung? Ja, wenn
    ///   * ein Stichtag gesetzt ist und der Eintrag an oder nach ihm liegt,
    ///   * er eine Auftragsnummer hat (oder ein Plugin ihn meldet),
    ///   * und er nicht einem ANDEREN AV zugeteilt ist (dann meldet der AV in seiner Zeile).
    /// Ob schon etwas zurückgemeldet wurde, prüft <see cref="Stufe"/>.
    /// </summary>
    public static bool Pflicht(PlanZeileDaten z, DateOnly? ab)
    {
        if (ab is not { } stichtag || z.Datum < stichtag || z.MitarbeiterId == null) return false;
        if (z.AvMitarbeiterId != null && z.AvMitarbeiterId != z.MitarbeiterId) return false;
        if (!string.IsNullOrWhiteSpace(z.Auftrag)) return true;
        try { return ZusatzPflicht?.Invoke(z) == true; }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
    }

    /// <summary>
    /// Wie dringend? 0 = (noch) nicht fällig, 1 = erster Arbeitstag danach, 2 = zweiter, 3 = ab dem dritten.
    /// Samstag und Sonntag zählen nicht mit (Freitag vergessen = Montag Stufe 1).
    /// </summary>
    public static int Stufe(DateOnly datum, DateOnly heute, bool schonGemeldet)
    {
        if (schonGemeldet || heute <= datum) return 0;
        int tage = 0;
        for (var t = datum.AddDays(1); t <= heute && tage < 3; t = t.AddDays(1))
            if (t.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday)) tage++;
        return tage;   // z. B. Freitag eingetragen, heute Samstag = 0 (noch nichts fällig)
    }

    /// <summary>Blinktakt der Stufe (halbe Periode = so lange an, so lange aus).</summary>
    public static TimeSpan Takt(int stufe) => stufe switch
    {
        1 => TimeSpan.FromSeconds(1),
        2 => TimeSpan.FromSeconds(0.5),
        _ => TimeSpan.FromSeconds(0.2),
    };

    // -----------------------------------------------------------------
    //  1.672 (Anwender 24.12.2026): Reihenfolge im kurzen Menü der Spalte Erledigt
    //    ✔ Tag erledigt
    //        o  Tag erledigt, mit Problemen        (darunter, eingerückt)
    //    ✕ nicht möglich                            (✕ fett)
    //        ✕  neu planen (ausgefallen)           (darunter, mit Kreuz)
    //        ✕  neu planen (nicht fertig)
    //    Termin✓  (wurde neu eingeplant)
    //    ➽ Fertige (Auftrag nach Fertige)
    //    fertig, abgerechnet
    //    alles andere wie in den Grunddaten sortiert
    //  „neu eingeplant“ (aus 1.671) und „in Fertige“ erscheinen nicht mehr.
    //  VBA-Vergleich: ein Select Case, das jedem Zeichen eine Gruppe gibt.
    // -----------------------------------------------------------------

    /// <summary>Ein Platz im Menü: Text wie in der Auswahlliste, Gruppe (0 = oben), darunter = eingerückt, Zeichen + Text zur Anzeige.</summary>
    public record MenuePlatz(string Text, int Gruppe, bool Darunter, string Zeichen, string? Erklaerung);

    /// <summary>Zeichen, die im Menü nicht mehr angeboten werden (in alten Einträgen bleiben sie stehen).</summary>
    public static readonly string[] NichtImMenue = { "neu eingeplant", "in Fertige" };

    /// <summary>Die Stufen in der Menü-Reihenfolge (texte = Listentexte wie „neu planen (ausgefallen)“, mit Beschreibung).</summary>
    public static List<MenuePlatz> MenueOrdnung(IEnumerable<(string Text, string? Erklaerung)> texte)
    {
        var liste = new List<MenuePlatz>();
        foreach (var (text, erklaerung) in texte)
        {
            if (NichtImMenue.Contains(text, StringComparer.OrdinalIgnoreCase)) continue;
            string? grund = PlanerDatenbank.NeuPlanenGrundAus(text);
            liste.Add(text switch
            {
                "✔" => new MenuePlatz(text, 0, false, "✔", erklaerung ?? "Tag erledigt"),
                "o" => new MenuePlatz(text, 0, true, "o", "Tag erledigt, mit Problemen"),
                "✕" => new MenuePlatz(text, 1, false, "✕", erklaerung ?? "nicht möglich"),
                _ when grund != null => new MenuePlatz(text, 1, true, "✕", text),
                "Termin✓" => new MenuePlatz(text, 2, false, text, "wurde neu eingeplant"),
                "➽ Fertige" => new MenuePlatz(text, 3, false, text, "Auftrag nach Fertige"),
                "fertig" or "abgerechnet" => new MenuePlatz(text, 4, false, text, erklaerung),
                _ => new MenuePlatz(text, 5, false, text, erklaerung),
            });
        }
        // stabil sortieren: innerhalb einer Gruppe bleibt die Reihenfolge der Grunddaten (o nach ✔, neu planen nach ✕)
        return liste.Select((p, i) => (p, i)).OrderBy(x => x.p.Gruppe).ThenBy(x => x.p.Darunter).ThenBy(x => x.i).Select(x => x.p).ToList();
    }

    /// <summary>
    /// Was darf setzen, wer nur die EIGENE Zeile darf (Recht eigenen_status)? Die Gruppen ✔ und ✕ und „➽ Fertige“
    /// (der Monteur schiebt den Auftrag selbst nach Fertige, Anwender 24.12.2026).
    /// </summary>
    public static bool EigeneDarf(string text) =>
        text is "✔" or "o" or "✕" or "➽ Fertige" || PlanerDatenbank.NeuPlanenGrundAus(text) != null;

    /// <summary>
    /// Stufen, die für den ganzen Auftrag gelten (Anwender 24.12.2026: „fertig und Aufmaß gilt für das ganze“).
    /// Wird eine davon gesetzt, bekommen die anderen Einträge desselben Auftrags am selben Tag, die noch leer
    /// sind (z. B. ein zweiter AV), sie auch.
    /// </summary>
    public static bool GiltFuerGanzenAuftrag(string text) => text is "fertig" or "abgerechnet" or "➽ Fertige";

    /// <summary>Gehören zwei Einträge zum selben Auftrag? Gleiche Nummer in der Spalte Auftrag (ohne Leerzeichen, Groß/klein egal).</summary>
    public static bool GleicherAuftrag(string? a, string? b) =>
        !string.IsNullOrWhiteSpace(a) && string.Equals(a.Trim(), b?.Trim(), StringComparison.OrdinalIgnoreCase);

    /// <summary>Tooltip-Text der leeren Erledigt-Zelle.</summary>
    public static string Hinweis(int stufe, bool ichBinDran) =>
        "Rückmeldung fehlt" + (stufe >= 3 ? " seit 3 Arbeitstagen oder länger" : stufe == 2 ? " seit 2 Arbeitstagen" : "") +
        (ichBinDran ? ".\nRechtsklick oder Doppelklick hier zum Zurückmelden." : ".");
}
