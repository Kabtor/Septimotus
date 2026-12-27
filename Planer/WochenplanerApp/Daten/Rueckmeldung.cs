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

    /// <summary>1.680: Farben der neuen Auswahl und der vorgegebene Starttermin (Anwender 24.12.2026).</summary>
    public const string Gruen = "#00AB4E";   // 1.722: eine Spur dunkler, weißer Haken braucht Kontrast 3
    public const string Dunkelgruen = "#00602B";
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
            if (IstArbeitstag(t)) tage++;
        return tage;   // z. B. Freitag eingetragen, heute Samstag = 0 (noch nichts fällig)
    }

    /// <summary>
    /// 1.710 (Anwender 26.12.2026): „über drei Tage fällig“ = mehr als 3 Arbeitstage nach dem Eintrag
    /// (Sa/So zählen nicht). Liefert den letzten Tag, der heute schon so lange offen ist.
    /// Beispiel: heute Freitag -> Montag derselben Woche (Di, Mi, Do, Fr = 4 Arbeitstage danach).
    /// </summary>
    public static DateOnly UeberfaelligBis(DateOnly heute, int tage = 3)
    {
        int n = 0;
        for (var t = heute; ; t = t.AddDays(-1))
            if (IstArbeitstag(t) && ++n > tage) return t.AddDays(-1);
    }

    /// <summary>
    /// Freie Feiertage (setzt das Hauptfenster aus der Tabelle Feiertage, z. B. 25./26.12.). Ohne Angabe zählen nur
    /// Sa/So als frei. Live-Test 27.12.2026: Der 21.12. war schon rot, obwohl die Feiertage dazwischen lagen.
    /// VBA-Vergleich: wie NETWORKDAYS mit der Liste der Feiertage als drittem Argument.
    /// </summary>
    public static Func<DateOnly, bool>? FreierFeiertag { get; set; }

    /// <summary>Mo–Fr und kein freier Feiertag.</summary>
    public static bool IstArbeitstag(DateOnly t)
    {
        if (t.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday) return false;
        try { return FreierFeiertag?.Invoke(t) != true; }
        catch (Exception) { return true; }   // Datenbank gerade nicht da: wie bisher nur Sa/So
    }

    /// <summary>Blinktakt der Stufe (halbe Periode = so lange an, so lange aus).</summary>
    public static TimeSpan Takt(int stufe) => stufe switch
    {
        1 => TimeSpan.FromSeconds(1),
        2 => TimeSpan.FromSeconds(0.5),
        _ => TimeSpan.FromSeconds(0.2),
    };

    // -----------------------------------------------------------------
    //  1.680 (Anwender 24.12.2026): Auswahl im kurzen Menü der Spalte Erledigt
    //  Einträge AB dem Stichtag bekommen nur die neue Auswahl:
    //    ✔  Tag erledigt
    //        ✔! Tag erledigt mit Problemen        (darunter, eingerückt)
    //    ✕  nicht möglich
    //        neu planen (ausgefallen)           (darunter)
    //        neu planen (nicht fertig)
    //    Termin✓   wurde neu eingeplant
    //    ➽ Fertige Auftrag nach Fertige
    //    abgerechnet
    //  Einträge VOR dem Stichtag bekommen die alte Auswahl (ohne die neuen
    //  Zeichen), so wie sie in den Grunddaten sortiert ist.
    //  VBA-Vergleich: ein Select Case, das jedem Zeichen seinen Platz gibt.
    // -----------------------------------------------------------------

    /// <summary>Ein Platz im Menü: Text wie in der Auswahlliste, Gruppe (0 = oben), darunter = eingerückt, Zeichen und Erklärung.</summary>
    public record MenuePlatz(string Text, int Gruppe, bool Darunter, string Zeichen, string? Erklaerung);

    /// <summary>Die neue Auswahl in dieser Reihenfolge: (Listentext, Gruppe, darunter, Erklärung).</summary>
    public static readonly (string Text, int Gruppe, bool Darunter, string Erklaerung)[] NeueAuswahl =
    {
        // 1.681: Texte nach des Anwenders Liste vom 25.12.2026
        ("✔", 0, false, "Tag erledigt"),
        ("✔!", 0, true, "Tag erledigt mit Problem"),
        ("✕", 1, false, "nicht möglich"),
        ("neu planen (ausgefallen)", 1, true, "ausgefallen, muss noch mal hin"),
        ("neu planen (nicht fertig)", 1, true, "nicht fertig, muss noch mal hin"),
        ("Termin✓", 2, false, "Aufgabe neu eingeplant"),
        ("➽ Fertige", 3, false, "in Fertige verschieben"),
        ("abgerechnet", 3, false, "Auftrag abgerechnet"),
    };

    /// <summary>Zeichen, die es erst mit der neuen Auswahl gibt (in der alten Auswahl nicht anbieten).</summary>
    public static readonly string[] NurNeu = { "✔", "✔!", "✕", "fertig", "abgerechnet", "neu eingeplant" };

    /// <summary>Die Stufen in Menü-Reihenfolge. neu = Eintrag ab Stichtag; texte = Listentexte mit Beschreibung.</summary>
    public static List<MenuePlatz> MenueOrdnung(IEnumerable<(string Text, string? Erklaerung)> texte, bool neu)
    {
        var liste = texte.ToList();
        if (neu)
            return NeueAuswahl.Where(n => liste.Any(t => t.Text == n.Text))
                              .Select(n => new MenuePlatz(n.Text, n.Gruppe, n.Darunter, Zeichen(n.Text), n.Erklaerung)).ToList();
        return liste.Where(t => !NurNeu.Contains(t.Text) && t.Text != "in Fertige")
                    .Select(t => new MenuePlatz(t.Text, 0, false, Zeichen(t.Text), t.Erklaerung ?? AltErklaerung(t.Text))).ToList();
    }

    /// <summary>1.681: Erklärung für alte Zeichen ohne eigene Beschreibung (jeder Menüpunkt hat einen Text).</summary>
    public static string? AltErklaerung(string text) => text switch
    {
        "✓" => "erledigt",
        "o" => "offen",
        "x" => "nicht erledigt",
        "Termin✓" => "Termin vereinbart",
        "➽ Fertige" => "nach Fertige",
        _ => PlanerDatenbank.NeuPlanenGrundAus(text) is { } g ? g : null,
    };

    /// <summary>1.681: Grund-Frage nach dem Setzen (Anwender 25.12.2026: bei „mit Problem“ und „nicht möglich“).</summary>
    public static bool FragtNachGrund(string? zeichen) => zeichen is "✔!" or "✕";

    /// <summary>1.681: Grund an die Spalte Gründe anhängen (steht schon etwas da, wird ergänzt).</summary>
    public static string? GrundErgaenzen(string? alt, string? neu)
    {
        if (string.IsNullOrWhiteSpace(neu)) return alt;
        if (string.IsNullOrWhiteSpace(alt)) return neu.Trim();
        return alt.TrimEnd() + "; " + neu.Trim();
    }

    /// <summary>Was in der Zelle steht: bei „neu planen (…)“ nur „neu planen“, sonst der Text selbst.</summary>
    public static string Zeichen(string listentext) =>
        PlanerDatenbank.NeuPlanenGrundAus(listentext) != null ? listentext[..listentext.IndexOf(" (", StringComparison.Ordinal)] : listentext;

    /// <summary>Gilt für diesen Tag schon die neue Auswahl?</summary>
    public static bool NeueAuswahlAm(DateOnly datum, DateOnly? ab) => ab is { } s && datum >= s;

    /// <summary>
    /// Was darf setzen, wer nur die EIGENE Zeile darf (Recht eigenen_status)? ✔, ✔!, ✕, neu planen und „➽ Fertige“
    /// (der Monteur schiebt den Auftrag selbst nach Fertige, Anwender 24.12.2026).
    /// </summary>
    public static bool EigeneDarf(string text) =>
        text is "✔" or "✔!" or "✕" or "➽ Fertige" || PlanerDatenbank.NeuPlanenGrundAus(text) != null;

    /// <summary>„Tag erledigt“ (mit oder ohne Probleme): am nächsten Arbeitstag muss das Aufmaß da sein.</summary>
    public static bool IstTagErledigt(string? zeichen) => zeichen is "✔" or "✔!";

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
