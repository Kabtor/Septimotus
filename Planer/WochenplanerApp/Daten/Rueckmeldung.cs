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

    /// <summary>Tooltip-Text der leeren Erledigt-Zelle.</summary>
    public static string Hinweis(int stufe, bool ichBinDran) =>
        "Rückmeldung fehlt" + (stufe >= 3 ? " seit 3 Arbeitstagen oder länger" : stufe == 2 ? " seit 2 Arbeitstagen" : "") +
        (ichBinDran ? ".\nRechtsklick oder Doppelklick hier zum Zurückmelden." : ".");
}
