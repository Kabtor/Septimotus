// =====================================================================
//  Zeittext.cs – Uhrzeit im freien Text der Spalte "Zeit" erkennen
// =====================================================================
//  Entscheidung (Anwender, 04.12.2026): Es gibt KEINE Spalten Beginn/Ende.
//  Die Liste bleibt freier Text. Der Me-Planer (Kalender) erkennt eine
//  Uhrzeit nur an der Schreibweise. Was er nicht erkennt, ist ein
//  Tagestermin; dem Listenplaner ist das egal.
//
//  Erkannt wird (erste passende Stelle im Text):
//    "7:00 bis 12:00", "10:00 - 12:00", "7.30-9", "8 bis 12 Uhr",
//    "8 - 12 Uhr", "8-12 Uhr"            -> Von bis Bis
//    "9:00", "ab 9.30"                   -> eine Stunde ab dieser Zeit
//  Im Zweifel KEINE Zeit (Anwender 04.12.2026): Ohne Minuten nur mit "Uhr"
//  dahinter. Steht "Std", "Stunden", "h" oder "Min" dahinter, ist es eine Dauer.
//  Nicht erkannt (bleibt Tagestermin): "2-3 Mann", "2-3 Stunden", "2 bis 3 Std",
//  "8 bis 12", "1:30 h", "Treffen 8", Text ohne Zahl.
//
//  Ziehen im Me-Planer (Etappe 2) schreibt mit Ersetzen() nur den Zeitteil
//  neu, immer im Standard "8:00 - 12:00"; der restliche Text bleibt.
//
//  VBA-Vergleich: wie ein "Like"-Vergleich bzw. RegExp-Objekt
//  (VBScript.RegExp), das im Zellentext nach einem Muster sucht.
// =====================================================================

using System.Text.RegularExpressions;

namespace Wochenplaner.Plan;

public static class Zeittext
{
    // Gruppen: 1 = Stunde von, 2 = Minuten von, 3 = Trenner, 4 = Stunde bis, 5 = Minuten bis, 6 = "Uhr"
    private static readonly Regex Spanne = new(
        @"(?<![\d.:])(\d{1,2})(?:[:.](\d{2}))?\s*(-|–|bis)\s*(\d{1,2})(?:[:.](\d{2}))?(?![\d])(\s*Uhr)?(?!\s*(?:Std|Stunde|h\b|Min))",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    // Einzelne Uhrzeit nur mit Minuten ("9:00", "9.30"), nicht Teil eines Datums wie "5.10.26"
    private static readonly Regex Einzeln = new(@"(?<![\d.:])(\d{1,2})[:.](\d{2})(?![\d.:])(?!\s*(?:Std|Stunde|h\b|Min))",
                                                 RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>Uhrzeit aus dem Text. null = keine erkannt (Tagestermin).</summary>
    public static (TimeSpan Von, TimeSpan Bis)? Erkennen(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        if (SpanneSuchen(text) is { } treffer) return (treffer.Von, treffer.Bis);
        foreach (Match e in Einzeln.Matches(text))
            if (Uhr(e.Groups[1].Value, e.Groups[2].Value) is TimeSpan nur && nur < TimeSpan.FromHours(24))
                return (nur, nur + TimeSpan.FromHours(1));
        return null;
    }

    /// <summary>
    /// Zeitteil im Text durch "8:00 - 12:00" ersetzen (Standard). Der übrige Text bleibt.
    /// Gab es noch keine Zeit, kommt sie vorne dazu ("8:00 - 12:00 Kran").
    /// </summary>
    public static string Ersetzen(string? text, TimeSpan von, TimeSpan bis)
    {
        string neu = $"{Format(von)} - {Format(bis)}";
        text ??= "";
        if (SpanneSuchen(text) is { } s)
            return text[..s.Start] + neu + text[(s.Start + s.Laenge)..];
        var e = Einzeln.Match(text);
        if (e.Success)
        {
            // "9:00 Uhr" -> das "Uhr" gehört mit zur alten Zeit
            int ende = e.Index + e.Length;
            var uhr = Regex.Match(text[ende..], @"^\s*Uhr", RegexOptions.IgnoreCase);
            if (uhr.Success) ende += uhr.Length;
            return text[..e.Index] + neu + text[ende..];
        }
        return string.IsNullOrWhiteSpace(text) ? neu : neu + " " + text.TrimStart();
    }

    /// <summary>
    /// Zeitteil aus dem Text nehmen (Termin wird Tagestermin), der Rest bleibt.
    /// "8:00 - 12:00 Kran" -> "Kran". Ohne erkannte Zeit: Text unverändert.
    /// </summary>
    public static string Entfernen(string? text)
    {
        text ??= "";
        if (SpanneSuchen(text) is { } s)
            return Aufraeumen(text[..s.Start] + text[(s.Start + s.Laenge)..]);
        var e = Einzeln.Match(text);
        if (!e.Success) return text;
        int ende = e.Index + e.Length;
        var uhr = Regex.Match(text[ende..], @"^\s*Uhr", RegexOptions.IgnoreCase);
        if (uhr.Success) ende += uhr.Length;
        return Aufraeumen(text[..e.Index] + text[ende..]);
    }

    private static string Aufraeumen(string t) => Regex.Replace(t, @"\s{2,}", " ").Trim();

    /// <summary>
    /// Eine einzelne getippte Uhrzeit lesen (Eingabefelder "von"/"bis" im My-Planer):
    /// "8", "8:30", "8.30", "830", "0830", "14". null = keine gültige Uhrzeit.
    /// </summary>
    public static TimeSpan? Uhrzeit(string? text)
    {
        var t = (text ?? "").Trim().Replace(" Uhr", "", StringComparison.OrdinalIgnoreCase).Trim();
        var m = Regex.Match(t, @"^(\d{1,2})(?:[:.,]?(\d{2}))?$");
        if (!m.Success) return null;
        return Uhr(m.Groups[1].Value, m.Groups[2].Success ? m.Groups[2].Value : null);
    }

    /// <summary>Standard-Schreibweise einer Uhrzeit: "8:00", "14:30".</summary>
    public static string Format(TimeSpan t) => $"{(int)t.TotalHours}:{t.Minutes:00}";

    private static (TimeSpan Von, TimeSpan Bis, int Start, int Laenge)? SpanneSuchen(string text)
    {
        foreach (Match s in Spanne.Matches(text))
        {
            // Ohne Minuten nur, wenn "Uhr" folgt ("2-3 Mann", "8 bis 12" sind keine Zeit: im Zweifel Tagestermin)
            bool mitMinuten = s.Groups[2].Success || s.Groups[5].Success;
            bool klar = mitMinuten || s.Groups[6].Success;
            if (!klar) continue;
            if (Uhr(s.Groups[1].Value, s.Groups[2].Success ? s.Groups[2].Value : null) is TimeSpan von
                && Uhr(s.Groups[4].Value, s.Groups[5].Success ? s.Groups[5].Value : null) is TimeSpan bis
                && von < TimeSpan.FromHours(24))
                return (von, bis > von ? bis : von + TimeSpan.FromHours(1), s.Index, s.Length);
        }
        return null;
    }

    private static TimeSpan? Uhr(string h, string? m)
    {
        int std = int.Parse(h), min = m == null ? 0 : int.Parse(m);
        return std is >= 0 and <= 24 && min is >= 0 and < 60 ? new TimeSpan(std, min, 0) : null;
    }
}
