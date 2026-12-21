// Sortierung nach einer Plugin-Spalte im Auftragspool (1.622). Ohne WPF, damit die Tests sie prüfen können.
namespace Wochenplaner.Daten;

/// <summary>
/// 1.622: Sortierung nach einer Plugin-Spalte. Texte wie „21.12.2026“ oder „21.12.26“ zählen als Datum,
/// „12,5“ als Zahl, sonst wird als Text verglichen. Leere Zellen stehen in beiden Richtungen unten.
/// VBA-Vergleich: eine Vergleichsfunktion für ein eigenes Sortier-Makro (CDate/CDbl, sonst StrComp).
/// </summary>
public sealed class PoolSpaltenSortierung : System.Collections.IComparer
{
    private readonly Func<PoolAuftrag, string?> _wert;
    private readonly bool _absteigend;

    public PoolSpaltenSortierung(Func<PoolAuftrag, string?> wert, System.ComponentModel.ListSortDirection richtung)
    {
        _wert = wert;
        _absteigend = richtung == System.ComponentModel.ListSortDirection.Descending;
    }

    private string Wert(object? x)
    {
        if (x is not PoolAuftrag a) return "";
        try { return (_wert(a) ?? "").Trim(); } catch { return ""; }
    }

    public int Compare(object? x, object? y) => Vergleichen(Wert(x), Wert(y), _absteigend);

    /// <summary>Zwei Zellen vergleichen (öffentlich für die Tests). Leere immer nach hinten.</summary>
    public static int Vergleichen(string a, string b, bool absteigend)
    {
        if (a.Length == 0 || b.Length == 0) return a.Length == b.Length ? 0 : a.Length == 0 ? 1 : -1;
        int ergebnis;
        var de = System.Globalization.CultureInfo.GetCultureInfo("de-DE");
        string[] formate = { "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yy", "d.M.yy" };
        if (DateOnly.TryParseExact(a, formate, de, System.Globalization.DateTimeStyles.None, out var da)
            && DateOnly.TryParseExact(b, formate, de, System.Globalization.DateTimeStyles.None, out var db))
            ergebnis = da.CompareTo(db);
        else if (decimal.TryParse(a, System.Globalization.NumberStyles.Number, de, out var za)
                 && decimal.TryParse(b, System.Globalization.NumberStyles.Number, de, out var zb))
            ergebnis = za.CompareTo(zb);
        // 1.623: „D2“ vor „D12“ (Buchstaben gleich, dann die Zahl wie eine Zahl)
        else if (System.Text.RegularExpressions.Regex.Match(a, @"^(\D*)(\d{1,9})$") is { Success: true } ma
                 && System.Text.RegularExpressions.Regex.Match(b, @"^(\D*)(\d{1,9})$") is { Success: true } mb
                 && string.Equals(ma.Groups[1].Value, mb.Groups[1].Value, StringComparison.OrdinalIgnoreCase))
            ergebnis = int.Parse(ma.Groups[2].Value).CompareTo(int.Parse(mb.Groups[2].Value));
        else ergebnis = string.Compare(a, b, de, System.Globalization.CompareOptions.IgnoreCase);
        return absteigend ? -ergebnis : ergebnis;
    }
}
