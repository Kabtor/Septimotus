// =====================================================================
//  Erweiterungen/Nachschlagen.cs – Nummer eintippen, ein Plugin füllt aus
// =====================================================================
//  Tippt man in "Auftrag" oder "Tätigkeit" eine Nummer, fragt der Planer
//  zuerst die Plugins: "Ist das deine Nummer?" (Erkennt). Sagt eines ja,
//  sucht es selbst (z. B. in einer Excel-Liste) und liefert die Werte für
//  die Zeile. Der Planer schreibt sie in EINEM Schritt (ein Strg + Z).
//  Erkennt kein Plugin die Nummer, sucht der Planer wie bisher im Pool
//  und in den Auftragsordnern.
//
//  VBA-Vergleich: wie ein Doppelklick-Ereignis, in das ein Add-In seine
//  eigene Suche einhängt.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>Was nachgeschlagen werden soll: Nummer, Tag und Person der Zeile.</summary>
/// <param name="Automatisch">true = gerade eingetippt (bei "nicht gefunden" nur leise melden)</param>
public sealed record NachschlagAnfrage(string Nummer, DateOnly Datum, string? Name, bool Automatisch);

/// <summary>
/// Ergebnis: woher (für die Statuszeile, z. B. "aus der Auftragsliste") und die Werte für die Zeile.
/// Erlaubte Spalten: taetigkeit, ort, ort_link, auftrag_nr, auftrag_link, produkt, hinweis, zeit.
/// </summary>
public sealed record NachschlagErgebnis(string Quelle, IReadOnlyList<(string Spalte, string? Wert)> Werte)
{
    /// <summary>
    /// 1.733: Kürzel einer Org (z. B. "Team A"), die nur in eine Personenzeile kommt, in der noch keine Org steht.
    /// VBA-Vergleich: If Range("Org") = "" Then Range("Org") = "Team A".
    /// </summary>
    public string? OrgWennLeer { get; init; }
}

public static class Nachschlagen
{
    /// <summary>Diese Spalten darf ein Plugin füllen (Schutz vor Tippfehlern und fremden Spalten).</summary>
    public static readonly IReadOnlySet<string> ErlaubteSpalten = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        { "taetigkeit", "ort", "ort_link", "auftrag_nr", "auftrag_link", "produkt", "hinweis", "zeit" };

    private static readonly List<(string Von, Func<string, bool> Erkennt, Func<NachschlagAnfrage, NachschlagErgebnis?> Suchen)> Quellen = new();

    /// <summary>Suche einhängen (aus einem Plugin, beim Start).</summary>
    public static void Hinzufuegen(string von, Func<string, bool> erkennt, Func<NachschlagAnfrage, NachschlagErgebnis?> suchen) =>
        Quellen.Add((von, erkennt, suchen));

    /// <summary>Gibt es ein Plugin, das diese Nummer kennt? Wirft ein Plugin einen Fehler, zählt es nicht.</summary>
    public static bool Erkennt(string? text) => text is { Length: > 0 } t && Zustaendig(t.Trim()) != null;

    /// <summary>
    /// Nachschlagen beim zuständigen Plugin. null = kein Plugin zuständig.
    /// Sonst (true, Ergebnis) oder (true, null) = zuständig, aber nichts übernommen (nicht gefunden, abgebrochen).
    /// </summary>
    public static (bool Zustaendig, NachschlagErgebnis? Ergebnis) Suchen(NachschlagAnfrage anfrage)
    {
        var quelle = Zustaendig(anfrage.Nummer.Trim());
        if (quelle == null) return (false, null);
        try
        {
            var e = quelle.Value.Suchen(anfrage with { Nummer = anfrage.Nummer.Trim() });
            if (e == null) return (true, null);
            var werte = e.Werte.Where(w => ErlaubteSpalten.Contains(w.Spalte))
                               .Select(w => (w.Spalte.ToLowerInvariant(), string.IsNullOrWhiteSpace(w.Wert) ? null : w.Wert.Trim()))
                               .ToList();
            return (true, e with { Werte = werte });
        }
        catch (Exception f)
        {
            Daten.Fehlerprotokoll.Schreiben("Nachschlagen von " + quelle.Value.Von, f);
            throw;
        }
    }

    private static (string Von, Func<string, bool> Erkennt, Func<NachschlagAnfrage, NachschlagErgebnis?> Suchen)? Zustaendig(string text)
    {
        foreach (var q in Quellen)
        {
            try { if (q.Erkennt(text)) return q; }
            catch (Exception f) { Daten.Fehlerprotokoll.Schreiben("Nachschlagen (Erkennt) von " + q.Von, f); }
        }
        return null;
    }

    /// <summary>Nur für Tests: alle Suchen entfernen.</summary>
    public static void Zuruecksetzen() => Quellen.Clear();
}
