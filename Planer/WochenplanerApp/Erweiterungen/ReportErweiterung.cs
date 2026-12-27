// =====================================================================
//  Erweiterungen/ReportErweiterung.cs – eigener Abschnitt im Report
// =====================================================================
//  Der Report (Zahnrad › Report …) zeigt je Team-Org (Haken "Team" bei
//  der Org, z. B. Team) die gearbeiteten Tage. Ein Plugin kann darunter
//  einen eigenen Abschnitt anhängen, z. B. "welche Arbeiten an wie vielen
//  Tagen" aus einer Auftragsliste. Es bekommt die gezählten Einträge und
//  liefert ein fertiges Stück Oberfläche (WPF) und den Text für
//  "Kopieren (für Excel)".
//  VBA-Vergleich: ein Add-In, das in ein Auswertungsblatt einen eigenen
//  Bereich schreibt.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>Ein gezählter Eintrag einer Team-Org: Tag, Mitarbeiter, Tätigkeit + Zeilenumbruch + Hinweis.</summary>
public sealed record ReportEintrag(DateOnly Datum, string Name, string Text);

/// <summary>Was der Report einem Plugin gibt.</summary>
/// <param name="Org">Kürzel der Team-Org, z. B. "Team"</param>
/// <param name="NeuAuswerten">Report neu rechnen (z. B. nachdem das Plugin eine Zuordnung gespeichert hat)</param>
/// <param name="ZumTag">im Planer zu diesem Tag springen</param>
public sealed record ReportAnfrage(string Org, DateOnly Von, DateOnly Bis, IReadOnlyList<ReportEintrag> Eintraege,
                                   Action NeuAuswerten, Action<DateOnly> ZumTag);

/// <summary>Was das Plugin liefert. Inhalt = ein WPF-Element (FrameworkElement).</summary>
public sealed record ReportAbschnitt(object Inhalt, string KopierText)
{
    /// <summary>
    /// 1.746: Kopiertext erst beim Klick auf „Kopieren (für Excel)“ holen, z. B. wenn das Plugin im Hintergrund rechnet
    /// und der Text beim Bauen noch nicht feststeht. null = KopierText nehmen.
    /// </summary>
    public Func<string>? KopierTextSpaeter { get; init; }

    /// <summary>Der Text, der jetzt kopiert werden soll.</summary>
    public string KopierTextJetzt()
    {
        try { return KopierTextSpaeter?.Invoke() ?? KopierText; }
        catch (Exception f) { Daten.Fehlerprotokoll.Schreiben("Report-Kopiertext", f); return KopierText; }
    }
}

public static class ReportErweiterung
{
    private static readonly List<(string Von, Func<ReportAnfrage, ReportAbschnitt?> Bauen)> Abschnitte = new();

    public static void Hinzufuegen(string von, Func<ReportAnfrage, ReportAbschnitt?> bauen) => Abschnitte.Add((von, bauen));

    /// <summary>Alle Abschnitte für diese Org. Ein Fehler im Plugin kommt als Text zurück, statt den Report zu stören.</summary>
    public static List<(string Von, ReportAbschnitt? Abschnitt, string? Fehler)> Bauen(ReportAnfrage anfrage)
    {
        var liste = new List<(string, ReportAbschnitt?, string?)>();
        foreach (var (von, bauen) in Abschnitte)
        {
            try { if (bauen(anfrage) is { } a) liste.Add((von, a, null)); }
            catch (Exception f)
            {
                Daten.Fehlerprotokoll.Schreiben("Report-Abschnitt von " + von, f);
                liste.Add((von, null, f.Message));
            }
        }
        return liste;
    }

    // ---- 1.745: ganze Karten von Plugins (Knopf neben „Fahrzeuge“) --------------------
    private static readonly List<(string Von, string Name, double Breite, Func<ReportAnfrage, ReportAbschnitt?> Bauen)> KartenListe = new();

    public static void KarteHinzufuegen(string von, string name, double breite, Func<ReportAnfrage, ReportAbschnitt?> bauen)
    {
        KartenListe.RemoveAll(k => k.Name.Equals(name, StringComparison.OrdinalIgnoreCase));   // gleicher Name: neuer gewinnt
        KartenListe.Add((von, name, breite, bauen));
    }

    public static IReadOnlyList<(string Von, string Name, double Breite, Func<ReportAnfrage, ReportAbschnitt?> Bauen)> Karten => KartenListe;

    /// <summary>Eine Karte bauen. Ein Fehler im Plugin kommt als Text zurück, statt den Report zu stören.</summary>
    public static (ReportAbschnitt? Abschnitt, string? Fehler) KarteBauen(string von, Func<ReportAnfrage, ReportAbschnitt?> bauen, ReportAnfrage anfrage)
    {
        try { return (bauen(anfrage), null); }
        catch (Exception f)
        {
            Daten.Fehlerprotokoll.Schreiben("Report-Karte von " + von, f);
            return (null, f.Message);
        }
    }

    public static void Zuruecksetzen() { Abschnitte.Clear(); KartenListe.Clear(); }
}
