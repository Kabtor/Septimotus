// =====================================================================
//  Erweiterungen/Auftraege.cs – Auftragsordner und Pool-Quellen (1.263)
// =====================================================================
//  Der Planer (Kern) kann ohne Plugin:
//    * eine Nummer eintippen -> Ordner suchen, dessen Name die Nummer
//      enthält; Tätigkeit = Ordnername, Auftrag = Nummer mit Link
//    * im Auftragspool alle Ordner der Bereiche zeigen, die eine Nummer
//      im Namen tragen
//  Ein Plugin kann das verfeinern:
//    * Ordnermuster:  Ordnername -> Ort, Zusatz, Tätigkeit, Kürzel, Datum
//    * Bereichsname:  "...\Nord Test" -> "Nord"
//    * PoolWerte:     was beim Eintragen zusätzlich in die Zeile kommt
//                     (z. B. Org oder Produkt)
//    * PoolQuelle:    weitere Aufträge einlesen (z. B. eine Excel-Liste)
//    * PoolKnopf:     eigener Knopf oben im Pool-Fenster
//
//  Diese Datei kennt kein WPF (läuft auch in den Tests).
//  VBA-Vergleich: Ereignisse, in die ein Add-In seine Makros einhängt.
// =====================================================================

using System.IO;
using System.Text.RegularExpressions;
using Wochenplaner.Daten;

namespace Wochenplaner.Erweiterungen;

/// <summary>
/// Zusätzliche Werte für die Planzeile beim Eintragen eines Auftrags.
/// Erlaubte Spalten wie beim Nachschlagen; Org = Kürzel einer Org (z. B. "AV"), nur bei Personenzeilen.
/// </summary>
public sealed record EintragsWerte(IReadOnlyList<(string Spalte, string? Wert)> Werte, string? Org = null);

public static class Auftraege
{
    private static Func<string, PoolAuftrag?>? _ordnermuster;
    private static Func<string, string>? _bereichsname;
    private static readonly List<Func<PoolAuftrag, EintragsWerte?>> _poolWerte = new();
    private static readonly List<(string Schluessel, string Anzeige, Func<string?> Einlesen)> _quellen = new();
    private static readonly List<(Func<string> Beschriftung, Func<object, int> Klick)> _knoepfe = new();

    // ---- vom Plugin (über den Kontext) ---------------------------------

    public static void OrdnermusterSetzen(Func<string, PoolAuftrag?> zerlegen) => _ordnermuster = zerlegen;
    public static void BereichsnameSetzen(Func<string, string> name) => _bereichsname = name;
    public static void PoolWerteHinzufuegen(Func<PoolAuftrag, EintragsWerte?> werte) => _poolWerte.Add(werte);
    public static void PoolQuelleHinzufuegen(string schluessel, string anzeige, Func<string?> einlesen) =>
        _quellen.Add((schluessel, anzeige, einlesen));
    public static void PoolKnopfHinzufuegen(Func<string> beschriftung, Func<object, int> klick) => _knoepfe.Add((beschriftung, klick));

    public static IReadOnlyList<(string Schluessel, string Anzeige, Func<string?> Einlesen)> PoolQuellen => _quellen;
    public static IReadOnlyList<(Func<string> Beschriftung, Func<object, int> Klick)> PoolKnoepfe => _knoepfe;

    // ---- vom Planer ------------------------------------------------------

    private static readonly Regex NummerImNamen = new(@"(?<!\d)\d{6,}(?!\d)", RegexOptions.Compiled);

    /// <summary>
    /// Ordnername -> Auftrag. Mit Plugin: dessen Muster (null = kein Auftragsordner, wird weiter durchsucht).
    /// Ohne Plugin: jeder Ordner mit einer Zahl ab 6 Ziffern im Namen; Tätigkeit = ganzer Name.
    /// </summary>
    public static PoolAuftrag? OrdnerZerlegen(string name)
    {
        if (_ordnermuster is { } muster)
        {
            try { return muster(name); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Ordnermuster (Plugin)", f); }
        }
        var m = NummerImNamen.Match(name);
        if (!m.Success) return null;
        return new PoolAuftrag { OrdnerName = name, Taetigkeit = name.Trim(), AuftragNr = m.Value };
    }

    /// <summary>Name eines Bereichsordners für die Ablage-Spalte (ohne Plugin: der Ordnername).</summary>
    public static string BereichName(string pfad)
    {
        string n = Path.GetFileName(pfad.TrimEnd('\\', '/'));
        if (_bereichsname is { } plugin)
        {
            try { return plugin(pfad); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Bereichsname (Plugin)", f); }
        }
        return n;
    }

    /// <summary>Werte der Plugins für diesen Auftrag (das erste Plugin, das etwas liefert, gilt).</summary>
    public static EintragsWerte? PoolWerte(PoolAuftrag a)
    {
        foreach (var w in _poolWerte)
        {
            try
            {
                if (w(a) is not { } e) continue;
                var erlaubt = e.Werte.Where(x => Nachschlagen.ErlaubteSpalten.Contains(x.Spalte))
                                     .Select(x => (x.Spalte.ToLowerInvariant(), string.IsNullOrWhiteSpace(x.Wert) ? null : x.Wert.Trim()))
                                     .ToList();
                return e with { Werte = erlaubt };
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("PoolWerte (Plugin)", f); }
        }
        return null;
    }

    /// <summary>Anzeigename einer Quelle ("ordner" = Ordner, sonst was das Plugin gemeldet hat).</summary>
    public static string QuellenName(string quelle) =>
        quelle == "ordner" ? "Ordner"
        : _quellen.FirstOrDefault(q => q.Schluessel == quelle).Anzeige ?? quelle;

    /// <summary>Nur für Tests: alles entfernen.</summary>
    public static void Zuruecksetzen()
    {
        _ordnermuster = null; _bereichsname = null;
        _poolWerte.Clear(); _quellen.Clear(); _knoepfe.Clear();
    }
}
