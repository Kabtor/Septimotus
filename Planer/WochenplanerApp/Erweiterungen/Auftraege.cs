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
public sealed record EintragsWerte(IReadOnlyList<(string Spalte, string? Wert)> Werte, string? Org = null)
{
    /// <summary>1.733: true = die Org nur eintragen, wenn in der Zeile noch keine steht (z. B. die Org eines Teams für dessen Aufträge).</summary>
    public bool OrgNurWennLeer { get; init; }
}

/// <summary>
/// 1.489: Zusätzlicher Knopf im Fenster "Auftrag bearbeiten" (Doppelklick im Pool).
/// Ein Klick speichert das Fenster, schließt es und ruft danach nachher auf.
/// </summary>
public sealed record PoolBearbeitenKnopf(string Text, string? Tipp, Action Nachher);

public static class Auftraege
{
    private static Func<string, PoolAuftrag?>? _ordnermuster;
    private static Func<string, string>? _bereichsname;
    private static readonly List<Func<PoolAuftrag, EintragsWerte?>> _poolWerte = new();
    private static readonly List<(string Schluessel, string Anzeige, Func<string?> Einlesen)> _quellen = new();
    private static readonly List<(Func<string> Beschriftung, Func<object, int> Klick)> _knoepfe = new();
    private static readonly List<(string Kopf, Func<PoolAuftrag, string?> Wert, double Breite)> _spalten = new();

    /// <summary>1.589 (Schnittstelle 13): zusätzliche Spalten im Pool (Kopf, Wert je Auftrag, Breite).</summary>
    public static IReadOnlyList<(string Kopf, Func<PoolAuftrag, string?> Wert, double Breite)> PoolSpalten => _spalten;
    public static void PoolSpalteHinzufuegen(string kopf, Func<PoolAuftrag, string?> wert, double breite) => _spalten.Add((kopf, wert, breite));

    /// <summary>1.734 (Schnittstelle 25): Hinweise je Auftrag; der erste Text, den ein Plugin liefert, gilt.</summary>
    private static readonly List<Func<PoolAuftrag, string?>> _ablageHinweise = new();
    public static void AblageHinweisHinzufuegen(Func<PoolAuftrag, string?> hinweis) => _ablageHinweise.Add(hinweis);
    public static string? AblageHinweis(PoolAuftrag a)
    {
        foreach (var h in _ablageHinweise)
        {
            try { if (h(a) is { Length: > 0 } text) return text; }
            catch (Exception f) { Daten.Fehlerprotokoll.Schreiben("Pool-Hinweis eines Plugins", f); }
        }
        return null;
    }

    /// <summary>1.628 (Schnittstelle 14): Tooltip je Plugin-Spalte (Schlüssel = Wert-Funktion der Spalte).</summary>
    private static readonly Dictionary<Func<PoolAuftrag, string?>, Func<PoolAuftrag, string?>> _tipps = new();
    public static void PoolSpaltenTippSetzen(Func<PoolAuftrag, string?> wert, Func<PoolAuftrag, string?> tipp) => _tipps[wert] = tipp;
    public static Func<PoolAuftrag, string?>? PoolSpaltenTipp(Func<PoolAuftrag, string?> wert) => _tipps.GetValueOrDefault(wert);

    /// <summary>1.633: Punkte von Plugins im Pool-Rechtsklick (Text, sichtbar?, Aktion).</summary>
    private static readonly List<(string Text, Func<PoolAuftrag, bool> Sichtbar, Action<PoolAuftrag> Aktion)> _menuePunkte = new();
    public static void PoolMenuePunktHinzufuegen(string text, Func<PoolAuftrag, bool> sichtbar, Action<PoolAuftrag> aktion)
    {
        _menuePunkte.RemoveAll(p => p.Text == text);   // Plugin neu gestartet: nicht doppelt
        _menuePunkte.Add((text, sichtbar, aktion));
    }
    public static IReadOnlyList<(string Text, Func<PoolAuftrag, bool> Sichtbar, Action<PoolAuftrag> Aktion)> PoolMenuePunkte => _menuePunkte;

    /// <summary>1.721: Untermenüs von Plugins im Pool-Rechtsklick (Text, Punkte je Auftrag).</summary>
    private static readonly List<(string Text, Func<PoolAuftrag, IReadOnlyList<(string Text, string? Tipp, Action Aktion)>?> Punkte)> _untermenues = new();
    public static void PoolUntermenueHinzufuegen(string text, Func<PoolAuftrag, IReadOnlyList<(string Text, string? Tipp, Action Aktion)>?> punkte)
    {
        _untermenues.RemoveAll(p => p.Text == text);
        _untermenues.Add((text, punkte));
    }
    public static IReadOnlyList<(string Text, Func<PoolAuftrag, IReadOnlyList<(string Text, string? Tipp, Action Aktion)>?> Punkte)> PoolUntermenues => _untermenues;

    // ---- vom Plugin (über den Kontext) ---------------------------------

    public static void OrdnermusterSetzen(Func<string, PoolAuftrag?> zerlegen) => _ordnermuster = zerlegen;
    public static void BereichsnameSetzen(Func<string, string> name) => _bereichsname = name;
    public static void PoolWerteHinzufuegen(Func<PoolAuftrag, EintragsWerte?> werte) => _poolWerte.Add(werte);
    public static void PoolQuelleHinzufuegen(string schluessel, string anzeige, Func<string?> einlesen) =>
        _quellen.Add((schluessel, anzeige, einlesen));
    public static void PoolKnopfHinzufuegen(Func<string> beschriftung, Func<object, int> klick) => _knoepfe.Add((beschriftung, klick));

    /// <summary>
    /// 1.488: externe Bestellliste (z. B. aus einem Web-Portal). Bekommt eine eigene Spalte im Pool,
    /// ihre Zeilen werden über Auftrags-/Bestellnummer mit Ordner-Aufträgen zusammengeführt.
    /// nummernMuster: Regex für Nummern in Texten (null = nur ganze Felder vergleichen).
    /// </summary>
    public static void ExternSetzen(string schluessel, string anzeige, string? nummernMuster)
    {
        PoolAuftrag.ExternQuelle = schluessel;
        PoolAuftrag.ExternName = anzeige;
        NummernMuster = string.IsNullOrWhiteSpace(nummernMuster) ? null : new Regex(nummernMuster, RegexOptions.Compiled);
        if (!_quellen.Any(q => q.Schluessel == schluessel)) _quellen.Add((schluessel, anzeige, () => null));
    }

    // ---- 1.489: Einplanen, "Auftrag bearbeiten", Doppelklick im Plan --------
    private static readonly List<(Func<PoolAuftrag, Wochenplaner.Plan.PlanZeile, PoolAuftrag?> Vorher, Action<PoolAuftrag, int> Nachher)> _einplanen = new();
    private static readonly List<Func<PoolAuftrag, IEnumerable<PoolBearbeitenKnopf>>> _bearbeitenKnoepfe = new();
    private static readonly List<(string Spalte, Func<Wochenplaner.Plan.PlanZeile, Action?> Aktion)> _doppelklicks = new();

    public static void EinplanenHinzufuegen(Func<PoolAuftrag, Wochenplaner.Plan.PlanZeile, PoolAuftrag?> vorher, Action<PoolAuftrag, int> nachher) =>
        _einplanen.Add((vorher, nachher));
    public static void BearbeitenKnoepfeHinzufuegen(Func<PoolAuftrag, IEnumerable<PoolBearbeitenKnopf>> knoepfe) => _bearbeitenKnoepfe.Add(knoepfe);
    public static void DoppelklickHinzufuegen(string spalte, Func<Wochenplaner.Plan.PlanZeile, Action?> aktion) => _doppelklicks.Add((spalte, aktion));

    /// <summary>
    /// Vor dem Eintragen eines Pool-Auftrags: jedes Plugin darf einen anderen Auftrag nehmen lassen
    /// (z. B. die Zeile aus einer anderen Liste) oder abbrechen (null). Fehler im Plugin = weiter wie bisher.
    /// </summary>
    public static PoolAuftrag? VorEinplanen(PoolAuftrag a, Wochenplaner.Plan.PlanZeile zeile)
    {
        foreach (var (vorher, _) in _einplanen)
        {
            try { if (vorher(a, zeile) is not { } neu) return null; a = neu; }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Einplanen prüfen (Plugin)", f); }
        }
        return a;
    }

    /// <summary>Nach dem Eintragen (einsatzId = der neue Eintrag).</summary>
    public static void NachEinplanen(PoolAuftrag a, int einsatzId)
    {
        foreach (var (_, nachher) in _einplanen)
        {
            try { nachher(a, einsatzId); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Nach dem Einplanen (Plugin)", f); }
        }
    }

    /// <summary>Knöpfe der Plugins für "Auftrag bearbeiten".</summary>
    public static List<PoolBearbeitenKnopf> BearbeitenKnoepfe(PoolAuftrag a)
    {
        var liste = new List<PoolBearbeitenKnopf>();
        foreach (var k in _bearbeitenKnoepfe)
        {
            try { liste.AddRange(k(a)); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Knöpfe Auftrag bearbeiten (Plugin)", f); }
        }
        return liste;
    }

    /// <summary>Doppelklick eines Plugins auf diese Spalte (Feldname der Plan-Spalte), null = keiner.</summary>
    public static Action? Doppelklick(string spalte, Wochenplaner.Plan.PlanZeile zeile)
    {
        foreach (var (sp, aktion) in _doppelklicks.Where(d => string.Equals(d.Spalte, spalte, StringComparison.OrdinalIgnoreCase)))
        {
            try { if (aktion(zeile) is { } a) return a; }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Doppelklick (Plugin)", f); }
        }
        return null;
    }

    // ---- 1.551 (Schnittstelle 10): Knopf neben „Ordner öffnen“, Rechtsklick am Eintrag ----------
    private static readonly List<(string Text, string? Tipp, Action<object> Klick)> _knoepfeRechts = new();
    private static readonly List<(string Text, string? Tipp, Func<Wochenplaner.Plan.PlanZeile, bool> Aktiv, Action<Wochenplaner.Plan.PlanZeile> Aktion)> _eintragMenue = new();

    public static void PoolKnopfRechtsHinzufuegen(string text, string? tipp, Action<object> klick) => _knoepfeRechts.Add((text, tipp, klick));
    public static void EintragMenueHinzufuegen(string text, string? tipp, Func<Wochenplaner.Plan.PlanZeile, bool> aktiv, Action<Wochenplaner.Plan.PlanZeile> aktion) =>
        _eintragMenue.Add((text, tipp, aktiv, aktion));

    // 1.781 (Schnittstelle 31): Punkte, die ganz oben im Rechtsklickmenü stehen sollen (Index in _eintragMenue)
    private static readonly HashSet<int> _eintragMenueOben = new();

    /// <summary>1.781: wie EintragMenueHinzufuegen, der Punkt steht aber ganz oben im Menü (mit Trennlinie darunter).</summary>
    public static void EintragMenueObenHinzufuegen(string text, string? tipp, Func<Wochenplaner.Plan.PlanZeile, bool> aktiv, Action<Wochenplaner.Plan.PlanZeile> aktion)
    {
        _eintragMenueOben.Add(_eintragMenue.Count);
        _eintragMenue.Add((text, tipp, aktiv, aktion));
    }

    // 1.798 (Schnittstelle 32): Punkte im Rechtsklick eines My-Planer-Tags
    private static readonly List<(string Text, string? Tipp, Action<DateOnly> Aktion)> _tagMenue = new();
    public static IReadOnlyList<(string Text, string? Tipp, Action<DateOnly> Aktion)> TagMenue => _tagMenue;
    public static void TagMenueHinzufuegen(string text, string? tipp, Action<DateOnly> aktion) => _tagMenue.Add((text, tipp, aktion));

    // 1.803 (Schnittstelle 33): Punkte nur für eine Spalte (Index in _eintragMenue -> Feldname); stehen ganz oben
    private static readonly Dictionary<int, string> _eintragMenueSpalte = new();
    public static void EintragMenueSpalteHinzufuegen(string spalte, string text, string? tipp, Func<Wochenplaner.Plan.PlanZeile, bool> aktiv, Action<Wochenplaner.Plan.PlanZeile> aktion)
    {
        _eintragMenueSpalte[_eintragMenue.Count] = spalte;
        EintragMenueObenHinzufuegen(text, tipp, aktiv, aktion);
    }
    /// <summary>Gilt der Punkt Nummer i nur für eine Spalte? Dann ihr Feldname, sonst null.</summary>
    public static string? EintragMenueSpalte(int i) => _eintragMenueSpalte.GetValueOrDefault(i);

    // 1.803 (Schnittstelle 33): Ort-Link-Vorschläge der Plugins (vor dem Karten-Link zur Adresse)
    private static readonly List<Func<Wochenplaner.Plan.PlanZeile, string?>> _ortLinks = new();
    public static void OrtLinkHinzufuegen(Func<Wochenplaner.Plan.PlanZeile, string?> link) => _ortLinks.Add(link);
    /// <summary>Erster Vorschlag eines Plugins für den Ort-Link dieser Zeile, null = keiner. Fehler im Plugin zählen als „keiner“.</summary>
    public static string? OrtLinkVorschlag(Wochenplaner.Plan.PlanZeile zeile)
    {
        foreach (var f in _ortLinks)
        {
            try { if (f(zeile) is { Length: > 0 } link) return link; }
            catch (Exception fehler) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Plugin Ort-Link", fehler); }
        }
        return null;
    }

    // 1.807 (Schnittstelle 35): Ort nach dem Tippen ergänzen (z. B. Ortsname vor eine Stationsnummer)
    private static readonly List<Func<Wochenplaner.Plan.PlanZeile, string, string?>> _ortErgaenzen = new();
    public static void OrtErgaenzenHinzufuegen(Func<Wochenplaner.Plan.PlanZeile, string, string?> f) => _ortErgaenzen.Add(f);
    /// <summary>Erster Vorschlag eines Plugins für den getippten Ort, null = so lassen. Fehler im Plugin zählen als „so lassen“.</summary>
    public static string? OrtErgaenzen(Wochenplaner.Plan.PlanZeile zeile, string text)
    {
        foreach (var f in _ortErgaenzen)
        {
            try { if (f(zeile, text) is { Length: > 0 } neu && neu != text) return neu; }
            catch (Exception fehler) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Plugin Ort ergänzen", fehler); }
        }
        return null;
    }

    /// <summary>Steht der Punkt Nummer i (in EintragMenue) ganz oben?</summary>
    public static bool EintragMenueOben(int i) => _eintragMenueOben.Contains(i);

    /// <summary>Knöpfe der Plugins rechts neben „Ordner öffnen“ im Pool.</summary>
    public static IReadOnlyList<(string Text, string? Tipp, Action<object> Klick)> PoolKnoepfeRechts => _knoepfeRechts;

    /// <summary>Punkte der Plugins im Rechtsklickmenü eines Eintrags.</summary>
    public static IReadOnlyList<(string Text, string? Tipp, Func<Wochenplaner.Plan.PlanZeile, bool> Aktiv, Action<Wochenplaner.Plan.PlanZeile> Aktion)> EintragMenue => _eintragMenue;

    /// <summary>1.488: Muster für Auftrags-/Bestellnummern in Texten (vom Plugin), null = keins.</summary>
    public static Regex? NummernMuster { get; private set; }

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
        _einplanen.Clear(); _bearbeitenKnoepfe.Clear(); _doppelklicks.Clear();
        _knoepfeRechts.Clear(); _eintragMenue.Clear(); _eintragMenueOben.Clear(); _eintragMenueSpalte.Clear(); _ortLinks.Clear(); _ortErgaenzen.Clear(); RollenHinweise.Zuruecksetzen();
        PoolAuftrag.ExternQuelle = null; PoolAuftrag.ExternName = "Extern"; NummernMuster = null;
    }
}
