// =====================================================================
//  HauptFenster.Suchen.cs – Suchen und Ersetzen im Plan (Strg + F, F3)
// =====================================================================
//  Das Fenster (SuchFenster.cs) fragt, dieser Teil sucht in der Datenbank
//  (PlanerDatenbank.Suchen.cs), springt zur Zelle und speichert Ersetzungen
//  mit Strg + Z.
//
//  "Weitersuchen" geht wie in Excel: ab der markierten Zelle nach rechts
//  und unten, am Ende der Woche in die nächste Woche mit einem Fund, nach
//  dem letzten Fund wieder von vorn. "Zurück" genauso andersherum.
//  Funde in ausgeblendeten Zeilen (Gruppe abgehakt, Me-Modus) werden
//  übersprungen.
//
//  VBA-Vergleich: wie Cells.Find(What:=..., After:=ActiveCell) und
//  .FindNext / .FindPrevious, nur über alle Wochen.
// =====================================================================
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private SuchFenster? _suchFenster;
    private SuchAnfrage? _letzteSuche;   // für F3 im Hauptfenster, auch wenn das Suchfenster zu ist

    private void Suchen_Click(object sender, RoutedEventArgs e) => SuchenOeffnen();

    /// <summary>Strg + F oder Knopf 🔍: Suchfenster öffnen (oder das offene nach vorn holen).</summary>
    private void SuchenOeffnen(bool ersetzen = false)
    {
        if (_db == null) return;
        Plan.CommitEdit();
        if (_suchFenster is { IsVisible: true } offen)
        {
            if (offen.WindowState == WindowState.Minimized) offen.WindowState = WindowState.Normal;
            offen.Activate();
            offen.SuchfeldFokus();
            return;
        }
        var fenster = new SuchFenster(_letzteSuche?.Text ?? "", darfErsetzen: !Plan.IsReadOnly, ersetzenOffen: ersetzen)
        {
            Owner = this,
            AlleSuchen = a => { _letzteSuche = a; return SuchenImHintergrund(a); },
            Weitersuchen = WeiterSuchen,
            Springen = ZuTreffer,
            Ersetzen = EinenErsetzen,
            AlleErsetzen = AlleErsetzen,
            TrefferErsetzen = TrefferErsetzen,
            AngezeigterMontag = () => _angezeigterMontag,
        };
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        _suchFenster = fenster;
        fenster.Closed += (_, _) => { _suchFenster = null; Activate(); };
        fenster.Show();
    }

    /// <summary>Suchen ohne Absturz: bei einem Datenbankfehler Meldung und leere Liste.</summary>
    private List<SuchTreffer> SicherSuchen(SuchAnfrage a)
    {
        try { return _db!.Suchen(a, vertraulicheZeigen: _darfUrlaub); }
        catch (Exception fehler)
        {
            Meldung.Show("Die Suche hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Suchen", MessageBoxButton.OK, MessageBoxImage.Warning);
            return new();
        }
    }

    /// <summary>
    /// 1.437: Suchen im Hintergrund. Solange läuft, zeigen Suchfenster und Statusleiste einen
    /// laufenden Balken, und das Programm bleibt bedienbar. Fehler wie bei SicherSuchen.
    /// VBA-Vergleich: wie eine Abfrage mit DoEvents dazwischen, nur sauberer.
    /// </summary>
    private async Task<List<SuchTreffer>> SuchenImHintergrund(SuchAnfrage a)
    {
        if (_db is not { } db) return new();
        bool vertraulich = _darfUrlaub;
        var fenster = _suchFenster;
        fenster?.Laeuft(true);
        LadenAn();
        try { return await Task.Run(() => db.Suchen(a, vertraulicheZeigen: vertraulich)); }
        catch (Exception fehler)
        {
            Meldung.Show("Die Suche hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Suchen", MessageBoxButton.OK, MessageBoxImage.Warning);
            return new();
        }
        finally
        {
            fenster?.Laeuft(false);
            LadenAus();
        }
    }

    /// <summary>Nur das Ergebnis des letzten Weitersuchens zählt (schnell mehrmals F3).</summary>
    private int _weiterNr;

    // -----------------------------------------------------------------
    //  Wo stehen die Funde in der angezeigten Woche?
    // -----------------------------------------------------------------
    private PlanSpalte? SpalteVon(string feld) => Plan.Columns.OfType<PlanSpalte>().FirstOrDefault(c => c.Feld == feld);

    /// <summary>Funde der angezeigten Woche mit Zeilennummer und Spalte (nur sichtbare Zeilen), in Leserichtung.</summary>
    private List<(int Zeile, int Spalte, SuchTreffer Treffer)> TrefferHier(List<SuchTreffer> alle)
    {
        var ende = _angezeigterMontag.AddDays(6);
        var zeileVon = new Dictionary<int, int>();
        for (int i = 0; i < _zeilen.Count; i++)
            if (_zeilen[i].EinsatzId is int id) zeileVon.TryAdd(id, i);
        var liste = new List<(int, int, SuchTreffer)>();
        foreach (var t in alle)
            if (t.Datum >= _angezeigterMontag && t.Datum <= ende
                && zeileVon.TryGetValue(t.EinsatzId, out int z) && SpalteVon(t.Feld) is { Visibility: Visibility.Visible } sp)
                liste.Add((z, sp.DisplayIndex, t));
        return liste.OrderBy(x => x.Item1).ThenBy(x => x.Item2).ToList();
    }

    private static bool Nach((int Z, int S) a, (int Z, int S) b) => a.Z > b.Z || (a.Z == b.Z && a.S > b.S);

    /// <summary>Weitersuchen (vorwaerts = true) bzw. Zurück, ab der markierten Zelle.</summary>
    private async void WeiterSuchen(SuchAnfrage a, bool vorwaerts)
    {
        if (_db == null) return;
        Plan.CommitEdit();
        _letzteSuche = a;
        int nr = ++_weiterNr;
        var alle = await SuchenImHintergrund(a);   // 1.437: im Hintergrund, mit Laufanzeige
        if (nr != _weiterNr) return;               // inzwischen nochmal gedrückt
        if (alle.Count == 0)
        {
            Statuszeile.Text = $"„{a.Text}“ wurde nicht gefunden" + (a.Von != null || a.Bis != null ? " (im gewählten Bereich)." : ".");
            System.Media.SystemSounds.Beep.Play();
            return;
        }

        // Wo steht der Cursor? Ohne Cursor: vor dem Anfang (vorwärts) bzw. hinter dem Ende (zurück)
        (int, int) pos = vorwaerts ? (-1, -1) : (int.MaxValue, int.MaxValue);
        if (Plan.CurrentCell.Item is PlanZeile cz && Plan.CurrentCell.Column is { } spalte && _zeilen.IndexOf(cz) is int ci and >= 0)
            pos = (ci, spalte.DisplayIndex);

        // 1) In der angezeigten Woche hinter (bzw. vor) dem Cursor
        var hier = TrefferHier(alle);
        var naechster = vorwaerts ? hier.Where(h => Nach((h.Zeile, h.Spalte), pos)).Cast<(int, int, SuchTreffer)?>().FirstOrDefault()
                                  : hier.Where(h => Nach(pos, (h.Zeile, h.Spalte))).Cast<(int, int, SuchTreffer)?>().LastOrDefault();
        if (naechster is { } n) { TrefferZeigen(n, alle.Count); return; }

        // 2) Die anderen Wochen mit Funden, in Suchrichtung; nach dem Ende von vorn
        var start = _angezeigterMontag;
        var wochen = alle.Select(t => Datumshilfe.Montag(t.Datum)).Distinct().OrderBy(w => w).ToList();
        var reihe = vorwaerts
            ? wochen.Where(w => w > start).Select(w => (w, false)).Concat(wochen.Where(w => w < start).Select(w => (w, true)))
            : wochen.Where(w => w < start).Reverse().Select(w => (w, false)).Concat(wochen.Where(w => w > start).Reverse().Select(w => (w, true)));
        int geladen = 0;
        foreach (var (woche, vonVorn) in reihe)
        {
            if (++geladen > 30)
            {
                Statuszeile.Text = "Viele Funde liegen in ausgeblendeten Zeilen. Gruppen unten einblenden oder den Me-Modus ausschalten.";
                break;
            }
            ZeigeWoche(woche);
            hier = TrefferHier(alle);
            if (hier.Count == 0) continue;
            TrefferZeigen(vorwaerts ? hier[0] : hier[^1], alle.Count, vonVorn ? (vorwaerts ? "Wieder von vorn: " : "Wieder vom Ende: ") : "");
            return;
        }

        // 3) Nur noch Funde in der Woche, in der man angefangen hat (vor bzw. hinter dem Cursor)
        if (_angezeigterMontag != start) ZeigeWoche(start);
        hier = TrefferHier(alle);
        if (hier.Count > 0)
            TrefferZeigen(vorwaerts ? hier[0] : hier[^1], alle.Count, vorwaerts ? "Wieder von vorn: " : "Wieder vom Ende: ");
        else
            Statuszeile.Text = $"„{a.Text}“ steht nur in ausgeblendeten Zeilen (Gruppe abgehakt oder Me-Modus).";
    }

    /// <summary>Zelle markieren und hinscrollen, ohne dem Suchfenster den Fokus zu nehmen.</summary>
    private void TrefferZeigen((int Zeile, int Spalte, SuchTreffer Treffer) h, int gesamt, string vorne = "")
    {
        var zeile = _zeilen[h.Zeile];
        var spalte = SpalteVon(h.Treffer.Feld)!;
        var info = new DataGridCellInfo(zeile, spalte);
        Plan.CurrentCell = info;
        Plan.SelectedCells.Clear();
        Plan.SelectedCells.Add(info);
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => Plan.ScrollIntoView(zeile, spalte));
        Statuszeile.Text = $"{vorne}{Datumshilfe.AnzeigeMitWochentag(h.Treffer.Datum)}, {h.Treffer.Wer}, {spalte.Header}" +
                           $"  ({gesamt} Fund{(gesamt == 1 ? "" : "e")} insgesamt, F3 = weiter, Umschalt + F3 = zurück)";
    }

    /// <summary>Klick in der Liste "Alle suchen": in die Woche wechseln und die Zelle markieren.</summary>
    private void ZuTreffer(SuchTreffer t)
    {
        if (Datumshilfe.Montag(t.Datum) != _angezeigterMontag) ZeigeWoche(t.Datum);
        var hier = TrefferHier(new List<SuchTreffer> { t });
        if (hier.Count > 0) TrefferZeigen(hier[0], 1);
        else Statuszeile.Text = $"{Datumshilfe.AnzeigeMitWochentag(t.Datum)}, {t.Wer}: diese Zeile ist gerade ausgeblendet " +
                                "(Gruppe abgehakt oder Me-Modus).";
    }

    // -----------------------------------------------------------------
    //  Ersetzen
    // -----------------------------------------------------------------

    /// <summary>"Ersetzen": steht der Cursor auf einem Fund, diesen ersetzen; dann zum nächsten (wie Excel).</summary>
    private void EinenErsetzen(SuchAnfrage a, string ersatz)
    {
        if (_db == null || Plan.IsReadOnly) return;
        Plan.CommitEdit();
        if (Plan.CurrentCell.Item is PlanZeile { EinsatzId: int id } zeile && Plan.CurrentCell.Column is PlanSpalte { Feld: string feld })
        {
            var t = SicherSuchen(a with { Von = zeile.Datum, Bis = zeile.Datum })
                        .FirstOrDefault(x => x.EinsatzId == id && x.Feld == feld);
            if (t != null && !PlanerDatenbank.ErsetzbareFelder.ContainsKey(feld))
                Statuszeile.Text = "In Name, Org und Fahrzeug wird nicht ersetzt (die kommen aus den Grunddaten).";
            else if (t != null && ErsetzenSpeichern(new List<SuchTreffer> { t }, a, ersatz, $"„{a.Text}“ → „{ersatz}“") is { } erg)
            {
                NeuLaden();
                if (erg.FormatWeg > 0) Statuszeile.Text = "Ersetzt. Die Teil-Formatierung dieser Zelle ist dabei weggefallen (Strg + Z holt sie zurück).";
            }
        }
        WeiterSuchen(a, true);
    }

    /// <summary>
    /// "Alle ersetzen" im gewählten Bereich, nach Rückfrage. true = es wurde etwas ersetzt.
    /// nurDiese: 1.436, Fundliste gefiltert = nur die sichtbaren Funde (wie Excel nur sichtbare Zellen).
    /// </summary>
    private bool AlleErsetzen(SuchAnfrage a, string ersatz, List<SuchTreffer>? nurDiese)
    {
        if (_db == null || Plan.IsReadOnly) return false;
        Plan.CommitEdit();
        var alle = nurDiese ?? SicherSuchen(a);
        var ersetzbar = alle.Where(t => PlanerDatenbank.ErsetzbareFelder.ContainsKey(t.Feld)).ToList();
        int bleiben = alle.Count - ersetzbar.Count;
        string hinweisListen = bleiben > 0
            ? $"\n\n{bleiben} Fund{(bleiben == 1 ? "" : "e")} in Name, Org oder Fahrzeug bleib{(bleiben == 1 ? "t" : "en")} so " +
              "(die pflegt man in den Grunddaten)."
            : "";
        if (ersetzbar.Count == 0)
        {
            Meldung.Show($"„{a.Text}“ steht in keiner Spalte, in der man ersetzen kann (Tätigkeit, Ort, Hinweis, Zeit, Auftrag, Produkt, Gründe)." +
                         hinweisListen, "Alle ersetzen", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }

        int eintraege = ersetzbar.Select(t => t.EinsatzId).Distinct().Count();
        string bereich = nurDiese != null ? "(nur die Funde, die der Filter in der Liste zeigt)"
                       : a.Von == null && a.Bis == null ? "im ganzen Plan"
                       : a.Bis == null ? $"ab {Datumshilfe.Anzeige(a.Von!.Value)}"
                       : $"vom {Datumshilfe.Anzeige(a.Von!.Value)} bis {Datumshilfe.Anzeige(a.Bis.Value)}";
        string zeitraum = $"{Datumshilfe.Anzeige(ersetzbar.Min(t => t.Datum))} bis {Datumshilfe.Anzeige(ersetzbar.Max(t => t.Datum))}";
        if (Meldung.Show(null, $"„{a.Text}“ in {ersetzbar.Count} Zelle{(ersetzbar.Count == 1 ? "" : "n")} ({eintraege} Eintr{(eintraege == 1 ? "ag" : "äge")}, " +
                         $"{zeitraum}) {bereich} durch „{ersatz}“ ersetzen?" + hinweisListen +
                         "\n\nStrg + Z nimmt alles auf einmal zurück.",
                         "Alle ersetzen", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Alle ersetzen", "Abbrechen" }) != MessageBoxResult.Yes)
            return false;

        if (ErsetzenSpeichern(ersetzbar, a, ersatz, $"„{a.Text}“ → „{ersatz}“") is not { } erg) return false;
        NeuLaden();
        Statuszeile.Text = $"{erg.Aenderungen.Count} Zelle{(erg.Aenderungen.Count == 1 ? "" : "n")} ersetzt.  Strg + Z nimmt alles zurück.";
        if (erg.FormatWeg > 0)
            Meldung.Show($"{erg.Aenderungen.Count} Zellen ersetzt.\n\nBei {erg.FormatWeg} Zelle{(erg.FormatWeg == 1 ? "" : "n")} ging der Suchtext über " +
                         "eine Formatgrenze (z. B. halb fett). Dort ist der Text richtig, nur die Teil-Formatierung ist weg. " +
                         "Strg + Z holt alles zurück.", "Alle ersetzen", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>
    /// 1.436: genau einen Fund aus der gefilterten Liste ersetzen (ohne Rückfrage, wie "Ersetzen"),
    /// danach dorthin springen. true = ersetzt.
    /// </summary>
    private bool TrefferErsetzen(SuchAnfrage a, string ersatz, SuchTreffer t)
    {
        if (_db == null || Plan.IsReadOnly) return false;
        Plan.CommitEdit();
        if (!PlanerDatenbank.ErsetzbareFelder.ContainsKey(t.Feld))
        {
            Statuszeile.Text = "In Name, Org und Fahrzeug wird nicht ersetzt (die kommen aus den Grunddaten).";
            return false;
        }
        if (ErsetzenSpeichern(new List<SuchTreffer> { t }, a, ersatz, $"„{a.Text}“ → „{ersatz}“") is not { } erg) return false;
        NeuLaden();
        ZuTreffer(t);
        if (erg.FormatWeg > 0) Statuszeile.Text = "Ersetzt. Die Teil-Formatierung dieser Zelle ist dabei weggefallen (Strg + Z holt sie zurück).";
        return true;
    }

    /// <summary>Ersetzen speichern und für Strg + Z merken. null = Fehler (Meldung kam schon) oder nichts geändert.</summary>
    private ErsetzErgebnis? ErsetzenSpeichern(List<SuchTreffer> treffer, SuchAnfrage a, string ersatz, string was)
    {
        try
        {
            int? ich = _benutzer?.Id;
            var erg = _db!.Ersetzen(treffer, a, ersatz, ich);
            if (erg.Aenderungen.Count == 0) return null;
            var aenderungen = erg.Aenderungen;
            Merken($"Ersetzt: {was} ({aenderungen.Count} Zelle{(aenderungen.Count == 1 ? "" : "n")})", treffer[0].Datum,
                   () => _db.ErsetzungAnwenden(aenderungen, rueckwaerts: true, ich),
                   () => _db.ErsetzungAnwenden(aenderungen, rueckwaerts: false, ich));
            return erg;
        }
        catch (Exception fehler)
        {
            Meldung.Show("Ersetzen hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Ersetzen", MessageBoxButton.OK, MessageBoxImage.Warning);
            return null;
        }
    }
}
