// =====================================================================
//  HauptFenster.Ziehen.cs – einen Eintrag mit der Maus verschieben
// =====================================================================
//  Eintrag am NAMEN packen (Maustaste gedrückt halten und ziehen) und
//  bei einer anderen Person loslassen: weiter unten, an einem anderen
//  Tag oder sogar im anderen Planer-Fenster. Auch auf eine Infozeile.
//  Eine grüne Leiste zeigt, wo er landet. Strg + Z holt ihn zurück.
//
//  War der Eintrag ein AV, bleiben seine Leute ohne AV zurück: Sie sind
//  orange umrandet (Name und Gruppe), bis man ihnen einen anderen AV
//  gibt, und es kommt die Meldung "Mitarbeiter ohne AV".
//
//  Gespeichert wird in Daten/PlanerDatenbank.Verschieben.cs.
//  VBA-Vergleich: Zeile ausschneiden und bei jemand anderem einfügen,
//  nur ohne Zwischenablage. WPF nennt das "Drag and Drop".
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Kennung der gezogenen Daten (andere Programme verstehen sie nicht und lassen sie in Ruhe).</summary>
    private const string ZiehFormat = "Wochenplaner.Eintrag";
    /// <summary>1.201: ein Auftrag aus dem Auftragspool wird in den Plan gezogen (Daten: PoolAuftrag).</summary>
    internal const string PoolFormat = "Wochenplaner.PoolAuftrag";

    /// <summary>Zieht gerade jemand etwas, das in den Plan darf (Eintrag oder Pool-Auftrag)?</summary>
    private static bool IstPlanZiehen(IDataObject daten) => daten.GetDataPresent(ZiehFormat) || daten.GetDataPresent(PoolFormat);

    /// <summary>Was beim Ziehen mitgeht. Klappt auch zwischen zwei Planer-Fenstern.</summary>
    private sealed record ZiehDaten(int EinsatzId, long? Version, string Name, DateOnly Datum, int? SerienterminId);

    private Point? _ziehStart;         // wo die Maustaste auf einem Namen gedrückt wurde
    private PlanZeile? _ziehZeile;     // welche Zeile da stand

    /// <summary>Beim Start (nur wenn bearbeitet werden darf): Maus beobachten.</summary>
    private void ZiehenEinrichten()
    {
        // "true": auch melden, wenn ein anderer Teil das Ereignis schon erledigt hat
        Plan.AddHandler(PreviewMouseLeftButtonDownEvent, new MouseButtonEventHandler(Ziehen_MausGedrueckt), true);
        Plan.PreviewMouseMove += Ziehen_MausBewegt;
        Plan.AddHandler(PreviewMouseLeftButtonUpEvent, new MouseButtonEventHandler((_, _) => _ziehStart = null), true);
        Plan.DragOver += Ziehen_DragOver;
        Plan.DragLeave += (_, _) => { ZiehZiel.Visibility = Visibility.Collapsed; _randTempo = 0; };
        Plan.Drop += Ziehen_Drop;
        // 1.179 (Wunsch): auch über der oberen Knopfleiste bzw. der KW-Leiste unten weiterrollen.
        // Dafür muss das ganze Fenster Ziehen "sehen" (AllowDrop); fallen lassen geht weiter nur im Plan.
        AllowDrop = true;
        AddHandler(DragOverEvent, new DragEventHandler(Fenster_DragOver), true);
        AddHandler(DragLeaveEvent, new DragEventHandler((_, _) => _randTempo = 0), true);
        // 1.207 (Wunsch): Nach dem Hineinziehen eines Pool-Auftrags schließt Esc im Planer den Pool,
        // solange man nichts anderes angeklickt oder getippt hat
        PreviewMouseDown += (_, _) => _poolAbgelegtUm = DateTime.MinValue;
        PreviewKeyDown += (_, e) =>
        {
            if (_poolAbgelegtUm == DateTime.MinValue) return;
            bool esc = e.Key == Key.Escape && (DateTime.Now - _poolAbgelegtUm).TotalMinutes < 2 && !RolltGerade;
            _poolAbgelegtUm = DateTime.MinValue;
            if (esc && PoolFensterSchliessen()) e.Handled = true;
        };
    }

    /// <summary>Maus beim Ziehen außerhalb des Plans: oberhalb = hochrollen, unterhalb = runterrollen.</summary>
    private void Fenster_DragOver(object sender, DragEventArgs e)
    {
        if (!IstPlanZiehen(e.Data) || _sicht == "MyPlaner") return;   // im My-Planer macht MyPlaner das Ziehen
        if (e.OriginalSource is DependencyObject d && IstInPlan(d)) return;   // im Plan macht das Ziehen_DragOver
        double y = e.GetPosition(Plan).Y;
        if (y < Spaltenkopfhoehe() || y > Plan.ActualHeight - BreiteWaagrechteLeiste()) RandScrollen(y);
        else _randTempo = 0;
        if (!e.Handled) { e.Effects = DragDropEffects.None; e.Handled = true; }
    }

    /// <summary>Maustaste auf einem Namen mit Eintrag: vielleicht wird gleich gezogen.</summary>
    private void Ziehen_MausGedrueckt(object sender, MouseButtonEventArgs e)
    {
        _ziehStart = null;
        if (Plan.IsReadOnly || e.ClickCount > 1) return;
        var element = e.OriginalSource as DependencyObject;
        if (SucheEltern<DataGridCell>(element) is not { Column: PlanSpalte { Feld: "Name" }, IsEditing: false }) return;
        if (SucheEltern<DataGridRow>(element)?.Item is not PlanZeile { EinsatzId: not null } zeile) return;
        if (zeile.Art is Zeilenart.Tageskopf) return;
        _ziehStart = e.GetPosition(Plan);
        _ziehZeile = zeile;
    }

    /// <summary>Weit genug bewegt (wie Windows es einstellt): Ziehen beginnt.</summary>
    private void Ziehen_MausBewegt(object sender, MouseEventArgs e)
    {
        if (_ziehStart is not Point start || _ziehZeile is not { EinsatzId: int id } zeile) return;
        if (e.LeftButton != MouseButtonState.Pressed) { _ziehStart = null; return; }
        var jetzt = e.GetPosition(Plan);
        if (Math.Abs(jetzt.X - start.X) < SystemParameters.MinimumHorizontalDragDistance
            && Math.Abs(jetzt.Y - start.Y) < SystemParameters.MinimumVerticalDragDistance) return;

        _ziehStart = null;
        if (zeile.UrlaubsantragId != null)
        {
            Statuszeile.Text = "Urlaub lässt sich nicht verschieben (über „Urlaub“ ändern).";
            return;
        }
        Plan.CommitEdit(DataGridEditingUnit.Row, true);
        var daten = new DataObject(ZiehFormat, new ZiehDaten(id, zeile.Version, zeile.Name, zeile.Datum, zeile.SerienterminId));
        try
        {
            // Läuft, bis die Maustaste losgelassen wird (auch über einem anderen Fenster)
            // 1.434: Esc bricht ab (Windows macht das zwar von sich aus, hier ausdrücklich, damit es sicher gilt)
            DragDrop.AddQueryContinueDragHandler(Plan, EscBrichtAb);
            // 1.680: Move | Copy, damit Umschalt/Strg beim Loslassen „kopieren“ zeigen kann (Pluszeichen am Mauszeiger)
            try { DragDrop.DoDragDrop(Plan, daten, DragDropEffects.Move | DragDropEffects.Copy); }
            finally { DragDrop.RemoveQueryContinueDragHandler(Plan, EscBrichtAb); }
        }
        finally
        {
            ZiehZiel.Visibility = Visibility.Collapsed;
            _randTempo = 0;
            _randTimer?.Stop();
        }
    }

    /// <summary>Während des Ziehens: Esc gedrückt = abbrechen, nichts wird verschoben.</summary>
    private void EscBrichtAb(object sender, QueryContinueDragEventArgs e)
    {
        if (!e.EscapePressed) return;
        e.Action = DragAction.Cancel;
        e.Handled = true;
        Statuszeile.Text = "Verschieben abgebrochen.";
    }

    /// <summary>Wohin würde der Eintrag gerade fallen? null = hier geht es nicht.</summary>
    private PlanZeile? ZielZeile(DragEventArgs e, out DataGridRow? reihe)
    {
        reihe = SucheEltern<DataGridRow>(e.OriginalSource as DependencyObject);
        if (Plan.IsReadOnly || _db == null || !IstPlanZiehen(e.Data)) return null;
        if (reihe?.Item is not PlanZeile ziel || ziel.Art is Zeilenart.Tageskopf or Zeilenart.NichtImPlan) return null;
        if (ziel.Art == Zeilenart.Person && ziel.MitarbeiterId == null) return null;
        return ziel;
    }

    // 1.178 (Wunsch): Am Rand gleichmäßig weiterscrollen, auch wenn die Maus stillsteht
    // und auch über Tagesüberschriften (vorher: nur bei Mausbewegung, ruckelig, und an der
    // Überschrift des nächsten Tages blieb es stehen).
    private System.Windows.Threading.DispatcherTimer? _randTimer;
    private double _randTempo;   // Pixel je Takt, negativ = nach oben, 0 = steht

    private void RandScrollen(double maus)
    {
        double oben = Spaltenkopfhoehe(), unten = Plan.ActualHeight - BreiteWaagrechteLeiste();
        const double zone = 40;
        // Je näher am Rand, desto schneller (4 bis 30 Pixel je 30 ms, außerhalb des Plans bis 56)
        _randTempo = maus < oben + zone ? -(4 + 26 * Math.Clamp((oben + zone - maus) / zone, 0, 2))
                   : maus > unten - zone ? 4 + 26 * Math.Clamp((maus - (unten - zone)) / zone, 0, 2)
                   : 0;
        if (_randTempo == 0) { _randTimer?.Stop(); return; }
        if (_randTimer == null)
        {
            _randTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(30) };
            _randTimer.Tick += (_, _) =>
            {
                _planScroller ??= SucheKind<ScrollViewer>(Plan);
                if (_randTempo == 0 || _planScroller == null) { _randTimer!.Stop(); return; }
                _planScroller.ScrollToVerticalOffset(_planScroller.VerticalOffset + _randTempo);
            };
        }
        if (!_randTimer.IsEnabled) _randTimer.Start();
    }

    /// <summary>Höhe der waagrechten Bildlaufleiste unten im Plan (0, wenn keine da ist).</summary>
    private double BreiteWaagrechteLeiste()
    {
        _planScroller ??= SucheKind<ScrollViewer>(Plan);
        return _planScroller?.ComputedHorizontalScrollBarVisibility == Visibility.Visible ? SystemParameters.HorizontalScrollBarHeight : 0;
    }

    private void Ziehen_DragOver(object sender, DragEventArgs e)
    {
        // Zuerst: am Rand scrollen, egal worüber die Maus gerade ist
        if (IstPlanZiehen(e.Data)) RandScrollen(e.GetPosition(Plan).Y);
        var ziel = ZielZeile(e, out var reihe);
        e.Effects = ziel == null ? DragDropEffects.None
                  : e.Data.GetDataPresent(PoolFormat) || Kopieren(e.KeyStates) ? DragDropEffects.Copy : DragDropEffects.Move;
        e.Handled = true;
        if (ziel == null || reihe == null) { ZiehZiel.Visibility = Visibility.Collapsed; return; }

        // Grüne Leiste über der Zielzeile (gleiche Rechnung wie der Rahmen der aktuellen Zeile)
        double y = reihe.TranslatePoint(new Point(0, 0), Plan).Y;
        double oben = Math.Max(y, Spaltenkopfhoehe());
        ZiehZiel.Margin = new Thickness(0, oben, BreiteSenkrechteLeiste(), 0);
        ZiehZiel.Height = Math.Max(0, y + reihe.ActualHeight - oben);
        ZiehZiel.Visibility = Visibility.Visible;
    }

    private void Ziehen_Drop(object sender, DragEventArgs e)
    {
        _randTempo = 0;
        ZiehZiel.Visibility = Visibility.Collapsed;
        var ziel = ZielZeile(e, out _);
        if (ziel == null || _db == null) return;
        // 1.201: Auftrag aus dem Pool fallen gelassen
        if (e.Data.GetData(PoolFormat) is PoolAuftrag auftrag)
        {
            e.Handled = true;
            Activate();
            if (PoolUebernehmen(auftrag, ziel)) PoolGeaendert?.Invoke();
            _poolAbgelegtUm = DateTime.Now;   // 1.207: jetzt schließt Esc hier im Planer den Pool
            return;
        }
        if (e.Data.GetData(ZiehFormat) is not ZiehDaten d) return;
        e.Handled = true;
        bool kopieren = Kopieren(e.KeyStates);
        if (!kopieren)
        {
            // 1.680: ein „neu planen“/✕-Eintrag an einen späteren Tag gezogen: kopieren (alter bleibt stehen
            // und wird Termin✓) oder wirklich verschieben?
            var frage = KopierenFragen(d, ziel);
            if (frage == MessageBoxResult.Cancel) { Statuszeile.Text = "Verschieben abgebrochen."; return; }
            kopieren = frage == MessageBoxResult.Yes;
        }
        if (kopieren) EintragKopieren(d, ziel);
        else EintragVerschieben(d, ziel);
    }

    /// <summary>1.680 (Anwender 24.12.2026): Umschalt oder Strg beim Loslassen = kopieren statt verschieben.</summary>
    private static bool Kopieren(DragDropKeyStates tasten) =>
        (tasten & (DragDropKeyStates.ShiftKey | DragDropKeyStates.ControlKey)) != 0;

    /// <summary>
    /// 1.680: Steht beim gezogenen Eintrag „neu planen“ oder ✕ (ab dem Stichtag der Rückmeldung) und geht es an
    /// einen späteren Tag, fragen: Ja = kopieren (alter bleibt, wird Termin✓), Nein = verschieben, Abbrechen.
    /// Sonst: None (= einfach verschieben, ohne Frage).
    /// </summary>
    private MessageBoxResult KopierenFragen(ZiehDaten d, PlanZeile ziel)
    {
        var quelle = _alleZeilen.FirstOrDefault(z => z.EinsatzId == d.EinsatzId);
        if (quelle == null || string.IsNullOrWhiteSpace(quelle.Auftrag) || ziel.Datum <= d.Datum) return MessageBoxResult.None;
        string zeichen = quelle.Erledigt?.Split('\n')[0].Trim() ?? "";
        if (zeichen != "✕" && !zeichen.StartsWith("neu planen", StringComparison.OrdinalIgnoreCase)) return MessageBoxResult.None;
        if (_db?.RueckmeldungAb() is not { } ab || d.Datum < ab) return MessageBoxResult.None;
        return Meldung.Show(this,
            $"„{quelle.Auftrag.Trim()}“ steht am {Datumshilfe.Anzeige(d.Datum)} auf „{zeichen}“.\n\n" +
            "Ja = kopieren: der alte Eintrag bleibt stehen und bekommt „Termin✓“ (wurde neu eingeplant),\n" +
            $"        der neue steht am {Datumshilfe.Anzeige(ziel.Datum)} bei {ziel.Name}.\n" +
            "Nein = nur verschieben.\n\n" +
            "Tipp: Mit gedrückter Umschalt- oder Strg-Taste ziehen kopiert immer.",
            "Eintrag kopieren?", MessageBoxButton.YesNoCancel, MessageBoxImage.Question);
    }

    /// <summary>
    /// 1.680: Legt eine Kopie des gezogenen Eintrags in der Zielzeile an (Inhalt und Formatierung, ohne
    /// Erledigt/Gründe). War die Person ihr eigener AV, wird die Zielperson AV. Mit Strg + Z.
    /// Steht eine Auftragsnummer drin, springen frühere „neu planen“/✕ derselben Nummer auf Termin✓.
    /// VBA-Vergleich: Zeile kopieren und mit Inhalten + Formaten einfügen statt ausschneiden.
    /// </summary>
    private bool EintragKopieren(ZiehDaten d, PlanZeile ziel)
    {
        if (_db == null) return false;
        int? person = ziel.Art == Zeilenart.Info ? null : ziel.MitarbeiterId;
        int? standort = ziel.Art == Zeilenart.Info ? ziel.StandortId : null;
        if ((person == null) == (standort == null)) return false;
        string[] spalten = { "org_id", "av_mitarbeiter_id", "fahrzeug_id", "taetigkeit", "ort", "ort_link", "hinweis",
                             "zeit", "auftrag_nr", "auftrag_link", "produkt" };
        var formatFelder = PlanerDatenbank.FormatFelder.Values.Where(f => f is not ("eingetragen" or "gruende")).ToList();
        int umgestellt = 0;
        Handlungsergebnis? e;
        try
        {
            e = HandlungAusfuehren(h =>
            {
                umgestellt = 0;
                if (!h.Gibt(d.EinsatzId)) return;   // inzwischen gelöscht: nichts zu kopieren
                var werte = spalten.Select(s => (s, h.Feld(d.EinsatzId, s))).ToArray();
                // AV: war die Person ihr eigener AV, ist es am Ziel die neue Person; in einer Infozeile keiner
                var alterMa = h.Feld(d.EinsatzId, "mitarbeiter_id");
                for (int i = 0; i < werte.Length; i++)
                    if (werte[i].s == "av_mitarbeiter_id")
                        werte[i].Item2 = standort != null ? null
                                       : werte[i].Item2 is { } av and not DBNull && alterMa is { } am and not DBNull
                                         && Convert.ToInt32(av) == Convert.ToInt32(am) ? person : werte[i].Item2;
                var formate = formatFelder.Select(f => (Feld: f, Format: h.LeseFormat(d.EinsatzId, f))).Where(f => f.Format != null).ToList();
                int neu = h.Neu(ziel.Datum, person, standort, werte);
                foreach (var (feld, format) in formate) h.Format(neu, null, feld, format);
                umgestellt = h.UmgestellteTermine;
            }, "Der Plan wird neu geladen, dann bitte noch einmal ziehen.");
            if (e == null || !e.HatAenderung) return false;
        }
        catch (Exception fehler)
        {
            Meldung.Show(this, "Kopieren hat nicht geklappt (es wurde nichts geändert):\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            NeuLaden();
            return false;
        }
        string text = $"{d.Name} ({Datumshilfe.Anzeige(d.Datum)}) → {ziel.Name} ({Datumshilfe.Anzeige(ziel.Datum)})"
                      + (umgestellt > 0 ? $", {umgestellt} alte(r) auf Termin✓" : "");
        ZustandMerken("Kopiert: " + text, ziel.Datum, e);
        if (ziel.EinsatzId == null) ExtraZeileVerbrauchen(ziel);
        PoolGeaendert?.Invoke();
        Statuszeile.Text = "Kopiert: " + text + "   (Strg + Z nimmt die Kopie wieder weg)";
        NeuLaden();
        return true;
    }

    /// <summary>Verschiebt den gezogenen Eintrag in die Zielzeile (Person/Infozeile und Tag), mit Strg + Z.
    /// 1.152: eigene Methode, damit auch die Sichten (Horizontal, Personen-Woche) sie benutzen.
    /// hinweise = false: keine Meldungen danach (die Sicht setzt danach noch den AV und meldet selbst).
    /// Liefert true, wenn verschoben wurde.</summary>
    private bool EintragVerschieben(ZiehDaten d, PlanZeile ziel, bool hinweise = true)
    {
        if (_db == null) return false;
        int? person = ziel.Art == Zeilenart.Info ? null : ziel.MitarbeiterId;
        int? standort = ziel.Art == Zeilenart.Info ? ziel.StandortId : null;
        // Auf die eigene Zeile zurückgelassen: nichts tun
        if (ziel.EinsatzId == d.EinsatzId) return false;
        if (GesperrtWeilBearbeitet(d.EinsatzId, "Verschieben")) return false;   // 1.281

        int? ich = _benutzer?.Id;

        // Was wird verschoben? Der gezogene Eintrag, und bei einer Serie für mehrere Personen
        // auf Wunsch auch die Termine der anderen am selben Tag (um gleich viele Tage, jeder bleibt bei sich).
        var schritte = new List<(int Id, long? Version, DateOnly Datum, int? Person, int? Standort)>
        {
            (d.EinsatzId, d.Version, ziel.Datum, person, standort)
        };
        int tage = ziel.Datum.DayNumber - d.Datum.DayNumber;
        if (d.SerienterminId is int serie && tage != 0)
        {
            var serien = SerienAuswahl(serie, d.Name, "Serientermin verschieben",
                                       $"der Termin vom {Datumshilfe.Anzeige(d.Datum)} auf den {Datumshilfe.Anzeige(ziel.Datum)} verschoben werden");
            if (serien == null) return false;   // Abbrechen
            try
            {
                foreach (var (id, ma, st) in _db.SerienEintraegeAm(serien.Where(x => x.SerienId != serie).Select(x => x.SerienId), d.Datum))
                    schritte.Add((id, null, d.Datum.AddDays(tage), ma, st));

                // "Für alle": Der ganze Termin zieht auf einen anderen Tag, also bleibt auch der
                // gezogene Eintrag bei SEINER Person (Wunsch 28.11.2026). Die Zielzeile
                // sagt dann nur, an welchen Tag. Sonst stünde A danach bei C, und bei A fehlte einer.
                // "Nur A" darf weiter die Person wechseln (z. B. C springt für A ein).
                if (serien.Count > 1)
                {
                    var eigener = _db.SerienEintraegeAm(new[] { serie }, d.Datum).FirstOrDefault(x => x.EinsatzId == d.EinsatzId);
                    if (eigener.EinsatzId == d.EinsatzId)
                        schritte[0] = (d.EinsatzId, d.Version, ziel.Datum, eigener.MitarbeiterId, eigener.StandortId);
                }
            }
            catch (Exception fehler)
            {
                Meldung.Show(this, "Die anderen Termine der Serie konnten nicht gelesen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                             MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
        }

        // 1.293 (Wunsch 04.12.2026): Wird ein AV-Eintrag am SELBEN Tag zu einer anderen Person gezogen,
        // übernimmt die neue Person das Team: alle, die dem alten AV an dem Tag zugeteilt sind, bekommen
        // die neue Person als AV (nur Einträge unserer Abteilung), sofern der alte AV dort kein
        // weiteres AV-Eintrag mehr hat. Alles in derselben Handlung, ein Strg + Z holt alles zurück.
        // VBA-Vergleich: nach dem Ausschneiden/Einfügen der AV-Zeile in den Zeilen der Mitarbeiter
        // den AV-Namen per Schleife ersetzen.
        var team = TeamZumMitnehmen(d, ziel, person);

        // 1.185: alle Einträge (auch die der Geschwister-Serien) in EINER Transaktion verschieben.
        // Der gezogene Eintrag wird auf seine Version geprüft; ist ein Geschwister-Termin inzwischen weg,
        // geht es ohne ihn weiter. Schlägt etwas fehl, ist gar nichts verschoben (kein halbes Verschieben mehr).
        var erledigt = new List<(int Id, DateOnly Datum)>();
        Handlungsergebnis? e;
        try
        {
            e = HandlungAusfuehren(h =>
            {
                erledigt.Clear();
                foreach (var x in schritte)
                {
                    if (erledigt.Count > 0 && !h.Gibt(x.Id)) continue;   // Geschwister-Termin inzwischen weg
                    h.Verschieben(x.Id, x.Version, x.Datum, x.Person, x.Standort);
                    erledigt.Add((x.Id, x.Datum));
                }
                foreach (var t in team)
                    if (h.Gibt(t.EinsatzId!.Value)) h.Aendern(t.EinsatzId.Value, t.Version, ("av_mitarbeiter_id", person));
            }, "Der Plan wird neu geladen, dann bitte noch einmal ziehen.");
            if (e == null) return false;
        }
        catch (Exception fehler)
        {
            Meldung.Show(this, "Verschieben hat nicht geklappt (es wurde nichts verschoben):\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            NeuLaden();
            return false;
        }

        // Bei "Für alle" bleibt der Eintrag bei seiner Person, dann nur den Tag nennen
        bool beiSich = schritte[0].Person != person || schritte[0].Standort != standort;
        string text = (beiSich
            ? $"{d.Name}: {Datumshilfe.Anzeige(d.Datum)} → {Datumshilfe.Anzeige(ziel.Datum)}"
            : $"{d.Name} ({Datumshilfe.Anzeige(d.Datum)}) → {ziel.Name} ({Datumshilfe.Anzeige(ziel.Datum)})")
                      + (erledigt.Count > 1 ? $" und {erledigt.Count - 1} weitere der Serie" : "")
                      + (team.Count > 0 ? $", Team ({team.Count}) mit" : "");
        ZustandMerken("Verschoben: " + text, ziel.Datum, e);
        // 1.201: Für die Historie im Auftragspool merken (nur Einträge mit Auftragsnummer, Fehler egal)
        // 1.209: nicht, wenn der Eintrag gerade erst aus dem noch offenen Pool kam (nur Zurechtrücken)
        if (!_ausPoolEingeplant.Contains(d.EinsatzId))
            try { _db.PoolVerschiebungMerken(d.EinsatzId, d.Datum, d.Name, schritte[0].Datum, beiSich ? d.Name : ziel.Name, ich); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        PoolGeaendert?.Invoke();   // 1.209: offener Pool zeigt "Im Plan" und Historie gleich richtig
        if (ziel.EinsatzId == null && !beiSich) ExtraZeileVerbrauchen(ziel);   // in eine leere Zusatzzeile gezogen
        Statuszeile.Text = "Verschoben: " + text + "   (Strg + Z holt ihn zurück)";
        NeuLaden();   // sagt es auch den anderen Fenstern
        if (!hinweise) return true;

        // Landet ein Eintrag bei jemandem, der an dem Tag nicht (mehr) im Plan steht oder abwesend ist?
        var problem = ProblemeNachVerschieben(erledigt);
        if (problem.Count > 0)
            Meldung.Show(this, "Bitte prüfen:\n\n• " + string.Join("\n• ", problem), "Verschoben",
                         MessageBoxButton.OK, MessageBoxImage.Information);

        // Wer steht jetzt ohne AV da? (am alten und am neuen Tag)
        var ohne = OhneAvAm(d.Datum).Concat(ziel.Datum == d.Datum ? Enumerable.Empty<string>() : OhneAvAm(ziel.Datum))
                                    .Distinct().ToList();
        if (ohne.Count > 0)
            Meldung.Show(this, "Mitarbeiter ohne AV:\n\n• " + string.Join("\n• ", ohne) +
                               "\n\nSie sind orange umrandet, bis sie in „Gruppe“ einen AV bekommen.",
                         "Mitarbeiter ohne AV", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>
    /// 1.293: Wer zieht mit, wenn ein AV-Eintrag am selben Tag zu einer anderen Person wandert?
    /// Die Einträge (unserer Abteilung) aller, die dem alten AV an dem Tag zugeteilt sind. Leer, wenn
    /// es kein AV-Eintrag ist, der Tag wechselt oder der alte AV an dem Tag noch einen AV-Eintrag hat.
    /// </summary>
    private List<PlanZeile> TeamZumMitnehmen(ZiehDaten d, PlanZeile ziel, int? neuePerson)
    {
        var leer = new List<PlanZeile>();
        if (_db == null || neuePerson == null || ziel.Datum != d.Datum) return leer;
        try
        {
            var zeilen = Datumshilfe.Montag(d.Datum) == _angezeigterMontag ? _alleZeilen : Wochenplan.Laden(_db, d.Datum).Zeilen;
            var gezogen = zeilen.FirstOrDefault(z => z.EinsatzId == d.EinsatzId);
            if (gezogen?.MitarbeiterId is not int alt || gezogen.AvMitarbeiterId != alt || alt == neuePerson) return leer;
            bool nochAv = zeilen.Any(z => z.Datum == d.Datum && z.MitarbeiterId == alt && z.AvMitarbeiterId == alt
                                          && z.EinsatzId != null && z.EinsatzId != d.EinsatzId);
            if (nochAv) return leer;
            return zeilen.Where(z => z.Datum == d.Datum && z.AvMitarbeiterId == alt && z.MitarbeiterId != alt
                                     && z.EinsatzId != null && z.FremdeAbteilung == null)
                         .GroupBy(z => z.EinsatzId).Select(g => g.First()).ToList();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return leer; }
    }

    /// <summary>
    /// Nach dem Verschieben: Steht ein Eintrag jetzt bei einer Person, die an dem Tag nicht im
    /// Plan ist (z. B. schon ausgeschieden oder noch nicht da), oder die an dem Tag abwesend ist?
    /// Der Eintrag geht dabei nie verloren: "nicht im Plan" steht ganz unten am Tag.
    /// </summary>
    private List<string> ProblemeNachVerschieben(List<(int Id, DateOnly Datum)> verschoben)
    {
        var liste = new List<string>();
        if (_db == null) return liste;
        try
        {
            foreach (var woche in verschoben.GroupBy(v => Datumshilfe.Montag(v.Datum)))
            {
                var zeilen = woche.Key == _angezeigterMontag ? _alleZeilen : Wochenplan.Laden(_db, woche.Key).Zeilen;
                foreach (var (id, tag) in woche)
                {
                    var z = zeilen.FirstOrDefault(x => x.EinsatzId == id);
                    if (z == null) continue;
                    string wann = Datumshilfe.Anzeige(tag);
                    if (z.Art == Zeilenart.NichtImPlan)
                        liste.Add($"{z.Name} am {wann}: steht an dem Tag nicht im Plan (ausgeschieden, noch nicht da oder anderer Standort). " +
                                  "Der Eintrag steht ganz unten am Tag.");
                    else if (z.MitarbeiterId != null && zeilen.Any(x => x.Datum == tag && x.MitarbeiterId == z.MitarbeiterId
                                                                        && x.EinsatzId != id && x.Abwesend))
                        liste.Add($"{z.Name} am {wann}: ist an dem Tag abwesend.");
                }
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* nur ein Hinweis: wenn das Nachschauen scheitert, ist das Verschieben trotzdem fertig */ }
        return liste;
    }

    /// <summary>Namen (mit Datum) aller, die an diesem Tag einem AV zugeteilt sind, der dort nicht AV ist.</summary>
    private IEnumerable<string> OhneAvAm(DateOnly tag)
    {
        if (_db == null) return Enumerable.Empty<string>();
        var zeilen = Datumshilfe.Montag(tag) == _angezeigterMontag ? _alleZeilen : Wochenplan.Laden(_db, tag).Zeilen;
        return zeilen.Where(z => z.Datum == tag && z.OhneAv)
                     .Select(z => $"{z.Name} ({Datumshilfe.Anzeige(tag)})")
                     .Distinct();
    }
}
