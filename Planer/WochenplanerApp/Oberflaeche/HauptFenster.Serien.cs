// =====================================================================
//  HauptFenster.Serien.cs – Serientermine eintragen und entfernen
// =====================================================================
//  Noch ein Teil des Hauptfensters (partial class).
//    * Knopf "Serie …", Strg + S oder Rechtsklick
//      › "Serientermin eintragen …" öffnet das SerienFenster. Für wen
//      und was ist schon aus der markierten Zeile vorausgefüllt.
//    * Mit "＋" im Serienfenster bekommen mehrere Personen dieselbe Serie
//      (Schnellknöpfe Alle, Team, NOR ... und eigene Gruppen, siehe unten).
//    * Rechtsklick auf einen Serientermin › "Serie entfernen …".
//  Beides lässt sich mit Strg + Z zurücknehmen.
//  VBA-Vergleich: SerienTermin.Show und SerienTerminErstellen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private void Serie_Click(object sender, RoutedEventArgs e) => SerieEintragen(Plan.CurrentCell.Item as PlanZeile);
    private void Menue_Serie(object sender, RoutedEventArgs e) => SerieEintragen(ZeileAmCursor);
    private void Menue_SerieEntfernen(object sender, RoutedEventArgs e) { if (ZeileAmCursor is { } z) SerieEntfernen(z); }
    private void Menue_SerieAendern(object sender, RoutedEventArgs e)
    {
        if (_db == null || ZeileAmCursor is not { SerienterminId: int id } z) return;
        if (_db.LadeSerienVorlage(id) is { } serie) SerieEintragen(z, serie);
    }

    /// <summary>
    /// Öffnet das Serienfenster, vorausgefüllt mit der markierten Zeile, und speichert die Serie.
    /// bestehend gefüllt = "Serie ändern": das Fenster zeigt diese Serie, die Änderung gilt ab dem Tag der Zeile.
    /// </summary>
    private void SerieEintragen(PlanZeile? zeile, SerienVorlage? bestehend = null)
    {
        if (_db == null) return;
        if (Plan.IsReadOnly || !_darfSerien)
        {
            Meldung.Show(_db.NurLesen ? "Das Programm ist auf „nur lesen“ gestellt."
                         : Plan.IsReadOnly ? "Du hast kein Recht, im Plan zu arbeiten (Recht „planen“)."
                         : "Du hast kein Recht, Serientermine anzulegen (Recht „serien“).",
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        // Nur ein Serienfenster gleichzeitig: ist schon eins offen, das nach vorn holen
        if (_serienFenster is { IsVisible: true } offen)
        {
            if (offen.WindowState == WindowState.Minimized) offen.WindowState = WindowState.Normal;
            offen.Activate();
            Statuszeile.Text = "Das Serienfenster ist schon offen. Erst dort eintragen oder abbrechen.";
            return;
        }
        Plan.CommitEdit();

        // Für wen? Alle Personen dieser Woche (alphabetisch), dahinter die Infozeilen der Standorte
        var personen = _alleZeilen.Where(z => z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.MitarbeiterId != null)
                              .GroupBy(z => z.MitarbeiterId!.Value)
                              .Select(g => g.First())
                              .OrderBy(z => z.Name, StringComparer.CurrentCultureIgnoreCase)
                              .ToList();
        // 1.534 (Wunsch 13.12.2026): Infos für ALLE Gruppen, auch ohne Infozeile (Ausbildung, Steuerung ...).
        // Gruppen ohne Standort bekommen dafür zuerst ihren versteckten Info-Standort.
        List<Plangruppe> plangruppen;
        try
        {
            if (!_db.NurLesen) _db.InfoStandorteSicherstellen();   // NeuLaden nach dem Speichern der Serie zeigt die neue Zeile
            plangruppen = _db.LadePlangruppen();
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Info-Standorte", f); plangruppen = new(); }
        var infoZiele = plangruppen.Where(g => g.StandortId != null)
                                   .GroupBy(g => g.StandortId!.Value)
                                   .Select(g => new SerienZiel(null, g.Key, "Info " + g.First().Name))
                                   .ToList();
        // Infozeilen, die im Plan stehen, aber zu keiner Gruppe dieser Abteilung gehören, wie bisher dazu
        infoZiele.AddRange(_alleZeilen.Where(z => z.Art == Zeilenart.Info && z.StandortId is int st && infoZiele.All(i => i.StandortId != st))
                                      .GroupBy(z => z.StandortId!.Value)
                                      .Select(g => new SerienZiel(null, g.Key, "Info " + g.First().Plangruppe)));
        var ziele = personen.Select(z => new SerienZiel(z.MitarbeiterId, null, z.Name)).Concat(infoZiele).ToList();

        // Vorauswahl aus der markierten Zeile
        SerienZiel? vorauswahl = zeile switch
        {
            { Art: Zeilenart.Info, StandortId: int st } => ziele.FirstOrDefault(z => z.StandortId == st),
            { MitarbeiterId: int ma } => ziele.FirstOrDefault(z => z.MitarbeiterId == ma),
            _ => null
        };

        // Gruppe: im alten Planer ging jeder Mitarbeiter, hier ebenso (mit ID wie in der Spalte)
        var gruppen = personen.Select(z => new Auswahlwert(z.MitarbeiterId!.Value, z.IdNummer ?? z.Name, z.Name)).ToList();

        DateOnly start = zeile?.Datum ?? _angezeigterMontag;
        var fenster = new SerienFenster(ziele, vorauswahl, _orgs, gruppen, _fahrzeuge,
                                        bestehend == null && zeile?.EinsatzId != null ? zeile : null, start,
                                        (von, bis) => _db.LadeFeiertage(von, bis).Values
                                                         .Where(f => f.IstFrei).Select(f => f.Datum).ToHashSet())
        {
            Owner = this,
            KalenderFeiertage = (von, bis) => _db.LadeFeiertage(von, bis),   // für die Kalenderknöpfe
            Schnellgruppen = SchnellgruppenBilden(personen),
            GruppeSpeichern = (name, ids) =>
            {
                try { _db.SerienGruppeSpeichern(name, ids); return true; }
                catch (Exception fehler)
                {
                    Meldung.Show("Die Gruppe konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Gruppe merken",
                                 MessageBoxButton.OK, MessageBoxImage.Warning);
                    return false;
                }
            }
        };
        if (bestehend != null) fenster.Vorbelegen(bestehend, start, ziele);
        FensterGroesse.Anpassen(fenster, BlindFaktor);

        // Nicht modal (seit 1.30): Fenster zeigen und sofort zurück. Gespeichert wird erst,
        // wenn es mit "Termine eintragen" zugeht (Ereignis Closed).
        _serienFenster = fenster;
        fenster.Closed += (_, _) =>
        {
            _serienFenster = null;
            if (!fenster.Bestaetigt || fenster.Ziel is not { } ziel || fenster.Regel is not { } regel) return;
            Plan.CommitEdit();
            SerieSpeichern(fenster, ziel, regel, bestehend, start);
        };
        fenster.Show();
    }

    /// <summary>Das offene Serienfenster (null = keins). Es darf nur eins geben.</summary>
    private SerienFenster? _serienFenster;

    /// <summary>Serienfenster mit OK geschlossen: Serie anlegen oder ändern.</summary>
    private void SerieSpeichern(SerienFenster fenster, SerienZiel ziel, SerienRegel regel, SerienVorlage? bestehend, DateOnly start)
    {
        if (_db == null) return;
        if (bestehend != null)
        {
            SerieAendernSpeichern(bestehend, fenster, ziel, regel, start);
            return;
        }

        try
        {
            // Jede Person bekommt ihre eigene Serie (wie einzeln eingetragen),
            // aber Strg + Z nimmt alle zusammen zurück.
            var fuerWen = fenster.Ziele.Count > 0 ? fenster.Ziele : new List<SerienZiel> { ziel };
            var angelegt = new List<(SerienZiel Ziel, SerienErgebnis Ergebnis)>();
            try
            {
                foreach (var z in fuerWen)
                    angelegt.Add((z, _db.SerieAnlegen(regel, fenster.Tage, z.MitarbeiterId, z.StandortId,
                                                      _benutzer?.Id, fenster.Inhalt)));
            }
            catch when (angelegt.Count > 0)
            {
                // Halb fertig? Lieber alles zurücknehmen, sonst weiß keiner, wer die Serie hat
                foreach (var (_, e) in angelegt) _db.SerieEntfernen(e.SerienId, null, auchGeaenderte: true);
                throw;
            }

            // Zusammen angelegt = eine Gruppe: später gemeinsam ändern oder entfernen
            if (angelegt.Count > 1)
                _db.SerienGruppieren(angelegt.Select(a => a.Ergebnis.SerienId).ToList());

            int termine = angelegt.Sum(a => a.Ergebnis.EinsatzIds.Count);
            string fuer = fuerWen.Count == 1 ? ziel.Name : $"{fuerWen.Count} Personen";
            // Zurücknehmen entfernt alle Termine (die Vorlagen bleiben), Wiederholen holt sie mit denselben IDs zurück
            List<EinsatzSicherung> entfernt = new();
            Merken($"Serie für {fuer} ({termine} Termine)", regel.Von,
                   () => entfernt = angelegt.SelectMany(a => _db.SerieEntfernen(a.Ergebnis.SerienId, null, auchGeaenderte: true)).ToList(),
                   () => _db.Wiederherstellen(entfernt));
            NeuLaden();

            string text = $"{termine} Termine für {fuer} eingetragen " +
                          $"({Serienmuster.Beschreibung(regel)}, {Datumshilfe.Anzeige(regel.Von)} bis {Datumshilfe.Anzeige(regel.Bis)}).";
            Statuszeile.Text = text + "  Strg + Z nimmt " + (fuerWen.Count == 1 ? "die ganze Serie" : "alle Serien") + " zurück.";

            // Wie im alten Planer: Tage melden, an denen schon etwas stand (je Person)
            var belegt = angelegt.Where(a => a.Ergebnis.SchonBelegt.Count > 0).ToList();
            if (belegt.Count > 0)
                Meldung.Show(text + "\n\n" +
                                "Dort stand schon etwas, der Termin steht in einer weiteren Zeile:\n" +
                                string.Join("\n", belegt.Take(15).Select(a => (fuerWen.Count > 1 ? a.Ziel.Name + ": " : "") +
                                                    string.Join(", ", a.Ergebnis.SchonBelegt.Select(Datumshilfe.Anzeige)))) +
                                (belegt.Count > 15 ? $"\n… und {belegt.Count - 15} weitere" : ""),
                                "Serientermin", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Serie konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// Schnellknöpfe für "Mehrere Personen" im Serienfenster:
    /// Alle, das Team, dann je Haken unten rechts (Standorte, SB, Steuerer, Azubis ...).
    /// Team = wer die Team-Qualifikation hat (Einstellung team_qualifikation),
    /// nicht wer gerade mit der Team-Org eingeteilt ist (Wunsch, 26.11.2026).
    /// </summary>
    private List<Schnellgruppe> SchnellgruppenBilden(List<PlanZeile> personen)
    {
        var liste = new List<Schnellgruppe>
        {
            new("Alle", personen.Select(p => p.MitarbeiterId!.Value).ToList(), Erklaerung: "Alle Personen"),
        };
        try
        {
            if (_db!.TeamQualifikation is { } quali)
            {
                var team = _db.TeamMitglieder();
                liste.Add(new(_db.TeamName, personen.Select(p => p.MitarbeiterId!.Value).Where(team.Contains).ToList(),
                              Erklaerung: $"Das {_db.TeamText} (Qualifikation {quali})"));
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        // Wie die Haken unten rechts (ohne Team-Orgs)
        foreach (var (kurz, gruppen) in _haken)
        {
            var ids = personen.Where(p => gruppen.Contains(p.Plangruppe, StringComparer.OrdinalIgnoreCase))
                              .Select(p => p.MitarbeiterId!.Value).ToList();
            if (ids.Count > 0)
                liste.Add(new(kurz, ids, Erklaerung: "Plangruppe " + string.Join(", ", gruppen)));
        }
        // Eigene Gruppen für Serientermine gibt es nicht mehr (Wunsch 27.11.2026: "brauche ich nicht")
        return liste;
    }

    /// <summary>
    /// Wurde die Serie zusammen mit anderen angelegt (Serie für mehrere Personen)?
    /// Dann fragen: nur diese Person oder alle. Ergebnis: die Serien, -1-Liste = Abbrechen (null).
    /// </summary>
    private List<SerienGeschwister>? SerienAuswahl(int serienId, string name, string titel, string was)
    {
        var geschwister = _db!.LadeSerienGeschwister(serienId);
        var ich = geschwister.FirstOrDefault(g => g.SerienId == serienId) ?? new SerienGeschwister(serienId, null, null, name);
        if (geschwister.Count <= 1) return new List<SerienGeschwister> { ich };
        int wahl = Frage(titel,
            $"Diese Serie wurde zusammen für {geschwister.Count} Personen angelegt:\n" +
            string.Join(", ", geschwister.Select(g => g.Name)) + $"\n\nFür wen soll {was}?",
            $"Nur {name}", $"Für alle {geschwister.Count}", "Abbrechen");
        return wahl switch { 0 => new List<SerienGeschwister> { ich }, 1 => geschwister, _ => null };
    }

    /// <summary>
    /// Speichert "Serie ändern" (siehe PlanerDatenbank.SerieAendern) und merkt es für Strg + Z / Strg + Y.
    /// abTag = der angeklickte Termin: ab da (oder ab dem neuen Datum Start, wenn das früher liegt)
    /// gilt die Änderung. War die Serie für mehrere Personen, geht es auf Wunsch für alle.
    /// </summary>
    private void SerieAendernSpeichern(SerienVorlage alt, SerienFenster fenster, SerienZiel ziel, SerienRegel regel, DateOnly abTag)
    {
        if (_db == null) return;
        // Während das Fenster offen war, konnte man weiterplanen: gibt es die Serie noch?
        if (_db.LadeSerienVorlage(alt.Id) == null)
        {
            Meldung.Show("Diese Serie gibt es nicht mehr (sie wurde inzwischen entfernt). Die Änderung wurde nicht gespeichert.",
                         "Serie ändern", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        var serien = SerienAuswahl(alt.Id, ziel.Name, "Serie ändern", "die Änderung gelten");
        if (serien == null) return;

        var erledigt = new List<(string Name, SerienAenderung Aenderung)>();
        try
        {
            foreach (var serie in serien)
            {
                // Die angeklickte Serie bekommt die Person aus dem Fenster (dort kann man sie ändern),
                // die anderen bleiben bei ihrer Person.
                bool ich = serie.SerienId == alt.Id;
                var (ma, st, name) = ich ? (ziel.MitarbeiterId, ziel.StandortId, ziel.Name) : (serie.MitarbeiterId, serie.StandortId, serie.Name);
                erledigt.Add((name, _db.SerieAendern(serie.SerienId, abTag, regel, fenster.Tage, ma, st, _benutzer?.Id, fenster.Inhalt)));
            }
        }
        catch (Exception fehler)
        {
            // Halb fertig? Was schon geändert ist, zurücknehmen, damit alle gleich bleiben
            foreach (var (_, a) in Enumerable.Reverse(erledigt)) _db.SerieAenderungAnwenden(a, rueckwaerts: true);
            Meldung.Show("Die Serie konnte nicht geändert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        // Weiter als Gruppe, damit die nächste Änderung wieder für alle gehen kann
        if (erledigt.Count > 1) _db.SerienGruppieren(erledigt.Select(e => e.Aenderung.NeuId).ToList());

        var ab = abTag < regel.Von ? abTag : regel.Von;
        string fuer = erledigt.Count == 1 ? erledigt[0].Name : $"{erledigt.Count} Personen";
        Merken($"Serie für {fuer} geändert ab {Datumshilfe.Anzeige(ab)}", ab,
               () => { foreach (var (_, a) in Enumerable.Reverse(erledigt)) _db.SerieAenderungAnwenden(a, rueckwaerts: true); },
               () => { foreach (var (_, a) in erledigt) _db.SerieAenderungAnwenden(a, rueckwaerts: false); });
        NeuLaden();

        int altZahl = erledigt.Sum(e => e.Aenderung.Entfernt.Count), neuZahl = erledigt.Sum(e => e.Aenderung.Neu.Count);
        string text = $"Serie für {fuer} ab {Datumshilfe.Anzeige(ab)} geändert: " +
                      $"{altZahl} alte Termine ersetzt durch {neuZahl} neue ({Serienmuster.Beschreibung(regel)}).";
        Statuszeile.Text = text + "  Strg + Z nimmt die Änderung zurück.";

        var hinweise = new List<string>();
        string Wer(string n) => erledigt.Count > 1 ? n + ": " : "";
        foreach (var (name, a) in erledigt)
        {
            if (a.Behalten.Count > 0)
                hinweise.Add(Wer(name) + "von Hand geändert und deshalb stehen geblieben: " +
                             string.Join(", ", a.Behalten.Select(Datumshilfe.Anzeige)));
            if (a.SchonBelegt.Count > 0)
                hinweise.Add(Wer(name) + "dort stand schon etwas, der Termin steht in einer weiteren Zeile: " +
                             string.Join(", ", a.SchonBelegt.Select(Datumshilfe.Anzeige)));
        }
        if (hinweise.Count > 0)
            Meldung.Show(text + "\n\n" + string.Join("\n\n", hinweise.Take(15)), "Serie ändern",
                            MessageBoxButton.OK, MessageBoxImage.Information);
    }

    /// <summary>Entfernt die Serie des markierten Termins: ab diesem Tag oder ganz.</summary>
    private void SerieEntfernen(PlanZeile zeile)
    {
        if (_db == null || Plan.IsReadOnly || !_darfSerien || zeile.SerienterminId is not int serienId) return;
        try
        {
            var serie = _db.LadeSerie(serienId, zeile.Datum);
            if (serie == null) return;
            var serien = SerienAuswahl(serienId, zeile.Name, "Serie entfernen", "die Serie entfernt werden");
            if (serien == null) return;
            string wer = serien.Count == 1 ? zeile.Name : $"alle {serien.Count} Personen";

            int wahl = Frage("Serie entfernen",
                $"Serie für {zeile.Name}: {serie.Beschreibung}, {Datumshilfe.Anzeige(serie.Von)} bis {Datumshilfe.Anzeige(serie.Bis)}.\n" +
                $"Davon stehen noch {serie.Gesamt} Termine im Plan, {serie.AbTag} ab dem {Datumshilfe.Anzeige(zeile.Datum)}.\n\n" +
                "Was soll entfernt werden?",
                $"Ab {Datumshilfe.Anzeige(zeile.Datum)} ({serie.AbTag})", $"Ganze Serie ({serie.Gesamt})", "Abbrechen");
            if (wahl is not (0 or 1)) return;
            DateOnly? ab = wahl == 0 ? zeile.Datum : null;

            // Von Hand geänderte Termine: lieber nachfragen, die hat jemand bewusst angepasst
            int geaendert = serien.Sum(x => _db.LadeSerie(x.SerienId, ab ?? DateOnly.MinValue)?.AbTagGeaendert ?? 0);
            bool auchGeaenderte = false;
            if (geaendert > 0)
            {
                var antwort = Meldung.Show(null, 
                    $"{geaendert} dieser Termine wurden nachträglich von Hand geändert. Sollen sie auch weg?",
                    "Serie entfernen", MessageBoxButton.YesNoCancel, MessageBoxImage.Question, new[] { "Auch diese entfernen", "Diese stehen lassen", "Abbrechen" });
                if (antwort == MessageBoxResult.Cancel) return;
                auchGeaenderte = antwort == MessageBoxResult.Yes;
            }

            List<EinsatzSicherung> AlleEntfernen() =>
                serien.SelectMany(x => _db.SerieEntfernen(x.SerienId, ab, auchGeaenderte)).ToList();
            var geloescht = AlleEntfernen();
            if (geloescht.Count > 0)
                Merken($"Serie von {wer} entfernt ({geloescht.Count} Termine)", zeile.Datum,
                       () => _db.Wiederherstellen(geloescht),
                       () => geloescht = AlleEntfernen());
            NeuLaden();
            Statuszeile.Text = $"{geloescht.Count} Termine der Serie von {wer} entfernt.  Strg + Z holt sie zurück.";
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Serie konnte nicht entfernt werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// Kleine Frage mit eigenen Knöpfen (eine MessageBox kann nur Ja/Nein/Abbrechen).
    /// Ergebnis: Nummer des Knopfs (0, 1, ...), -1 = Fenster geschlossen.
    /// VBA-Vergleich: ein Mini-UserForm, das nur eine Zahl zurückgibt.
    /// </summary>
    private int Frage(string titel, string text, params string[] knoepfe)
    {
        int ergebnis = -1;
        var fenster = new Window
        {
            Title = titel, Owner = this, SizeToContent = SizeToContent.WidthAndHeight, MaxWidth = 640,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        // WrapPanel: bei vielen Knöpfen (z. B. Urlaub "Alle / Nur dieser Tag") in die nächste Zeile umbrechen
        var leiste = new WrapPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                      Margin = new Thickness(0, 14, 0, 0) };
        for (int i = 0; i < knoepfe.Length; i++)
        {
            int nr = i;   // eigene Kopie für den Klick (sonst hätten alle Knöpfe das letzte i)
            var knopf = new Button
            {
                Content = knoepfe[i], Style = (Style)Application.Current.FindResource("DunklerKnopf"),
                Padding = new Thickness(14, 5, 14, 5), Margin = new Thickness(8, 0, 0, 0),
                IsDefault = i == 0, IsCancel = i == knoepfe.Length - 1
            };
            knopf.Click += (_, _) => { ergebnis = nr; fenster.Close(); };
            leiste.Children.Add(knopf);
        }

        var inhalt = new StackPanel { Margin = new Thickness(16) };
        inhalt.Children.Add(new TextBlock
        {
            Text = text, TextWrapping = TextWrapping.Wrap, FontSize = 13,
            Foreground = (Brush)Application.Current.FindResource("LeisteSchrift")
        });
        inhalt.Children.Add(leiste);
        fenster.Content = inhalt;
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        fenster.ShowDialog();
        return ergebnis == knoepfe.Length - 1 ? -1 : ergebnis;   // letzter Knopf = Abbrechen
    }
}
