// =====================================================================
//  HauptFenster.Urlaub.cs – Urlaub beantragen, genehmigen, Sperren
// =====================================================================
//  * Knopf "Urlaub …" (neben "Serie …"): jeder beantragt seinen eigenen
//    Urlaub (UrlaubFenster). Strg + Z nimmt den Antrag zurück.
//  * Beantragter Urlaub steht als "beantragt" (hellblau) in Org, sichtbar
//    nur für Steuerer (Recht 'urlaub') und den Antragsteller.
//    Doppelklick darauf (Steuerer): Genehmigen oder Ablehnen.
//  * Zahnrad › "Urlaubssperren …" (nur Steuerer): Tage, an denen kein
//    Antrag geht. Zahnrad › "Abwesenheitsplaner …".
//  * 1.499: Der Knopf "Urlaub" leuchtet bei Steuerern in der Signalfarbe
//    des Designs mit "!", solange Anträge warten (HauptFenster.UrlaubSignal.cs).
//    Jeder sieht im Urlaubsfenster seine offenen Anträge und kann sie
//    ändern oder zurückziehen, solange noch nicht entschieden ist.
//  Später: E-Mail an den Antragsteller nach dem Genehmigen/Ablehnen.
//  VBA-Vergleich: ein UserForm "Urlaubsantrag" und ein Doppelklick-Ereignis.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Darf beantragten Urlaub sehen und entscheiden, Sperren eintragen (Recht 'urlaub').</summary>
    private bool _darfUrlaub;

    /// <summary>Wer schaut auf den Plan (für "beantragt" ein- oder ausblenden).</summary>
    private UrlaubSicht UrlaubSichtJetzt => new(_benutzer?.Id, _darfUrlaub);

    private UrlaubRegeln UrlaubRegelnLaden()
    {
        try { return UrlaubRegeln.AusEinstellungen(_db!.LadeEinstellungswerte()); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return UrlaubRegeln.Standard; }
    }

    /// <summary>Kann hier Urlaub genutzt werden? Sonst Meldung und false.</summary>
    private bool UrlaubMoeglich()
    {
        string? grund = _db == null ? "Keine Datenbank."
                      : _db.NurLesen ? "Das Programm ist auf „nur lesen“ gestellt."
                      : !_db.HatUrlaub ? "Die Datenbank kennt den Urlaub noch nicht (Datenbankmodell Version 6)."
                      : _benutzer == null ? $"Dein Windows-Benutzer ({_windowsBenutzer}) ist keinem Mitarbeiter zugeordnet " +
                                            "(Spalte windows_user in der Tabelle mitarbeiter)."
                      : null;
        if (grund == null) return true;
        Meldung.Show(grund, "Urlaub", MessageBoxButton.OK, MessageBoxImage.Information);
        return false;
    }

    // -----------------------------------------------------------------
    //  Beantragen
    // -----------------------------------------------------------------
    /// <summary>
    /// 1.810 (Wunsch Anwender 02.01.2027): Liegen Anträge vor („Urlaub !“), landet der Steuerer mit dem Klick gleich im
    /// Abwesenheitsplaner beim ersten offenen Antrag. Den eigenen Urlaub beantragt er dann per Rechtsklick auf den Knopf.
    /// VBA-Vergleich: If offeneAntraege > 0 Then frmAbwesenheit.Show Else frmUrlaub.Show.
    /// </summary>
    private void Urlaub_Click(object sender, RoutedEventArgs e)
    {
        if (_darfUrlaub && _urlaubOffen > 0 && _db != null)
        {
            Plan.CommitEdit();
            DateOnly start = _angezeigterMontag;
            try
            {
                if (_db.LadeOffeneAntraegeKurz().FirstOrDefault() is { } erster)
                    start = erster.Von.AddDays(-((int)erster.Von.DayOfWeek + 6) % 7);   // Montag der Woche
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            if (start < Heute().AddDays(-((int)Heute().DayOfWeek + 6) % 7)) start = Heute().AddDays(-((int)Heute().DayOfWeek + 6) % 7);
            AbwesenheitsPlanerOeffnen(start)?.ErstenAntragZeigen();
            return;
        }
        UrlaubFensterOeffnen();
    }

    /// <summary>1.810: Rechtsklick auf „Urlaub“ = immer das Urlaubsfenster (eigenen Urlaub beantragen), auch wenn Anträge vorliegen.</summary>
    private void UrlaubKnopfMenue()
    {
        var menue = new ContextMenu();
        var eigen = new MenuItem { Header = "Eigenen Urlaub beantragen …" };
        eigen.Click += (_, _) => UrlaubFensterOeffnen();
        var planer = new MenuItem { Header = "Abwesenheitsplaner …" };
        planer.Click += (_, _) => AbwesenheitsPlanerOeffnen(_angezeigterMontag);
        menue.Items.Add(eigen);
        menue.Items.Add(planer);
        KnopfUrlaub.ContextMenu = menue;
    }

    /// <summary>Urlaubsfenster öffnen. aendern (1.499) = gleich diesen offenen Antrag zum Ändern vorbelegen.</summary>
    private void UrlaubFensterOeffnen(OffenerUrlaubsantrag? aendern = null)
    {
        Plan.CommitEdit();
        if (!UrlaubMoeglich() || _benutzer is not { } ich) return;
        // Nur ein Urlaubsfenster gleichzeitig
        if (_urlaubFenster is { IsVisible: true } offen)
        {
            if (offen.WindowState == WindowState.Minimized) offen.WindowState = WindowState.Normal;
            offen.Activate();
            if (aendern != null) offen.AendernBeginnen(aendern);
            return;
        }

        // Vorschlag: der markierte Tag, sonst der Montag der angezeigten Woche
        DateOnly start = (Plan.CurrentCell.Item as PlanZeile)?.Datum ?? _angezeigterMontag;
        if (start < Heute()) start = Heute();

        var fenster = new UrlaubFenster(_db!, ich.Id, ich.Name, start, UrlaubRegelnLaden())
        {
            Owner = this,
            PlanerOeffnen = tag => AbwesenheitsPlanerOeffnen(tag),
            Zurueckziehen = antrag => UrlaubZurueckziehen(antrag)
        };
        // 1.499: Steuerer sehen oben, wie viele Anträge warten
        if (_darfUrlaub)
            try { fenster.OffeneZeigen(_db!.OffeneUrlaubsantraege(), _db.ErsterOffenerUrlaubstag()); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (aendern != null) fenster.AendernBeginnen(aendern);
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        // Nicht modal (seit 1.30): beantragt wird erst, wenn das Fenster mit "Anmelden" zugeht
        _urlaubFenster = fenster;
        fenster.Closed += (_, _) =>
        {
            _urlaubFenster = null;
            if (!fenster.Bestaetigt || fenster.Tage.Count == 0) return;
            if (fenster.AendernAntragId is int antrag) UrlaubAendernSpeichern(antrag, fenster.Tage, ich);
            else UrlaubSpeichern(fenster, ich);
        };
        fenster.Show();
    }

    /// <summary>Das offene Urlaubsfenster (null = keins).</summary>
    private UrlaubFenster? _urlaubFenster;

    /// <summary>Urlaubsfenster mit "Anmelden" geschlossen: Antrag speichern.</summary>
    private void UrlaubSpeichern(UrlaubFenster fenster, (int Id, string Name) ich)
    {
        Plan.CommitEdit();
        try
        {
            int? gruppe = _db!.LadePersonen(fenster.Tage[0]).FirstOrDefault(p => p.MitarbeiterId == ich.Id)?.PlangruppeId;
            int antrag = _db.UrlaubBeantragen(ich.Id, gruppe, fenster.Tage, ich.Id);
            var tage = fenster.Tage;
            string zeitraum = tage.Count == 1 ? Datumshilfe.Anzeige(tage[0])
                                              : $"{Datumshilfe.Anzeige(tage[0])} bis {Datumshilfe.Anzeige(tage[^1])}";
            UrlaubsantragSicherung? entfernt = null;
            Merken($"Urlaub beantragt ({tage.Count} Tage, {zeitraum})", tage[0],
                   () => entfernt = _db.UrlaubsantragEntfernen(antrag),
                   () => { if (entfernt != null) _db.UrlaubsantragWiederherstellen(entfernt); });
            NeuLaden();
            Statuszeile.Text = $"Urlaub beantragt: {tage.Count} Tag{(tage.Count == 1 ? "" : "e")} ({zeitraum}). " +
                               "Ein Steuerer muss ihn noch genehmigen.  Strg + Z nimmt den Antrag zurück.";
            // 1.525 (Regeln 2.5): Engpass in der Team-Rotation? Der Antrag bleibt trotzdem gestellt.
            string engpass = _db.UrlaubVerteilungsHinweis(ich.Id, ich.Name, tage, Heute(), mitDienst: false);
            if (engpass.Length > 0)
                Meldung.Show(this, "Dein Antrag ist gestellt. Bitte beachten:\n\n" + engpass, "Urlaub",
                             MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        catch (Exception fehler)
        {
            Meldung.Show("Der Urlaub konnte nicht beantragt werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Urlaub",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// 1.499: Eigenen offenen Antrag mit neuen Tagen speichern. Strg + Z holt die alten Tage zurück.
    /// Hat inzwischen ein Steuerer entschieden, wird nichts geändert (Meldung).
    /// </summary>
    private void UrlaubAendernSpeichern(int antrag, List<DateOnly> tage, (int Id, string Name) ich)
    {
        Plan.CommitEdit();
        try
        {
            int? gruppe = _db!.LadePersonen(tage[0]).FirstOrDefault(p => p.MitarbeiterId == ich.Id)?.PlangruppeId;
            var alt = _db.UrlaubsantragAendern(antrag, ich.Id, gruppe, tage, ich.Id);
            string zeitraum = tage.Count == 1 ? Datumshilfe.Anzeige(tage[0])
                                              : $"{Datumshilfe.Anzeige(tage[0])} bis {Datumshilfe.Anzeige(tage[^1])}";
            // Strg + Z: neuen Stand sichern und entfernen, alten zurückholen. Strg + Y umgekehrt.
            UrlaubsantragSicherung? neu = null;
            Merken($"Urlaubsantrag geändert ({zeitraum})", tage[0],
                   () => { neu = _db.UrlaubsantragEntfernen(antrag); _db.UrlaubsantragWiederherstellen(alt); },
                   () => { if (neu != null) { alt = _db.UrlaubsantragEntfernen(antrag); _db.UrlaubsantragWiederherstellen(neu); } });
            NeuLaden();
            Statuszeile.Text = $"Urlaubsantrag geändert: {tage.Count} Tag{(tage.Count == 1 ? "" : "e")} ({zeitraum}). " +
                               "Ein Steuerer muss ihn noch genehmigen.  Strg + Z nimmt die Änderung zurück.";
        }
        catch (PlanerDatenbank.UrlaubSchonEntschiedenException)
        {
            Meldung.Show("Über diesen Antrag hat inzwischen ein Steuerer entschieden. Er kann nicht mehr geändert werden.\n\n" +
                         "Für andere Tage bitte einen neuen Antrag stellen.", "Urlaub", MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
        }
        catch (Exception fehler)
        {
            Meldung.Show("Der Urlaubsantrag konnte nicht geändert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Urlaub",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>1.499: Eigenen offenen Antrag zurückziehen. Strg + Z holt ihn zurück. true = hat geklappt.</summary>
    private bool UrlaubZurueckziehen(int antrag)
    {
        Plan.CommitEdit();
        try
        {
            var a = _db!.LadeUrlaubsantrag(antrag);
            var weg = _db.UrlaubsantragZurueckziehen(antrag);
            DateOnly tag = a?.Tage.FirstOrDefault() ?? _angezeigterMontag;
            Merken("Urlaubsantrag zurückgezogen", tag,
                   () => _db.UrlaubsantragWiederherstellen(weg),
                   () => weg = _db.UrlaubsantragEntfernen(antrag));
            NeuLaden();
            Statuszeile.Text = "Urlaubsantrag zurückgezogen.  Strg + Z holt ihn zurück.";
            return true;
        }
        catch (PlanerDatenbank.UrlaubSchonEntschiedenException)
        {
            Meldung.Show("Über diesen Antrag hat inzwischen ein Steuerer entschieden. Er kann nicht mehr zurückgezogen werden.",
                         "Urlaub", MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
        }
        catch (Exception fehler)
        {
            Meldung.Show("Der Urlaubsantrag konnte nicht zurückgezogen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Urlaub",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        return false;
    }

    // -----------------------------------------------------------------
    //  Genehmigen / Ablehnen (Doppelklick auf "beantragt" in Org)
    // -----------------------------------------------------------------
    private void UrlaubDoppelklick(PlanZeile zeile)
    {
        if (zeile.UrlaubsantragId is not int antrag) return;
        if (!_darfUrlaub)
        {
            // 1.499 (Anwender 09.12.2026): eigener offener Antrag: ändern oder zurückziehen
            if (_benutzer is { } ich && zeile.MitarbeiterId == ich.Id && UrlaubMoeglich())
            {
                var offen = _db!.MeineOffenenUrlaubsantraege(ich.Id).FirstOrDefault(a => a.Id == antrag);
                if (offen == null) { NeuLaden(); return; }   // inzwischen entschieden
                string zeitraum = offen.Von == offen.Bis ? Datumshilfe.Anzeige(offen.Von)
                                                         : $"{Datumshilfe.Anzeige(offen.Von)} bis {Datumshilfe.Anzeige(offen.Bis)}";
                var wahl = Meldung.Show(this, $"Dein Urlaub ({zeitraum}) ist beantragt. Ein Steuerer muss ihn noch genehmigen.\n\n" +
                                              "Solange kannst du ihn noch ändern oder zurückziehen.", "Urlaub",
                                        MessageBoxButton.YesNoCancel, MessageBoxImage.Information,
                                        new[] { "Ändern …", "Zurückziehen", "Schließen" });
                if (wahl == MessageBoxResult.Yes) UrlaubFensterOeffnen(offen);
                else if (wahl == MessageBoxResult.No) UrlaubZurueckziehen(antrag);
                return;
            }
            Meldung.Show("Dieser Urlaub ist beantragt. Ein Steuerer muss ihn noch genehmigen.", "Urlaub",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        UrlaubEntscheiden(antrag, zeile.Datum);
    }

    /// <summary>
    /// Fragt "Genehmigen / Ablehnen" und speichert. true = es wurde entschieden.
    /// tag = der angeklickte Tag: Hat der Antrag mehrere Tage, kann man auch nur diesen
    /// einen Tag entscheiden (der Antrag wird dafür geteilt, siehe UrlaubsantragTeilen).
    /// </summary>
    private bool UrlaubEntscheiden(int antragId, DateOnly? tag = null)
    {
        try { return UrlaubEntscheidenInnen(antragId, tag); }
        finally { UrlaubSignalPruefen(sofort: true, frisch: true); }   // 1.810: „!“ gleich neu zählen, nicht erst nach bis zu 2 Minuten
    }

    private bool UrlaubEntscheidenInnen(int antragId, DateOnly? tag)
    {
        if (_db == null || Plan.IsReadOnly) return false;
        Plan.CommitEdit();
        _urlaubSignalGeprueft = DateTime.MinValue;   // 1.499: danach gleich neu zählen (Knopf "Urlaub !")
        Urlaubsantrag? antrag;
        try { antrag = _db.LadeUrlaubsantrag(antragId); }
        catch (Exception fehler) { Meldung.Show(Fehlerprotokoll.Verstaendlich(fehler), "Urlaub", MessageBoxButton.OK, MessageBoxImage.Warning); return false; }
        if (antrag == null || antrag.Status != PlanerDatenbank.UrlaubBeantragt)
        {
            Meldung.Show("Über diesen Antrag wurde schon entschieden.", "Urlaub", MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
            return false;
        }

        // Die Arbeitslage dazu: wie viele fehlen an dem Tag mit den meisten Abwesenden?
        string lage = "";
        try
        {
            var tage = Abwesenheit.Berechnen(_db, antrag.MitarbeiterId, antrag.Von, antrag.Bis, UrlaubRegelnLaden())
                                  .Where(t => t.Arbeitstag && antrag.Tage.Contains(t.Tag)).ToList();
            if (tage.Count > 0)
            {
                // Der Antrag selbst zählt in "Abwesend" nicht mit (er ist ja der Antragsteller)
                var hoechster = tage.OrderByDescending(t => t.Abwesend).First();
                lage = $"\n\nAm {Datumshilfe.Anzeige(hoechster.Tag)} sind ohne diesen Antrag schon {hoechster.Abwesend} von {hoechster.Gesamt} " +
                       $"abwesend ({hoechster.Gruppe}).";
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ohne Lage geht es auch */ }

        // Hinweis auf andere Einträge der Person an diesen Tagen (Termine, AV, Serien ...)
        string andere = "";
        try
        {
            var eintraege = _db.LadeEinsaetze(antrag.Tage.Min(), antrag.Tage.Max())
                .Where(e => e.MitarbeiterId == antrag.MitarbeiterId && e.UrlaubsantragId != antragId
                            && antrag.Tage.Contains(e.Datum))
                .OrderBy(e => e.Datum).ToList();
            if (eintraege.Count > 0)
            {
                var zeilen = eintraege.Take(8).Select(e =>
                {
                    string inhalt = string.Join(" · ", new[] { e.Org, e.Taetigkeit, e.Ort }
                        .Where(w => !string.IsNullOrWhiteSpace(w)).Select(w => w!.Replace("\n", " ").Trim()));
                    return $"   {Datumshilfe.Wochentag(e.Datum)} {Datumshilfe.Anzeige(e.Datum)}: " +
                           (inhalt.Length > 0 ? inhalt : "(Eintrag ohne Text)");
                });
                andere = "\n\n⚠ An diesen Tagen steht schon etwas im Plan:\n" + string.Join("\n", zeilen) +
                         (eintraege.Count > 8 ? $"\n   … und {eintraege.Count - 8} weitere" : "");
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ohne Hinweis geht es auch */ }

        // 1.525 (Regeln 2.5 und 4.5): Team-Rotation zu dünn? Bereitschaft in der Urlaubszeit?
        string verteilung = _db.UrlaubVerteilungsHinweis(antrag.MitarbeiterId, antrag.Name, antrag.Tage.ToList(), Heute(), mitDienst: true);
        if (verteilung.Length > 0) verteilung = "\n\n" + verteilung;

        string zeitraum = antrag.Von == antrag.Bis ? Datumshilfe.Anzeige(antrag.Von)
                                                   : $"{Datumshilfe.Anzeige(antrag.Von)} bis {Datumshilfe.Anzeige(antrag.Bis)}";
        string text = $"Urlaubsantrag von {antrag.Name}: {zeitraum} ({antrag.Tage.Count} Arbeitstag{(antrag.Tage.Count == 1 ? "" : "e")})." +
                      lage + andere + verteilung +
                      "\n\nGenehmigen: Die Tage stehen dann als „Urlaub“ im Plan (das sehen nur Steuerer, alle anderen sehen „Abwesend“).\nAblehnen: Die Tage werden entfernt.";

        // Mehrere Tage und ein bestimmter Tag angeklickt: auch "nur diesen Tag" anbieten
        bool einzeln = tag is DateOnly t0 && antrag.Tage.Count > 1 && antrag.Tage.Contains(t0);
        bool genehmigt, nurTag = false;
        if (einzeln)
        {
            string kurz = Datumshilfe.Anzeige(tag!.Value)[..6];   // "30.09."
            int wahl = Frage("Urlaubsantrag", text,
                             $"Alle {antrag.Tage.Count} Tage genehmigen", $"Nur {kurz} genehmigen",
                             "Alle ablehnen", $"Nur {kurz} ablehnen", "Abbrechen");
            if (wahl is < 0 or > 3) return false;
            genehmigt = wahl is 0 or 1;
            nurTag = wahl is 1 or 3;
        }
        else
        {
            int wahl = Frage("Urlaubsantrag", text, "Genehmigen", "Ablehnen", "Abbrechen");
            if (wahl is < 0 or > 1) return false;
            genehmigt = wahl == 0;
        }

        try
        {
            PlanerDatenbank.UrlaubTeilung? teilung = null;
            int entscheiden = antragId;
            if (nurTag)
            {
                teilung = _db.UrlaubsantragTeilen(antragId, new[] { tag!.Value });
                entscheiden = teilung.NeuId;
            }
            UrlaubEntscheidung entscheidung;
            try { entscheidung = _db.UrlaubEntscheiden(entscheiden, genehmigt, _benutzer?.Id); }
            catch (PlanerDatenbank.UrlaubSchonEntschiedenException schon)
            {
                // Ein anderer war schneller: Teilen zurücknehmen, Hinweis, neu laden
                if (teilung != null) _db.UrlaubsantragZusammenfuehren(teilung);
                NeuLaden();
                Meldung.Show(schon.Message, "Urlaub", MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }
            string wasTage = nurTag ? Datumshilfe.Anzeige(tag!.Value) : zeitraum;
            // Mail an den Antragsteller (UrlaubMail.cs): sofort, oder wenn über alle seine Anträge entschieden ist
            var entschiedeneTage = nurTag ? new List<DateOnly> { tag!.Value } : antrag.Tage.ToList();
            void MailMerken() => UrlaubMail.Entschieden(_db, this, entscheidung.AntragId, antrag.MitarbeiterId, antrag.Name,
                                                        genehmigt, entschiedeneTage, _benutzer?.Name);
            Merken($"Urlaub {antrag.Name} ({wasTage}) {(genehmigt ? "genehmigt" : "abgelehnt")}", nurTag ? tag!.Value : antrag.Von,
                   () =>
                   {
                       // Rückwärts: erst die Entscheidung, dann das Teilen zurücknehmen
                       UrlaubMail.Zurueckgenommen(entscheidung.AntragId);   // noch nicht verschickte Mail fällt weg
                       _db.UrlaubEntscheidungZuruecknehmen(entscheidung);
                       if (teilung != null) _db.UrlaubsantragZusammenfuehren(teilung);
                   },
                   () =>
                   {
                       if (teilung != null)
                       {
                           teilung = _db.UrlaubsantragTeilen(antragId, new[] { tag!.Value });
                           entscheidung = _db.UrlaubEntscheiden(teilung.NeuId, genehmigt, _benutzer?.Id);
                       }
                       else entscheidung = _db.UrlaubEntscheidungWiederholen(entscheidung, _benutzer?.Id);
                       MailMerken();
                   });
            NeuLaden();
            MailMerken();
            Statuszeile.Text = $"Urlaub von {antrag.Name} ({wasTage}) {(genehmigt ? "genehmigt" : "abgelehnt")}.  Strg + Z nimmt das zurück.";
            return true;
        }
        catch (Exception fehler)
        {
            Meldung.Show("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Urlaub", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }
    }

    // -----------------------------------------------------------------
    //  Abwesenheitsplaner
    // -----------------------------------------------------------------
    private AbwesenheitsPlaner? AbwesenheitsPlanerOeffnen(DateOnly start)
    {
        if (_db == null) return null;
        if (!_db.HatUrlaub)
        {
            Meldung.Show("Die Datenbank kennt den Urlaub noch nicht (Datenbankmodell Version 6).", "Abwesenheitsplaner",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            return null;
        }
        // Eigenes Fenster (nicht modal): man kann nebenher weiterplanen
        var planer = new AbwesenheitsPlaner(_db, UrlaubSichtJetzt, UrlaubRegelnLaden(), start)
        {
            Owner = this,
            AntragEntscheiden = (id, tag) => UrlaubEntscheiden(id, tag)
        };
        planer.Vergroessern(BlindFaktor);
        // 1.365 (Wunsch 05.12.2026): Mausrad-Klick = Steuerkreuz-Rollen wie im Plan und im Auftragspool
        // (HauptFenster.AutoRollen.cs). Seitlich kippen kann der Abwesenheitsplaner selbst.
        AutoRollenAn(planer, e => planer.RollerUnter(e) is { } roller ? (roller, roller) : (null, null));
        // Beim Schließen: wartende Mails (Person hat noch offene Anträge) jetzt verschicken
        planer.Closed += (_, _) => UrlaubMail.AlleSenden(_db, this);
        planer.Show();
        return planer;
    }

    // -----------------------------------------------------------------
    //  Urlaubssperren (Zahnrad, nur mit Recht 'urlaub')
    // -----------------------------------------------------------------
    private void UrlaubssperrenZeigen()
    {
        if (!UrlaubMoeglich()) return;
        var db = _db!;
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var fenster = new Window
        {
            Title = "Urlaubssperren", Width = 560, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
            ShowInTaskbar = false, Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        // ---- Liste der Sperren ab heute ---------------------------------
        var liste = new StackPanel();
        void Fuellen()
        {
            liste.Children.Clear();
            List<Urlaubssperre> sperren;
            try { sperren = db.LadeUrlaubssperren(Heute(), Heute().AddYears(5)); }
            catch (Exception f) { liste.Children.Add(new TextBlock { Text = Fehlerprotokoll.VerstaendlichKurz(f), Foreground = schrift }); return; }
            if (sperren.Count == 0)
                liste.Children.Add(new TextBlock { Text = "Keine Urlaubssperren ab heute.", Foreground = leise, Margin = new Thickness(0, 4, 0, 4) });
            foreach (var s in sperren)
            {
                var loeschen = new Button { Content = "Löschen", Style = knopfStil,
                                            Margin = new Thickness(10, 0, 0, 0) };
                Knoepfe.Klein(loeschen);
                loeschen.Click += (_, _) =>
                {
                    if (Meldung.Show(fenster, "Diese Urlaubssperre löschen?", "Urlaubssperre",
                                     MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Löschen", "Abbrechen" }) != MessageBoxResult.Yes) return;
                    try { db.UrlaubssperreLoeschen(s.Id); }
                    catch (Exception f) { Meldung.Show(fenster, Fehlerprotokoll.Verstaendlich(f), "Urlaubssperre", MessageBoxButton.OK, MessageBoxImage.Warning); }
                    Fuellen();
                };
                // Sperre aus einem Hinweis ("Urlaubssperre" im Text): weg nur, indem man den Hinweis ändert
                if (s.Id < 0)
                {
                    loeschen.IsEnabled = false;
                    loeschen.Content = "aus Hinweis";
                    loeschen.ToolTip = "Steht im Hinweis eines Eintrags. Entfernen: das Wort „Urlaubssperre“ aus dem Hinweis löschen.";
                }
                var text = new TextBlock { Foreground = schrift, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
                text.Inlines.Add(new System.Windows.Documents.Run(s.Von == s.Bis ? Datumshilfe.Anzeige(s.Von)
                                     : $"{Datumshilfe.Anzeige(s.Von)} – {Datumshilfe.Anzeige(s.Bis)}") { FontWeight = FontWeights.SemiBold });
                text.Inlines.Add(new System.Windows.Documents.Run($"  {s.Plangruppe ?? "alle"}" +
                                     (string.IsNullOrWhiteSpace(s.Grund) ? "" : ": " + s.Grund)) { Foreground = leise });
                var zeile = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
                DockPanel.SetDock(loeschen, Dock.Right);
                zeile.Children.Add(loeschen);
                zeile.Children.Add(text);
                liste.Children.Add(zeile);
            }
        }
        Fuellen();

        // ---- Neue Sperre ------------------------------------------------
        var von = new TextBox { FontSize = 13, Padding = new Thickness(3) };
        var bis = new TextBox { FontSize = 13, Padding = new Thickness(3), ToolTip = "Leer = nur ein Tag" };
        // Für: alle, das Team (Einstellung team_qualifikation, z. B. Team-Quali), dann die Plangruppen
        var gruppen = new List<object> { "alle" };
        string? teamQuali = null, teamText = null;
        try { if (db.HatSperreFuerTeam && db.TeamQualifikation is { } tq) { teamQuali = tq; teamText = db.TeamText; } }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (teamText != null) gruppen.Add(teamText);
        try { gruppen.AddRange(db.LadePlangruppen().OrderBy(g => g.Sortierung).Select(g => (object)g.Name)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var gruppe = new ComboBox { ItemsSource = gruppen, SelectedIndex = 0, FontSize = 13, Padding = new Thickness(4, 3, 4, 3) };
        var grund = new TextBox { FontSize = 13, Padding = new Thickness(3), MaxLength = 200 };
        Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>> feiertage = (a, b) => db.LadeFeiertage(a, b);

        FrameworkElement Beschriftet(string text, FrameworkElement feld, double breite)
        {
            var teil = new StackPanel { Width = breite, Margin = new Thickness(0, 0, 10, 0) };
            teil.Children.Add(new TextBlock { Text = text, Foreground = leise, FontSize = 12, Margin = new Thickness(1, 0, 0, 2) });
            teil.Children.Add(feld);
            return teil;
        }
        var reihe = new WrapPanel();
        reihe.Children.Add(Beschriftet("Von", KalenderFeld.Bauen(von, feiertage, Heute), 140));
        reihe.Children.Add(Beschriftet("Bis", KalenderFeld.Bauen(bis, feiertage,
                               () => Datumshilfe.VersucheEingabe(von.Text, Heute(), out var v) ? v : Heute()), 140));
        reihe.Children.Add(Beschriftet("Für", gruppe, 200));
        var grundTeil = Beschriftet("Grund (sehen alle, z. B. Inventur, Großbaustelle)", grund, 400);
        grundTeil.Margin = new Thickness(0, 8, 10, 0);

        var hinzu = new Button { Content = "Sperre eintragen", Style = knopfStil,
                                 HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 10, 0, 0) };
        Knoepfe.Normal(hinzu);
        hinzu.Click += (_, _) =>
        {
            if (!Datumshilfe.VersucheEingabe(von.Text, Heute(), out var a))
            { Meldung.Show(fenster, "Bitte „Von“ eintragen (TT.MM.JJJJ).", "Urlaubssperre", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            DateOnly b = a;
            if (!string.IsNullOrWhiteSpace(bis.Text) && !Datumshilfe.VersucheEingabe(bis.Text, Heute(), out b))
            { Meldung.Show(fenster, "Bitte „Bis“ eintragen (TT.MM.JJJJ) oder leer lassen.", "Urlaubssperre", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            if (b < a) { Meldung.Show(fenster, "„Bis“ liegt vor „Von“.", "Urlaubssperre", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            int? gruppenId = null, qualiId = null;
            if (teamText != null && (string)gruppe.SelectedItem == teamText)
            {
                qualiId = db.QualifikationId(teamQuali!);
                if (qualiId == null)
                { Meldung.Show(fenster, $"Es gibt keine Qualifikation „{teamQuali}“.", "Urlaubssperre",
                               MessageBoxButton.OK, MessageBoxImage.Warning); return; }
            }
            else if (gruppe.SelectedIndex > 0)
                gruppenId = db.LadePlangruppen().FirstOrDefault(g => g.Name == (string)gruppe.SelectedItem)?.Id;
            try
            {
                db.UrlaubssperreSpeichern(a, b, gruppenId, grund.Text, _benutzer?.Id, qualiId);
                von.Text = bis.Text = grund.Text = "";
                Fuellen();
                // Schon beantragter Urlaub in der Sperre? Nur ein Hinweis, entscheiden muss der Steuerer
                int offen = db.LadeEinsaetze(a, b).Count(e => e.UrlaubBeantragt);
                if (offen > 0)
                    Meldung.Show(fenster, $"In diesem Zeitraum gibt es schon {offen} Tage mit beantragtem Urlaub. " +
                                          "Die bleiben, bis jemand sie genehmigt oder ablehnt.", "Urlaubssperre",
                                 MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception f) { Meldung.Show(fenster, Fehlerprotokoll.Verstaendlich(f), "Urlaubssperre", MessageBoxButton.OK, MessageBoxImage.Warning); }
        };

        var alles = new StackPanel { Margin = new Thickness(14) };
        alles.Children.Add(new TextBlock
        {
            Text = "An diesen Tagen kann niemand Urlaub beantragen (auch nicht über einen Umweg).",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 10)
        });
        alles.Children.Add(new ScrollViewer { Content = liste, MaxHeight = 300, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        alles.Children.Add(new TextBlock { Text = "Neue Sperre", Foreground = schrift, FontSize = 14, FontWeight = FontWeights.SemiBold,
                                           Margin = new Thickness(0, 14, 0, 4) });
        alles.Children.Add(reihe);
        alles.Children.Add(grundTeil);
        alles.Children.Add(hinzu);
        alles.Children.Add(new Button { Content = "Schließen", IsCancel = true, Style = knopfStil, Padding = new Thickness(18, 5, 18, 5),
                                        HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 12, 0, 0) });
        fenster.Content = alles;
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        fenster.ShowDialog();
        NeuLaden(weitersagen: false);
    }
}
