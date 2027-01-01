// =====================================================================
//  HauptFenster.Bearbeiten.cs – Einträge im Plan ändern
// =====================================================================
//  Der zweite Teil des Hauptfensters ("partial class"): alles, was mit
//  Eintragen und Ändern zu tun hat. HauptFenster.xaml.cs zeigt an, diese
//  Datei schreibt.
//
//  So funktioniert es (wie in Excel):
//    * Zelle markieren und lostippen, F2 oder ein zweiter Klick: bearbeiten.
//      Enter oder Tab speichert, Esc bricht ab. Alt + Enter = neue Zeile.
//    * Org, Gruppe, Fahrzeug, Erledigt: aufklappbare Liste (man kann tippen).
//      Gruppe zeigt nur die Personen, die an dem Tag "AV" haben.
//    * In eine leere Zeile tippen legt einen neuen Eintrag an.
//    * Entf leert die markierten Zellen. Entf auf dem Namen löscht den Eintrag.
//    * Doppelklick auf den Namen: weitere Zeile für diese Person.
//    * Doppelklick auf die Spalte vor dem Namen: Tagesmarkierung "Dienst" an/aus.
//    * Doppelklick auf "Eingetragen von": eigener Name und Uhrzeit.
//    * Strg + Z: letzte Änderung zurücknehmen (beliebig oft).
//    * Strg + V: Text aus der Zwischenablage in die Zelle.
//    * Quadrat unten rechts an der Markierung ziehen: Zellen in andere
//      Zeilen kopieren (HauptFenster.Ausfuellen.cs).
//
//  Nach jedem Speichern wird die Woche neu aus der Datenbank gebaut. Damit
//  nichts springt, werden nur die Zeilen ausgetauscht, die sich geändert
//  haben (ZeilenAustauschen). So sind auch Farben, Bereitschaft und
//  doppelt belegte Fahrzeuge sofort richtig.
//
//  VBA-Vergleich: das ist der Teil, der früher in Workbook_SheetChange und
//  Workbook_SheetBeforeDoubleClick stand.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Wer sitzt am Rechner (Mitarbeiter-ID und Name)? null = unbekannt.</summary>
    private (int Id, string Name)? _benutzer;
    private string _windowsBenutzer = Environment.UserName;

    /// <summary>Leere Zusatzzeilen (Doppelklick auf den Namen), die noch nicht gespeichert sind.</summary>
    private readonly List<ExtraZeile> _extraZeilen = new();

    /// <summary>
    /// Eine Änderung, die man mit Strg + Z zurücknehmen kann.
    /// "Zuruecknehmen" ist ein Stück Code, das man später ausführt (ein "Delegate").
    /// VBA-Vergleich: als würde man sich den Namen einer Prozedur samt Argumenten merken.
    /// </summary>
    /// "Wiederholen" macht die Änderung nach dem Zurücknehmen wieder (Strg + Y).
    private record Aenderung(string Beschreibung, DateOnly Tag, Action Zuruecknehmen, Action Wiederholen);
    private readonly Stack<Aenderung> _rueckgaengig = new();
    private readonly Stack<Aenderung> _wiederholen = new();

    // Auswahllisten (beim Start einmal geladen)
    private List<Auswahlwert> _orgs = new(), _fahrzeuge = new(), _erledigt = new();
    /// <summary>Kürzel der Orgs mit Haken "Team" (z. B. "Team"), siehe PlanerDatenbank.LadeTeamOrgs.</summary>
    private List<string> _teamOrgs = new();

    /// <summary>true, solange eine Zelle bearbeitet wird (dann gehören Entf, Strg+Z ... dem Eingabefeld).</summary>
    private bool _bearbeitetGerade;

    // -----------------------------------------------------------------
    //  Beim Start: Darf bearbeitet werden? Wer bin ich? Listen laden.
    // -----------------------------------------------------------------
    private void BearbeitenEinrichten(Einstellungen einstellungen)
    {
        if (_db == null) return;
        Plan.IsReadOnly = _db.NurLesen;
        SerienSichtbarkeit();   // erst aus; PlanRechteLaden zeigt "Serie" wieder, wenn man darf
        VerlaufEinrichten();    // 1.289: Tooltip "Änderungen" an "Eingetragen von" (HauptFenster.Verlauf.cs)
        QrEinrichten();         // 1.636: QR-Code fürs Handy an „Produkt“ (HauptFenster.QrCode.cs)
        if (_db.NurLesen)
        {
            // Auch beim reinen Lesen wissen, wer ich bin (Me-Modus, roter Strich)
            try { _benutzer = _db.SucheAngemeldeten(_windowsBenutzer, einstellungen.Benutzer); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            StartAbteilungWaehlen();
            AdminPruefen();
            LogoUndAbteilungLaden();
            return;
        }

        try
        {
            // 1.291: nur einmal je Programmlauf, nicht bei jedem weiteren Fenster (kostete auf dem Netzlaufwerk Sekunden)
            using (Leistungsprotokoll.Messen("Fenster öffnen: Datenbank-Aufbau prüfen"))
                _db.SchemaErgaenzen(nurEinmal: true);   // ältere Arbeitskopie: neue Spalten nachrüsten
            var messung = Leistungsprotokoll.Messen("Fenster öffnen: Benutzer, Abteilung, Rechte");
            _benutzer = _db.SucheAngemeldeten(_windowsBenutzer, einstellungen.Benutzer);
            StartAbteilungWaehlen();   // 1.285: mehrere Abteilungen: mit der eigenen anfangen (HauptFenster.Abteilungen.cs)
            AdminPruefen();
            // Darf beantragten Urlaub sehen und genehmigen (Recht 'urlaub', z. B. Steuerer)
            _darfUrlaub = _benutzer is { } b && _db.HatUrlaub && _db.HatRechtHier(b.Id, "urlaub", adminUeberall: false);
            StammdatenRechteLaden();   // Recht 'stammdaten' / 'rollen_vergeben' (HauptFenster.Ausruestung.cs)
            PlanRechteLaden();         // Recht 'planen' / 'serien': sonst nur lesen (Urlaub beantragen geht trotzdem)
            messung?.Dispose();
            messung = Leistungsprotokoll.Messen("Fenster öffnen: Listen (Org, Fahrzeuge, Erledigt)");
            _orgs = _db.LadeOrgAuswahl(_darfUrlaub);   // Urlaub/Krank wählen nur Steuerer
            _teamOrgs = _db.LadeTeamOrgs();
            // "nicht verfügbar bis" vorbei: wieder verfügbar (1.76, PlanerDatenbank.Verfuegbar.cs)
            try { _db.AbgelaufeneAusfaelleBeenden(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            _fahrzeuge = _db.LadeFahrzeugAuswahl();
            _erledigt = _db.LadeErledigtAuswahl();
            _erledigtFarben = null;   // 1.680: Farben fürs Erledigt-Menü beim nächsten Öffnen neu lesen
            _rueckAb = _db.RueckmeldungAb();   // 1.681: Stichtag für Menü und Dropdown (nicht bei jedem Öffnen lesen)
            messung?.Dispose();
            using (Leistungsprotokoll.Messen("Fenster öffnen: Logo und Abteilung"))
                LogoUndAbteilungLaden();   // 1.84: Logo und Abteilung oben in der Leiste
            // Jede Spalte dieses Fensters fragt dieses Fenster (wichtig bei mehreren Fenstern)
            foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
            {
                spalte.AuswahlLiefern = AuswahlFuer;
                spalte.KlickDaneben = KlickWeiterreichen;
                // Rechtsklick auf ein Fahrzeug in der Liste: Grunddaten dazu (nur mit Recht 'stammdaten')
                // 1.285: Fahrzeug einer anderen Abteilung: Datenblatt nur zum Ansehen (HauptFenster.Abteilungen.cs)
                spalte.FahrzeugRechtsklick = FahrzeugRechtsklick;
            }
            Plan.SelectedCellsChanged += (_, _) =>
                Dispatcher.BeginInvoke(DispatcherPriority.Background, MarkierungAufraeumen);
            // Kleines Quadrat unten rechts an der Markierung: nach unten ziehen = kopieren (wie Excel)
            FuellGriffEinrichten();
            // Eintrag am Namen packen und woanders hinziehen (HauptFenster.Ziehen.cs)
            ZiehenEinrichten();

            if (_db.ArbeitskopieNeu)
                Meldung.Show(
                    "Für deine Einträge wurde eine Arbeitskopie der Datenbank angelegt:\n\n" +
                    einstellungen.SqliteDateiImBetrieb() + "\n\n" +
                    "Die Testdatenbank selbst bleibt unverändert. Neu anfangen: Programm schließen, " +
                    "die Arbeitskopie löschen, neu starten.",
                    "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception fehler)
        {
            Plan.IsReadOnly = true;
            SerienSichtbarkeit();
            Meldung.Show("Bearbeiten ist nicht möglich, die Datenbank wird nur gelesen:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    // -----------------------------------------------------------------
    //  ZUM TESTEN: Benutzer wechseln (Strg + X). Seit 1.268 nur, wer mit
    //  seiner eigenen Windows-Kennung das Recht 'benutzer_wechseln' hat
    //  (Rolle Administrator). Wird einmal beim Start geprüft, damit man
    //  nach einem Wechsel zu einer Person ohne das Recht zurückwechseln kann.
    //  Ganz abschalten: BenutzerWechselEingebaut = false.
    //  VBA-Vergleich: If IstAdmin(Environ("USERNAME")) Then ... beim Öffnen der Mappe merken.
    // -----------------------------------------------------------------
    private const bool BenutzerWechselEingebaut = true;
    private bool _istAdmin;
    /// <summary>1.274: Recht 'stresstest' (ab Werk Steuerer, Hilfssteuerer, Administrator): Strg + X zeigt nur Stresstest und Messprotokoll.</summary>
    private bool _darfStresstest;
    private bool BenutzerWechselErlaubt => BenutzerWechselEingebaut && (_istAdmin || _darfStresstest);

    /// <summary>Hat der echte Windows-Benutzer (nicht der Eintrag "Benutzer" in der json) das Recht 'benutzer_wechseln'?</summary>
    private void AdminPruefen()
    {
        ProtokolleAufraeumen();
        try
        {
            var echt = _db?.SucheBenutzer(_windowsBenutzer, null);
            _istAdmin = echt != null && _db!.HatRecht(echt.Value.Id, "benutzer_wechseln");
            _darfStresstest = echt != null && _db!.HatRecht(echt.Value.Id, "stresstest");
        }
        catch (Exception stillerFehler) { _istAdmin = false; _darfStresstest = false; Fehlerprotokoll.Schreiben(stillerFehler); }
    }
    // Testadresse für Urlaubsmails: 1.183 nicht mehr hier im Code (Prüfbericht N1), sondern
    // "TestMailAdresse" in planer.einstellungen.json bzw. im Strg + X-Fenster (planer.ansicht.json).
    // Vor dem Verteilen: Modus im Strg + X-Fenster auf "echt" bzw. BenutzerWechselEingebaut = false (dann Standard "echt").

    // 1.658 (Anwender 22.12.2026): Fehlerprotokolle kurz halten. Einmal je Programmlauf im Hintergrund:
    // Einträge älter als 30 Tage bzw. vor dem Rücksetzdatum (Strg + X, Einstellung fehlerprotokoll_ab) fallen weg.
    // VBA-Vergleich: beim Öffnen der Mappe alte Zeilen im Protokollblatt löschen.
    private static bool _protokolleAufgeraeumt;
    private void ProtokolleAufraeumen()
    {
        if (_protokolleAufgeraeumt || _db == null) return;
        _protokolleAufgeraeumt = true;
        var db = _db;
        System.Threading.Tasks.Task.Run(() =>
        {
            DateTime? ab = null;
            try { ab = Fehlerprotokoll.RuecksetzDatumLesen(db.LadeEinstellungswerte().GetValueOrDefault(Fehlerprotokoll.RuecksetzSchluessel)); }
            catch (Exception) { /* ohne Datenbank: nur die 30 Tage */ }
            Fehlerprotokoll.Aufraeumen(ab);
        });
    }

    private void BenutzerWechseln()
    {
        if (_db == null) return;
        List<MitarbeiterDaten> alle;
        try { alle = _db.LadeMitarbeiterStamm(); }
        catch (Exception fehler)
        {
            Meldung.Show("Mitarbeiter konnten nicht geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Benutzer wechseln",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        DateTime? fehlerAb = null;
        try { fehlerAb = Fehlerprotokoll.RuecksetzDatumLesen(_db.LadeEinstellungswerte().GetValueOrDefault(Fehlerprotokoll.RuecksetzSchluessel)); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var fenster = new BenutzerWechsel(alle, _benutzer?.Id, UrlaubMail.Modus, UrlaubMail.TestAdresse, nurMessen: !_istAdmin, fehlerAb: fehlerAb) { Owner = this };
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        bool angemeldet = fenster.ShowDialog() == true;
        // Die Mail-Einstellung gilt auch ohne Anmelden (Knopf "Schließen")
        if (fenster.MailModus != UrlaubMail.Modus || fenster.TestAdresse != UrlaubMail.TestAdresse)
            MailEinstellungSpeichern(fenster.MailModus, fenster.TestAdresse);
        // 1.658: Rücksetzdatum der Fehlerprotokolle geändert -> in der Datenbank merken (gilt für alle PCs
        // beim nächsten Start) und hier gleich aufräumen
        if (fenster.FehlerAbGeaendert && _istAdmin && !_db.NurLesen)
        {
            try
            {
                _db.EinstellungenSpeichern(new[] { (Fehlerprotokoll.RuecksetzSchluessel, (string?)fenster.FehlerAb?.ToString("yyyy-MM-dd")) });
                Fehlerprotokoll.Aufraeumen(fenster.FehlerAb);
            }
            catch (Exception fehler)
            {
                Meldung.Show(Fehlerprotokoll.Verstaendlich(fehler), "Fehlerprotokolle", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
        // 1.240: Stresstest in eigenem, nicht modalem Fenster (normales Planen geht weiter)
        if (fenster.StresstestGewuenscht && _db != null)
        {
            if (_db.NurLesen)
                Meldung.Show("Der Stresstest braucht Schreibrechte (\"NurLesen\" ist an).", "Stresstest");
            else
            {
                var stress = new Stresstest(_db.Einstellungen, _benutzer?.Id);
                FensterGroesse.Anpassen(stress, BlindFaktor);
                stress.Show();
            }
        }
        // 1.671: Testmodus starten / Datum ändern / beenden (HauptFenster.Testmodus.cs)
        // 1.706: auch Steuerer (Recht stresstest), Anwender 26.12.2026
        if (fenster.TestmodusStarten || fenster.TestmodusBeenden || fenster.TestHeuteGeaendert)
            TestmodusBehandeln(fenster);
        // 1.175: Datenbank umgestellt -> Planer beenden, beim nächsten Start gilt die neue
        if (fenster.DatenbankGewechselt)
        {
            Meldung.Show("Die Datenbank ist umgestellt.\n\nDer Planer schließt sich jetzt. Bitte einfach wieder starten.",
                         "Datenbank umschalten", MessageBoxButton.OK, MessageBoxImage.Information);
            Application.Current.Shutdown();
            return;
        }
        if (!angemeldet || fenster.Gewaehlt is not { } m) return;
        if (!_istAdmin && !Testmodus.Aktiv) return;   // 1.706: Steuerer wechseln die Person nur im Testmodus

        // In allen offenen Planerfenstern gleich anmelden (sonst wäre man in jedem jemand anderes)
        foreach (var f in Application.Current.Windows.OfType<HauptFenster>())
            f.AlsBenutzer((m.Id, m.Anzeigename));
    }

    /// <summary>Angemeldeten Benutzer umstellen und alle Rechte neu laden.</summary>
    private void AlsBenutzer((int Id, string Name) wer)
    {
        if (_db == null) return;
        Plan.CommitEdit();
        _benutzer = wer;
        // Rechte zurücksetzen und für die neue Person laden (wie beim Programmstart)
        _darfStammdaten = _darfRollen = _darfUrlaub = _darfSerien = _darfDatenpflege = false;
        Plan.IsReadOnly = _db.NurLesen;
        SerienSichtbarkeit();
        if (!_db.NurLesen)
        {
            try { _darfUrlaub = _db.HatUrlaub && _db.HatRechtHier(wer.Id, "urlaub", adminUeberall: false); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            StammdatenRechteLaden();
            PlanRechteLaden();
            try { _orgs = _db.LadeOrgAuswahl(_darfUrlaub); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        // Rückgängig gehört zur alten Person ("Eingetragen von"), deshalb leeren
        _rueckgaengig.Clear();
        _wiederholen.Clear();
        RueckgaengigKnoepfeSetzen();   // 1.328: sonst sah ↶ nach dem Leeren weiter bedienbar aus
        AbteilungNachBenutzerwechsel();   // 1.288: Umschalten/Anlegen je Person (HauptFenster.Abteilungen.cs)
        NeuLaden(weitersagen: false);
        Statuszeile.Text = BenutzerText() + "Benutzer gewechselt (nur zum Testen, Strg + X)";
    }

    /// <summary>Anfang der Statuszeile: wer ist angemeldet?</summary>
    private string BenutzerText()
    {
        if (_db == null || _db.NurLesen) return "Nur lesen   ·   ";
        if (Plan.IsReadOnly)
            return _benutzer is { } leser
                ? $"Angemeldet: {leser.Name} (nur lesen, kein Recht zum Planen)   ·   "
                : $"Nur lesen: Benutzer {_windowsBenutzer} ist keinem Mitarbeiter zugeordnet   ·   ";
        return _benutzer is { } b
            ? $"Angemeldet: {b.Name}   ·   "
            : $"Benutzer {_windowsBenutzer} ist keinem Mitarbeiter zugeordnet   ·   ";
    }

    /// <summary>Die Einträge der Auswahlliste einer Spalte (PlanSpalte fragt hier nach).</summary>
    /// <summary>
    /// Fahrzeugliste für eine Zeile: Fahrzeuge, die an diesem Tag schon in einem ANDEREN Eintrag
    /// stehen, bekommen VerplantBei (= vorne ein dicker Strich, Maus darüber zeigt bei wem).
    /// Das eigene Fahrzeug der Zeile zählt nicht, sonst hätte es immer einen Strich.
    /// VBA-Vergleich: wie ZÄHLENWENN über die Fahrzeugspalte des Tages.
    /// </summary>
    private IEnumerable<Auswahlwert> FahrzeugeMitVerplant(PlanZeile zeile, IEnumerable<PlanZeile>? quelle = null)
    {
        // 1.345: quelle = die Woche des Tags (My-Planer kann eine andere Woche zeigen als der Plan)
        var bei = (quelle ?? _alleZeilen)
            .Where(z => z.Datum == zeile.Datum && z.EinsatzId != null && z.EinsatzId != zeile.EinsatzId
                        && z.FremdeAbteilung == null   // 1.285: andere Abteilungen bekommen ein X (MitFremdenFahrzeugen)
                        && !string.IsNullOrWhiteSpace(z.Fahrzeug))
            .GroupBy(z => z.Fahrzeug!.Split('\n')[0].Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => string.Join(", ", g.Select(z => z.Name).Distinct()), StringComparer.OrdinalIgnoreCase);
        // Je Zeile eine Kopie ("with"): verplant bei wem, und ob das Fahrzeug an DIESEM Tag
        // nicht verfügbar ist (1.76, dunkelroter Text). VBA-Vergleich: Kopie eines Type-Werts ändern.
        return _fahrzeuge.Select(f => f with
        {
            VerplantBei = bei.TryGetValue(f.Text, out var wer) ? wer : null,
            NichtVerfuegbar = f.Ausfall?.Am(zeile.Datum) == true
        });
    }

    // Fahrzeuge vom Standort der Person (bzw. der Infozeile) zuerst, dann die anderen
    private IList<Auswahlwert> FahrzeugAuswahl(PlanZeile zeile, IEnumerable<PlanZeile>? quelle = null) =>
        MitFremdenFahrzeugen(zeile, FahrzeugeMitVerplant(zeile, quelle)
            .OrderBy(f => f.Fremd ? 1 : 0)   // 1.285: andere Abteilungen ganz unten
            .ThenBy(f => f.StandortId != null && f.StandortId == (zeile.PersonStandortId ?? zeile.StandortId) ? 0 : 1)
            .ToList());

    private IList<Auswahlwert> AuswahlFuer(string liste, PlanZeile zeile) => liste switch
    {
        "Org"      => _orgs,
        // Fahrzeuge vom Standort der Person (bzw. der Infozeile) zuerst, dann die anderen
        // (OrderBy behält sonst die Reihenfolge bei)
        "Fahrzeug" => FahrzeugAuswahl(zeile),
        "Erledigt" => ErledigtAuswahl(zeile),   // 1.681: wie das Rechtsklick-Menü
        // Gruppe: wer hat an DIESEM Tag "AV"? (wie GruppeNameNummer1 im alten Planer)
        // 1.290: danach alle anderen eigenen Leute (HauptFenster.Gruppe.cs)
        "Gruppe"   => MitFremdenAvs(zeile, EigeneGruppenAuswahl(zeile)),
        _ => new List<Auswahlwert>()
    };

    // =================================================================
    //  Bearbeiten einer Zelle
    // =================================================================

    /// <summary>
    /// Darf diese Spalte in dieser Zeile direkt geändert werden? Nicht in Tagesüberschriften
    /// und nicht der Name (den Namen einer Infozeile wählt man per Rechtsklick, siehe InfoTitel).
    /// Org in einer Infozeile auch nicht (Wunsch 28.11.2026: dort gibt es kein Abwesend, AV ...):
    /// keine Liste, kein Einfügen, kein Ausfüllen. Ein alter Wert darf mit Entf gelöscht werden.
    /// </summary>
    private static bool Aenderbar(PlanZeile zeile, PlanSpalte spalte) =>
        zeile.Art != Zeilenart.Tageskopf
        && !zeile.IstOutlook   // 1.161: Outlook-Zeile ist nur Anzeige
        && PlanerDatenbank.Spalten.ContainsKey(spalte.Feld)
        && spalte.Feld != "Name"
        && !OrgInInfozeile(zeile, spalte)
        // Beantragter Urlaub: im Hinweis steht für Steuerer "beantragt am ..." (nur Anzeige),
        // der darf beim Bearbeiten nicht in die Datenbank rutschen
        && !(zeile.UrlaubBeantragt && spalte.Feld == "Hinweis")
        // 1.285: Einträge anderer Abteilungen nur ansehen (ändern nur dort, nach Umschalten)
        && zeile.FremdeAbteilung == null;

    private static bool OrgInInfozeile(PlanZeile zeile, PlanSpalte spalte) =>
        zeile.Art == Zeilenart.Info && spalte.Feld == "Org";

    /// <summary>Darf diese Zelle bearbeitet werden?</summary>
    private void Plan_BeginningEdit(object? sender, DataGridBeginningEditEventArgs e)
    {
        // 1.592: Netz weg: nur lesen (gezeigt wird ggf. die Offline-Kopie)
        if (Verbindungslage.Weg)
        {
            e.Cancel = true;
            Statuszeile.Text = "Keine Verbindung zur Datenbank: gerade nur lesen. Eintragen geht wieder, sobald das Netz da ist.";
            return;
        }
        bool erlaubt = !Plan.IsReadOnly
                       && e.Row.Item is PlanZeile zeile
                       && e.Column is PlanSpalte spalte
                       && Aenderbar(zeile, spalte)
                       // "U-beantragt" in Org ist keine Org aus der Liste: dort entscheidet der
                       // Doppelklick (genehmigen/ablehnen), die Liste darf nicht aufgehen
                       && !(spalte.Feld == "Org" && zeile.UrlaubBeantragt);
        // 1.285: Person heute schon bei einer anderen Abteilung eingeteilt? Einmal Bescheid sagen,
        // dann geht das Bearbeiten ganz normal weiter (oder man lässt es).
        if (erlaubt && e.Row.Item is PlanZeile { Art: Zeilenart.Person } p && FremdHinweisNoetig(p.MitarbeiterId, p.Datum))
        {
            e.Cancel = true;
            _bearbeitetGerade = false;
            Dispatcher.BeginInvoke(() => { if (FremdHinweis(p.MitarbeiterId, p.Datum)) Plan.BeginEdit(); },
                                   DispatcherPriority.Background);
            return;
        }
        // 1.363 (Wunsch 05.12.2026): Schreibt ein Kollege gerade in GENAU dieser Zelle, darf man dort
        // nicht auch schreiben. Gefragt wird frisch in der Datenbank, nicht nur der Stand der letzten
        // Abfrage (der ist bis zu 3 Sekunden alt). Wird es trotzdem nicht rechtzeitig erkannt (beide
        // fangen im selben Augenblick an), greift beim Speichern die Konfliktfrage mit beiden Ständen.
        // VBA-Vergleich: wie Excel "Datei ist gesperrt von ...", nur für eine einzelne Zelle.
        if (erlaubt && e.Row.Item is PlanZeile zz && e.Column is PlanSpalte sp && WerSchreibtInZelle(zz, sp.Feld) is { } wer)
        {
            e.Cancel = true;
            _bearbeitetGerade = false;
            Dispatcher.BeginInvoke(() => Meldung.Show(this,
                $"{wer} schreibt gerade in dieser Zelle.\n\nDu kannst hier schreiben, sobald {wer} fertig ist (Enter oder Esc).",
                "Gerade in Arbeit", MessageBoxButton.OK, MessageBoxImage.Information), DispatcherPriority.Background);
            return;
        }
        e.Cancel = !erlaubt;
        _bearbeitetGerade = erlaubt;
        // 1.363: sofort melden, dass hier getippt wird (nicht erst beim nächsten 3-Sekunden-Takt),
        // damit die Kollegen die Zelle so früh wie möglich gesperrt sehen
        if (erlaubt) SofortMelden();
        // Mit einem Mausklick begonnen? Merken, wann: Ist es nur der erste Klick eines
        // Doppelklicks, nimmt Plan_MouseDoubleClick das Bearbeiten wieder zurück.
        _bearbeitenPerKlick = erlaubt && e.EditingEventArgs is MouseButtonEventArgs ? Environment.TickCount64 : 0;
    }

    /// <summary>Zeitpunkt (ms), zu dem ein Klick das Bearbeiten gestartet hat; 0 = nicht per Klick.</summary>
    private long _bearbeitenPerKlick;

    /// <summary>
    /// Die Bearbeitung einer Zelle endet: Enter/Tab/Klick woanders = speichern, Esc = verwerfen.
    /// VBA-Vergleich: Worksheet_Change.
    /// </summary>
    private void Plan_CellEditEnding(object? sender, DataGridCellEditEndingEventArgs e)
    {
        _bearbeitetGerade = false;
        SofortMelden();   // 1.363: Zelle für die Kollegen gleich wieder freigeben
        if (e.EditAction != DataGridEditAction.Commit) return;
        if (e.Column is not PlanSpalte spalte || e.Row.Item is not PlanZeile zeile) return;

        string? alterText = Feldtext(zeile, spalte.Feld);
        object? neuerWert;
        string? neuerText;
        bool mitHtml = false;    // Textzelle mit einzelnen formatierten Wörtern?
        string? neuesHtml = null;
        string? neuPlanenGrund = null;   // 1.128: "neu planen (ausgefallen)" / "(nicht fertig)"
        Auswahlwert? gewaehlt = null;    // 1.290: gewählter Listeneintrag (Gruppe: AV oder nicht?)

        if (e.EditingElement is ComboBox liste)
        {
            // Aus der Liste: es zählt die ID des Eintrags, nicht der Text
            neuerText = liste.Text.Trim();
            // 1.128: "neu planen" steht nur noch mit Grund in der Liste; unverändert zugemacht = nichts tun
            if (string.Equals(ErsteZeile(alterText), neuerText, StringComparison.OrdinalIgnoreCase)) return;
            if (neuerText.Length == 0) neuerWert = null;
            else if (FindeInListe(liste, neuerText) is { } gefunden)
            {
                neuerWert = gefunden.Id; neuerText = gefunden.Text; gewaehlt = gefunden;
                if (spalte.Feld == "Erledigt") neuPlanenGrund = PlanerDatenbank.NeuPlanenGrundAus(gefunden.Text);
            }
            else
            {
                Meldung.Show($"„{neuerText}“ steht nicht in der Liste.\n\nBitte einen Eintrag aus der Liste wählen " +
                                "oder die Zelle leeren.", "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
                e.Cancel = true;            // Eingabefeld bleibt offen
                _bearbeitetGerade = true;
                return;
            }
            // Fahrzeug: in der Zelle stehen darunter noch die Geräte, verglichen wird die erste Zeile
            if (string.Equals(ErsteZeile(alterText), neuerText, StringComparison.OrdinalIgnoreCase)) return;
        }
        else if (e.EditingElement is RichEditor editor)
        {
            // Formatierbares Feld: reiner Text in die Spalte, Formatierung als HTML in einsatz_format
            var abschnitte = RichText.Lesen(editor);
            neuerText = string.Concat(abschnitte.Select(a => a.Text)).TrimEnd();
            neuerWert = neuerText.Length == 0 ? null : neuerText;
            neuesHtml = neuerText.Length == 0 ? null : Textformat.Schreiben(abschnitte);
            string? altesHtml = (typeof(PlanZeile).GetProperty(spalte.Feld + "Format")?.GetValue(zeile) as Hervorhebung)?.Html;
            // Altes HTML zählt nur, wenn es zum alten Text passte (sonst wurde es ohnehin nicht gezeigt)
            if (altesHtml != null && !RichAnzeige.Gleich(Textformat.ZuText(altesHtml), alterText ?? "")) altesHtml = null;
            bool textGleich = RichAnzeige.Gleich(alterText ?? "", neuerText);
            if (textGleich && altesHtml == neuesHtml) return;   // nichts geändert
            mitHtml = altesHtml != neuesHtml;
            if (textGleich)
            {
                // Nur die Formatierung hat sich geändert
                string nurFormat = $"Formatierung {Ueberschrift(spalte)} bei {zeile.Name}";
                Dispatcher.BeginInvoke(DispatcherPriority.Normal, () => HtmlSpeichern(zeile, spalte.Feld, neuesHtml, nurFormat));
                return;
            }
        }
        else if (e.EditingElement is TextBox feld)
        {
            neuerText = feld.Text.TrimEnd();
            neuerWert = neuerText.Length == 0 ? null : neuerText;
            if ((alterText ?? "") == neuerText) return;   // nichts geändert
        }
        else return;

        // Nummer in Auftrag oder Tätigkeit getippt (z. B. "310-26" oder "12345")?
        // Dann Auftrag nachschlagen und die ganze Zeile füllen (HauptFenster.Auftrag.cs).
        // Findet sich nichts, wird der getippte Text ganz normal gespeichert.
        // Link in Auftrag eingefügt? Dann Nummer als Text, der Link dahinter.
        if (spalte.Feld == "Auftrag" && Auftragssuche.IstLink(neuerText))
        {
            var mitLink = AuftragAusLink(neuerText!);
            string wasLink = $"Auftrag (Link) bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
            Dispatcher.BeginInvoke(DispatcherPriority.Normal, () => Speichern(zeile, mitLink, wasLink));
            return;
        }

        if (spalte.Feld is "Auftrag" or "Taetigkeit" && IstNachschlagbar(neuerText))
        {
            string getippt = neuerText!.Trim();
            var nurText = new (string, object?)[] { (PlanerDatenbank.Spalten[spalte.Feld], neuerWert) };
            string wasGetippt = $"{Ueberschrift(spalte)} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
            Dispatcher.BeginInvoke(DispatcherPriority.Normal, () =>
            {
                if (!AuftragNachschlagen(zeile, getippt, automatisch: true, taetigkeitFragen: spalte.Feld == "Auftrag")) Speichern(zeile, nurText, wasGetippt);
            });
            return;
        }

        // 1.290 (Wunsch): In "Gruppe" jemanden gewählt, der heute kein AV ist: diese Person wird AV,
        // der Gewählte ihr erster Mitarbeiter (HauptFenster.Gruppe.cs)
        if (spalte.Feld == "Gruppe" && gewaehlt is { KeinAv: true } keinAv)
        {
            Dispatcher.BeginInvoke(DispatcherPriority.Normal, () => ZumAvMachen(zeile, keinAv));
            return;
        }

        // 1.807 (Anwender 01.01.2027: „Stationsnummer, KV oder Schalter im Ort … den Ort im Text ergänzen“):
        // ein Plugin darf den getippten Ort ergänzen (z. B. „Stat 610“ -> „Musterdorf, Stat 610“). Einzelne
        // Wortformatierung fällt dann weg, weil der Text ein anderer ist.
        if (spalte.Feld == "Ort" && neuerText is { Length: > 0 } && Erweiterungen.Auftraege.OrtErgaenzen(zeile, neuerText) is { } ergaenzt)
        {
            neuerText = ergaenzt;
            neuerWert = ergaenzt;
            mitHtml = false;
            neuesHtml = null;
        }

        // Speichern erst, wenn die Tabelle mit dem Bearbeiten fertig ist
        // (sonst würden wir ihr die Zeile unter den Händen austauschen)
        var werte = new List<(string, object?)> { (PlanerDatenbank.Spalten[spalte.Feld], neuerWert) };
        if (neuPlanenGrund != null) werte.Add(("neu_planen_grund", neuPlanenGrund));

        // Text bei Ort/Auftrag ganz gelöscht? Dann auch den Link dahinter entfernen
        if (neuerWert == null && LinkSpalte(spalte) is { } linkSpalte) werte.Add((linkSpalte, null));

        // Wie im alten Planer: Wer einer Gruppe zugeteilt wird, bekommt die Org "Mitarbeit",
        // wenn noch keine Org dasteht
        if (spalte.Feld == "Gruppe" && neuerWert != null && string.IsNullOrWhiteSpace(zeile.Org)
            && _orgs.FirstOrDefault(o => o.Text.Equals("Mitarbeit", StringComparison.OrdinalIgnoreCase)) is { } mitarbeit)
            werte.Add(("org_id", mitarbeit.Id));

        string was = $"{Ueberschrift(spalte)} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
        // "Normal" läuft vor der nächsten Taste, so kann man nicht schon wieder in der Zeile tippen.
        // 1.681 (Anwender 25.12.2026): Dropdown in Erledigt wirkt wie das Rechtsklick-Menü
        // (ganzer Auftrag, Grund-Frage, Rückfrage der Plugins bei ✕)
        if (spalte.Feld == "Erledigt")
        {
            if (ErledigtBefehl(gewaehlt, zeile)) return;   // „Aufmaß …“ gewählt: nichts speichern
            string symbol = gewaehlt?.Text ?? "";
            Dispatcher.BeginInvoke(DispatcherPriority.Normal, () => StatusSetzen(zeile, werte.ToArray(), symbol));
            return;
        }
        Dispatcher.BeginInvoke(DispatcherPriority.Normal, () =>
        {
            int? id = Speichern(zeile, werte.ToArray(), was);
            // Formatierung der Wörter dazu (erst jetzt, weil ein neuer Eintrag hier erst seine ID hat)
            if (mitHtml && id != null && neuerWert != null)
                HtmlSpeichern(zeile with { EinsatzId = id, Version = null }, spalte.Feld, neuesHtml, "Formatierung " + was);   // eben selbst gespeichert
        });
    }

    /// <summary>
    /// Speichert die Formatierung einzelner Wörter (HTML) eines Felds; die übrigen
    /// Hervorhebungen (ganze Zelle fett, Farbe ...) bleiben. Mit Strg + Z / Strg + Y.
    /// </summary>
    private void HtmlSpeichern(PlanZeile zeile, string feld, string? html, string was)
    {
        if (_db == null || zeile.EinsatzId is not int id) return;
        try
        {
            string dbFeld = PlanerDatenbank.FormatFelder[feld];
            var e = HandlungAusfuehren(h =>
            {
                var alt = h.LeseFormat(id, dbFeld) ?? Hervorhebung.Keine;
                var neu = alt with { Html = html };
                if (!Equals(alt, neu)) h.Format(id, zeile.Version, dbFeld, neu);
            });
            if (e is { HatAenderung: true }) ZustandMerken(was, zeile.Datum, e);
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Formatierung konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }

    /// <summary>Sucht in einer Auswahlliste: zuerst genau, sonst eindeutiger Anfang ("Mit" -> "Mitarbeit").</summary>
    private static Auswahlwert? FindeInListe(ComboBox liste, string text)
    {
        // 1.285: in der ganzen Liste suchen (Tag), auch in zugeklappten Abteilungen; Kopfzeilen nie
        var eintraege = ((liste.Tag ?? liste.ItemsSource) as IEnumerable<Auswahlwert>)?.Where(w => !w.Kopf).ToList() ?? new List<Auswahlwert>();
        if (liste.SelectedItem is Auswahlwert { Kopf: false } gewaehlt && gewaehlt.Text.Equals(text, StringComparison.OrdinalIgnoreCase))
            return gewaehlt;
        var genau = eintraege.FirstOrDefault(w => w.Text.Equals(text, StringComparison.OrdinalIgnoreCase));
        if (genau != null) return genau;
        var anfang = eintraege.Where(w => w.Text.StartsWith(text, StringComparison.OrdinalIgnoreCase)).ToList();
        return anfang.Count == 1 ? anfang[0] : null;
    }

    // =================================================================
    //  Speichern: Eintrag ändern oder neu anlegen
    // =================================================================

    /// <summary>
    /// 1.280 (Wunsch 03.12.2026): Zwei tippen gleichzeitig in dieselbe leere Zeile. Wer zuerst Enter
    /// drückt, legt einen Eintrag an; der zweite würde einen weiteren anlegen. Vorher nachsehen, ob
    /// es für diese Person (bzw. Infozeile) an dem Tag einen Eintrag gibt, der beim Laden noch nicht
    /// da war, und dann fragen. true = trotzdem anlegen.
    /// VBA-Vergleich: vor dem Schreiben prüfen, ob die Zelle inzwischen gefüllt ist (If Not IsEmpty ...).
    /// </summary>
    private bool NeuTrotzFremdemEintrag(PlanZeile zeile)
    {
        if (_db == null) return true;
        try
        {
            if (!_db.GleichzeitigFragen) return true;   // in den Grunddaten abgeschaltet
            bool info = zeile.Art == Zeilenart.Info;
            var bekannt = _alleZeilen.Where(z => z.EinsatzId != null).Select(z => z.EinsatzId!.Value).ToHashSet();
            var neu = _db.LadeEinsaetze(zeile.Datum, zeile.Datum)
                         .Where(e => e.Datum == zeile.Datum && !bekannt.Contains(e.Id)
                                     && (info ? e.MitarbeiterId == null && e.StandortId == zeile.StandortId
                                              : e.MitarbeiterId == zeile.MitarbeiterId))
                         .ToList();
            if (neu.Count == 0) return true;
            var f = neu[^1];
            string inhalt = new[] { f.Taetigkeit, f.AuftragNr, f.Ort, f.Hinweis }
                                .FirstOrDefault(t => !string.IsNullOrWhiteSpace(t)) ?? "(ohne Text)";
            var antwort = Meldung.Show(null, 
                $"{f.EingetragenVon ?? "Jemand"} hat hier gerade auch einen Eintrag angelegt:\n\n„{inhalt}“\n\n" +
                "Deinen trotzdem als zweiten Eintrag anlegen? Sonst wird deiner verworfen und der Plan neu geladen.",
                "Gleichzeitig eingetragen", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Beide behalten", "Meinen verwerfen" });
            if (antwort == MessageBoxResult.Yes) return true;
            NeuLaden();
            return false;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return true; }   // im Zweifel speichern
    }

    /// <summary>
    /// Schreibt Werte in die Datenbank. Hat die Zeile schon einen Eintrag, wird
    /// er geändert, sonst neu angelegt. Danach: Rückgängig merken, Plan auffrischen.
    /// </summary>
    private int? Speichern(PlanZeile zeile, (string Spalte, object? Wert)[] werte, string was)
    {
        if (_db == null || zeile.IstOutlook) return null;   // 1.161: Outlook-Zeile wird nie gespeichert
        int? ich = _benutzer?.Id;
        int? gespeichertId = zeile.EinsatzId;
        try
        {
            if (zeile.EinsatzId is int id)
            {
                // 1.185: Ändern und (falls danach leer) Entfernen in EINER Transaktion, mit Versionsprüfung
                bool entfernt = false;
                void Arbeit(PlanerDatenbank.Handlung h, long? version)
                {
                    h.Aendern(id, version, werte);
                    entfernt = h.LeerEntfernen(id);   // leere Zeilen speichern wir nicht
                }
                // 1.239 (Wunsch): Hat jemand anderes den Eintrag inzwischen geändert, beide Stände
                // zeigen und wählen lassen: seinen behalten oder meinen darüber speichern.
                var e = _db.Handeln(ich, h => Arbeit(h, zeile.Version));
                if (!e.Gespeichert)
                {
                    var jetzt = e.Ergebnis == Speicherergebnis.Veraltet ? _db.Sichern(id) : null;
                    if (jetzt == null)
                    {
                        Meldung.Show("Diesen Eintrag gibt es nicht mehr (jemand anderes hat ihn gelöscht).\n\n" +
                                     "Deine Änderung wurde nicht gespeichert. Der Plan wird neu geladen.",
                                     "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                        NeuLaden();
                        return null;
                    }
                    // 1.441 (Wunsch 06.12.2026): Hat der andere nur ANDERE Zellen geändert (meine Felder
                    // stehen noch so da, wie ich sie gesehen habe), nicht fragen, sondern einfach dazuspeichern.
                    if (!NurAndereFelderGeaendert(zeile, jetzt, werte) && !KonfliktMeinenSpeichern(jetzt, werte, was))
                    { NeuLaden(); return null; }
                    // Meinen Wert auf den Stand des anderen setzen (nur meine Felder, seine übrigen bleiben)
                    long? seineVersion = PlanerDatenbank.VersionVon(jetzt);
                    e = HandlungAusfuehren(h => Arbeit(h, seineVersion),
                        "Deine Änderung wurde nicht gespeichert, damit nichts überschrieben wird. Bitte noch einmal eintragen.");
                    if (e == null) return null;
                }
                if (entfernt) gespeichertId = null;   // gibt es nicht mehr
                ZustandMerken(entfernt ? was + " (Eintrag war danach leer und wurde entfernt)" : was, zeile.Datum, e);
            }
            else
            {
                // Leere Zeile: neuer Eintrag. Nur leere Werte? Dann gibt es nichts zu speichern.
                if (werte.All(w => w.Wert == null)) return null;
                // 1.280: Hat ein Kollege hier inzwischen auch etwas eingetragen? Dann fragen statt still zwei Einträge.
                if (!NeuTrotzFremdemEintrag(zeile)) return null;
                bool info = zeile.Art == Zeilenart.Info;
                // 1.285: feste Infozeile (Grunddaten): ihr Name wird zum Titel des Eintrags, damit er in ihr bleibt
                if (info && zeile.InfoTitelFest is { } fest && !werte.Any(w => w.Spalte == "info_titel"))
                    werte = werte.Append(("info_titel", (object?)fest)).ToArray();
                var e = HandlungAusfuehren(h => h.Neu(zeile.Datum, info ? null : zeile.MitarbeiterId,
                                                      info ? zeile.StandortId : null, werte));
                if (e == null) return null;
                ExtraZeileVerbrauchen(zeile);
                ZustandMerken(was + " (neuer Eintrag)", zeile.Datum, e);
                gespeichertId = e.NeueId;
            }
            Statuszeile.Text = "Gespeichert: " + was;

            // Fahrzeug zugeteilt: passt Führerschein/Kran-/Bühnenschein? (wie PrüfeFahrerlaubnis)
            // Nur Warnung, die Zuteilung bleibt (z. B. Kran fahren ohne Kranschein geht).
            if (gespeichertId is int gid && werte.Any(w => w.Spalte == "fahrzeug_id" && w.Wert != null)
                && _db.LadeBerechtigungswarnungen(zeile.Datum, zeile.Datum).TryGetValue(gid, out var fehlt))
            {
                NeuLaden();
                Meldung.Show(string.Join("\n", fehlt),
                                "Fehlende Berechtigung", MessageBoxButton.OK, MessageBoxImage.Exclamation);
                return gespeichertId;
            }
        }
        catch (Exception fehler)
        {
            // 1.476 (Anwender 07.12.2026): Vorher blieb der getippte Wert in der Zelle stehen, als wäre er
            // gespeichert. Jetzt: Meldung nennt, was NICHT gespeichert ist, der Text liegt in der Zwischenablage,
            // und der Plan zeigt wieder den gespeicherten Stand.
            Fehlerprotokoll.Schreiben("Speichern", fehler);
            NichtGespeichertMelden(zeile, werte, was, fehler);
            NeuLaden();
            return null;
        }
        NeuLaden();
        return gespeichertId;
    }

    /// <summary>
    /// 1.476: Speichern ist gescheitert (z. B. Zeitüberschreitung, Netz weg). Meldung mit allem, was nicht
    /// gespeichert wurde, und die getippten Texte in die Zwischenablage, damit man sie nicht neu tippen muss.
    /// VBA-Vergleich: im Fehlerfall MsgBox mit dem Wert und vorher DataObject.PutInClipboard.
    /// </summary>
    private void NichtGespeichertMelden(PlanZeile zeile, (string Spalte, object? Wert)[] werte, string was, Exception fehler)
    {
        var texte = new List<string>();
        var zeilen = new List<string>();
        foreach (var (spalte, wert) in werte)
        {
            if (spalte.EndsWith("_html")) continue;   // Formatierung: der reine Text steht schon im Feld selbst
            string name = PlanerDatenbank.FeldName(spalte);
            if (spalte.EndsWith("_id"))
                zeilen.Add(wert == null ? $"{name}: (leeren)" : $"{name}: geändert");
            else
            {
                string text = Convert.ToString(wert) ?? "";
                zeilen.Add(text.Length == 0 ? $"{name}: (leeren)" : $"{name}: „{text}“");
                if (text.Length > 0) texte.Add(text);
            }
        }
        bool inAblage = false;
        if (texte.Count > 0)
            try { Clipboard.SetText(string.Join(Environment.NewLine, texte)); inAblage = true; }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Zwischenablage", stillerFehler); }
        string wer = string.IsNullOrWhiteSpace(zeile.Name) ? "" : zeile.Name + ", ";
        Meldung.Show($"Nicht gespeichert: {was}\n{wer}{Datumshilfe.Anzeige(zeile.Datum)}\n\n" +
                     string.Join("\n", zeilen) + "\n\n" +
                     (inAblage ? "Der Text liegt in der Zwischenablage (Strg + V), du musst ihn nicht neu tippen.\n" : "") +
                     "Der Plan zeigt wieder den gespeicherten Stand.\n\nGrund: " + Fehlerprotokoll.Verstaendlich(fehler),
                     "Wochenplaner – nicht gespeichert", MessageBoxButton.OK, MessageBoxImage.Warning);
        Statuszeile.Text = "NICHT gespeichert: " + was;
    }

    // =================================================================
    //  1.185: Bedienhandlung in EINER Transaktion, Rückgängig über Stände
    //  (Daten/PlanerDatenbank.Handlung.cs, Prüfbericht K1, H1, M4)
    // =================================================================

    /// <summary>
    /// Führt eine Handlung aus. Hat jemand anderes einen der Einträge inzwischen geändert
    /// oder gelöscht, ist nichts gespeichert: Meldung, Plan neu laden, Ergebnis null.
    /// Andere Fehler (Netz weg ...) kommen als Ausnahme heraus; auch dann ist nichts gespeichert.
    /// </summary>
    private Handlungsergebnis? HandlungAusfuehren(Action<PlanerDatenbank.Handlung> arbeit, string? zusatz = null)
    {
        var e = _db!.Handeln(_benutzer?.Id, arbeit);
        if (e.Gespeichert) return e;
        Meldung.Show((e.Ergebnis == Speicherergebnis.Fehlt
                         ? "Diesen Eintrag gibt es nicht mehr (jemand anderes hat ihn gelöscht)."
                         : "Dieser Eintrag wurde inzwischen von jemand anderem geändert.") +
                     "\n\n" + (zusatz ?? "Es wurde nichts geändert, damit nichts überschrieben wird.") +
                     "\nDer Plan wird neu geladen.",
                     "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        NeuLaden();
        return null;
    }

    /// <summary>
    /// 1.239: Konflikt beim Speichern. Zeigt für jedes Feld, das ich ändern wollte, den Wert,
    /// der jetzt in der Datenbank steht (vom Kollegen), und meinen. true = meinen speichern.
    /// VBA-Vergleich: MsgBox mit zwei Knöpfen, Text vorher aus beiden Ständen zusammengebaut.
    /// </summary>
    /// <summary>
    /// 1.441: Stehen alle Felder, die ich speichern will, in der Datenbank noch so, wie ich sie beim Laden
    /// gesehen habe? Dann hat der Kollege nur andere Zellen geändert, und mein Wert kommt ohne Frage dazu.
    /// Felder, deren alten Wert die Zeile nicht kennt (z. B. Org, Fahrzeug), gelten als "unbekannt": dann wird gefragt.
    /// VBA-Vergleich: vor dem Zurückschreiben prüfen, ob die Zelle noch den Wert von vorhin hat.
    /// </summary>
    private static bool NurAndereFelderGeaendert(PlanZeile zeile, EinsatzSicherung jetzt, (string Spalte, object? Wert)[] werte)
    {
        foreach (var (spalte, _) in werte)
        {
            string? gesehen;
            switch (spalte)
            {
                case "taetigkeit":   gesehen = zeile.Taetigkeit; break;
                case "ort":          gesehen = zeile.Ort; break;
                case "ort_link":     gesehen = zeile.OrtLinkAutomatisch ? null : zeile.OrtLink; break;   // 1.641: Karten-Link steht nicht in der DB
                case "hinweis":      gesehen = zeile.Hinweis; break;
                case "zeit":         gesehen = zeile.Zeit; break;
                case "auftrag_nr":   gesehen = zeile.Auftrag; break;
                case "auftrag_link": gesehen = zeile.AuftragLink; break;
                case "produkt":      gesehen = zeile.Produkt; break;
                case "gruende":      gesehen = zeile.Gruende; break;
                case "av_mitarbeiter_id": gesehen = zeile.AvMitarbeiterId?.ToString(); break;
                default: return false;   // alter Wert unbekannt: lieber fragen
            }
            jetzt.Einsatz.TryGetValue(spalte, out var inDb);
            string? dort = inDb == null || inDb is DBNull ? null : Convert.ToString(inDb, System.Globalization.CultureInfo.InvariantCulture);
            if (!string.Equals(string.IsNullOrEmpty(gesehen) ? null : gesehen, string.IsNullOrEmpty(dort) ? null : dort, StringComparison.Ordinal))
                return false;
        }
        return true;
    }

    private bool KonfliktMeinenSpeichern(EinsatzSicherung jetzt, (string Spalte, object? Wert)[] werte, string was)
    {
        var einsatz = jetzt.Einsatz;
        string wer = einsatz.TryGetValue("geaendert_von_id", out var vonId) && vonId != null
                     ? PersonText(Convert.ToInt32(vonId)) : "jemand anderes";
        string wann = einsatz.TryGetValue("geaendert_am", out var am) && am != null
                      && DateTime.TryParse(Convert.ToString(am), out var zeit) ? $" um {zeit:HH:mm} Uhr" : "";

        var text = new System.Text.StringBuilder();
        text.AppendLine($"{wer} hat diesen Eintrag{wann} geändert, während du ihn bearbeitet hast.");
        text.AppendLine($"({was})");
        foreach (var (spalte, wert) in werte)
        {
            if (spalte == "neu_planen_grund") continue;
            einsatz.TryGetValue(spalte, out var seiner);
            text.AppendLine();
            text.AppendLine(SpaltenName(spalte) + ":");
            text.AppendLine($"   Jetzt gespeichert ({wer}):  {WertText(spalte, seiner)}");
            text.AppendLine($"   Deine Eingabe:  {WertText(spalte, wert)}");
        }
        text.AppendLine();
        text.Append($"Was soll bleiben? Die übrigen Änderungen von {wer} am Eintrag bleiben in jedem Fall erhalten.");

        var antwort = Meldung.Show(this, text.ToString(), "Gleichzeitig geändert", MessageBoxButton.YesNo,
                                   MessageBoxImage.Question, new[] { "Gespeicherten Stand behalten", "Meine Eingabe speichern" });
        return antwort == MessageBoxResult.No;
    }

    /// <summary>1.239: Lesbarer Name einer Tabellenspalte für die Konfliktmeldung.</summary>
    private static string SpaltenName(string spalte) => spalte switch
    {
        "org_id" => "Org", "av_mitarbeiter_id" => "Gruppe", "fahrzeug_id" => "Fahrzeug",
        "taetigkeit" => "Tätigkeit", "ort" => "Ort", "ort_link" => "Ort-Link", "hinweis" => "Hinweis",
        "zeit" => "Zeit", "auftrag_nr" => "Auftrag", "auftrag_link" => "Auftrag-Link", "produkt" => "Produkt",
        "eingetragen_von_id" => "Eingetragen von", "status_id" => "Erledigt", "gruende" => "Gründe",
        "info_titel" => "Name der Infozeile", _ => spalte
    };

    /// <summary>1.239: Wert für die Konfliktmeldung lesbar machen (Nummern in Namen übersetzen).</summary>
    private string WertText(string spalte, object? wert)
    {
        if (wert == null || wert is DBNull || (wert is string t && string.IsNullOrWhiteSpace(t))) return "(leer)";
        if (spalte.EndsWith("_id") && int.TryParse(Convert.ToString(wert), out int id))
        {
            List<Auswahlwert>? liste = spalte switch
            {
                "org_id" => _orgs, "fahrzeug_id" => _fahrzeuge, "status_id" => _erledigt, _ => null
            };
            if (liste?.FirstOrDefault(w => w.Id == id) is { } treffer) return treffer.Text;
            if (spalte is "av_mitarbeiter_id" or "eingetragen_von_id") return PersonText(id);
        }
        return Convert.ToString(wert) ?? "";
    }

    /// <summary>1.239: "Vorname Nachname" eines Mitarbeiters (für die Konfliktmeldung).</summary>
    private string PersonText(int id)
    {
        try
        {
            var (vor, nach) = _db!.MitarbeiterName(id);
            string name = $"{vor} {nach}".Trim();
            return name.Length > 0 ? name : "jemand anderes";
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return "jemand anderes"; }
    }

    /// <summary>Merkt eine Handlung für Strg + Z / Strg + Y (über die gemerkten Stände).</summary>
    private void ZustandMerken(string was, DateOnly tag, Handlungsergebnis ergebnis)
    {
        if (!ergebnis.HatAenderung) return;
        IReadOnlyList<Zustandsschritt> zurueck = ergebnis.Rueckgaengig;
        IReadOnlyList<Zustandsschritt> vor = Array.Empty<Zustandsschritt>();
        Merken(was, tag, () => vor = ZustaendeAnwenden(zurueck), () => zurueck = ZustaendeAnwenden(vor));
    }

    /// <summary>1.209: welche Versionsnummern nach Strg + Z / Strg + Y den gleichen Inhalt haben (siehe ZustaendeSetzen).</summary>
    private readonly Dictionary<(int Id, long Version), long> _gleichwertig = new();

    /// <summary>Setzt die Stände; hat jemand anderes inzwischen geändert, wird abgelehnt (Ausnahme mit Text).</summary>
    private IReadOnlyList<Zustandsschritt> ZustaendeAnwenden(IReadOnlyList<Zustandsschritt> schritte)
    {
        var e = _db!.ZustaendeSetzen(schritte, _benutzer?.Id, _gleichwertig);
        if (!e.Gespeichert)
            throw new InvalidOperationException(e.Ergebnis == Speicherergebnis.Fehlt
                ? "Den Eintrag hat inzwischen jemand anderes gelöscht."
                : "Jemand anderes hat den Eintrag inzwischen geändert. Damit diese Änderung nicht verloren geht, " +
                  "wurde nichts zurückgesetzt.");
        return e.Rueckgaengig;
    }

    /// <summary>Merkt eine Änderung für Strg + Z.</summary>
    /// Eine neue Änderung löscht die Liste zum Wiederholen (wie in Excel).
    private void Merken(string was, DateOnly tag, Action zuruecknehmen, Action wiederholen)
    {
        _rueckgaengig.Push(new Aenderung(was, tag, zuruecknehmen, wiederholen));
        _wiederholen.Clear();
        RueckgaengigKnoepfeSetzen();
    }

    /// <summary>
    /// Wurde in eine angeforderte Zusatzzeile getippt, ist sie jetzt ein echter Eintrag
    /// und muss nicht mehr extra angezeigt werden. (Die erste leere Zeile einer Person
    /// ohne Einträge ist keine Zusatzzeile, die zeigt der Plan von selbst.)
    /// </summary>
    private void ExtraZeileVerbrauchen(PlanZeile zeile)
    {
        int? person = zeile.Art == Zeilenart.Info ? null : zeile.MitarbeiterId;
        int? standort = zeile.Art == Zeilenart.Info ? zeile.StandortId : null;
        bool hatteSchonEintraege = _zeilen.Any(z => z.Datum == zeile.Datum && z.EinsatzId != null
                                                    && z.Art == zeile.Art
                                                    && z.MitarbeiterId == zeile.MitarbeiterId
                                                    && z.StandortId == zeile.StandortId);
        if (!hatteSchonEintraege) return;
        int i = _extraZeilen.FindIndex(x => x.Datum == zeile.Datum && x.MitarbeiterId == person && x.StandortId == standort);
        if (i >= 0) _extraZeilen.RemoveAt(i);
    }

    // =================================================================
    //  Plan auffrischen, ohne dass etwas springt
    // =================================================================

    /// <summary>
    /// Baut die angezeigte Woche neu und tauscht nur die geänderten Zeilen aus.
    /// weitersagen = true: die anderen offenen Fenster laden danach auch neu
    /// (siehe HauptFenster.Fenster.cs), damit alle dasselbe zeigen.
    /// </summary>
    private void NeuLaden(bool weitersagen = true)
    {
        if (_db == null) return;
        // 1.592: Netz weg: Offline-Kopie zeigen. 1.701 (Anwender 25.12.2026: Markierung ließ sich bei „nur lesen“
        // nicht versetzen): steht die Woche schon da, NICHT neu aufbauen – jedes Neuaufbauen setzte die Markierung
        // zurück, und bei Netz weg kommt ohnehin nichts Neues (die Kopie ist älter als das Gezeigte).
        if (Verbindungslage.Weg) { if (Plan.ItemsSource == null || _zeilen.Count == 0) ZeigeWoche(_angezeigterMontag); return; }
        using var messung = Leistungsprotokoll.Messen("Woche neu laden" + (IsActive ? "" : " (Hintergrund)"));   // 1.210
        _auffrischenOffen = false;   // jetzt ist alles frisch, auch was andere Fenster geändert haben
        if (weitersagen) AndereFensterAuffrischen();
        try
        {
            // 1.171: Hebebühne einer Person zugewiesen -> Outlook-Infozeile an dem Tag gleich weg
            if (_outlookTermine && !Plan.IsReadOnly)
                try { _db.GeraeteInfozeilenAufraeumen(_angezeigterMontag, _angezeigterMontag.AddDays(7)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            string? standVorher;
            WochenplanErgebnis ergebnis;
            // 1.250: Stand und Woche in EINEM Lesevorgang (Netzlaufwerk: einmal sperren statt zweimal)
            using (_db.Lesevorgang())
            {
                standVorher = WochenStandLesen(_angezeigterMontag);   // 1.185: VOR dem Laden (M5)
                ergebnis = Wochenplan.Laden(_db, _angezeigterMontag, _extraZeilen, UrlaubSichtJetzt, EigeneFarben);
            }
            WocheMerken(ergebnis);   // 1.181
            _auffrischNummer++; _auffrischStand = null;   // 1.181/1.254: ein laufendes Auffrischen im Hintergrund ist damit überholt
            _alleZeilen = MitOutlook(DesignZeilen(InfoZeilenWieExcel(ergebnis.Zeilen)));   // 1.116 (Old Robert), 1.161 Outlook, 1.173 Design
            _wochenStand = standVorher;   // 1.174: eigene Änderung soll nicht nochmal laden
            ZeilenAustauschen(Anzeigezeilen(_alleZeilen));   // HauptFenster.Modus.cs
            SichtAktualisieren();   // 1.146 (HauptFenster.Sichten.cs)
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, ZeilenRahmenSetzen);
            UrlaubSignalPruefen();   // 1.499: Knopf "Urlaub !" bei offenen Anträgen
            OffeneAuftraegeZaehlen();   // 1.671: Knopf "Offene Aufträge" (HauptFenster.Rueckmeldung.cs)
        }
        catch (Exception fehler) when (Verbindungslage.Melden(fehler))
        {
            // 1.547: Netz kurz weg (Netz gewechselt, Rechner aufgewacht): kein Meldungsfenster,
            // das verunsichert nur. Hinweis unten, der Mehrnutzer-Takt lädt nach, sobald das Netz da ist.
            Fehlerprotokoll.Schreiben("Woche neu laden (Netz kurz weg)", fehler);
            _wochenStand = "";   // erzwingt beim nächsten Takt mit Verbindung ein Neuladen
            Statuszeile.Text = $"Keine Verbindung zur Datenbank ({DateTime.Now:HH:mm:ss}). Die Woche wird neu geladen, sobald das Netz wieder da ist.";
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Woche konnte nicht neu geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// Vergleicht alte und neue Zeilen: Vorne und hinten gleiche Zeilen bleiben
    /// stehen, nur der Bereich dazwischen wird ersetzt. (PlanZeile ist ein "record",
    /// deshalb heißt "gleich" hier: alle Werte gleich.)
    /// </summary>
    private void ZeilenAustauschen(List<PlanZeile> neu)
    {
        // Wo stand der Cursor? (Zeilennummer und Spalte merken)
        int zeilenNr = Plan.CurrentCell.Item is PlanZeile aktuell ? _zeilen.IndexOf(aktuell) : -1;
        var spalte = Plan.CurrentCell.Column;

        int vorne = 0;
        while (vorne < _zeilen.Count && vorne < neu.Count && _zeilen[vorne].Equals(neu[vorne])) vorne++;
        int hinten = 0;
        while (hinten < _zeilen.Count - vorne && hinten < neu.Count - vorne
               && _zeilen[_zeilen.Count - 1 - hinten].Equals(neu[neu.Count - 1 - hinten])) hinten++;

        int altAnzahl = _zeilen.Count - vorne - hinten;
        int neuAnzahl = neu.Count - vorne - hinten;
        int gemeinsam = Math.Min(altAnzahl, neuAnzahl);

        for (int i = 0; i < gemeinsam; i++) _zeilen[vorne + i] = neu[vorne + i];            // ersetzen
        for (int i = altAnzahl - 1; i >= gemeinsam; i--) _zeilen.RemoveAt(vorne + i);         // weg
        for (int i = gemeinsam; i < neuAnzahl; i++) _zeilen.Insert(vorne + i, neu[vorne + i]); // dazu
        if (altAnzahl != neuAnzahl) AnkerNachholen();   // 1.333: Tag wieder nach oben (HauptFenster.xaml.cs)

        // Cursor wieder setzen, damit man gleich weitertippen kann:
        //  - Zeile mit dem Cursor ist geblieben: dort bleiben
        //  - sie wurde ausgetauscht: dieselbe Stelle (Zeilennummer) in der neuen Liste
        if (spalte == null || zeilenNr < 0 || _zeilen.Count == 0) return;
        if (Plan.CurrentCell.Item is PlanZeile bleibt && _zeilen.Contains(bleibt))
            ZelleAuswaehlen(bleibt, spalte);
        else
            ZelleAuswaehlen(_zeilen[Math.Min(zeilenNr, _zeilen.Count - 1)], spalte);
    }

    /// <summary>Setzt den Cursor auf eine Zelle und gibt ihr den Tastatur-Fokus.</summary>
    private void ZelleAuswaehlen(PlanZeile zeile, DataGridColumn spalte)
    {
        var info = new DataGridCellInfo(zeile, spalte);
        Plan.CurrentCell = info;
        Plan.SelectedCells.Clear();
        Plan.SelectedCells.Add(info);

        // Die Zelle selbst bekommt den Fokus erst, wenn sie gebaut ist
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            Plan.ScrollIntoView(zeile, spalte);
            if (Plan.ItemContainerGenerator.ContainerFromItem(zeile) is DataGridRow reihe
                && spalte.GetCellContent(reihe)?.Parent is DataGridCell zelle)
                zelle.Focus();
        });
    }

    // =================================================================
    //  Tasten in der Tabelle: Entf, Strg + Z, Strg + V
    // =================================================================
    private void Plan_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        // 1.710 (Anwender 26.12.2026): Entf in Erledigt nimmt den Status heraus, wie „(kein Status)“ im Menü,
        // auch für Monteure in der eigenen Zeile (HauptFenster.Rueckmeldung.cs prüft das Recht)
        if (!_bearbeitetGerade && e.Key == Key.Delete && Keyboard.Modifiers == ModifierKeys.None
            && Plan.SelectedCells.Count == 1 && Plan.CurrentCell.Column is PlanSpalte { Feld: "Erledigt" }
            && Plan.CurrentCell.Item is PlanZeile ez)
        {
            e.Handled = true;
            StatusEntfernen(ez);
            return;
        }
        // 1.723 (Bericht Bedienbarkeit, Punkt 7): Strg + Enter = Doppelklick auf die markierte Zelle (Dienst umschalten,
        // mich eintragen, Ordner öffnen, Urlaub genehmigen …). Beim Tippen in der Zelle bleibt Strg + Enter, wie es ist.
        if (!_bearbeitetGerade && e.Key == Key.Enter && Keyboard.Modifiers == ModifierKeys.Control
            && Plan.CurrentCell is { Column: { } dkSpalte, Item: PlanZeile dkZeile } && dkSpalte.GetCellContent(dkZeile) is FrameworkElement dkInhalt)
        {
            e.Handled = true;
            if (!Doppelklick(dkInhalt)) Statuszeile.Text = "Strg + Enter (wie Doppelklick): in dieser Zelle gibt es dafür nichts.";
            return;
        }
        if (_bearbeitetGerade || Plan.IsReadOnly) return;   // im Eingabefeld gehören die Tasten dem Feld
        bool strg = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);

        if (e.Key == Key.Delete && Keyboard.Modifiers == ModifierKeys.None)
        {
            e.Handled = true;
            if (Plan.CurrentCell.Column is PlanSpalte { Feld: "Name" } && Plan.CurrentCell.Item is PlanZeile z)
                EintragLoeschen(z);
            else
                MarkierteZellenLeeren();
        }
        else if (strg && Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && e.Key == Key.F)
        {
            e.Handled = true;
            FettUmschalten();      // wie im deutschen Excel
        }
        else if (strg && Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && e.Key == Key.K)
        {
            e.Handled = true;
            KursivUmschalten();
        }
        else if (strg && Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && e.Key == Key.U)
        {
            e.Handled = true;
            UnterstrichenUmschalten();
        }
        else if (strg && Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && e.Key is Key.OemPeriod or Key.OemComma)
        {
            e.Handled = true;
            GroesseAendern(e.Key == Key.OemPeriod ? +2 : -2);
        }
        else if (strg && e.Key == Key.S)   // Strg + S = Serie (gespeichert wird ohnehin sofort)
        {
            e.Handled = true;
            SerieEintragen(Plan.CurrentCell.Item as PlanZeile);
        }
        else if (strg && e.Key == Key.K)
        {
            e.Handled = true;
            LinkBearbeiten();      // Strg + K = Link wie in Excel
        }
        else if (strg && e.Key == Key.Y)
        {
            e.Handled = true;
            Wiederholen();
        }
        else if (strg && e.Key == Key.Z)
        {
            e.Handled = true;
            Rueckgaengig();
        }
        else if (strg && e.Key == Key.V)
        {
            e.Handled = true;
            Einfuegen();
        }
    }

    /// <summary>
    /// Entf: markierte Zellen leeren (wie ClearContents). Pro Eintrag ein Speichern;
    /// Strg + Z nimmt alles auf einmal zurück.
    /// </summary>
    /// <summary>Datenbankspalte des Links hinter einer Spalte (Ort, Auftrag); sonst null.</summary>
    private static string? LinkSpalte(PlanSpalte spalte) => spalte.LinkFeld switch
    {
        "OrtLink" => "ort_link",
        "AuftragLink" => "auftrag_link",
        _ => null
    };

    private void MarkierteZellenLeeren()
    {
        if (_db == null) return;
        int? ich = _benutzer?.Id;

        // Markierte Zellen nach Zeile sortieren: Zeile -> Liste der Datenbankspalten
        var jeZeile = Plan.SelectedCells
            .Where(c => c.Item is PlanZeile { EinsatzId: not null } z && c.Column is PlanSpalte s
                        && (Aenderbar(z, s) || OrgInInfozeile(z, s))   // alte Org in Infozeile: löschen geht
                        && (!c.Column.IsReadOnly || s.Feld == "EingetragenVon"))   // "Eingetragen von" darf man leeren
            .GroupBy(c => (PlanZeile)c.Item)
            .ToList();
        if (jeZeile.Count == 0) return;
        // 1.285: Eintrag einer anderen Abteilung: nur ansehen
        if (jeZeile.FirstOrDefault(g => g.Key.FremdeAbteilung != null) is { } fremd
            && GesperrtWeilBearbeitet(fremd.Key.EinsatzId, "Leeren")) return;
        // 1.440 (Wunsch 06.12.2026): gesperrt ist nur die Zelle, in der ein Kollege gerade tippt,
        // nicht mehr die ganze Zeile (wie beim Eintippen, 1.363). Andere Zellen der Zeile darf man leeren.
        // VBA-Vergleich: statt "ganze Zeile gesperrt" nur die eine Zelle mit Locked = True.
        foreach (var gruppe in jeZeile)
            foreach (var zelle in gruppe)
                if (WerSchreibtInZelle(gruppe.Key, ((PlanSpalte)zelle.Column).Feld) is { } wer)
                {
                    Meldung.Show($"{wer} tippt gerade in der Zelle „{zelle.Column.Header}“.\n\n" +
                                 "Leeren geht dort erst, wenn fertig getippt ist (Enter oder Esc). Die anderen Zellen der Zeile sind frei.",
                                 "Gerade in Arbeit", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

        // 1.185: alle Zeilen in EINER Transaktion, jede mit Versionsprüfung (alles oder nichts)
        int geleert = 0;
        try
        {
            var e = HandlungAusfuehren(h =>
            {
                geleert = 0;
                foreach (var gruppe in jeZeile)
                {
                    var zeile = gruppe.Key;
                    int id = zeile.EinsatzId!.Value;
                    var spalten = gruppe.Select(c => PlanerDatenbank.Spalten[((PlanSpalte)c.Column).Feld]).Distinct().ToList();
                    if (gruppe.Any(c => ((PlanSpalte)c.Column).Feld == "EingetragenVon")) spalten.Add("eingetragen_am");
                    // Ort/Auftrag: den Link dahinter gleich mit entfernen (wie Entf in Excel)
                    spalten.AddRange(gruppe.Select(c => LinkSpalte((PlanSpalte)c.Column)).OfType<string>());
                    if (spalten.All(s => h.Feld(id, s) == null)) continue;   // war schon leer

                    h.Aendern(id, zeile.Version, spalten.Select(s => (s, (object?)null)).ToArray());
                    // tippt ein Kollege noch in einer anderen Zelle dieser Zeile, bleibt sie stehen
                    if (WerBearbeitet(id) == null) h.LeerEntfernen(id);
                    geleert++;
                }
            });
            if (e is { HatAenderung: true })
            {
                ZustandMerken($"{geleert} Zeile(n) geleert", jeZeile[0].Key.Datum, e);
                Statuszeile.Text = $"Geleert: {geleert} Zeile(n)";
            }
            if (e == null) return;   // veraltet: schon gemeldet und neu geladen
        }
        catch (Exception fehler)
        {
            Meldung.Show("Leeren hat nicht geklappt (es wurde nichts geändert):\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }

    /// <summary>
    /// Entf auf dem Namen (wie DEL_Name_löschen im alten Planer): den ganzen Eintrag
    /// löschen. Mit Inhalt wird vorher gefragt. Leere Zusatzzeilen verschwinden einfach.
    /// </summary>
    private void EintragLoeschen(PlanZeile zeile)
    {
        if (_db == null || zeile.Art == Zeilenart.Tageskopf) return;

        if (zeile.EinsatzId is not int id)
        {
            // Leere Zusatzzeile: nur aus der Anzeige nehmen
            int? person = zeile.Art == Zeilenart.Info ? null : zeile.MitarbeiterId;
            int? standort = zeile.Art == Zeilenart.Info ? zeile.StandortId : null;
            int i = _extraZeilen.FindIndex(x => x.Datum == zeile.Datum && x.MitarbeiterId == person && x.StandortId == standort);
            if (i >= 0) { _extraZeilen.RemoveAt(i); NeuLaden(); }
            return;
        }

        if (GesperrtWeilBearbeitet(id, "Löschen")) return;   // 1.281
        if (Meldung.Show(null, $"Den Eintrag von {zeile.Name} am {Datumshilfe.Anzeige(zeile.Datum)} löschen?\n\n" +
                            "(Mit Strg + Z kannst du das zurücknehmen.)",
                            "Eintrag löschen?", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Löschen", "Abbrechen" }) != MessageBoxResult.Yes)
            return;

        try
        {
            var e = HandlungAusfuehren(h => h.Loeschen(id, zeile.Version));
            if (e == null) return;
            ZustandMerken($"Eintrag von {zeile.Name} gelöscht", zeile.Datum, e);
            Statuszeile.Text = $"Gelöscht: Eintrag von {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
        }
        catch (Exception fehler)
        {
            Meldung.Show("Löschen hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }

    /// <summary>Strg + Z: die letzte Änderung zurücknehmen.</summary>
    private void Rueckgaengig()
    {
        // 1.368 (Meldung 05.12.2026): Ist der My-Planer zu sehen (z. B. Knopf ↶ oben), macht er den Schritt selbst,
        // damit er ruhig an derselben Stelle bleibt (siehe MyPlaner.RueckgaengigSchritt).
        if (_sicht == "MyPlaner" && _myPlaner != null) { _myPlaner.RueckgaengigSchritt(vor: false); return; }
        Schritt(_rueckgaengig, _wiederholen, zurueck: true);
    }

    /// <summary>Strg + Y oder Knopf ↷: die zuletzt zurückgenommene Änderung wieder ausführen.</summary>
    private void Wiederholen()
    {
        if (_sicht == "MyPlaner" && _myPlaner != null) { _myPlaner.RueckgaengigSchritt(vor: true); return; }   // 1.368, wie oben
        Schritt(_wiederholen, _rueckgaengig, zurueck: false);
    }

    /// <summary>
    /// Nimmt die oberste Änderung von einem Stapel, führt sie aus (zurück oder wieder vor)
    /// und legt sie auf den anderen Stapel. VBA-Vergleich: zwei Collections, aus denen
    /// man jeweils das letzte Element nimmt.
    /// </summary>
    /// <param name="fuerMyPlaner">1.368: aus dem My-Planer. Dann wird der (versteckte) Plan nicht zur Woche der
    /// Änderung gewechselt; der My-Planer lädt die betroffene Woche selbst nach.</param>
    /// <returns>1.368: Tag der Änderung (null = es gab nichts zum Zurücknehmen/Wiederholen).</returns>
    private DateOnly? Schritt(Stack<Aenderung> von, Stack<Aenderung> nach, bool zurueck, bool fuerMyPlaner = false)
    {
        if (von.Count == 0)
        {
            Statuszeile.Text = zurueck ? "Nichts zum Zurücknehmen." : "Nichts zum Wiederholen.";
            return null;
        }
        Plan.CommitEdit();
        var aenderung = von.Pop();
        try
        {
            if (zurueck) aenderung.Zuruecknehmen(); else aenderung.Wiederholen();
            nach.Push(aenderung);
            Statuszeile.Text = (zurueck ? "Zurückgenommen: " : "Wiederholt: ") + aenderung.Beschreibung;
        }
        catch (Exception fehler)
        {
            // Hat es nicht geklappt (z. B. jemand anderes hat inzwischen gelöscht), ist die Kette unterbrochen
            _wiederholen.Clear();
            Meldung.Show((zurueck ? "Zurücknehmen" : "Wiederholen") + " hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        RueckgaengigKnoepfeSetzen();

        // 1.368 (Meldung 05.12.2026): Im My-Planer NICHT mit ZeigeWoche zur Woche der Änderung wechseln. Der versteckte
        // Plan meldete dem My-Planer dann "neue Woche", der sprang dorthin und baute mehrmals neu auf (kurz die
        // Vorwoche zu sehen, hin und her). Jetzt: Liegt die Änderung in der Woche des Plans, diese neu laden (wie
        // bisher); sonst nur den gemerkten Stand dieser Woche vergessen (er ist veraltet). Der My-Planer holt die
        // Woche selbst im Hintergrund. VBA-Vergleich: nur das betroffene Blatt neu berechnen statt Activate + alles.
        if (fuerMyPlaner)
        {
            var montag = Datumshilfe.Montag(aenderung.Tag);
            if (montag == _angezeigterMontag) NeuLaden();
            else
            {
                _wochenSpeicher.Remove(montag);
                _speicherReihenfolge.Remove(montag);
                AndereFensterAuffrischen();
            }
            return aenderung.Tag;
        }

        // Lag die Änderung in einer anderen Woche? Dann dorthin wechseln.
        if (Datumshilfe.Montag(aenderung.Tag) != _angezeigterMontag) ZeigeWoche(aenderung.Tag, zumTag: true);
        else NeuLaden();
        return aenderung.Tag;
    }

    /// <summary>Die Knöpfe ↶ ↷ oben links: grau, wenn es nichts gibt; Tooltip sagt, was passiert.</summary>
    private void RueckgaengigKnoepfeSetzen()
    {
        KnopfRueckgaengig.IsEnabled = _rueckgaengig.Count > 0;
        KnopfWiederholen.IsEnabled = _wiederholen.Count > 0;
        KnopfRueckgaengig.ToolTip = _rueckgaengig.Count > 0
            ? $"Rückgängig: {_rueckgaengig.Peek().Beschreibung} (Strg + Z)" : "Rückgängig (Strg + Z)";
        KnopfWiederholen.ToolTip = _wiederholen.Count > 0
            ? $"Wiederholen: {_wiederholen.Peek().Beschreibung} (Strg + Y)" : "Wiederholen (Strg + Y)";
    }

    private void Rueckgaengig_Click(object sender, RoutedEventArgs e) => Rueckgaengig();
    private void Wiederholen_Click(object sender, RoutedEventArgs e) => Wiederholen();

    /// <summary>
    /// Strg + V: Text aus der Zwischenablage in die markierte Zelle (nur Text, keine
    /// Formate, wie "BBR_SicheresEinfuegen" im alten Planer). Bei Listen-Spalten muss
    /// der Text zu einem Listeneintrag passen.
    /// </summary>
    private void Einfuegen()
    {
        if (Plan.CurrentCell.Item is not PlanZeile zeile || zeile.Art == Zeilenart.Tageskopf) return;
        if (Plan.CurrentCell.Column is not PlanSpalte spalte || spalte.IsReadOnly
            || !Aenderbar(zeile, spalte)) return;
        if (!Clipboard.ContainsText()) return;

        // Aus Excel kopiert hängt ein Zeilenumbruch hinten dran; Tabs = mehrere Zellen nebeneinander
        string ganz = Clipboard.GetText().TrimEnd('\r', '\n').Split('\n')[0].TrimEnd('\r');
        if (ganz.Contains('\t')) { MehrereEinfuegen(zeile, spalte, ganz.Split('\t')); return; }
        string text = ganz.Trim();
        object? wert = text.Length == 0 ? null : text;

        if (spalte.Auswahl != null && text.Length > 0)
        {
            var passend = AuswahlFuer(spalte.Auswahl, zeile)
                .FirstOrDefault(w => w.Text.Equals(text, StringComparison.OrdinalIgnoreCase));
            if (passend == null)
            {
                Meldung.Show($"„{text}“ steht nicht in der Liste der Spalte {Ueberschrift(spalte)}.",
                                "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            wert = passend.Id;
        }
        var werte = spalte.Feld == "Auftrag" && Auftragssuche.IstLink(text)
            ? AuftragAusLink(text)                                        // Link: Nummer + Link
            : spalte.Feld == "Erledigt" && PlanerDatenbank.NeuPlanenGrundAus(text) is { } grund
            ? new[] { (PlanerDatenbank.Spalten[spalte.Feld], wert), ("neu_planen_grund", (object?)grund) }   // 1.128
            : new[] { (PlanerDatenbank.Spalten[spalte.Feld], wert) };
        Speichern(zeile, werte,
                  $"{Ueberschrift(spalte)} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)}) eingefügt");
    }

    /// <summary>
    /// 1.349 (Anwender 05.12.2026): Mehrere Zellen einer Zeile kopiert (aus Excel oder dem Planer):
    /// ab der markierten Zelle nach rechts verteilen, in der Reihenfolge, wie die Spalten gerade stehen.
    /// Spalten, die man nicht ändern kann (Name, Eingetragen ...), werden übersprungen, der Wert dafür
    /// verfällt. Passt ein Wert nicht zur Liste (Org, Fahrzeug ...), bleibt diese Zelle unverändert und
    /// es kommt am Ende ein Hinweis. Alles in EINEM Schritt gespeichert, ein Strg + Z nimmt es zurück.
    /// Nur die erste kopierte Zeile zählt (mehrere Zeilen auf einmal: nicht eindeutig, wohin).
    /// VBA-Vergleich: wie Range("D5").PasteSpecial xlPasteValues mit einem Bereich von 1 x 6 Zellen.
    /// </summary>
    private void MehrereEinfuegen(PlanZeile zeile, PlanSpalte start, string[] teile)
    {
        var spalten = Plan.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).ToList();
        int i = spalten.IndexOf(start);
        if (i < 0) return;
        var werte = new List<(string Spalte, object? Wert)>();
        var nichtInListe = new List<string>();
        foreach (string roh in teile)
        {
            if (i >= spalten.Count) break;
            var spalte = spalten[i++] as PlanSpalte;
            if (spalte == null || spalte.IsReadOnly || !Aenderbar(zeile, spalte)) continue;
            string text = roh.Trim();
            object? wert = text.Length == 0 ? null : text;
            if (spalte.Auswahl != null && text.Length > 0)
            {
                var passend = AuswahlFuer(spalte.Auswahl, zeile).FirstOrDefault(w => w.Text.Equals(text, StringComparison.OrdinalIgnoreCase));
                if (passend == null) { nichtInListe.Add($"{Ueberschrift(spalte)}: „{text}“"); continue; }
                wert = passend.Id;
            }
            if (spalte.Feld == "Auftrag" && Auftragssuche.IstLink(text)) { werte.AddRange(AuftragAusLink(text)); continue; }
            werte.Add((PlanerDatenbank.Spalten[spalte.Feld], wert));
            if (spalte.Feld == "Erledigt" && PlanerDatenbank.NeuPlanenGrundAus(text) is { } grund) werte.Add(("neu_planen_grund", grund));
        }
        if (werte.Count > 0)
            Speichern(zeile, werte.ToArray(), $"{werte.Count} Zellen bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)}) eingefügt");
        if (nichtInListe.Count > 0)
            Meldung.Show("Diese Werte stehen nicht in der Liste und wurden ausgelassen:\n\n" + string.Join("\n", nichtInListe),
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // =================================================================
    //  Doppelklick-Aktionen (und dieselben Befehle im Rechtsklick-Menü)
    // =================================================================

    /// <summary>Doppelklick auf den Namen: eine weitere (leere) Zeile für diese Person.</summary>
    private void WeitereZeile(PlanZeile zeile)
    {
        if (Plan.IsReadOnly || zeile.Art is Zeilenart.Tageskopf or Zeilenart.NichtImPlan) return;
        bool info = zeile.Art == Zeilenart.Info;
        if (!info && !FremdHinweis(zeile.MitarbeiterId, zeile.Datum)) return;   // 1.285: heute schon bei einer anderen Abteilung?
        var extra = new ExtraZeile(zeile.Datum, info ? null : zeile.MitarbeiterId, info ? zeile.StandortId : null);
        _extraZeilen.Add(extra);
        NeuLaden();

        // Cursor in die neue Zeile, Spalte Tätigkeit: Man kann gleich lostippen
        var neueZeile = _zeilen.LastOrDefault(z => z.Datum == zeile.Datum && z.EinsatzId == null && z.Art == zeile.Art
                                                   && z.MitarbeiterId == extra.MitarbeiterId
                                                   && (!info || z.StandortId == extra.StandortId));
        var taetigkeit = Plan.Columns.OfType<PlanSpalte>().FirstOrDefault(s => s.Feld == "Taetigkeit");
        if (neueZeile != null && taetigkeit != null) ZelleAuswaehlen(neueZeile, taetigkeit);
        Statuszeile.Text = $"Weitere Zeile für {zeile.Name}. Sie wird gespeichert, sobald etwas drinsteht.";
    }

    /// <summary>
    /// Doppelklick auf "Eingetragen von": eigener Name und jetzige Uhrzeit, wenn die
    /// Zelle leer ist (wie DoppelklickNameDatum im alten Planer).
    /// </summary>
    private void MichEintragen(PlanZeile zeile)
    {
        if (Plan.IsReadOnly || zeile.Art == Zeilenart.Tageskopf) return;
        if (_benutzer is not { } ich)
        {
            Meldung.Show($"Der Windows-Benutzer „{_windowsBenutzer}“ ist keinem Mitarbeiter zugeordnet.\n\n" +
                            "Abhilfe: beim Mitarbeiter die Spalte windows_user füllen, oder zum Testen in " +
                            $"{Einstellungen.Dateiname} bei \"Benutzer\" deinen Namen eintragen.",
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (!string.IsNullOrWhiteSpace(zeile.EingetragenVon)) return;   // steht schon jemand drin

        Speichern(zeile, new (string, object?)[]
                  {
                      ("eingetragen_von_id", ich.Id),
                      ("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
                  },
                  $"Eingetragen von bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})");
    }

    // ---- Rechtsklick-Menü -------------------------------------------

    /// <summary>Rechtsklick markiert zuerst die Zelle darunter (wie in Excel).</summary>
    private void Plan_RechtsKlick(object sender, MouseButtonEventArgs e)
    {
        if (e.OriginalSource is not DependencyObject element) return;
        // 1.77 (Wunsch 29.11.2026): Steuerer (Recht 'stammdaten') öffnen mit Rechtsklick auf den
        // Namen gleich die Grunddaten dieser Person. Alle anderen bekommen das normale Menü.
        _menueUnterdruecken = false;
        if (_darfStammdaten && SucheEltern<DataGridCell>(element) is { Column: PlanSpalte { Feld: "Name" } spalte, IsEditing: false }
            && SucheEltern<DataGridRow>(element)?.Item is PlanZeile { Art: Zeilenart.Person, MitarbeiterId: int id } zeile)
        {
            ZelleAuswaehlen(zeile, spalte);
            _menueUnterdruecken = true;   // das Menü kommt erst beim Loslassen: dort abfangen
            e.Handled = true;
            Dispatcher.BeginInvoke(() => StammdatenOeffnen(0, id), DispatcherPriority.Background);
            return;
        }
        MenueVorbereiten(element);
    }

    // 1.582 (Anwender 17.12.): Zwischenablage im Rechtsklickmenü, dieselben Wege wie die Knöpfe im Menüband.
    // VBA-Vergleich: Selection.Copy / Selection.Cut / ActiveSheet.Paste aus einem eigenen Kontextmenü.
    private void Menue_Kopieren(object sender, RoutedEventArgs e) => Kopieren();
    private void Menue_Ausschneiden(object sender, RoutedEventArgs e) { if (Kopieren()) MarkierteZellenLeeren(); }
    private void Menue_Einfuegen(object sender, RoutedEventArgs e) => Einfuegen();

    /// <summary>true = das nächste Rechtsklickmenü nicht öffnen (es gingen schon die Grunddaten auf).</summary>
    private bool _menueUnterdruecken;

    /// <summary>
    /// Nachttest 28.12.2026 (Punkt 56): Umschalt + F10 und die Menütaste öffneten das Menü oft erst beim zweiten Mal
    /// und in der Mitte der Tabelle (die Lage wurde in ContextMenuOpening zu spät umgestellt). Jetzt selbst öffnen:
    /// Menü vorbereiten, an die markierte Zelle hängen, aufmachen. Beim Bearbeiten einer Zelle bleibt das Textmenü
    /// (Ausschneiden/Kopieren/Einfügen für den Text), wie in Excel.
    /// </summary>
    private void Plan_MenueTaste(object sender, KeyEventArgs e)
    {
        bool taste = e.Key == Key.Apps || (e.Key == Key.System && e.SystemKey == Key.F10 && Keyboard.Modifiers == ModifierKeys.Shift)
                     || (e.Key == Key.F10 && Keyboard.Modifiers == ModifierKeys.Shift);
        if (!taste || Keyboard.FocusedElement is TextBox or ComboBox || SucheEltern<DataGridCell>(Keyboard.FocusedElement as DependencyObject) is { IsEditing: true }) return;
        if (Plan.ContextMenu is not { } menue || Plan.CurrentCell is not { Column: { } spalte, Item: PlanZeile zeile }
            || spalte.GetCellContent(zeile) is not FrameworkElement inhalt || SucheEltern<DataGridCell>(inhalt) is not { } zelle) return;
        e.Handled = true;
        MenueVorbereiten(inhalt);
        menue.PlacementTarget = zelle;
        menue.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
        void Zurueck(object? s, RoutedEventArgs a)
        {
            menue.Closed -= Zurueck;
            menue.ClearValue(ContextMenu.PlacementTargetProperty);
            menue.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;
        }
        menue.Closed += Zurueck;
        menue.IsOpen = true;
        // erster Eintrag gleich markiert, damit Pfeiltasten und Enter sofort gehen
        menue.Dispatcher.BeginInvoke(() => menue.Items.OfType<MenuItem>().FirstOrDefault(m => m.IsVisible && m.IsEnabled)?.Focus(),
                                     System.Windows.Threading.DispatcherPriority.Input);
    }

    /// <summary>Plan.ContextMenuOpening (HauptFenster.Fenster.cs)</summary>
    private void Plan_MenueOeffnet(object sender, ContextMenuEventArgs e)
    {
        // 1.723 (Bericht Bedienbarkeit, Punkt 3): per Tastatur geöffnet (Umschalt + F10, Menütaste; dann steht der
        // Mauszeiger auf -1): das Menü für die markierte Zelle vorbereiten, nicht den Stand vom letzten Rechtsklick lassen
        if (e.CursorLeft < 0 && e.CursorTop < 0 && !_menueUnterdruecken
            && Plan.CurrentCell is { Column: { } spalte, Item: PlanZeile zeile }
            && spalte.GetCellContent(zeile) is FrameworkElement inhalt)
        {
            MenueVorbereiten(inhalt);
            // An der Zelle aufgehen, nicht in der Mitte der Tabelle (Live-Test 27.12.2026); danach wieder an der Maus
            if (Plan.ContextMenu is { } menue && SucheEltern<DataGridCell>(inhalt) is { } zelle)
            {
                menue.PlacementTarget = zelle;
                menue.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
                void Zurueck(object? s, RoutedEventArgs a)
                {
                    menue.Closed -= Zurueck;
                    menue.ClearValue(ContextMenu.PlacementTargetProperty);
                    menue.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;
                }
                menue.Closed += Zurueck;
            }
            return;
        }
        if (!_menueUnterdruecken) return;
        _menueUnterdruecken = false;
        e.Handled = true;
    }

    /// <summary>
    /// Markiert die Zelle unter "element" und schaltet die Menüeinträge passend an/aus.
    /// Für die Maus (Rechtsklick) und den Finger (lange drücken, HauptFenster.Touch.cs).
    /// </summary>
    private void MenueVorbereiten(DependencyObject element)
    {
        if (SucheEltern<DataGridCell>(element) is { } zelle && SucheEltern<DataGridRow>(element)?.Item is PlanZeile zeile)
        {
            if (!zelle.IsSelected) ZelleAuswaehlen(zeile, zelle.Column);
            bool bearbeitbar = !Plan.IsReadOnly && zeile.Art != Zeilenart.Tageskopf && !zeile.IstOutlook;
            MenueWeitereZeile.IsEnabled = bearbeitbar && zeile.Art != Zeilenart.NichtImPlan;
            MenueFormat.IsEnabled = bearbeitbar && zeile.EinsatzId != null;
            // Bereitschaft nur im Menü, solange Spalte B ausgeblendet ist (HauptFenster.Schmal.cs)
            MenueBereitschaft.Visibility = _schmal ? Visibility.Visible : Visibility.Collapsed;
            MenueBereitschaft.IsEnabled = bearbeitbar && zeile.Art == Zeilenart.Person && zeile.MitarbeiterId != null;
            MenueBereitschaft.Header = zeile.HatDienst ? Erweiterungen.Dienst.Name + " austragen" : Erweiterungen.Dienst.Name + " eintragen";
            MenueSkillTree.IsEnabled = zeile.MitarbeiterId != null;   // ansehen geht auch ohne Schreibrecht
            MenueMeMarkierung.IsEnabled = _benutzer != null;          // nur wenn das Programm weiß, wer ich bin
            MenueOutlook.IsEnabled = _benutzer != null;
            MenueOutlookEintragen.Visibility = zeile.IstOutlook ? Visibility.Visible : Visibility.Collapsed;   // 1.164
            MenueOutlookEintragen.IsEnabled = DarfOutlookEintragen(zeile);   // 1.608: auch mit Recht outlook_eintragen (eigene Zeile)
            OutlookKalenderMenueVorbereiten();   // 1.303
            // 1.582: Kopieren geht immer (auch nur lesen), Ausschneiden/Einfügen nur wer bearbeiten darf
            MenueKopieren.IsEnabled = Plan.SelectedCells.Count > 0;
            MenueAusschneiden.IsEnabled = bearbeitbar && Plan.SelectedCells.Count > 0;
            MenueEinfuegen.IsEnabled = bearbeitbar && Clipboard.ContainsText();
            MenueLink.IsEnabled = bearbeitbar && zelle.Column is PlanSpalte { LinkFeld: not null } && zeile.EinsatzId != null;
            MenueLoeschen.IsEnabled = bearbeitbar && zeile.EinsatzId != null;
            // Leer: "mich eintragen"; gefüllt: "entfernen"
            MenueSerie.IsEnabled = bearbeitbar && _darfSerien;
            InfoTitelMenue(zeile, bearbeitbar);
            AusruestungMenue(zeile, bearbeitbar);   // HauptFenster.Ausruestung.cs
            MenueSerieEntfernen.IsEnabled = bearbeitbar && _darfSerien && zeile.SerienterminId != null;
            MenueSerieAendern.IsEnabled = bearbeitbar && _darfSerien && zeile.SerienterminId != null;
            QrMenueVorbereiten(element, zelle, zeile);   // 1.636: „QR-Code zeigen“ (HauptFenster.QrCode.cs)
            PluginMenueVorbereiten(zeile, (zelle.Column as PlanSpalte)?.Feld);   // 1.551, 1.803 mit Spalte: Punkte der Plugins (HauptFenster.Erweiterungen.cs)
            ErledigtMenueVorbereiten(zelle, zeile);   // 1.671: kurzes Menü in der Spalte Erledigt (HauptFenster.Rueckmeldung.cs)
            MenueRueckgaengig.IsEnabled = _rueckgaengig.Count > 0;
            MenueWiederholen.IsEnabled = _wiederholen.Count > 0;
            MenueWiederholen.Header = _wiederholen.Count > 0 ? "Wiederholen: " + _wiederholen.Peek().Beschreibung : "Wiederholen";
            MenueRueckgaengig.Header = _rueckgaengig.Count > 0
                ? "Rückgängig: " + _rueckgaengig.Peek().Beschreibung
                : "Rückgängig";
            NichtNutzbareAusblenden();
        }
    }

    /// <summary>Menüpunkte, die dieses Programm gerade selbst versteckt hat (beim nächsten Mal wieder zeigen).</summary>
    private readonly List<MenuItem> _vonMirVersteckt = new();

    /// <summary>
    /// Ausgegraute Punkte im Rechtsklickmenü gar nicht erst zeigen (Wunsch 29.11.2026, 1.76:
    /// der Monteur sah viele graue Punkte, die er nicht nutzen kann). Danach Trennstriche
    /// aufräumen: keiner am Anfang, am Ende oder zwei hintereinander.
    /// Ausnahme: Wer planen darf, sieht "Rückgängig"/"Wiederholen" auch grau (die gehören zum Bearbeiten).
    /// VBA-Vergleich: CommandBarControl.Visible = .Enabled
    /// </summary>
    private void NichtNutzbareAusblenden()
    {
        if (Plan.ContextMenu is not { } menue) return;
        foreach (var p in _vonMirVersteckt) p.Visibility = Visibility.Visible;
        _vonMirVersteckt.Clear();

        foreach (var punkt in menue.Items.OfType<MenuItem>())
        {
            if (punkt.Visibility != Visibility.Visible) continue;
            // 1.671: kurzes Menü in der Spalte Erledigt: nur die Punkte dafür (HauptFenster.Rueckmeldung.cs)
            bool kurzWeg = _kurzMenue && !KurzMenueErlaubt(punkt);
            if (!kurzWeg && punkt.IsEnabled) continue;
            if (!kurzWeg && !Plan.IsReadOnly && (punkt == MenueRueckgaengig || punkt == MenueWiederholen)) continue;
            punkt.Visibility = Visibility.Collapsed;
            _vonMirVersteckt.Add(punkt);
        }

        // Trennstriche: nur zwischen zwei sichtbaren Punkten
        Separator? offen = null;          // Strich, der noch auf einen Punkt danach wartet
        bool davorEinPunkt = false;       // seit dem letzten Strich schon ein sichtbarer Punkt?
        foreach (var teil in menue.Items.OfType<Control>())
        {
            if (teil is Separator s)
            {
                s.Visibility = Visibility.Collapsed;
                if (davorEinPunkt && offen == null) offen = s;
                continue;
            }
            if (teil.Visibility != Visibility.Visible) continue;
            if (offen != null) { offen.Visibility = Visibility.Visible; offen = null; }
            davorEinPunkt = true;
        }
    }

    /// <summary>
    /// 1.116: Old Robert zeigt die Infozeilen wie das alte Excel: statt "Info Nordhafen" kursiv
    /// nur "Nordhafen" fett. Eigene Titel (z. B. "Info Team Nord") bleiben, werden aber auch fett.
    /// Nur die Anzeige ändert sich, gespeichert wird nichts.
    /// </summary>
    private List<PlanZeile> InfoZeilenWieExcel(List<PlanZeile> zeilen)
    {
        // 1.351: die Lagernummer ("x45") steht jetzt in JEDEM Design in der ersten Infozeile
        // des Standorts (Anwender: "bei den Orten allgemein"); nur Schrift/Fett bleibt Old-Robert-Sache.
        // VBA-Vergleich: wie ein SVERWEIS Standort -> Lagernummer, nur für die erste Info-Zeile je Ort.
        bool wieExcel = Wirksam?.InfoWieExcel == true;
        var lager = _db?.LadeLagernummern() ?? new Dictionary<int, string>();
        if (!wieExcel && lager.Count == 0) return zeilen;
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        PlanZeile? vorher = null;
        foreach (var z in zeilen)
        {
            if (z.Art != Zeilenart.Info) { ergebnis.Add(z); vorher = z; continue; }
            bool erste = vorher?.Art != Zeilenart.Info;
            // 1.353: Lagernummer wird ohne "x" eingetragen (z. B. "45"), angezeigt wird "x45" wie im Excel.
            // Steht schon ein Buchstabe vorne, bleibt sie, wie sie ist.
            string? id = erste && z.StandortId is int sid && lager.TryGetValue(sid, out var nr)
                ? (nr.Trim() is { Length: > 0 } t && char.IsDigit(t[0]) ? "x" + t : nr.Trim())
                : z.IdNummer;
            if (!wieExcel) { ergebnis.Add(id == z.IdNummer ? z : z with { IdNummer = id }); vorher = z; continue; }
            ergebnis.Add(z with
            {
                Name = z.Name == "Info " + z.Plangruppe ? z.Plangruppe : z.Name,
                NameFett = true,
                NameKursiv = false,
                // 1.193: Excel-Schrift der Infozeilen (Spalte C/D: Arial Narrow 10 / 10,5 pt, Design-Farbe Text 2 dunkler)
                InfoSchriftart = "Arial Narrow", InfoNameGroesse = 13.3, InfoIdGroesse = 14, InfoFarbe = "#333F50",
                IdNummer = id
            });
            vorher = z;
        }
        return ergebnis;
    }

    /// <summary>
    /// 1.173: Zeilenfarben nach dem Design: alle Zeilen neutral (Farbe der Plangruppe nur noch
    /// im Namensfeld) und/oder durchscheinend (Glas). Nur die Anzeige ändert sich.
    /// </summary>
    private List<PlanZeile> DesignZeilen(List<PlanZeile> zeilen, bool fuerMyPlaner = false)
    {
        var w = Wirksam;
        zeilen = RollenZeilen(zeilen, w);   // 1.188 Old Robert: Ausbilder-Zeile ganz gelb
        // Der My-Planer zeichnet Karten und Balken selbst und braucht die echten Feldfarben
        if (w?.DunkleZeilen is { } dunkel && !fuerMyPlaner) return DunkleZeilen(zeilen, dunkel, w.ZeilenDeckkraft, w.NeonSchrift);
        string? neutral = w?.ZeilenNeutral;
        double zeilenDeck = Math.Clamp(w?.ZeilenDeckkraft ?? 1, 0.05, 1);
        double infoDeck = Math.Clamp(w?.InfoDeckkraft ?? zeilenDeck, 0.05, 1);   // 1.209 (Blaupause)
        bool infoKraeftig = w?.InfoImmerKraeftig == true;
        if (neutral == null && zeilenDeck >= 1 && infoDeck >= 1 && !infoKraeftig) return zeilen;
        double deck = zeilenDeck;
        string? Durch(string? hex)
        {
            if (deck >= 1 || string.IsNullOrWhiteSpace(hex)) return hex;
            try
            {
                var c = (System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString(hex);
                return $"#{(byte)Math.Round(c.A * deck):X2}{c.R:X2}{c.G:X2}{c.B:X2}";
            }
            catch { return hex; }
        }
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        foreach (var z in zeilen)
        {
            if (z.Art == Zeilenart.Tageskopf) { ergebnis.Add(z); continue; }
            var n = neutral == null ? z : z with { ZeilenFarbe = neutral, NameFarbe = z.NameFarbe ?? z.ZeilenFarbe };
            // 1.215: leere Infozeile in der Farbe einer Infozeile mit Eintrag (Wochenplan.Kraeftiger), ohne 3D
            if (infoKraeftig && n.Art == Zeilenart.Info && !n.Erhoeht)
                n = n with { ZeilenFarbe = Wochenplan.Kraeftiger(n.ZeilenFarbe), NameFarbe = Wochenplan.Kraeftiger(n.NameFarbe) };
            deck = z.Art == Zeilenart.Info ? infoDeck : zeilenDeck;
            // 1.213 (Wunsch): Infozeile mit Eintrag noch etwas deckender als die leere
            if (z.Art == Zeilenart.Info && (z.Erhoeht || infoKraeftig) && deck < 1) deck = Math.Min(1, deck + 0.15);
            if (deck < 1)
                n = n with
                {
                    ZeilenFarbe = Durch(n.ZeilenFarbe), NameFarbe = Durch(n.NameFarbe), OrgFarbe = Durch(n.OrgFarbe),
                    FahrzeugFarbe = Durch(n.FahrzeugFarbe), ErledigtFarbe = Durch(n.ErledigtFarbe)
                };
            ergebnis.Add(n);
        }
        return ergebnis;
    }

    /// <summary>
    /// Neon-Designs: alle Zeilen dunkel, die Farben der Felder werden zur (aufgehellten) Schriftfarbe.
    /// Eigene Schriftfarben (Bereitschaft, Abwesend, doppelt belegt) bleiben.
    /// </summary>
    /// <summary>Zu jeder dunkel umgefärbten Zeile die Zeile mit den echten Farben (für den My-Planer).</summary>
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<PlanZeile, PlanZeile> _vorDunkel = new();

    /// <summary>Zeilen wieder mit ihren echten Farben (nur bei Designs mit dunklen Zeilen anders).</summary>
    internal static List<PlanZeile> MitEchtenFarben(List<PlanZeile> zeilen) =>
        zeilen.Select(z => _vorDunkel.TryGetValue(z, out var echt) ? echt : z).ToList();

    private static List<PlanZeile> DunkleZeilen(List<PlanZeile> zeilen, string dunkel, double deckkraft = 1, bool neon = false)
    {
        // Zeilen leicht durchsichtig, damit ein Hintergrundbild durchscheint (z. B. Vektor)
        if (deckkraft < 1 && Farbumwandler.Pinsel(dunkel) is System.Windows.Media.SolidColorBrush db)
            dunkel = $"#{(byte)Math.Round(Math.Clamp(deckkraft, 0.05, 1) * 255):X2}{db.Color.R:X2}{db.Color.G:X2}{db.Color.B:X2}";
        string? Hell(string? hex)
        {
            if (string.IsNullOrWhiteSpace(hex)) return null;
            // Neon-Designs: gleicher Farbton, aber leuchtend statt pastell (KomplettDesigns.Neon)
            if (neon) return KomplettDesigns.Neon(hex);
            try
            {
                var c = (System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString(hex);
                double l = (0.299 * c.R + 0.587 * c.G + 0.114 * c.B) / 255;
                if (l >= 0.6) return $"#{c.R:X2}{c.G:X2}{c.B:X2}";
                double t = (0.6 - l) / (1 - l);   // so weit Richtung Weiß, bis es auf Schwarz gut lesbar ist
                byte M(byte x) => (byte)Math.Round(x + (255 - x) * t);
                return $"#{M(c.R):X2}{M(c.G):X2}{M(c.B):X2}";
            }
            catch { return null; }
        }
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        foreach (var z in zeilen)
        {
            if (z.Art == Zeilenart.Tageskopf) { ergebnis.Add(z); continue; }
            var neu = z with
            {
                ZeilenFarbe = dunkel,
                NameFarbe = dunkel, NameSchrift = Hell(z.NameSchrift) ?? Hell(z.NameFarbe ?? z.ZeilenFarbe),   // auch gedämpfte Namen (z. B. Spezialteam) auf dunkel lesbar
                OrgFarbe = null, OrgSchrift = Hell(z.OrgFarbe) ?? z.OrgSchrift,
                FahrzeugFarbe = null, FahrzeugSchrift = Hell(z.FahrzeugSchrift) ?? Hell(z.FahrzeugFarbe),
                ErledigtFarbe = null, ErledigtSchrift = Hell(z.ErledigtFarbe) ?? z.ErledigtSchrift
            };
            _vorDunkel.AddOrUpdate(neu, z);
            ergebnis.Add(neu);
        }
        return ergebnis;
    }

    /// <summary>
    /// 1.188 (Wunsch, Old Robert): Im Excel ist die ganze Zeile eines Ausbilders hellgelb (#FFF2CC),
    /// nicht nur der Name. Das Design sagt das mit dem Farbschlüssel "rolle:#ROLLENFARBE" = Zeilenfarbe:
    /// Hat der Name genau diese Rollenfarbe, bekommen Zeile und Name die neue Farbe. Org, Fahrzeug
    /// usw. mit eigener Farbe bleiben. Nur die Anzeige ändert sich.
    /// VBA-Vergleich: Range("B5:P5").Interior.Color statt nur Range("C5").
    /// </summary>
    private static List<PlanZeile> RollenZeilen(List<PlanZeile> zeilen, EigenesDesign? w)
    {
        if (w?.Farben is not { Count: > 0 } farben) return zeilen;
        var tausch = farben.Where(f => f.Key.StartsWith("rolle:", StringComparison.OrdinalIgnoreCase))
                           .ToDictionary(f => f.Key[6..].Trim(), f => f.Value, StringComparer.OrdinalIgnoreCase);
        if (tausch.Count == 0) return zeilen;
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        foreach (var z in zeilen)
            ergebnis.Add(z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.NameFarbe is { } nf && tausch.TryGetValue(nf, out var neu)
                ? z with { ZeilenFarbe = neu, NameFarbe = neu, AbstandFarbe = z.ZeilenFarbe }   // 1.192: Abstand in Gruppenfarbe
                : z);
        return ergebnis;
    }

    private PlanZeile? ZeileAmCursor => Plan.CurrentCell.Item as PlanZeile;

    /// <summary>
    /// Rechtsklick auf eine Infozeile: Untermenü mit den möglichen Namen, z. B.
    /// "Info Nordhafen" und "Info Team Nord". Weitere Namen stehen in der Tabelle
    /// einstellung unter info_titel_Nordhafen (mehrere mit ; getrennt), ohne Programmänderung.
    /// </summary>
    private void InfoTitelMenue(PlanZeile zeile, bool bearbeitbar)
    {
        MenueInfoTitel.Items.Clear();
        MenueInfoTitel.Visibility = zeile.Art == Zeilenart.Info ? Visibility.Visible : Visibility.Collapsed;
        if (zeile.Art != Zeilenart.Info || _db == null) return;
        MenueInfoTitel.IsEnabled = bearbeitbar;

        string standard = "Info " + zeile.Plangruppe;
        var namen = new List<string> { standard };
        try
        {
            if (_db.LadeEinstellungswerte().TryGetValue("info_titel_" + zeile.Plangruppe, out var wert) && wert != null)
                namen.AddRange(wert.Split(';').Select(n => n.Trim()).Where(n => n.Length > 0));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ohne Einstellungen nur der Standardname */ }
        // 1.285: feste Infozeilen dieser Gruppe (Grunddaten) stehen auch zur Wahl
        try
        {
            var gruppe = _db.LadePlangruppen().FirstOrDefault(g => g.Name == zeile.Plangruppe);
            if (gruppe != null) namen.AddRange(_db.LadeInfozeilen().Where(i => i.PlangruppeId == gruppe.Id).Select(i => i.Name));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }

        foreach (var name in namen.Distinct())
        {
            bool istEs = name == zeile.Name || (name == standard && zeile.Name == zeile.Plangruppe);   // 1.116: Excel-Anzeige ohne "Info "
            var punkt = new MenuItem { Header = name, IsCheckable = false, IsChecked = istEs };
            string? titel = name == standard ? null : name;   // Standardname = nichts speichern
            punkt.Click += (_, _) =>
            {
                if (istEs) return;
                Speichern(zeile, new (string, object?)[] { ("info_titel", titel) },
                          $"Name der Infozeile: {name} ({Datumshilfe.Anzeige(zeile.Datum)})");
            };
            MenueInfoTitel.Items.Add(punkt);
        }
    }

    private void Menue_WeitereZeile(object sender, RoutedEventArgs e) { if (ZeileAmCursor is { } z) WeitereZeile(z); }
    private void Menue_Loeschen(object sender, RoutedEventArgs e) { if (ZeileAmCursor is { } z) EintragLoeschen(z); }
    private void Menue_Rueckgaengig(object sender, RoutedEventArgs e) => Rueckgaengig();

    // ---- kleine Helfer ----------------------------------------------

    /// <summary>Der angezeigte Text einer Spalte in einer Zeile (über den Namen der Eigenschaft).</summary>
    private static string? Feldtext(PlanZeile zeile, string feld) =>
        typeof(PlanZeile).GetProperty(feld)?.GetValue(zeile) as string;

    private static string? ErsteZeile(string? text) => Texte.ErsteZeile(text);

    private static string Ueberschrift(DataGridColumn spalte) => spalte.Header as string ?? "";
}
