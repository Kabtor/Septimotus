// =====================================================================
//  HauptFenster.Abteilungen.cs – mehrere Abteilungen im Fenster (1.285)
// =====================================================================
//  * Beim Start die eigene Abteilung zeigen (Standort der angemeldeten Person)
//  * Klick auf den Abteilungsnamen oben neben dem Logo: in eine andere
//    Abteilung umschalten (Recht 'alle_abteilungen', ab Werk Steuerer und
//    Administrator). Rechte gelten danach für DIESE Abteilung.
//  * Auswahllisten Fahrzeug und Gruppe: unten die anderen Abteilungen zum
//    Aufklappen, dickes X bei Fahrzeugen, die dort verplant sind
//  * Hinweis, wenn eine Person heute schon bei einer anderen Abteilung ist
//  Bei nur einer Abteilung in der Datenbank ändert sich nichts.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Alle Abteilungen (Id, Name); leer = es gibt nur eine.</summary>
    private List<AbteilungInfo> _abteilungen = new();

    /// <summary>Hintergrund fremder Fahrzeuge in der Liste (einstellung farbe_fremdes_fahrzeug).</summary>
    private string _fremdesFahrzeugFarbe = "#D9D2E9";

    /// <summary>Welche Hinweise "heute bei Abteilung Y" kamen schon? (Person, Tag) – nur einmal fragen.</summary>
    private readonly HashSet<(int, DateOnly)> _fremdHinweisGezeigt = new();

    /// <summary>Darf ich umschalten? (Recht 'alle_abteilungen' in irgendeiner meiner Rollen)</summary>
    private bool _darfUmschalten;

    /// <summary>1.287: Administrator? Dann steht am Abteilungsnamen auch "Neue Abteilung anlegen …".</summary>
    private bool _abteilungAdmin;

    /// <summary>Ist der Abteilungsname oben anklickbar?</summary>
    private bool AbteilungKlickbar => (MehrereAbteilungen && _darfUmschalten) || _abteilungAdmin;

    /// <summary>Beim Start (nach SucheBenutzer): Abteilungen laden, mit der eigenen anfangen.</summary>
    private void StartAbteilungWaehlen()
    {
        if (_db == null) return;
        AbteilungRechteLaden();
        try
        {
            _abteilungen = _db.MehrereAbteilungen ? _db.LadeAbteilungen() : new List<AbteilungInfo>();
            if (_abteilungen.Count < 2) { _abteilungen.Clear(); return; }
            if (_benutzer is { } b)
            {
                if (_db.HeimAbteilung(b.Id) is int heim && _abteilungen.Any(a => a.Id == heim)) _db.AbteilungWechseln(heim);
            }
            if (_db.LadeEinstellungswerte().TryGetValue("farbe_fremdes_fahrzeug", out var f) && !string.IsNullOrWhiteSpace(f))
                _fremdesFahrzeugFarbe = f.Trim();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); _abteilungen.Clear(); }
    }

    /// <summary>
    /// Wer darf umschalten, wer neue Abteilungen anlegen? Beim Start und nach Strg + X (anderer
    /// Benutzer) neu prüfen, sonst gelten die Rechte der vorigen Person weiter (Fehler in 1.287).
    /// </summary>
    private void AbteilungRechteLaden()
    {
        _darfUmschalten = _abteilungAdmin = false;
        if (_db == null || _benutzer is not { } ich) return;
        try
        {
            _darfUmschalten = _db.HatRechtIrgendwo(ich.Id, "alle_abteilungen");
            // Admin klickt auch bei nur einer Abteilung auf den Namen und legt dort eine weitere an (Wunsch 04.12.2026)
            _abteilungAdmin = !_db.NurLesen && (_db.HatRecht(ich.Id, "benutzer_wechseln") || _db.HatRecht(ich.Id, "erweiterungen"));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    /// <summary>Nach Strg + X: Rechte neu, und wer nicht umschalten darf, landet in seiner eigenen Abteilung.</summary>
    private void AbteilungNachBenutzerwechsel()
    {
        AbteilungRechteLaden();
        if (_db != null && MehrereAbteilungen && _benutzer is { } b && _db.HeimAbteilung(b.Id) is int heim
            && heim != _db.AbteilungId && _abteilungen.Any(a => a.Id == heim))
            AbteilungUmschalten(heim);
        else
            LogoUndAbteilungLaden();   // Mauszeiger und Tipp am Abteilungsnamen
    }

    /// <summary>Gibt es mehrere Abteilungen? Dann zeigt die Leiste deren Namen statt abteilung_bezeichnung.</summary>
    private bool MehrereAbteilungen => _abteilungen.Count > 1;

    /// <summary>Name der gerade gezeigten Abteilung.</summary>
    private string AktuelleAbteilung => _abteilungen.FirstOrDefault(a => a.Id == _db?.AbteilungId)?.Name ?? "";

    /// <summary>Ist die gezeigte Abteilung NICHT meine eigene? (dann "Ansicht: Abteilung X" in der Statuszeile)</summary>
    private bool FremdeAnsicht =>
        MehrereAbteilungen && _benutzer is { } b && _db != null && _db.HeimAbteilung(b.Id) is int heim && heim != _db.AbteilungId;

    // -----------------------------------------------------------------
    //  Umschalten (Klick auf den Abteilungsnamen)
    // -----------------------------------------------------------------

    /// <summary>Klick auf den Abteilungsnamen: Liste der Abteilungen zum Umschalten.</summary>
    private void AnzeigeAbteilung_Klick(object sender, MouseButtonEventArgs e)
    {
        if (AbteilungMenueZeigen(AnzeigeAbteilung)) e.Handled = true;
    }

    /// <summary>
    /// Liste der Abteilungen unter "ziel" aufklappen (Abteilungsname oben). false = es gibt nichts umzuschalten.
    /// </summary>
    internal bool AbteilungMenueZeigen(FrameworkElement ziel)
    {
        if (_db == null || (!MehrereAbteilungen && !_abteilungAdmin)) return false;
        if (!_darfUmschalten && !_abteilungAdmin)
        {
            Statuszeile.Text = BenutzerText() + "In eine andere Abteilung umschalten dürfen nur Steuerer und Administratoren (Recht „Pläne aller Abteilungen ansehen“).";
            return true;
        }
        var menue = new ContextMenu { PlacementTarget = ziel, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom };
        if (MehrereAbteilungen && _darfUmschalten)
            foreach (var a in _abteilungen)
            {
                var punkt = new MenuItem { Header = a.Name, IsChecked = a.Id == _db.AbteilungId };
                int id = a.Id;
                punkt.Click += (_, _) => AbteilungUmschalten(id);
                menue.Items.Add(punkt);
            }
        if (_abteilungAdmin)
        {
            if (menue.Items.Count > 0) menue.Items.Add(new Separator());
            var neu = new MenuItem { Header = "Neue Abteilung anlegen …" };
            neu.Click += (_, _) => NeueAbteilungAnlegen();
            menue.Items.Add(neu);
            // 1.288: Löschen (nur leere Abteilungen, nicht die gezeigte)
            var andere = _abteilungen.Where(a => a.Id != _db.AbteilungId).ToList();
            if (andere.Count > 0)
            {
                var loeschen = new MenuItem { Header = "Abteilung löschen" };
                foreach (var a in andere)
                {
                    var punkt = new MenuItem { Header = a.Name + " …" };
                    int id = a.Id; string name = a.Name;
                    punkt.Click += (_, _) => AbteilungLoeschen(id, name);
                    loeschen.Items.Add(punkt);
                }
                menue.Items.Add(loeschen);
            }
        }
        // Größer als normale Menüs, und es wächst mit Zoom und Blindfischmodus mit (Wunsch 04.12.2026)
        menue.FontSize = 16;
        double faktor = BlindFaktor * Math.Max(1.0, _zoomProzent / 100.0);
        menue.LayoutTransform = faktor == 1.0 ? System.Windows.Media.Transform.Identity : new System.Windows.Media.ScaleTransform(faktor, faktor);
        menue.IsOpen = true;
        return true;
    }

    /// <summary>
    /// 1.287: Neue Abteilung direkt am Abteilungsnamen anlegen (nur Administratoren). Ab zwei Abteilungen
    /// zeigt die Leiste den Namen aus der Tabelle abteilung statt der Einstellung abteilung_bezeichnung;
    /// deshalb bekommt die bisherige Abteilung beim ersten Mal den Namen aus der Leiste.
    /// VBA-Vergleich: InputBox für den Namen, dann neue Zeile ins Blatt "Abteilungen".
    /// </summary>
    private void NeueAbteilungAnlegen()
    {
        if (_db == null || _db.NurLesen) return;
        try
        {
            // Bisher nur eine Abteilung: Sie heißt ab jetzt so, wie es oben in der Leiste stand (Einstellung
            // abteilung_bezeichnung, z. B. "Team 3"), ohne Rückfrage (Wunsch 04.12.2026).
            var alle = _db.LadeAbteilungen();
            if (alle.Count == 1 && _abteilung.Length > 0 && alle[0].Name != _abteilung)
                _db.AbteilungUmbenennen(alle[0].Id, _abteilung);
            var name = Eingabe.Frage(this, "Name der neuen Abteilung:", "Neue Abteilung", "", 100, "Anlegen");
            if (string.IsNullOrWhiteSpace(name)) return;
            var standort = Eingabe.Frage(this, "Erster Standort der neuen Abteilung (optional, legt Standort und Plangruppe mit Infozeile an):",
                                         "Neue Abteilung", "", 50);
            if (standort == null) return;
            int id = _db.AbteilungAnlegen(name, standort);
            _abteilungen = _db.LadeAbteilungen();
            if (_benutzer is { } b) _darfUmschalten = _db.HatRechtIrgendwo(b.Id, "alle_abteilungen");
            LogoUndAbteilungLaden();
            if (Meldung.Show(this, $"Die Abteilung „{name.Trim()}“ ist angelegt. Sie fängt leer an: Standorte, Mitarbeiter und " +
                                   "Fahrzeuge legst du dort in den Grunddaten an. Rollen, Orgs, Qualifikationen und Einstellungen " +
                                   "gelten für alle Abteilungen.\n\nJetzt in die neue Abteilung umschalten?",
                             "Neue Abteilung", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Umschalten", "Hier bleiben" }) == MessageBoxResult.Yes)
                AbteilungUmschalten(id);
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Neue Abteilung", f);
            Meldung.Show(this, "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Neue Abteilung", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// 1.288: Abteilung löschen (Klick auf den Namen › Abteilung löschen, nur Administratoren).
    /// Geht nur, wenn dort nichts mehr steht; sonst sagt die Meldung, was noch daran hängt.
    /// </summary>
    private void AbteilungLoeschen(int id, string name)
    {
        if (_db == null) return;
        // 1.289: leer = einfach löschen, sonst "komplett löschen" mit Sicherung anbieten (AbteilungEntfernenDialog.cs)
        if (!AbteilungEntfernenDialog.Ausfuehren(this, _db, id, name, _benutzer?.Id)) return;
        try
        {
            _abteilungen = _db.LadeAbteilungen();
            if (_abteilungen.Count < 2) _abteilungen.Clear();
            _fahrzeuge = _db.LadeFahrzeugAuswahl();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        LogoUndAbteilungLaden();
        NeuLaden(weitersagen: false);
        Statuszeile.Text = BenutzerText() + $"Abteilung „{name}“ gelöscht.";
    }

    /// <summary>
    /// In eine andere Abteilung umschalten: Rechte, Listen, Plan neu. Die json-Datei bleibt, wie sie ist
    /// (beim nächsten Start wieder die eigene Abteilung).
    /// VBA-Vergleich: AktAbteilung = neu, dann alle Blätter neu berechnen.
    /// </summary>
    private void AbteilungUmschalten(int id)
    {
        if (_db == null || id == _db.AbteilungId) return;
        Plan.CommitEdit();
        _stammdatenFenster?.Close();   // zeigt sonst noch die Grunddaten der alten Abteilung
        _db.AbteilungWechseln(id);
        _extraZeilen.Clear();
        _rueckgaengig.Clear();   // Rückgängig gehört zur alten Abteilung
        _wiederholen.Clear();
        RueckgaengigKnoepfeSetzen();   // 1.328: sonst sah ↶ nach dem Leeren weiter bedienbar aus
        _darfStammdaten = _darfRollen = _darfUrlaub = _darfSerien = _darfDatenpflege = false;
        Plan.IsReadOnly = _db.NurLesen;
        SerienSichtbarkeit();
        if (!_db.NurLesen && _benutzer is { } b)
        {
            try { _darfUrlaub = _db.HatUrlaub && _db.HatRechtHier(b.Id, "urlaub", adminUeberall: false); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            StammdatenRechteLaden();
            PlanRechteLaden();
            try { _orgs = _db.LadeOrgAuswahl(_darfUrlaub); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        try { _fahrzeuge = _db.LadeFahrzeugAuswahl(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        try { _teamOrgs = _db.LadeTeamOrgs(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        LogoUndAbteilungLaden();
        // 1.306: Der My-Planer merkt sich geladene Wochen der alten Abteilung: neu aufbauen
        // (seine Einstellungen wie Ansicht und Stunden bleiben, die stehen in der Ansicht-Datei)
        _myPlaner = null;
        NeuLaden(weitersagen: false);
        Statuszeile.Text = BenutzerText() + (FremdeAnsicht
            ? $"Ansicht: Abteilung {AktuelleAbteilung}. Ändern geht nur mit einer Rolle dort (z. B. Hilfssteuerer)."
            : $"Wieder in der eigenen Abteilung {AktuelleAbteilung}.");
    }

    // -----------------------------------------------------------------
    //  Auswahllisten mit den anderen Abteilungen
    // -----------------------------------------------------------------

    /// <summary>
    /// Fahrzeugliste: eigene zuerst, dann je andere Abteilung eine Kopfzeile "Abteilung X" und ihre
    /// Fahrzeuge (zum Aufklappen, eigene Hintergrundfarbe). Ist ein Fahrzeug heute in einer anderen
    /// Abteilung verplant, steht ein dickes X davor.
    /// </summary>
    private IList<Auswahlwert> MitFremdenFahrzeugen(PlanZeile zeile, List<Auswahlwert> liste)
    {
        if (!MehrereAbteilungen || _db == null) return liste;
        Dictionary<(DateOnly, int), string> belegt;
        try { belegt = _db.LadeFremdeFahrzeugBelegung(zeile.Datum, zeile.Datum); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); belegt = new(); }
        var ergebnis = new List<Auswahlwert>(liste.Count + _abteilungen.Count);
        foreach (var f in liste.Where(f => !f.Fremd))
            ergebnis.Add(belegt.TryGetValue((zeile.Datum, f.Id), out var bei) ? f with { FremdVerplantBei = bei } : f);
        foreach (var a in _abteilungen.Where(a => a.Id != _db.AbteilungId))
        {
            var dort = liste.Where(f => f.Fremd && f.AbteilungId == a.Id).ToList();
            if (dort.Count == 0) continue;
            ergebnis.Add(Kopfzeile(a));
            foreach (var f in dort)
                ergebnis.Add(f with
                {
                    Farbe = _fremdesFahrzeugFarbe,
                    FremdVerplantBei = belegt.TryGetValue((zeile.Datum, f.Id), out var bei) ? bei : null
                });
        }
        return ergebnis;
    }

    /// <summary>Liste Gruppe (AV wählen): eigene AVs, dann die Leute der anderen Abteilungen (kursiv, Fremd-Farbe).</summary>
    private IList<Auswahlwert> MitFremdenAvs(PlanZeile zeile, List<Auswahlwert> eigene)
    {
        if (!MehrereAbteilungen || _db == null) return eigene;
        List<Auswahlwert> fremde;
        try { fremde = _db.LadeFremdeAvAuswahl(zeile.Datum); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return eigene; }
        var ergebnis = new List<Auswahlwert>(eigene);
        foreach (var a in _abteilungen.Where(a => a.Id != _db.AbteilungId))
        {
            var dort = fremde.Where(f => f.AbteilungId == a.Id).ToList();
            if (dort.Count == 0) continue;
            ergebnis.Add(Kopfzeile(a));
            ergebnis.AddRange(dort.Select(f => f with { FremdName = true }));
        }
        return ergebnis;
    }

    /// <summary>Kopfzeile "Abteilung X" (der Pfeil ▸/▾ kommt von der Liste dazu). Id negativ: nie ein echter Wert.</summary>
    private static Auswahlwert Kopfzeile(AbteilungInfo a) =>
        new(-a.Id, "Abteilung " + a.Name) { Kopf = true, AbteilungId = a.Id };

    /// <summary>Rechtsklick auf ein Fahrzeug in der Liste: fremd = Datenblatt (nur lesen), eigen = Grunddaten.</summary>
    private void FahrzeugRechtsklick(int id)
    {
        if (_db == null) return;
        var f = _fahrzeuge.FirstOrDefault(x => x.Id == id);
        if (f is { Fremd: true })
        {
            try
            {
                if (_db.LadeFahrzeugBlatt(id, _angezeigterMontag) is { } blatt)
                    new FremdesFahrzeugFenster(blatt, _db.BilderOrdner(), _angezeigterMontag) { Owner = this }.Show();
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("FremdesFahrzeug", fehler); }
            return;
        }
        if (_darfDatenpflege) StammdatenOeffnen(1, fahrzeugId: id);
    }

    // -----------------------------------------------------------------
    //  Hinweis: Person heute schon bei einer anderen Abteilung
    // -----------------------------------------------------------------

    /// <summary>
    /// Hat diese (eigene) Person heute einen Eintrag in einer anderen Abteilung, den NICHT ich eingetragen
    /// habe, und kam der Hinweis noch nicht? (Wunsch 04.12.2026)
    /// </summary>
    private bool FremdHinweisNoetig(int? mitarbeiterId, DateOnly tag) =>
        mitarbeiterId is int m && !_fremdHinweisGezeigt.Contains((m, tag))
        && _alleZeilen.Any(z => z.MitarbeiterId == m && z.Datum == tag && z.FremdeAbteilung != null
                                && (z.FremdVonId == null || z.FremdVonId != _benutzer?.Id));

    /// <summary>Hinweis zeigen (einmal je Person und Tag). true = weitermachen.</summary>
    private bool FremdHinweis(int? mitarbeiterId, DateOnly tag)
    {
        if (!FremdHinweisNoetig(mitarbeiterId, tag)) return true;
        _fremdHinweisGezeigt.Add((mitarbeiterId!.Value, tag));
        var z = _alleZeilen.First(x => x.MitarbeiterId == mitarbeiterId && x.Datum == tag && x.FremdeAbteilung != null);
        return Meldung.Show($"{z.Name} ist am {Datumshilfe.Anzeige(tag)} bei der Abteilung {z.FremdeAbteilung} eingeteilt.\n\n" +
                            "Trotzdem hier eintragen?",
                            "Andere Abteilung", MessageBoxButton.OKCancel, MessageBoxImage.Information) == MessageBoxResult.OK;
    }
}
