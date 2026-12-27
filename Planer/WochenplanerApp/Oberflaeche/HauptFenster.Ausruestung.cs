// =====================================================================
//  HauptFenster.Ausruestung.cs – Anhänger und Geräte zum Fahrzeug planen
//  und das Fenster "Grunddaten" öffnen
// =====================================================================
//  Rechtsklick auf einen Eintrag › "Geräte zu Fahrzeug hinzufügen/entfernen" (bis 1.280 "Anhänger / Gerät dazu"): Untermenü mit
//  allen Anhängern und Geräten aus den Stammdaten. Ein Klick hängt es an
//  das Fahrzeug des Eintrags oder nimmt es wieder ab (Haken = dran).
//  Im Plan steht es dann unter dem Fahrzeug ("+ Anhänger ...").
//  Hinweise im Menü: "schon bei Müller" (am selben Tag vergeben), "passt
//  nicht an dieses Fahrzeug", "nicht verfügbar". Es bleibt eine Warnung,
//  keine Sperre; im Plan wird die Fahrzeugzelle rot mit Erklärung.
//  Strg + Z nimmt es zurück.
//
//  VBA-Vergleich: ein Kontextmenü mit Häkchen (wie msoControlButton mit
//  State = msoButtonDown).
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private bool _darfStammdaten;
    private bool _darfRollen;
    /// <summary>1.707: Recht 'datenpflege' (Rolle Datenerfasser) ODER 'stammdaten': Fahrzeuge, Geräte, Skill Tree ändern.</summary>
    private bool _darfDatenpflege;

    /// <summary>Beim Start: Darf der Benutzer Stammdaten und Rollen pflegen?</summary>
    private void StammdatenRechteLaden()
    {
        if (_db == null || _db.NurLesen || _benutzer is not { } b) return;
        try
        {
            _darfStammdaten = _db.HatRechtHier(b.Id, "stammdaten");
            _darfRollen = _db.HatRechtHier(b.Id, "rollen_vergeben");
            _darfDatenpflege = _darfStammdaten || _db.HatRechtHier(b.Id, "datenpflege");
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank ohne Rechte: dann eben nicht */ }
    }

    private bool _darfSerien;

    /// <summary>
    /// Beim Start: Darf der Benutzer im Plan arbeiten (Recht 'planen') und Serien anlegen
    /// (Recht 'serien')? Ohne 'planen' ist der Plan nur zum Lesen da. Das gilt für Monteure;
    /// ein Hilfssteuerer (Rolle mit 'planen', ohne 'stammdaten') darf planen, aber keine Grunddaten.
    /// Urlaub beantragen geht auch ohne 'planen' (das hängt nur an "NurLesen" in der json).
    /// VBA-Vergleich: wie Blattschutz, der je nach Benutzer an oder aus ist.
    /// </summary>
    private void PlanRechteLaden()
    {
        if (_db == null || _db.NurLesen) return;
        bool planen, serien;
        try
        {
            planen = _benutzer is { } b && _db.HatRechtHier(b.Id, "planen");
            serien = _benutzer is { } b2 && _db.HatRechtHier(b2.Id, "serien");
        }
        catch (Exception fehler)
        {
            // Fehler beim Lesen der Rechte: sicherheitshalber NICHTS erlauben (früher: alles erlaubt)
            planen = serien = false;
            Fehlerprotokoll.Schreiben("PlanRechteLaden", fehler);
        }
        _darfSerien = planen && serien;
        if (!planen) Plan.IsReadOnly = true;
        SerienSichtbarkeit();
        OffeneAuftraegeZaehlen(sofort: true);   // 1.738: Knopf „Fehlende Rückmeldung“ hängt an den Rechten (Steuerer sehen alle)
    }

    /// <summary>
    /// Knopf "Serie" und die Serien-Punkte im Rechtsklickmenü nur zeigen, wer Serien anlegen darf
    /// (Wunsch 28.11.2026: wer nicht planen kann, braucht den Knopf nicht).
    /// VBA-Vergleich: Steuerelement.Visible = False je nach Benutzer.
    /// </summary>
    private void SerienSichtbarkeit()
    {
        var sicht = _darfSerien && !Plan.IsReadOnly ? Visibility.Visible : Visibility.Collapsed;
        bool geaendert = KnopfSerie.Visibility != sicht;
        foreach (var teil in new UIElement[] { KnopfSerie, TrennerSerie, MenueSerie, MenueSerieAendern, MenueSerieEntfernen })
            teil.Visibility = sicht;
        // Die obere Leiste rückt je nach Platz zusammen: ohne den Knopf neu einteilen
        if (geaendert && IsLoaded) LeisteAnpassen();
    }

    /// <summary>Das offene Grunddaten-Fenster (null = keins).</summary>
    private StammdatenFenster? _stammdatenFenster;

    /// <summary>
    /// Zahnrad › Grunddaten …: Fenster öffnen, nach dem Schließen Listen und Plan neu laden.
    /// Seit 1.69 nicht mehr modal (Wunsch): man kann nebenbei im Planer weiterarbeiten.
    /// VBA-Vergleich: UserForm.Show vbModeless statt .Show.
    /// </summary>
    private void StammdatenOeffnen(int reiter = 0, int? mitarbeiterId = null, int? fahrzeugId = null)
    {
        if (_db == null) return;
        if (_stammdatenFenster is { } offen)
        {
            if (offen.WindowState == WindowState.Minimized) offen.WindowState = WindowState.Normal;
            offen.Activate();
            if (fahrzeugId is int f) offen.FahrzeugZeigen(f);
            else if (mitarbeiterId is int m) offen.MitarbeiterZeigen(m);
            return;
        }
        // 1.707: Datenerfasser (ohne 'stammdaten') sehen nur Fahrzeuge und Anhänger/Geräte
        var fenster = new StammdatenFenster(_db, this, Heute, _darfRollen, reiter, mitarbeiterId, fahrzeugId) { BenutzerId = _benutzer?.Id };
        if (!_darfStammdaten) fenster.NurDatenpflege();
        _stammdatenFenster = fenster;
        fenster.Closed += (_, _) =>
        {
            _stammdatenFenster = null;
            if (!fenster.Geaendert || _db == null) return;
            try
            {
                _fahrzeuge = _db.LadeFahrzeugAuswahl();
                _orgs = _db.LadeOrgAuswahl(_darfUrlaub);   // Urlaub/Krank nur für Steuerer
                _teamOrgs = _db.LadeTeamOrgs();
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            NeuLaden();
            Statuszeile.Text = "Grunddaten gespeichert, Plan neu geladen.";
        };
        fenster.Show();
    }

    /// <summary>Der offene Skill Tree (null = keiner).</summary>
    private SkillTreeFenster? _skillTree;
    private DateTime _skillTreeGeoeffnet;

    /// <summary>
    /// Skill Tree eines Mitarbeiters (wie DoppelklickSkilltreeMitarbeiter im alten Planer):
    /// Doppelklick auf die ID oder Rechtsklick › "Skill Tree …".
    /// Ansehen darf jeder, ändern nur mit Recht 'stammdaten'.
    /// </summary>
    private void SkillTreeZeigen(PlanZeile zeile)
    {
        if (_db == null || zeile.MitarbeiterId is not int id) return;
        bool darfAendern = _darfDatenpflege && !_db.NurLesen;   // 1.707: auch Datenerfasser
        // Seit 1.69 nicht modal: ein Klick in den Planer schließt ihn wieder (SkillTreeSchliessen),
        // außer man hat darin schon etwas geändert und noch nicht gespeichert.
        if (_skillTree is { } alt)
        {
            if (alt.Bearbeitet) { alt.Activate(); return; }
            alt.Close();
        }
        // 1.525: Wunschfaktor der fairen Verteilung sieht man nur bei sich selbst, Steuerer bei allen
        var fenster = new SkillTreeFenster(_db, this, id, Heute(), darfAendern, wunschZeigen: _darfUrlaub || _benutzer?.Id == id);
        _skillTree = fenster;
        _skillTreeGeoeffnet = DateTime.Now;
        // 1.76: Schon beim Schließen austragen. Sonst wird beim Schließen der Planer aktiv,
        // SkillTreeSchliessen ruft Close() ein zweites Mal auf und WPF meldet
        // "Close ... kann nicht aufgerufen werden, während ein Window geschlossen wird".
        fenster.Closing += (_, e) => { if (!e.Cancel && _skillTree == fenster) _skillTree = null; };
        fenster.Closed += (_, _) =>
        {
            if (_skillTree == fenster) _skillTree = null;
            if (fenster.AllesBearbeiten && _darfStammdaten)
            {
                // Stammdaten auf dem Reiter Mitarbeiter öffnen, diese Person ist schon ausgewählt
                StammdatenOeffnen(0, id);   // Reiter 0 = Mitarbeiter
                return;
            }
            if (!fenster.Geaendert || _db == null) return;
            try { _fahrzeuge = _db.LadeFahrzeugAuswahl(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            NeuLaden();
            Statuszeile.Text = "Skill Tree gespeichert, Plan neu geladen.";
        };
        fenster.Show();
    }

    /// <summary>
    /// Der Planer wird wieder aktiv (man hat hineingeklickt): Skill Tree zu, wenn darin nichts
    /// Ungespeichertes ist. Aufruf aus dem Activated-Ereignis des Hauptfensters.
    /// </summary>
    private void SkillTreeSchliessen()
    {
        // Kurz nach dem Öffnen nicht (der Doppelklick, der ihn geöffnet hat, kann den Planer noch einmal aktivieren)
        if (_skillTree is { Bearbeitet: false } st && !st.IsActive
            && DateTime.Now - _skillTreeGeoeffnet > TimeSpan.FromMilliseconds(500))
        {
            _skillTree = null;
            // Erst nach dem Aktivieren schließen (nicht mitten im Fensterwechsel)
            Dispatcher.BeginInvoke(() => { try { st.Close(); } catch (InvalidOperationException) { } });
        }
    }

    /// <summary>Rechtsklick › "Skill Tree …"</summary>
    private void Menue_SkillTree(object sender, RoutedEventArgs e)
    {
        if (ZeileAmCursor is { } z) SkillTreeZeigen(z);
    }

    /// <summary>Rechtsklick: Untermenü "Geräte zu Fahrzeug hinzufügen/entfernen" füllen.</summary>
    /// 1.294: menue = anderes Menü füllen (Rechtsklick auf einen Termin im My-Planer)
    private void AusruestungMenue(PlanZeile zeile, bool bearbeitbar, MenuItem? menue = null)
    {
        var MenueAusruestung = menue ?? this.MenueAusruestung;
        MenueAusruestung.Items.Clear();
        MenueAusruestung.IsEnabled = false;
        if (_db == null || !bearbeitbar || zeile.EinsatzId is not int id) return;

        if (_db.LeseFeld(id, "fahrzeug_id") == null)
        {
            MenueAusruestung.Items.Add(new MenuItem { Header = "Zuerst ein Fahrzeug eintragen", IsEnabled = false });
            MenueAusruestung.IsEnabled = true;
            return;
        }

        List<AusruestungWahl> wahl;
        HashSet<int> dran;
        try
        {
            wahl = _db.LadeAusruestungWahl(zeile.Datum, id);
            dran = _db.LadeEinsatzAusruestung(id).ToHashSet();
        }
        catch (Exception f)
        {
            MenueAusruestung.Items.Add(new MenuItem { Header = "Fehler: " + Fehlerprotokoll.VerstaendlichKurz(f), IsEnabled = false });
            MenueAusruestung.IsEnabled = true;
            return;
        }

        MenueAusruestung.IsEnabled = true;
        if (wahl.Count == 0)
        {
            MenueAusruestung.Items.Add(new MenuItem { Header = "Noch keine Anhänger/Geräte angelegt", IsEnabled = false });
        }
        string? letzteArt = null;
        // 1.285: Geräte anderer Abteilungen je Abteilung in einem Untermenü (zum Aufklappen), ganz unten
        var untermenues = new Dictionary<int, MenuItem>();
        foreach (var a in wahl.OrderBy(a => a.Fremd))
        {
            var ziel = MenueAusruestung;
            if (a.Fremd && a.AbteilungId is int ab)
            {
                if (!untermenues.TryGetValue(ab, out var unter))
                {
                    MenueAusruestung.Items.Add(new Separator());
                    unter = new MenuItem { Header = "Abteilung " + (_abteilungen.FirstOrDefault(x => x.Id == ab)?.Name ?? ab.ToString()) };
                    untermenues[ab] = unter;
                    MenueAusruestung.Items.Add(unter);
                }
                ziel = unter;
            }
            else
            {
                if (letzteArt != null && a.Art != letzteArt) MenueAusruestung.Items.Add(new Separator());
                letzteArt = a.Art;
            }
            var hinweise = new List<string>();
            if (a.FremdBei != null) hinweise.Add("✖ in anderer Abteilung bei " + a.FremdBei);
            if (a.SchonBei != null) hinweise.Add("schon bei " + a.SchonBei);
            if (a.PasstNicht) hinweise.Add("passt nicht an dieses Fahrzeug");
            if (!a.Verfuegbar) hinweise.Add("nicht verfügbar");
            var punkt = new MenuItem
            {
                Header = a.Bezeichnung + (hinweise.Count > 0 ? "   (" + string.Join(", ", hinweise) + ")" : ""),
                IsCheckable = true, IsChecked = dran.Contains(a.Id),
                ToolTip = a.Art,
            };
            if (hinweise.Count > 0 && !dran.Contains(a.Id))
                punkt.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0xC0, 0x00, 0x00));
            if (a.Fremd) punkt.Background = Farbumwandler.Pinsel(_fremdesFahrzeugFarbe);
            if (a.FremdBei != null) punkt.Header = "✖ " + punkt.Header;
            punkt.Click += (_, _) => AusruestungUmschalten(zeile, id, a, !dran.Contains(a.Id));
            ziel.Items.Add(punkt);
        }
        if (_darfDatenpflege)
        {
            MenueAusruestung.Items.Add(new Separator());
            var pflegen = new MenuItem { Header = "Anhänger und Geräte pflegen …" };
            pflegen.Click += (_, _) => StammdatenOeffnen(2);   // Reiter 2 = Anhänger und Geräte
            MenueAusruestung.Items.Add(pflegen);
        }
    }

    /// <summary>Anhängen oder abnehmen, mit Strg + Z.</summary>
    private void AusruestungUmschalten(PlanZeile zeile, int einsatzId, AusruestungWahl a, bool dran)
    {
        if (_db == null) return;
        List<string> neueWarnungen = new();
        try
        {
            // Warnungen dieses Eintrags vorher merken, damit nachher nur die NEUEN gemeldet werden
            // (z. B. "braucht für Fahrzeug + Anhänger die Klasse CE" oder fehlende Fähigkeit)
            var warnungenVorher = _db.LadeBerechtigungswarnungen(zeile.Datum, zeile.Datum).GetValueOrDefault(einsatzId) ?? new();
            // 1.185: eine Transaktion mit Versionsprüfung, Strg + Z über die gemerkten Stände
            var e = HandlungAusfuehren(h => h.Ausruestung(einsatzId, zeile.EinsatzId == einsatzId ? zeile.Version : null, a.Id, dran));
            if (e == null) return;
            string was = $"{a.Bezeichnung} {(dran ? "an" : "ab von")} {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
            ZustandMerken(was, zeile.Datum, e);
            Statuszeile.Text = "Gespeichert: " + was;
            if (dran)
                neueWarnungen = (_db.LadeBerechtigungswarnungen(zeile.Datum, zeile.Datum).GetValueOrDefault(einsatzId) ?? new())
                                .Except(warnungenVorher).ToList();
        }
        catch (Exception f)
        {
            Meldung.Show("Hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();

        // Wie beim Fahrzeug: fehlt Führerschein oder Fähigkeit, gleich eine Meldung (nur Warnung,
        // das Gerät bleibt dran). Vorher stand es nur im Tooltip der roten Fahrzeugzelle.
        if (neueWarnungen.Count > 0)
            Meldung.Show(string.Join("\n", neueWarnungen), "Fehlende Berechtigung", MessageBoxButton.OK, MessageBoxImage.Exclamation);
    }
}
