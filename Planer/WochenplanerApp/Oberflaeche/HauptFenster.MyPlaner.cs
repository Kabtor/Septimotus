// =====================================================================
//  HauptFenster.MyPlaner.cs – Verbindung zum My-Planer (1.292, Modus seit 1.294)
// =====================================================================
//  Wunsch 04.12.2026: "My-Planer" ist ein Modus wie Horizontal (kein
//  eigenes Fenster mehr), damit KW-Leiste, Zahnrad und Zoom bleiben.
//  Der Kalender selbst steht in MyPlaner.cs. Er holt seine Daten und
//  speichert über das Hauptfenster: dieselben Regeln, Strg + Z,
//  Warnungen, Urlaub nur für Steuerer, Einträge anderer Abteilungen nur
//  ansehen.
//  VBA-Vergleich: ein Blatt, das die Prozeduren des Hauptmoduls aufruft,
//  statt sie noch einmal zu schreiben.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

/// <summary>Was sich der My-Planer merkt (in planer.ansicht.json, für alle Fenster gleich).</summary>
public sealed class MyPlanerDaten
{
    public string Ansicht { get; set; } = "Monat";
    public double Streckung { get; set; } = 1.0;
    /// <summary>Tag/Woche: gezeigte Stunden (Wunsch 04.12.2026: ab Werk 6 bis 17 Uhr).</summary>
    public int VonStunde { get; set; } = 6;
    public int BisStunde { get; set; } = 17;
    /// <summary>Tag/Woche: Höhe der Ganztägig-Zeile, mit der Maus gezogen (0 = automatisch).</summary>
    public double GanzHoehe { get; set; }
    /// <summary>Woche, 3 Wochen, Monat: nur Montag bis Freitag (Wunsch 04.12.2026, ab 1.431 ab Werk an).</summary>
    public bool NurArbeitstage { get; set; } = true;
    /// <summary>Planungsansicht: Breite eines Tages in Punkten (0 = ab Werk drei Viertel des Fensters).</summary>
    public double PlanTagBreite { get; set; }
    /// <summary>1.312: Stand der gemerkten Werte. Unter 1 = Streckung stammt evtl. noch aus der Planungsansicht (1.306/1.307) und wird zurückgesetzt.</summary>
    public int Stand { get; set; }
}

public partial class HauptFenster
{
    private MyPlaner? _myPlaner;

    /// <summary>Darf der My-Planer gezeigt werden? (eigener Mitarbeiter oder Recht, andere anzusehen)</summary>
    /// <summary>Hintergrund und Schrift des Plans (Design) für die Kalenderfläche.</summary>
    internal System.Windows.Media.Brush MyPlanHintergrund => MyHintergrundUndSchrift().Grund;
    internal System.Windows.Media.Brush MyPlanSchrift => MyHintergrundUndSchrift().Schrift;

    /// <summary>
    /// 1.294 (Wunsch): Hintergrund des Kalenders passend zum Design, nicht grell.
    ///  * Dunkles Design (dunkle Knopfleiste): die Farbe der Leiste etwas aufgehellt, mit einem
    ///    Hauch der häufigsten Zeilenfarbe; helle Schrift.
    ///  * Helles Design: Hintergrund des Plans (oder Bild hinter dem Plan), wenn er nicht durchsichtig
    ///    und nicht grell weiß ist; sonst die häufigste Zeilenfarbe mit 75 % Weiß; dunkle Schrift.
    /// VBA-Vergleich: Farbe per RGB() aus zwei anderen Farben mischen.
    /// </summary>
    private (System.Windows.Media.Brush Grund, System.Windows.Media.Brush Schrift) MyHintergrundUndSchrift()
    {
        static double Hell(System.Windows.Media.Color c) => Farben.Helligkeit(c);
        static System.Windows.Media.Color Mischen((int R, int G, int B) a, (int R, int G, int B) b, double anteilB) =>
            Farben.Mischen(System.Windows.Media.Color.FromRgb((byte)a.R, (byte)a.G, (byte)a.B),
                           System.Windows.Media.Color.FromRgb((byte)b.R, (byte)b.G, (byte)b.B), anteilB);
        var leiste = (Rahmenfarben.Pinsel("LeisteHintergrund") as System.Windows.Media.SolidColorBrush)?.Color ?? System.Windows.Media.Color.FromRgb(0x2D, 0x2D, 0x30);
        var zeile = _zeilenGrund != null && LiesRgb(_zeilenGrund) is { } z ? z : (200, 200, 200);
        var dunkleSchrift = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0x20, 0x20, 0x20));

        // Hat das Design einen eigenen Plan-Hintergrund (Kästchenpapier der Blaupause, Verlauf bei Glas,
        // Bento ...), bekommt der Kalender genau diesen. Schrift hell oder dunkel nach der ersten Farbe.
        if (Wirksam is { } w && (w.PlanRaster != null || w.PlanHintergrund is { Count: > 0 }))
        {
            var eigen = _planBild != null ? PlanFlaeche.Background : Plan.Background;
            if (eigen != null && !ReferenceEquals(eigen, TryFindResource("LeisteHintergrund")))
            {
                var erste = w.PlanHintergrund is { Count: > 0 } f && (Farbumwandler.Pinsel(f[0]) as System.Windows.Media.SolidColorBrush)?.Color is { } c0
                    ? c0 : System.Windows.Media.Colors.White;
                return (eigen, Hell(erste) < 140 ? System.Windows.Media.Brushes.WhiteSmoke : dunkleSchrift);
            }
        }

        if (Hell(leiste) < 110)
        {
            // Dunkles Design: Leiste + 12 % Weiß + 12 % Zeilenfarbe
            var c = Mischen((leiste.R, leiste.G, leiste.B), (255, 255, 255), 0.12);
            c = Mischen((c.R, c.G, c.B), zeile, 0.12);
            return (new System.Windows.Media.SolidColorBrush(c), System.Windows.Media.Brushes.WhiteSmoke);
        }
        bool Passend(System.Windows.Media.Brush? b) =>
            b != null && (b is not System.Windows.Media.SolidColorBrush s
                          || (s.Color.A >= 200 && Hell(s.Color) < 245
                              && Math.Abs(s.Color.R - leiste.R) + Math.Abs(s.Color.G - leiste.G) + Math.Abs(s.Color.B - leiste.B) >= 40));
        if (Passend(Plan.Background)) return (Plan.Background, Plan.Background is System.Windows.Media.SolidColorBrush p && Hell(p.Color) < 140 ? System.Windows.Media.Brushes.WhiteSmoke : dunkleSchrift);
        if (Passend(PlanFlaeche.Background)) return (PlanFlaeche.Background, dunkleSchrift);
        return (new System.Windows.Media.SolidColorBrush(Mischen(zeile, (255, 255, 255), 0.75)), dunkleSchrift);
    }

    /// <summary>Großes Bild hinter dem Plan (Blaupause: Mast-Zeichnung), null = keins. Der My-Planer zeigt es auch.</summary>
    internal System.Windows.Media.ImageSource? MyPlanBild => _planBild?.Source;
    /// <summary>Hintergrundbild füllt die ganze Fläche (eigenes Foto) statt mittig mit Rand.</summary>
    internal bool MyPlanBildFuellen => _planBild?.Stretch == System.Windows.Media.Stretch.UniformToFill;

    internal double MyBlindFaktor => BlindFaktor;

    // ---- Ladeanzeige unten in der Statusleiste (Wunsch 04.12.2026) ----------------------
    // Solange im Hintergrund etwas lädt (My-Planer-Wochen, Auffrischen), läuft links neben
    // "Anzeigen" ein kleiner Balken in der Akzentfarbe des Designs hin und her.
    // VBA-Vergleich: Application.StatusBar = "Lädt …", nur als laufender Balken.
    private int _laedt;
    private System.Windows.Controls.Border? _ladeanzeige;

    internal void LadenAn()
    {
        _laedt++;
        LadeanzeigeSetzen();
    }

    internal void LadenAus()
    {
        _laedt = Math.Max(0, _laedt - 1);
        LadeanzeigeSetzen();
    }

    private void LadeanzeigeSetzen()
    {
        if (_ladeanzeige == null)
        {
            if (_laedt == 0) return;
            var lauf = new System.Windows.Controls.Border { Width = 18, Height = 4, CornerRadius = new CornerRadius(2), HorizontalAlignment = HorizontalAlignment.Left };
            lauf.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Akzent");
            var schieben = new System.Windows.Media.TranslateTransform();
            lauf.RenderTransform = schieben;
            _ladeanzeige = new System.Windows.Controls.Border
            {
                Width = 60, Height = 4, CornerRadius = new CornerRadius(2), Margin = new Thickness(12, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center,
                ClipToBounds = true, Child = lauf, ToolTip = "Lädt im Hintergrund …",
                Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(50, 128, 128, 128))
            };
            System.Windows.Controls.DockPanel.SetDock(_ladeanzeige, System.Windows.Controls.Dock.Right);
            int stelle = LeisteUnten.Children.IndexOf(AnzeigenPopup);
            LeisteUnten.Children.Insert(stelle < 0 ? 0 : stelle, _ladeanzeige);
            schieben.BeginAnimation(System.Windows.Media.TranslateTransform.XProperty,
                new System.Windows.Media.Animation.DoubleAnimation(-18, 60, TimeSpan.FromSeconds(1.1)) { RepeatBehavior = System.Windows.Media.Animation.RepeatBehavior.Forever });
        }
        _ladeanzeige.Visibility = _laedt > 0 ? Visibility.Visible : Visibility.Hidden;
    }

    /// <summary>Erste Farbe des Plan-Hintergrunds im Design (z. B. Papierblau der Blaupause), null = keine.</summary>
    internal System.Windows.Media.Color? MyPlanGrundfarbe =>
        Wirksam is { PlanHintergrund: { Count: > 0 } f } && Farbumwandler.Pinsel(f[0]) is System.Windows.Media.SolidColorBrush b ? b.Color : null;

    /// <summary>Rechtsklick auf einen Namen im My-Planer: Grunddaten der Person (wie im Plan, nur mit Recht stammdaten).</summary>
    internal void MyNameRechtsklick(int mitarbeiterId) { if (_darfStammdaten) StammdatenOeffnen(0, mitarbeiterId); }

    /// <summary>Rechtsklick auf ein Fahrzeug im My-Planer: wie in der Fahrzeugliste (eigenes = Grunddaten, fremdes = Datenblatt).</summary>
    internal void MyFahrzeugRechtsklick(int fahrzeugId) => FahrzeugRechtsklick(fahrzeugId);

    /// <summary>Nur die Zeilen der Gruppen, die unten bei "Anzeigen" angehakt sind.</summary>
    internal List<PlanZeile> MySichtbar(List<PlanZeile> zeilen) => Sichtbar(zeilen);
    /// <summary>Ist unten bei "Anzeigen" etwas weggehakt? (1.342: dann auch Fahrzeuge filtern)</summary>
    internal bool MyFilterAktiv => _ausgeblendet.Count > 0;

    /// <summary>
    /// Outlook-Termine eines Tages für den My-Planer (Wunsch 04.12.2026): nur die eigenen (Outlook auf
    /// diesem PC gehört mir) und nur, wenn "Outlook-Termine" eingeschaltet ist. Fehlt die Woche noch,
    /// wird sie im Hintergrund gelesen und kommt beim nächsten Zeichnen dazu.
    /// </summary>
    internal List<(string Betreff, string Ort, string Zeit)> MyOutlookTermine(DateOnly tag, int personId)
    {
        var liste = new List<(string, string, string)>();
        if (!_outlookTermine || _benutzer is not { } ich || ich.Id != personId) return liste;
        var termine = OutlookTermineDerWoche(Datumshilfe.Montag(tag));
        if (termine == null) return liste;
        var anfang = tag.ToDateTime(TimeOnly.MinValue);
        foreach (var t in termine.Where(t => t.Start < anfang.AddDays(1) && (t.Ende > anfang || t.Start >= anfang))
                                 .OrderBy(t => !t.Ganztag).ThenBy(t => t.Start))
            liste.Add((t.Betreff, t.Ort, t.ZeitText));
        return liste;
    }
    internal double MyPlanZoom => PlanZoom.ScaleY > 0 ? PlanZoom.ScaleY : 1;

    private bool MyPlanerMoeglich => _db != null && (_benutzer != null || MyDarfAndere);

    /// <summary>Aus SichtAktualisieren: den Kalender zeigen und ihm die gerade geladene Woche geben.</summary>
    private FrameworkElement MyPlanerZeigen()
    {
        if (_myPlaner == null)
        {
            int? person = _benutzer?.Id ?? MyPersonen().Select(p => (int?)p.Id).FirstOrDefault();
            string name = _benutzer?.Name ?? MyPersonen().Select(p => p.Name).FirstOrDefault() ?? "";
            if (person == null)
                return new System.Windows.Controls.TextBlock { Text = "Der My-Planer geht nur, wenn dein Windows-Benutzer einem Mitarbeiter zugeordnet ist.",
                                                               Margin = new Thickness(16) };
            _myPlaner = new MyPlaner(this, person.Value, name);
        }
        _myPlaner.PlanGeladen(_angezeigterMontag, MitEchtenFarben(_alleZeilen));
        if (_myStartZiel is { } ziel)
        {
            _myStartZiel = null;
            // 1.485 (Meldung 08.12.2026): erst NACH dem Aufbau springen. Vorher hat der Kalender noch keine Breite,
            // der Bildlauf landete dann ganz links (Vorwoche) bzw. die Planungsansicht blieb bei heute.
            // VBA-Vergleich: DoEvents, dann erst Application.Goto.
            var mp = _myPlaner;
            mp.ZuTagAusListe(ziel.Tag, ziel.Person);
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle,
                                   () => { if (_myPlaner == mp && _sicht == "MyPlaner") mp.ZuTagAusListe(ziel.Tag, ziel.Person); });
        }
        return _myPlaner;
    }

    /// <summary>1.454: Tag (und Person) aus der Liste, die der My-Planer beim Umschalten zeigen soll.</summary>
    private (DateOnly Tag, int? Person)? _myStartZiel;

    /// <summary>Gemerkte Einstellungen des My-Planers (nie null).</summary>
    internal static MyPlanerDaten MyPlanerGemerkt => _ansicht?.MyPlaner ?? new MyPlanerDaten();

    internal static void MyPlanerMerken(MyPlanerDaten daten)
    {
        if (_ansicht == null) return;
        _ansicht.MyPlaner = daten;
        AnsichtDateiSchreiben(null);
    }

    /// <summary>Darf andere Personen im My-Planer ansehen (Steuerer: Recht planen oder stammdaten).</summary>
    internal bool MyDarfAndere => _darfStammdaten || !Plan.IsReadOnly;
    internal bool MyNurLesen => _db == null || Plan.IsReadOnly;

    /// <summary>Personen der gezeigten Woche (für die Auswahl oben), nach Namen.</summary>
    internal List<(int Id, string Name)> MyPersonen() =>
        _alleZeilen.Where(z => z.MitarbeiterId != null && z.Art == Zeilenart.Person && !z.NameFremd)
                   .GroupBy(z => z.MitarbeiterId!.Value)
                   .Select(g => (g.Key, g.First().Name))
                   .OrderBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase)
                   .ToList();

    /// <summary>
    /// Liefert eine Funktion, die eine Woche lädt (läuft im Hintergrund). Urlaub-Sicht und eigene
    /// Farben werden JETZT (im Fenster-Thread) festgehalten, wie beim Vorladen der Nachbarwochen.
    /// </summary>
    internal Func<DateOnly, List<PlanZeile>>? MyWochenLader()
    {
        if (_db == null) return null;
        var db = _db;
        var sicht = UrlaubSichtJetzt;
        var farben = EigeneFarben;
        return montag => Wochenplan.Laden(db, montag, null, sicht, farben).Zeilen;
    }

    /// <summary>
    /// 1.423 (Tempo-Prüfung T5): mehrere Wochen auf einmal ins gemeinsame Gedächtnis laden
    /// (läuft im Hintergrund). Danach findet der Wochen-Lader oben jede dieser Wochen dort.
    /// </summary>
    internal Action<List<DateOnly>>? MyWochenVorlader()
    {
        if (_db == null) return null;
        var db = _db;
        return montage => db.WochenVorladen(montage);
    }

    /// <summary>
    /// Für wen und mit welchen Farben geladen wird (Benutzer, Urlaubsrecht, Design-Farben).
    /// Ändert er sich (anderes Design), sind alle Wochen im My-Planer mit alten Farben geladen.
    /// </summary>
    internal string MyLadeSchluessel() => SpeicherSchluessel();

    /// <summary>Geladene Woche wie im Plan aufbereiten (Design-Farben); im Fenster-Thread aufrufen.</summary>
    internal List<PlanZeile> MyAufbereiten(List<PlanZeile> zeilen) => DesignZeilen(zeilen, fuerMyPlaner: true);

    /// <summary>Schon einmal im Plan geladene Woche (sofort da, wird danach frisch geladen).</summary>
    internal List<PlanZeile>? MyGemerkteWoche(DateOnly montag) =>
        GemerkteWoche(montag) is { } e ? DesignZeilen(e.Zeilen, fuerMyPlaner: true) : null;

    /// <summary>Die KW-Leiste und der Plan sollen dieselbe Woche zeigen (Tag/Woche im My-Planer).</summary>
    internal void MyZeigeWoche(DateOnly tag)
    {
        if (Datumshilfe.Montag(tag) != _angezeigterMontag) ZeigeWoche(tag, imHintergrund: true);
    }

    // 1.368 (Meldung 05.12.2026): Schritt für den My-Planer (ohne Wochenwechsel im versteckten Plan).
    // Rückgabe: Tag der Änderung, damit der My-Planer nur diese Woche zuerst frisch holt (null = nichts getan).
    internal DateOnly? MyRueckgaengig() => Schritt(_rueckgaengig, _wiederholen, zurueck: true, fuerMyPlaner: true);
    internal DateOnly? MyWiederholen() => Schritt(_wiederholen, _rueckgaengig, zurueck: false, fuerMyPlaner: true);

    /// <summary>Mausrad seitlich gekippt, während der My-Planer zu sehen ist (true = erledigt).</summary>
    private bool MyGekippt(int weite)
    {
        if (_sicht != "MyPlaner" || _myPlaner == null) return false;
        _myPlaner.Gekippt(weite);
        return true;
    }

    /// <summary>Der Termin darf nicht im My-Planer geändert werden? Dann Meldung und true.</summary>
    private bool MyGesperrt(Window besitzer, PlanZeile p)
    {
        string? grund = p.FremdeAbteilung != null ? $"Dieser Eintrag gehört zur Abteilung {p.FremdeAbteilung}. Ändern geht nur dort."
                      : p.UrlaubsantragId != null || p.UrlaubBeantragt ? "Urlaub bitte über „Urlaub“ bzw. im Abwesenheitsplaner ändern."
                      : Plan.IsReadOnly ? "Du darfst hier nur ansehen, nicht planen."
                      : null;
        if (grund == null) return false;
        Meldung.Show(besitzer, grund, "My-Planer", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>
    /// Termin im My-Planer bearbeiten (einsatzId) oder neu anlegen (einsatzId = null). Das Terminfenster
    /// (TerminFenster.cs) ist nicht modal: der Plan bleibt bedienbar. Gespeichert wird wie im Plan.
    /// geaendert(tag) wird nach dem Speichern aufgerufen, damit der Kalender die Woche neu holt.
    /// </summary>
    /// <summary>
    /// 1.488 (Wunsch Anwender): Auftrag aus dem Pool in den My-Planer gezogen.
    /// Legt bei der Person an dem Tag einen NEUEN Termin an (wie Doppelklick + Auftrag eintragen),
    /// zeit = "8:00 - 9:00", wenn er auf eine Uhrzeit gezogen wurde, sonst ganztägig. Mit Strg + Z.
    /// </summary>
    internal bool MyPoolAblegen(PoolAuftrag a, DateOnly tag, int personId, string? zeit, Action<DateOnly> geaendert)
    {
        if (_db == null) return false;
        if (Plan.IsReadOnly)
        {
            Meldung.Show(this, "Du darfst hier nur ansehen, nicht planen.", "My-Planer", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
        List<PlanZeile> woche;
        try { woche = Datumshilfe.Montag(tag) == _angezeigterMontag ? MitEchtenFarben(_alleZeilen) : Wochenplan.Laden(_db, tag, null, UrlaubSichtJetzt, EigeneFarben).Zeilen; }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("My-Planer Woche laden", f);
            Meldung.Show(this, "Die Woche konnte nicht geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(f), "My-Planer", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }
        // Wie bei einem neuen Termin: leere Zeile der Person, sonst eine Kopie ohne Eintrag (= zusätzlicher Termin)
        var frei = woche.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == personId && z.EinsatzId == null
                                             && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan);
        var irgendeine = woche.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == personId
                                                   && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.FremdeAbteilung == null);
        frei ??= irgendeine == null ? null
                 : irgendeine with { EinsatzId = null, Version = null, SerienterminId = null, UrlaubsantragId = null };
        if (frei == null)
        {
            Meldung.Show(this, "Diese Person steht an dem Tag nicht im Plan (z. B. noch nicht eingetreten).",
                         "My-Planer", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
        Activate();
        bool ok = PoolUebernehmen(a, frei, fragen: false, quelle: "aus dem Pool (My-Planer)", zeit: zeit);
        if (ok)
        {
            PoolGeaendert?.Invoke();
            _poolAbgelegtUm = DateTime.Now;   // Esc schließt danach den Pool (wie im Plan)
            geaendert(tag);
        }
        return ok;
    }

    internal void MyBearbeiten(DateOnly tag, int personId, int? einsatzId, string? vorgabeTaetigkeit, string? vorgabeZeit,
                               Action<DateOnly> geaendert, string? vorgabeOrg = null, int? vorgabeAv = null)
    {
        if (_db == null) return;
        List<PlanZeile> woche;
        try { woche = Datumshilfe.Montag(tag) == _angezeigterMontag ? MitEchtenFarben(_alleZeilen) : Wochenplan.Laden(_db, tag, null, UrlaubSichtJetzt, EigeneFarben).Zeilen; }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("My-Planer Woche laden", f);
            Meldung.Show(this, "Die Woche konnte nicht geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(f), "My-Planer", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        PlanZeile? p = null;
        bool nurAnsehen = false;
        if (einsatzId is int id)
        {
            p = woche.FirstOrDefault(z => z.EinsatzId == id);
            if (p == null)
            {
                Meldung.Show(this, "Diesen Eintrag gibt es nicht mehr (jemand anderes hat ihn gelöscht).", "My-Planer",
                             MessageBoxButton.OK, MessageBoxImage.Information);
                geaendert(tag);
                return;
            }
            // Fremde Abteilung, Urlaub, nur lesen: Fenster zum Ansehen (ohne Speichern)
            nurAnsehen = p.FremdeAbteilung != null || p.UrlaubsantragId != null || p.UrlaubBeantragt || Plan.IsReadOnly;
        }
        else if (Plan.IsReadOnly)
        {
            Meldung.Show(this, "Du darfst hier nur ansehen, nicht planen.", "My-Planer", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        // Neuer Termin: die (leere) Zeile der Person an dem Tag
        PlanZeile? frei = null;
        if (p == null)
        {
            frei = woche.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == personId && z.EinsatzId == null
                                             && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan);
            var irgendeine = woche.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == personId
                                                       && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.FremdeAbteilung == null);
            frei ??= irgendeine == null ? null
                     : irgendeine with { EinsatzId = null, Version = null, SerienterminId = null, UrlaubsantragId = null };
            if (frei == null)
            {
                Meldung.Show(this, "Diese Person steht an dem Tag nicht im Plan (z. B. noch nicht eingetreten).",
                             "My-Planer", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
        }
        var muster = p ?? frei!;
        var gruppen = MitFremdenAvs(muster, EigeneGruppenAuswahl(muster, woche));
        // Org-Farben für die Leiste oben im Terminfenster (aus den Zeilen der Woche)
        var orgFarben = woche.Where(z => !string.IsNullOrWhiteSpace(z.Org) && z.OrgFarbe != null)
                             .GroupBy(z => z.Org!.Split('\n')[0].Trim(), StringComparer.OrdinalIgnoreCase)
                             .ToDictionary(g => g.Key, g => g.First().OrgFarbe!, StringComparer.OrdinalIgnoreCase);
        // 1.345 (Anwender 05.12.2026): Anhänger/Geräte gleich im Terminfenster (wie Rechtsklick im Plan)
        List<AusruestungWahl>? geraete = null;
        HashSet<int> geraeteDran = new();
        if (_db != null && !nurAnsehen && muster.FremdeAbteilung == null)
            try
            {
                geraete = _db.LadeAusruestungWahl(tag, p?.EinsatzId ?? 0);
                if (p?.EinsatzId is int eid) geraeteDran = _db.LadeEinsatzAusruestung(eid).ToHashSet();
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        // 1.371 (Wunsch 05.12.2026): Team oben in der Kopfleiste und Produkt mit Auftragsordner (wie Doppelklick im Plan)
        int termin = p?.EinsatzId ?? 0;
        var fenster = new TerminFenster(muster.Name, tag, p, _orgs, gruppen, FahrzeugAuswahl(muster, woche), orgFarben,
                                        vorgabeTaetigkeit, vorgabeZeit, nurAnsehen, geraete, geraeteDran, p != null ? _erledigt : null,
                                        personId, av => MyTeamAm(woche, tag, av, termin),
                                        link => AuftragsordnerOeffnen(muster with { AuftragLink = link }),
                                        // 1.445 (Wunsch 06.12.2026): Nummer + Enter füllt wie im Plan (Nummer eines Plugins, Auftrag, Teil einer Nummer)
                                        (text, leise) => TerminNachschlagen(text, tag, muster.Name, muster.Art, leise, p?.Org),
                                        BelegteZeiten(woche, muster)) { Owner = this };
        fenster.TeamOrgVon = org => MyTeamOrgAm(woche, tag, org, termin);   // 1.487: Spezialteam oben
        fenster.OrdnerWebLink = link => AuftragsordnerWebLink(muster with { AuftragLink = link });   // 1.660: QR-Code neben dem Hinweis
        if (p == null && (vorgabeOrg != null || vorgabeAv != null)) fenster.Vorgeben(vorgabeOrg, vorgabeAv);   // 1.518: Sichten
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        fenster.Fertig += f =>
        {
            // 1.371 (Wunsch 05.12.2026): zeilengenau zum Eintrag und ihn kurz leicht hervorheben (statt Anfang des Tages)
            // 1.371 (Wunsch 05.12.2026): "Tag" = Tagesansicht im My-Planer (bei der Person des Termins)
            // 1.375 (Wunsch 05.12.2026): Beide Sprünge speichern vorher, was im Fenster geändert wurde.
            // Darum wird der Sprung nur gemerkt und erst nach dem Speichern ausgeführt.
            // VBA-Vergleich: erst ActiveWorkbook.Save, dann Sheets("Tag").Activate.
            Action? danach = f.ImPlanZeigen ? () => { ZumEintrag(tag, p?.EinsatzId); Activate(); }
                           // 1.462 (Anwender 06.12.2026): Person des Termins selbst nehmen (z. B. nach Klick im Fahrzeugstreifen)
                           : f.TagZeigen ? () => { MyTagZeigen(tag, p?.MitarbeiterId ?? personId); Activate(); }
                           : null;
            if (f.Loeschen && p != null) { EintragLoeschen(p); geaendert(tag); return; }
            if (f.Werte.Count == 0 && f.GeraeteAenderungen.Count == 0) { danach?.Invoke(); return; }
            var zeile = p ?? frei!;
            // Wie im Plan: wer einem Team zugeteilt wird und noch keine Org hat, bekommt "Mitarbeit"
            if (f.Werte.Any(w => w.Spalte == "av_mitarbeiter_id" && w.Wert != null) && !f.Werte.Any(w => w.Spalte == "org_id")
                && string.IsNullOrWhiteSpace(zeile.Org) && OrgId("Mitarbeit") is int mitarbeit)
                f.Werte.Add(("org_id", mitarbeit));
            int? gespeichert = f.Werte.Count > 0 ? Speichern(zeile, f.Werte.ToArray(), $"Termin bei {zeile.Name} ({Datumshilfe.Anzeige(tag)})") : zeile.EinsatzId;
            // Anhänger/Geräte erst nach dem Termin speichern (ein neuer Termin hat vorher noch keine Nummer).
            // Version null: der Eintrag wurde eben selbst gespeichert, seine alte Versionsnummer gilt nicht mehr.
            // Braucht ein Fahrzeug (wie im Plan): ohne Fahrzeug wird nichts angehängt.
            if (gespeichert is int neuId && f.GeraeteAenderungen.Count > 0)
            {
                if (_db?.LeseFeld(neuId, "fahrzeug_id") == null)
                    Meldung.Show(this, "Anhänger und Geräte brauchen ein Fahrzeug. Bitte zuerst ein Fahrzeug wählen.", "My-Planer",
                                 MessageBoxButton.OK, MessageBoxImage.Information);
                else
                    foreach (var (a, dran) in f.GeraeteAenderungen)
                        AusruestungUmschalten(zeile with { EinsatzId = neuId, Version = null }, neuId, a, dran);
            }
            geaendert(tag);
            danach?.Invoke();
        };
        // Solange das Fenster offen ist, sehen die Kollegen "✎ Name" an diesem Termin (HauptFenster.Mehrnutzer.cs)
        if (p != null && !nurAnsehen)
        {
            _myOffenerTermin = p;
            _myOffenesFenster = fenster;
            fenster.Closed += (_, _) => { if (ReferenceEquals(_myOffenerTermin, p)) { _myOffenerTermin = null; _myOffenesFenster = null; SofortMelden(); } };
            // 1.466 (Anwender 07.12.2026): Zellsperre wie im Plan, geprüft beim Speichern (eine frische Abfrage)
            fenster.ZelleBelegt = felder => WerSchreibtInZellen(p, felder);
            fenster.FeldGewechselt += SofortMelden;
            SofortMelden();
        }
        fenster.Show();   // nicht modal (Wunsch: andere Fenster bleiben bedienbar)
    }

    /// <summary>
    /// 1.371 (Wunsch 05.12.2026): Wer gehört an "tag" zum Team (AV-Gruppe) von "avId", mit welchen Fahrzeugen?
    /// Für die Kopfleiste im Terminfenster. Der Termin, der gerade im Fenster offen ist (ohneEinsatz), fehlt:
    /// den setzt das Fenster mit seiner aktuellen Auswahl dazu. Abwesende (Urlaub/Krank ...) und Urlaubsanträge
    /// kommen nicht in die Liste, so verrät die Anzeige nichts, was nur das Recht "urlaub" sehen darf.
    /// VBA-Vergleich: AutoFilter auf Datum und Spalte "Gruppe", dann die sichtbaren Namen einsammeln.
    /// </summary>
    /// <summary>
    /// 1.487 (Wunsch 08.12.2026): Wie MyTeamAm, aber für eine Team-Org (Haken "Team", z. B. Spezialteam): alle mit dieser
    /// Org am Tag. null, wenn die Org kein Team ist. Abwesende und Urlaubsanträge nicht (wie oben).
    /// </summary>
    private List<TeamMitglied>? MyTeamOrgAm(IEnumerable<PlanZeile> woche, DateOnly tag, string org, int ohneEinsatz)
    {
        bool istTeam;
        try { istTeam = _db?.LadeTeamOrgs().Any(t => string.Equals(t, org.Trim(), StringComparison.OrdinalIgnoreCase)) == true; }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
        if (!istTeam) return null;
        return woche.Where(z => z.Datum == tag && z.MitarbeiterId != null && z.EinsatzId != null && z.EinsatzId != ohneEinsatz
                                && !z.IstOutlook && !z.Abwesend && z.UrlaubsantragId == null && !z.UrlaubBeantragt
                                && string.Equals(z.Org?.Trim(), org.Trim(), StringComparison.OrdinalIgnoreCase))
                    .GroupBy(z => z.MitarbeiterId!.Value)
                    .Select(g => new TeamMitglied(g.Key, g.First().Name, false,
                        g.Where(z => !string.IsNullOrWhiteSpace(z.Fahrzeug))
                         .Select(z =>
                         {
                             var teile = z.Fahrzeug!.Split('\n').Select(t => t.Trim()).Where(t => t.Length > 0).ToList();
                             IReadOnlyList<string> geraete = teile.Skip(1).Select(t => t.TrimStart('+').Trim()).ToList();
                             return (teile.FirstOrDefault() ?? "", geraete);
                         })
                         .Where(x => x.Item1.Length > 0)
                         .ToList()))
                    .ToList();
    }

    private static List<TeamMitglied> MyTeamAm(IEnumerable<PlanZeile> woche, DateOnly tag, int avId, int ohneEinsatz)
    {
        var zeilen = woche.Where(z => z.Datum == tag && z.MitarbeiterId != null && z.EinsatzId != null && z.EinsatzId != ohneEinsatz
                                      && !z.IstOutlook && !z.Abwesend && z.UrlaubsantragId == null && !z.UrlaubBeantragt
                                      && (z.AvMitarbeiterId == avId || (z.MitarbeiterId == avId && z.IstAv)))
                          .ToList();
        return zeilen.GroupBy(z => z.MitarbeiterId!.Value)
                     .Select(g => new TeamMitglied(
                         g.Key, g.First().Name, g.Key == avId,
                         g.Where(z => !string.IsNullOrWhiteSpace(z.Fahrzeug))
                          .Select(z =>
                          {
                              // Plan-Text: erste Zeile Fahrzeug, darunter "+ Gerät" je Anhänger/Gerät
                              var teile = z.Fahrzeug!.Split('\n').Select(t => t.Trim()).Where(t => t.Length > 0).ToList();
                              IReadOnlyList<string> geraete = teile.Skip(1).Select(t => t.TrimStart('+').Trim()).ToList();
                              return (teile.FirstOrDefault() ?? "", geraete);
                          })
                          .Where(x => x.Item1.Length > 0)
                          .ToList()))
                     .ToList();
    }

    /// <summary>
    /// 1.371 (Wunsch 05.12.2026): Knopf "Tag" im Terminfenster: My-Planer zeigen (falls inzwischen der Plan
    /// zu sehen ist) und dort in die Tagesansicht dieses Tages wechseln.
    /// </summary>
    private void MyTagZeigen(DateOnly tag, int personId)
    {
        if (_sicht != "MyPlaner") SichtSetzen("MyPlaner");
        _myPlaner?.TagZeigen(tag, personId);
    }

    /// <summary>Termin, dessen Terminfenster gerade offen ist (zum Melden an die Kollegen).</summary>
    private PlanZeile? _myOffenerTermin;
    private TerminFenster? _myOffenesFenster;

    /// <summary>
    /// Was meldet der My-Planer an die Kollegen? Offenes Terminfenster = "bearbeitet" (✎), sonst der
    /// angeklickte Termin. null = nichts zu melden (wie eine leere Zelle im Plan).
    /// VBA-Vergleich: statt ActiveCell die gerade markierte Karte melden.
    /// </summary>
    private (PlanZeile? Zeile, bool Bearbeitet, string Feld)? MyMeldeEintrag()
    {
        if (_myOffenerTermin != null) return (_myOffenerTermin, true, _myOffenesFenster?.AktivesFeld ?? "Taetigkeit");
        return (_myPlaner?.GewaehlterEintrag, false, "Taetigkeit");
    }

    /// <summary>
    /// 1.544: Fahrzeugliste (wie im Plan: Strich = schon verplant, ✖ = andere Abteilung, Standortfarbe)
    /// in ein Menü füllen. Benutzt vom My-Planer (Rechtsklick › Fahrzeug) und von Horizontal (Klick aufs Fahrzeug).
    /// VBA-Vergleich: eine Prozedur, die eine ComboBox mit .AddItem füllt.
    /// </summary>
    internal void FahrzeugPunkte(ItemsControl ziel, PlanZeile z, Action<DateOnly> geaendert)
    {
        string? jetzt = z.Fahrzeug?.Split('\n')[0].Trim();
        var keins = new MenuItem { Header = "(kein Fahrzeug)", IsEnabled = !string.IsNullOrEmpty(jetzt) };
        keins.Click += (_, _) => { Speichern(z, new (string, object?)[] { ("fahrzeug_id", null) }, $"Fahrzeug bei {z.Name}"); geaendert(z.Datum); };
        ziel.Items.Add(keins);
        ziel.Items.Add(new Separator());
        try
        {
            // 1.348 (Anwender 05.12.2026): wie die Liste im Plan: Strich = schon verplant, ✖ = andere Abteilung,
            // Hintergrund in Standortfarbe, rot = nicht verfügbar. Belegung aus der Woche des Termins.
            var woche = Datumshilfe.Montag(z.Datum) == _angezeigterMontag || _db == null ? MitEchtenFarben(_alleZeilen)
                        : Wochenplan.Laden(_db, z.Datum, null, UrlaubSichtJetzt, EigeneFarben).Zeilen;
            foreach (var f in FahrzeugAuswahl(z, woche))
            {
                if (f.Id == 0 || f.Kopf) continue;
                var punkt = new MenuItem
                {
                    Header = f, HeaderTemplate = PlanSpalte.FahrzeugVorlage,
                    IsCheckable = true, IsChecked = string.Equals(f.Text, jetzt, StringComparison.OrdinalIgnoreCase)
                };
                if (f.Farbe != null)
                {
                    punkt.Background = Farbumwandler.Pinsel(f.Farbe);
                    // 1.494 (Anwender): Schrift passend zur Standortfarbe (dunkle Menüs haben sonst weiße Schrift auf hellem Grund)
                    if (new SchriftZuHintergrund().Convert(f.Farbe, typeof(object), null!, System.Globalization.CultureInfo.InvariantCulture) is System.Windows.Media.Brush schrift)
                        punkt.Foreground = schrift;
                }
                int id = f.Id;
                punkt.Click += (_, _) => { Speichern(z, new (string, object?)[] { ("fahrzeug_id", id) }, $"Fahrzeug bei {z.Name}"); geaendert(z.Datum); };
                ziel.Items.Add(punkt);
            }
        }
        catch (Exception f) { ziel.Items.Add(new MenuItem { Header = "Fehler: " + Fehlerprotokoll.VerstaendlichKurz(f), IsEnabled = false }); }
    }

    /// <summary>
    /// 1.294 (Wunsch): Rechtsklick auf einen Termin im My-Planer: Fahrzeug wählen, Anhänger/Geräte
    /// anhängen, bearbeiten, im Plan zeigen, löschen. Gespeichert wird wie im Plan (Warnungen, Strg + Z).
    /// VBA-Vergleich: ein Kontextmenü (CommandBar "Cell"), das je nach Zeile neu gefüllt wird.
    /// </summary>
    internal ContextMenu MyKontextmenue(PlanZeile z, Action bearbeiten, Action<DateOnly> geaendert)
    {
        var menue = new ContextMenu();
        MenueGroesse(menue);
        var bearb = new MenuItem { Header = "Bearbeiten …", FontWeight = FontWeights.SemiBold };
        bearb.Click += (_, _) => bearbeiten();
        menue.Items.Add(bearb);
        bool darf = !Plan.IsReadOnly && z.FremdeAbteilung == null && z.UrlaubsantragId == null && !z.UrlaubBeantragt && z.EinsatzId != null;

        // Fahrzeug: dieselbe Liste wie im Plan (schon verplante mit Hinweis), oben "kein Fahrzeug"
        var fahrzeug = new MenuItem { Header = "Fahrzeug", IsEnabled = darf };
        if (darf) FahrzeugPunkte(fahrzeug, z, geaendert);
        menue.Items.Add(fahrzeug);

        // 1.347 (Wunsch 05.12.2026): Status setzen (Spalte "Erledigt" im Plan), Haken = jetziger Status
        var status = new MenuItem { Header = "Status", IsEnabled = darf };
        if (darf)
        {
            string? jetzt = z.Erledigt?.Split('\n')[0].Trim();
            var keiner = new MenuItem { Header = "(kein Status)", IsEnabled = !string.IsNullOrEmpty(jetzt) };
            keiner.Click += (_, _) => { Speichern(z, new (string, object?)[] { ("status_id", null) }, $"Status bei {z.Name}"); geaendert(z.Datum); };
            status.Items.Add(keiner);
            status.Items.Add(new Separator());
            foreach (var w in _erledigt)
            {
                if (w.Id == 0) continue;
                string? grund = PlanerDatenbank.NeuPlanenGrundAus(w.Text);
                var punkt = new MenuItem
                {
                    Header = w.Text, IsCheckable = true,
                    IsChecked = grund == null ? string.Equals(w.Text, jetzt, StringComparison.OrdinalIgnoreCase) : z.ErledigtTipp?.EndsWith(grund) == true
                };
                if (w.Farbe != null) punkt.Background = Farbumwandler.Pinsel(w.Farbe);
                int id = w.Id;
                var werte = grund == null ? new (string, object?)[] { ("status_id", id) } : new (string, object?)[] { ("status_id", id), ("neu_planen_grund", grund) };
                punkt.Click += (_, _) => { Speichern(z, werte, $"Status bei {z.Name}"); geaendert(z.Datum); };
                status.Items.Add(punkt);
            }
        }
        menue.Items.Add(status);

        // Anhänger/Geräte: wie "Geräte zu Fahrzeug" im Plan (braucht ein Fahrzeug)
        var geraete = new MenuItem { Header = "Anhänger/Geräte" };
        AusruestungMenue(z, darf, geraete);
        geraete.SubmenuClosed += (_, _) => geaendert(z.Datum);
        menue.Items.Add(geraete);

        menue.Items.Add(new Separator());
        var zeigen = new MenuItem { Header = "Im Plan zeigen" };
        zeigen.Click += (_, _) => ZumEintrag(z.Datum, z.EinsatzId);   // 1.371 (Wunsch 05.12.2026): zeilengenau, wie im Terminfenster
        menue.Items.Add(zeigen);
        var loeschen = new MenuItem { Header = "Löschen", IsEnabled = darf };
        loeschen.Click += (_, _) => { EintragLoeschen(z); geaendert(z.Datum); };
        menue.Items.Add(loeschen);
        return menue;
    }

    /// <summary>Eckbild unten rechts neu neben die Bildlaufleisten des My-Planers stellen.</summary>
    internal void MyEckbildAnpassen() { if (_sicht == "MyPlaner") MaskottchenSetzen(); }

    /// <summary>Name einer Person aus der gezeigten Woche (für Meldungen), sonst "Nr. id".</summary>
    internal string MyPersonName(int personId) =>
        _alleZeilen.FirstOrDefault(z => z.MitarbeiterId == personId && z.Art == Zeilenart.Person)?.Name ?? $"Nr. {personId}";

    /// <summary>
    /// 1.296 Planungsansicht: die aktiven Fahrzeuge der eigenen Abteilung in Plan-Reihenfolge
    /// (mit Zeitraum "nicht verfügbar"). Dieselbe Liste wie die Auswahl in der Spalte Fahrzeug.
    /// </summary>
    internal List<Auswahlwert> MyFahrzeuge() => _fahrzeuge.Where(f => f.Id > 0 && !f.Fremd && !f.Kopf).ToList();

    /// <summary>
    /// 1.296 Planungsansicht: Termin auf einen Fahrzeugstreifen gezogen = dieses Fahrzeug eintragen
    /// (wie Rechtsklick › Fahrzeug, mit Warnungen und Strg + Z). Rückgabe true = gespeichert.
    /// </summary>
    internal bool MyFahrzeugSetzen(PlanZeile z, int fahrzeugId)
    {
        if (_db == null || z.EinsatzId == null || MyGesperrt(this, z)) return false;
        Speichern(z, new (string, object?)[] { ("fahrzeug_id", fahrzeugId) }, $"Fahrzeug bei {z.Name}");
        return true;
    }

    /// <summary>
    /// 1.294: Termin im My-Planer mit der Maus verschoben oder länger/kürzer gezogen.
    /// tag = neuer Tag (gleiche Person); neueZeit = neuer Text für "Zeit" (null = Zeit bleibt).
    /// Eine Handlung, also ein Strg + Z. Rückgabe true = gespeichert.
    /// VBA-Vergleich: Zeile ausschneiden/einfügen und in derselben Prozedur die Zelle "Zeit" setzen.
    /// </summary>
    internal bool MyVerschieben(PlanZeile z, DateOnly tag, int personId, string? neueZeit, bool zeitAendern)
    {
        if (_db == null || z.EinsatzId is not int id) return false;
        if (MyGesperrt(this, z)) return false;
        if (GesperrtWeilBearbeitet(id, "Verschieben")) return false;
        bool tagNeu = tag != z.Datum;
        // Planungsansicht: auch zu einer anderen Person ziehen (gleicher oder anderer Tag)
        bool personNeu = z.MitarbeiterId != null && personId != z.MitarbeiterId;
        if (!tagNeu && !personNeu && (!zeitAendern || (neueZeit ?? "") == (z.Zeit ?? ""))) return false;
        Handlungsergebnis? e;
        try
        {
            e = HandlungAusfuehren(h =>
            {
                if (tagNeu || personNeu) h.Verschieben(id, z.Version, tag, personId, null);
                // Nach dem Verschieben hat der Eintrag eine neue Version: dann nicht noch einmal prüfen
                if (zeitAendern) h.Aendern(id, tagNeu || personNeu ? null : z.Version, ("zeit", string.IsNullOrWhiteSpace(neueZeit) ? null : neueZeit));
            }, "Der Kalender wird neu geladen, dann bitte noch einmal ziehen.");
        }
        catch (Exception f)
        {
            Meldung.Show(this, "Verschieben hat nicht geklappt (es wurde nichts geändert):\n\n" + Fehlerprotokoll.Verstaendlich(f), "My-Planer",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            NeuLaden();
            return false;
        }
        if (e == null) return false;
        string was = tagNeu ? $"{z.Name}: {Datumshilfe.Anzeige(z.Datum)} → {Datumshilfe.Anzeige(tag)}" : $"{z.Name} ({Datumshilfe.Anzeige(tag)})";
        if (personNeu) was += $" → {MyPersonName(personId)}";
        if (zeitAendern) was += $", Zeit „{neueZeit}“";
        ZustandMerken("My-Planer: " + was, tag, e);
        Statuszeile.Text = "Geändert: " + was + "   (Strg + Z holt es zurück)";
        NeuLaden();
        return true;
    }

    /// <summary>
    /// 1.483 (Wunsch 08.12.2026): Mehrere markierte Termine in der Planungsansicht zusammen verschieben
    /// (anderer Tag und/oder andere Uhrzeit, jeder bleibt bei seinem Mitarbeiter). Alles in EINER Aktion:
    /// entweder alle oder keiner, und ein Strg + Z holt alle zurück.
    /// VBA-Vergleich: mehrere Zeilen auf einmal ausschneiden und einfügen, ein Rückgängig-Schritt.
    /// </summary>
    internal bool MyVerschiebenViele(List<(PlanZeile Z, DateOnly Tag, string? NeueZeit, bool ZeitAendern)> liste)
    {
        if (_db == null) return false;
        var echt = liste.Where(x => x.Z.EinsatzId != null && (x.Tag != x.Z.Datum || (x.ZeitAendern && (x.NeueZeit ?? "") != (x.Z.Zeit ?? "")))).ToList();
        if (echt.Count == 0) return false;
        foreach (var x in echt)
        {
            if (MyGesperrt(this, x.Z)) return false;
            if (GesperrtWeilBearbeitet(x.Z.EinsatzId!.Value, "Verschieben")) return false;
        }
        Handlungsergebnis? e;
        try
        {
            e = HandlungAusfuehren(h =>
            {
                foreach (var (z, tag, neueZeit, zeitAendern) in echt)
                {
                    int id = z.EinsatzId!.Value;
                    bool tagNeu = tag != z.Datum;
                    if (tagNeu) h.Verschieben(id, z.Version, tag, z.MitarbeiterId, null);
                    if (zeitAendern) h.Aendern(id, tagNeu ? null : z.Version, ("zeit", string.IsNullOrWhiteSpace(neueZeit) ? null : neueZeit));
                }
            }, "Der Kalender wird neu geladen, dann bitte noch einmal ziehen.");
        }
        catch (Exception f)
        {
            Meldung.Show(this, "Verschieben hat nicht geklappt (es wurde nichts geändert):\n\n" + Fehlerprotokoll.Verstaendlich(f), "My-Planer",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            NeuLaden();
            return false;
        }
        if (e == null) return false;
        var erster = echt[0];
        string was = $"{echt.Count} Termine" + (erster.Tag != erster.Z.Datum ? $" {Datumshilfe.Anzeige(erster.Z.Datum)} → {Datumshilfe.Anzeige(erster.Tag)}" : $" ({Datumshilfe.Anzeige(erster.Tag)})")
                     + (erster.ZeitAendern ? ", Zeit verschoben" : "");
        ZustandMerken("My-Planer: " + was, erster.Tag, e);
        Statuszeile.Text = "Geändert: " + was + "   (Strg + Z holt alle zurück)";
        NeuLaden();
        return true;
    }

    /// <summary>
    /// 1.494 (Anwender 09.12.2026): Entf in der Planungsansicht. Ein Termin: wie Löschen im Plan (mit Frage).
    /// Mehrere markierte: einmal fragen, alle in EINER Handlung löschen (ein Strg + Z holt alle zurück).
    /// VBA-Vergleich: mehrere Zeilen markieren und Entf, mit einer Sicherheitsabfrage vorher.
    /// </summary>
    internal void MyLoeschen(List<PlanZeile> zeilen, Action<DateOnly> geaendert)
    {
        if (_db == null || zeilen.Count == 0) return;
        if (zeilen.Count == 1) { EintragLoeschen(zeilen[0]); geaendert(zeilen[0].Datum); return; }
        var echt = zeilen.Where(z => z.EinsatzId != null).ToList();
        foreach (var z in echt)
        {
            if (MyGesperrt(this, z)) return;
            if (GesperrtWeilBearbeitet(z.EinsatzId!.Value, "Löschen")) return;
        }
        string liste = string.Join("\n", echt.Take(8).Select(z => $"{Datumshilfe.Anzeige(z.Datum)}  {z.Name}  {z.Taetigkeit}".TrimEnd()))
                       + (echt.Count > 8 ? $"\n… und {echt.Count - 8} weitere" : "");
        if (Meldung.Show(this, $"Diese {echt.Count} Termine löschen?\n\n{liste}\n\n(Mit Strg + Z kannst du das zurücknehmen.)",
                         "Termine löschen?", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Löschen", "Abbrechen" }) != MessageBoxResult.Yes)
            return;
        Handlungsergebnis? e;
        try
        {
            e = HandlungAusfuehren(h => { foreach (var z in echt) h.Loeschen(z.EinsatzId!.Value, z.Version); },
                                   "Der Kalender wird neu geladen, dann bitte noch einmal löschen.");
        }
        catch (Exception f)
        {
            Meldung.Show(this, "Löschen hat nicht geklappt (es wurde nichts gelöscht):\n\n" + Fehlerprotokoll.Verstaendlich(f), "My-Planer",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            NeuLaden();
            return;
        }
        if (e == null) return;
        ZustandMerken($"My-Planer: {echt.Count} Termine gelöscht", echt[0].Datum, e);
        Statuszeile.Text = $"Gelöscht: {echt.Count} Termine   (Strg + Z holt alle zurück)";
        NeuLaden();
        foreach (var tag in echt.Select(z => Datumshilfe.Montag(z.Datum)).Distinct()) geaendert(tag);
    }
}
