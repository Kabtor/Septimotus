// =====================================================================
//  HauptFenster.Modus.cs – Knopf "Modus" unten links, Blindfischmodus
//                           und die untere Leiste bei schmalem Fenster
// =====================================================================
//  Der Knopf "Modus" (links vor den KW-Knöpfen) klappt ein kleines Menü auf:
//    * Me-Modus         nur ich, mein AV und die anderen seiner Gruppe
//    * Listenmodus      der normale Plan
//    * Gruppenmodus     Zugeteilte stehen direkt unter ihrem AV
//    * ABC              alle nach Namen A–Z, nochmal anklicken: Z–A
//    * Blindfisch       Aus, Stufe 1, 2, 3: vergrößert alles, was beim
//                       Zoomen mit dem Mausrad NICHT mitwächst (Leisten
//                       oben und unten, Statuszeile, Menüs, Bildlaufleisten)
//  Gerechnet wird in Plan/Anordnung.cs. Jedes Fenster merkt sich seine
//  Einstellung in planer.ansicht.json.
//
//  Schmales Fenster: Passen unten weniger als 9 KW-Knöpfe hin, werden die
//  Haken (WES, NOR ...) zum Knopf "Anzeigen ▾" mit kleinem Menü. Reicht es
//  dann immer noch nicht, steht auf den KW-Knöpfen nur noch die Zahl.
//  VBA-Vergleich: wie UserForm_Resize, das Steuerelemente umstellt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private Sortierung _sortierung = Sortierung.Liste;
    private bool _abcAbwaerts;     // ABC: false = A–Z, true = Z–A
    private bool _meModus;
    private bool _meMarkierung = true;   // roter Strich unter mir und meinem AV (Rechtsklick › Me-Markierung)
    private int _blindStufe;       // 0 = aus, 1 bis 3
    private bool _kwNurZahl;       // KW-Knöpfe zeigen nur "48" statt "KW 48"
    private bool _hakenImMenue;    // Haken stecken im Menü "Anzeigen ▾"
    private TextBlock? _anzeigenText;   // das Wort "Anzeigen:" vor den Haken (HauptFenster.Ansicht.cs)

    /// <summary>Wie stark der Blindfischmodus vergrößert (Stufe 0 bis 3).</summary>
    private static readonly double[] BlindFaktoren = { 1.0, 1.2, 1.4, 1.65 };
    private double BlindFaktor => BlindFaktoren[Math.Clamp(_blindStufe, 0, 3)];

    /// <summary>Beim Start: was sich dieses Fenster gemerkt hat.</summary>
    private void ModusEinrichten(FensterDaten gemerkt)
    {
        _sortierung = Enum.TryParse<Sortierung>(gemerkt.Sortierung, out var s) ? s : Sortierung.Liste;
        _abcAbwaerts = gemerkt.AbcAbwaerts;
        _meModus = gemerkt.MeModus;
        _sicht = gemerkt.Sicht;   // 1.146
        _sichtArbeitswoche = gemerkt.SichtArbeitswoche;   // 1.544
        _meMarkierung = gemerkt.MeMarkierung;
        MenueMeMarkierung.IsChecked = _meMarkierung;
        _outlookTermine = gemerkt.OutlookTermine;   // 1.161
        MenueOutlook.IsChecked = _outlookTermine;
        _blindStufe = Math.Clamp(gemerkt.Blindfisch, 0, 3);
        _design = KomplettDesigns.Finde(gemerkt.Design)?.Name ?? gemerkt.Design;   // 1.141: alte Namen (z. B. "Robert Reload") umstellen
        _eigen = gemerkt.Eigen;   // Eigene Einstellungen (HauptFenster.EigenesDesign.cs)
        RahmenSetzen(gemerkt.Rahmen ?? _ansicht?.Rahmen, speichern: false);   // 1.106: Rahmen je Fenster
        _kontrast = Math.Clamp(gemerkt.Kontrast, 0, 3);
        DesignAnwenden(_design);   // HauptFenster.Design.cs
        KontrastSetzen(_kontrast); // HauptFenster.Kontrast.cs
        if (_blindStufe > 0) Loaded += (_, _) => BlindfischSetzen(_blindStufe);
        BlindKnoepfeMarkieren();
        Loaded += (_, _) => UntereLeisteAnpassen();
        ModusKnopfBeschriften();
    }

    /// <summary>Die Zeilen, die die Tabelle zeigt: ohne abgehakte Gruppen, im gewählten Modus.</summary>
    private List<PlanZeile> Anzeigezeilen(List<PlanZeile> alle) =>
        RueckmeldungMarkieren(GruppenAbstaende(FremdeFaerben(Anordnung.Anwenden(Sichtbar(alle), _sortierung, _abcAbwaerts, _meModus && _benutzer != null, _benutzer?.Id,
                                                          _meMarkierung))));   // 1.671: Rückmeldung fehlt (HauptFenster.Rueckmeldung.cs)

    /// <summary>1.285: Namen aus anderen Abteilungen (bzw. Einträge dort) in der Fremd-Farbe, kursiv.</summary>
    private List<PlanZeile> FremdeFaerben(List<PlanZeile> zeilen)
    {
        // 1.292 (Wunsch): Orange muss sich vom Zeilenhintergrund abheben (Rahmen "ohne AV" und Fremd-Schrift)
        _zeilenGrund = zeilen.Where(z => z.Art == Zeilenart.Person && z.ZeilenFarbe != null)
                             .GroupBy(z => z.ZeilenFarbe!).OrderByDescending(g => g.Count()).FirstOrDefault()?.Key ?? _zeilenGrund;
        OhneAvFarbeAnpassen();
        if (!zeilen.Any(z => z.NameFremd || z.GruppeFremd)) return zeilen;
        // 1.290 (Wunsch): auch die ID der Person und die ID eines fremden AV in "Gruppe"
        return zeilen.Select(z => z.NameFremd || z.GruppeFremd
            ? z with
            {
                NameSchrift = z.NameFremd ? GutSichtbar(_fremdFarbe, z.NameFarbe ?? z.ZeilenFarbe) : z.NameSchrift, NameKursiv = z.NameKursiv || z.NameFremd,
                IdSchrift = z.NameFremd ? GutSichtbar(_fremdFarbe, z.ZeilenFarbe) : z.IdSchrift, IdKursiv = z.NameFremd,
                GruppeSchrift = z.GruppeFremd ? GutSichtbar(_fremdFarbe, z.ZeilenFarbe) : z.GruppeSchrift, GruppeKursiv = z.GruppeFremd
            }
            : z).ToList();
    }

    /// <summary>
    /// 1.190 (Wunsch, Old Robert): Im Excel war zwischen den Orten, den Steuerern usw. immer eine
    /// schmale Leerzeile. Hier bekommt die letzte Zeile jeder Plangruppe unten einen kleinen Abstand
    /// (Zellvorlage in HauptFenster.xaml, Höhe GruppenAbstand). Nur im Listenmodus, denn nur dort
    /// stehen die Gruppen am Stück. Es entsteht keine echte Zeile, Cursor und Bearbeiten bleiben gleich.
    /// </summary>
    private List<PlanZeile> GruppenAbstaende(List<PlanZeile> zeilen)
    {
        if (Wirksam?.GruppenAbstand is not > 0 || _sortierung != Sortierung.Liste || _sicht != null) return zeilen;
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        for (int i = 0; i < zeilen.Count; i++)
        {
            var z = zeilen[i];
            var n = i + 1 < zeilen.Count ? zeilen[i + 1] : null;
            bool abstand = z.Art != Zeilenart.Tageskopf && n != null && n.Art != Zeilenart.Tageskopf && n.Plangruppe != z.Plangruppe;
            ergebnis.Add(abstand == z.AbstandUnten ? z : z with { AbstandUnten = abstand });
        }
        return ergebnis;
    }

    /// <summary>Rechtsklick › "Me-Markierung": roten Strich unter mir und meinem AV ein-/ausschalten.</summary>
    private void Menue_MeMarkierung(object sender, RoutedEventArgs e)
    {
        _meMarkierung = MenueMeMarkierung.IsChecked;   // IsCheckable: der Klick hat den Haken schon umgestellt
        ModusGeaendert();
    }

    /// <summary>Einer der vier A-Knöpfe im Rechtsklickmenü: Tag = Blindfischstufe 0 bis 3.</summary>
    private void BlindKnopf_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { Tag: string t } || !int.TryParse(t, out int stufe)) return;
        BlindfischSetzen(stufe);
        AnsichtSpeichern();
    }

    /// <summary>Der A-Knopf der aktuellen Stufe ist fett und orange (wie "ausgewählt").</summary>
    private void BlindKnoepfeMarkieren()
    {
        foreach (var k in BlindKnoepfe.Children.OfType<Button>())
        {
            bool aktiv = k.Tag is string t && t == _blindStufe.ToString();
            k.FontWeight = aktiv ? FontWeights.Bold : FontWeights.Normal;
            if (aktiv) k.Foreground = AktivSchrift;
            else k.ClearValue(ForegroundProperty);   // zurück zur Farbe aus dem Stil
        }
    }
    private static Brush AktivSchrift => Rahmenfarben.Pinsel("AktivKnopfSchrift");   // 1.83: aus dem Rahmenstil

    // -----------------------------------------------------------------
    //  Das Menü am Knopf "Modus"
    // -----------------------------------------------------------------
    private void KnopfModus_Click(object sender, RoutedEventArgs e)
    {
        var menue = new ContextMenu { PlacementTarget = KnopfModus, Placement = PlacementMode.Top };
        MenueGroesse(menue);

        MenuItem Punkt(string text, bool an, Action aktion, string? tipp = null, bool erlaubt = true)
        {
            var punkt = new MenuItem { Header = text, IsCheckable = true, IsChecked = an, IsEnabled = erlaubt, ToolTip = tipp };
            if (tipp != null) ToolTipService.SetShowOnDisabled(punkt, true);
            punkt.Click += (_, _) => aktion();
            menue.Items.Add(punkt);
            return punkt;
        }

        Punkt("Listenmodus", _sicht == null && _sortierung == Sortierung.Liste, () => { _sicht = null; _sortierung = Sortierung.Liste; ModusGeaendert(); },
              "Der normale Plan: Standorte und Gruppen in fester Reihenfolge");
        Punkt("Gruppenmodus", _sicht == null && _sortierung == Sortierung.Gruppen, () => { _sicht = null; _sortierung = Sortierung.Gruppen; ModusGeaendert(); },
              "Wer einem AV zugeteilt ist, steht direkt unter seinem AV");
        string abc = _sortierung == Sortierung.Abc && !_abcAbwaerts ? "ABC (jetzt A–Z, nochmal: Z–A)"
                   : _sortierung == Sortierung.Abc ? "ABC (jetzt Z–A, nochmal: A–Z)" : "ABC (A–Z)";
        Punkt(abc, _sicht == null && _sortierung == Sortierung.Abc, () =>
        {
            _sicht = null;
            // Schon ABC: Richtung umdrehen. Sonst mit A–Z anfangen.
            _abcAbwaerts = _sortierung == Sortierung.Abc && !_abcAbwaerts;
            _sortierung = Sortierung.Abc;
            ModusGeaendert();
        }, "Alle Personen eines Tages nach Namen sortiert");

        // 1.146 (Wunsch): andere Darstellungen zum Ausprobieren (HauptFenster.Sichten.cs), nur ansehen
        menue.Items.Add(new Separator());
        // 1.294 (Wunsch): My-Planer (Kalender wie Outlook) als Modus, über Horizontal
        var my = Punkt("My-Planer", _sicht == "MyPlaner", () => SichtSetzen(_sicht == "MyPlaner" ? null : "MyPlaner"),
                       MyPlanerMoeglich ? "Meine Termine als Kalender: Monat, Woche, Tag; Termine ziehen, länger/kürzer ziehen"
                                        : "Geht nur, wenn dein Windows-Benutzer einem Mitarbeiter zugeordnet ist",
                       erlaubt: MyPlanerMoeglich);
        my.FontWeight = FontWeights.SemiBold;
        Punkt("Horizontal: Tage nebeneinander (beta)", _sicht == "Horizontal", () => SichtSetzen(_sicht == "Horizontal" ? null : "Horizontal"),
              "Tage nebeneinander, darunter die Teams (AV und Zugeteilte), wie das Excel-Planer einer anderen Abteilung");
        Punkt("Personen-Woche (beta)", _sicht == "Personen", () => SichtSetzen(_sicht == "Personen" ? null : "Personen"),
              "Jede Person eine Zeile, die Tage als Spalten: wer macht die ganze Woche was");
        Punkt("Fahrzeug-Woche (beta)", _sicht == "Fahrzeuge", () => SichtSetzen(_sicht == "Fahrzeuge" ? null : "Fahrzeuge"),
              "Jedes Fahrzeug eine Zeile: wer hat es an welchem Tag");

        // Me-Modus ist ein Filter, kein eigener Modus: als Haken unter den Ansichten.
        // Er wirkt in Liste, Gruppen und den Sichten. Blindfisch steht im Rechtsklickmenü (A-Knöpfe).
        menue.Items.Add(new Separator());
        var me = Punkt("Me-Modus – nur meine Gruppe", _meModus, () => { _meModus = !_meModus; ModusGeaendert(); },
                       _benutzer == null
                           ? "Geht nur, wenn dein Windows-Benutzer einem Mitarbeiter zugeordnet ist"
                           : "Nur du, dein AV und die anderen, die ihm zugeteilt sind (je Tag)",
                       erlaubt: _benutzer != null);
        me.FontWeight = FontWeights.SemiBold;

        menue.IsOpen = true;
    }

    /// <summary>Modus umgeschaltet: neu anordnen, Knopf beschriften, merken.</summary>
    private void ModusGeaendert()
    {
        ModusKnopfBeschriften();
        AnsichtSpeichern();
        Plan.CommitEdit();
        NeuLaden(weitersagen: false);   // nur die Ansicht ändert sich, nicht die Daten
    }

    private void ModusKnopfBeschriften()
    {
        string text = _sortierung switch
        {
            Sortierung.Gruppen => "Gruppen",
            Sortierung.Abc => _abcAbwaerts ? "Z–A" : "A–Z",
            _ => "Liste"
        };
        if (SichtName is { } sn) text = _sicht == "MyPlaner" ? sn : sn + " (beta)";   // 1.146
        if (_meModus && _benutzer != null) text += " 👤";   // Me-Modus an: Personen-Zeichen statt eigenem Knopf
        KnopfModus.Content = text + " ▾";
    }

    // -----------------------------------------------------------------
    //  Blindfischmodus
    // -----------------------------------------------------------------
    /// <summary>Listenfenster, die mit dem Blindfisch dieses Planerfensters wachsen (offen und von diesem Fenster).</summary>
    private readonly List<Window> _blindListenfenster = new();

    /// <summary>
    /// Ein großes Listenfenster an den Blindfisch dieses Planerfensters hängen: gleich auf die
    /// aktuelle Stufe bringen und bei jeder Änderung der Stufe mitziehen.
    /// </summary>
    internal void BlindfischListenfensterAnmelden(Window fenster)
    {
        if (_blindListenfenster.Contains(fenster)) return;
        _blindListenfenster.Add(fenster);
        fenster.Closed += (_, _) => _blindListenfenster.Remove(fenster);
        // gemerkten eigenen Zoom dieser Fenster-Art übernehmen (1.703)
        if (fenster.Resources[EigenerZoomSchluessel] is not double && GemerkteZooms().TryGetValue(ZoomArt(fenster), out var gemerkt))
            fenster.Resources[EigenerZoomSchluessel] = Math.Clamp(gemerkt, 0.5, 3.0);
        void Anwenden() => FensterGroesse.GanzSkalieren(fenster, BlindFaktor * EigenerZoom(fenster));
        if (fenster.Content != null && fenster.IsLoaded) Anwenden();
        else fenster.Loaded += (_, _) => Anwenden();

        // 1.696 (Anwender 25.12.2026): Strg + Mausrad zoomt nur DIESES Fenster. Es startet in der Stufe des
        // Blindfischs, Strg + Mausrad stellt es feiner (je Raste 10 %), Strg + Rad-Klick zurück auf die Stufe.
        // Steht die Maus über einer Liste mit eigener Lupe (z. B. im Auftragspool), zoomt die Liste wie bisher.
        // VBA-Vergleich: ActiveWindow.Zoom nur für dieses Fenster.
        fenster.PreviewMouseWheel += (_, e) =>
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) == 0 || e.Handled || HatEigeneLupe(e.OriginalSource as DependencyObject)) return;
            e.Handled = true;
            double neu = Math.Round((EigenerZoom(fenster) + Math.Sign(e.Delta) * 0.1) * 10) / 10;
            fenster.Resources[EigenerZoomSchluessel] = Math.Clamp(neu, 0.5, 3.0);
            ZoomMerken(fenster);
            Anwenden();
        };
        fenster.PreviewMouseDown += (_, e) =>
        {
            if (e.ChangedButton != MouseButton.Middle || (Keyboard.Modifiers & ModifierKeys.Control) == 0 || HatEigeneLupe(e.OriginalSource as DependencyObject)) return;
            e.Handled = true;
            fenster.Resources[EigenerZoomSchluessel] = 1.0;
            ZoomMerken(fenster);
            Anwenden();
        };
    }

    // 1.703 (Anwender 26.12.2026: „die Zoomgrößen bleiben nicht gespeichert … sonst wäre das schön“):
    // eigener Zoom je Fenster-Art in fenster_zoom.json auf diesem PC (wie VBA SaveSetting je UserForm).
    private static Dictionary<string, double>? _gemerkteZooms;
    private static string ZoomDatei => System.IO.Path.Combine(Daten.Fehlerprotokoll.Ordner, "fenster_zoom.json");
    private static string ZoomArt(Window fenster) => fenster.GetType().FullName ?? fenster.GetType().Name;

    private static Dictionary<string, double> GemerkteZooms()
    {
        if (_gemerkteZooms != null) return _gemerkteZooms;
        try
        {
            _gemerkteZooms = System.IO.File.Exists(ZoomDatei)
                ? System.Text.Json.JsonSerializer.Deserialize<Dictionary<string, double>>(System.IO.File.ReadAllText(ZoomDatei)) ?? new()
                : new();
        }
        catch (Exception) { _gemerkteZooms = new(); }
        return _gemerkteZooms;
    }

    private static void ZoomMerken(Window fenster)
    {
        try
        {
            var alle = GemerkteZooms();
            double z = EigenerZoom(fenster);
            if (Math.Abs(z - 1) < 0.001) alle.Remove(ZoomArt(fenster)); else alle[ZoomArt(fenster)] = z;
            System.IO.File.WriteAllText(ZoomDatei, System.Text.Json.JsonSerializer.Serialize(alle));
        }
        catch (Exception f) { Daten.Fehlerprotokoll.Schreiben("Fenster-Zoom merken", f); }
    }

    private const string EigenerZoomSchluessel = "EigenerZoom";

    /// <summary>Eigener Zoom eines Listenfensters (1 = genau die Blindfisch-Stufe).</summary>
    private static double EigenerZoom(Window fenster) => fenster.Resources[EigenerZoomSchluessel] is double z ? z : 1.0;

    /// <summary>Liegt das Element in einer Liste mit eigener Lupe (ListeZoomEinrichten)?</summary>
    private static bool HatEigeneLupe(DependencyObject? d)
    {
        for (; d != null; d = d is Visual or System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            if (d is FrameworkElement fe && _lupen.TryGetValue(fe, out _)) return true;
        return false;
    }

    /// <summary>Alle Listen mit eigener Lupe (schwach gemerkt, verschwinden mit ihrem Fenster).</summary>
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<FrameworkElement, object> _lupen = new();

    private IEnumerable<Window> BlindfischListenfenster() => _blindListenfenster.Where(f => f.IsVisible).ToList();

    private void BlindfischSetzen(int stufe)
    {
        _blindStufe = Math.Clamp(stufe, 0, 3);
        BlindKnoepfeMarkieren();
        // Offene Nebenfenster (Suchen, Serie, Urlaub) wachsen gleich mit
        foreach (var nebenfenster in new Window?[] { _suchFenster, _serienFenster, _urlaubFenster })
            if (nebenfenster is { IsVisible: true }) FensterGroesse.Umstellen(nebenfenster, BlindFaktor);
        // Große Listenfenster (Auftragspool, Aufmaße aus dem Plugin) werden ganz mitvergrößert
        foreach (var listenfenster in BlindfischListenfenster())
            FensterGroesse.GanzSkalieren(listenfenster, BlindFaktor * EigenerZoom(listenfenster));
        if (_suchFenster is { IsVisible: true } suche)
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, suche.ListeEinpassen);
        var gross = _blindStufe == 0 ? Transform.Identity : new ScaleTransform(BlindFaktor, BlindFaktor);
        LeisteObenRahmen.LayoutTransform = gross;
        LeisteUntenRahmen.LayoutTransform = gross;
        Statusleiste.LayoutTransform = gross;
        _myPlaner?.LeisteZoomen();
        if (Plan.ContextMenu != null) MenueGroesse(Plan.ContextMenu);
        HinweisZoomSetzen();
        SetzeZoom(_zoomProzent);   // Bildlaufleisten neu (sie bekommen den Faktor mit)
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () =>
        {
            LeisteAnpassen();
            UntereLeisteAnpassen();
            FuellerAnpassen();
        });
    }

    /// <summary>
    /// Hinweise (Tooltips) gibt es nur einmal fürs ganze Programm, darum gilt die Stufe
    /// des Fensters, das gerade vorne ist (auch beim Wechsel zwischen Fenstern).
    /// Jedes Mal eine neue ScaleTransform, weil eine Ressource sonst eingefroren sein kann.
    /// </summary>
    private void HinweisZoomSetzen()
    {
        if (Application.Current is not { } app) return;
        app.Resources["HinweisZoom"] = _blindStufe == 0 ? Transform.Identity : new ScaleTransform(BlindFaktor, BlindFaktor);
    }

    /// <summary>Ein Menü im Blindfischmodus größer zeichnen (bei Stufe 0 normal).</summary>
    private void MenueGroesse(ContextMenu menue) =>
        menue.LayoutTransform = _blindStufe == 0 ? Transform.Identity : new ScaleTransform(BlindFaktor, BlindFaktor);

    // -----------------------------------------------------------------
    //  Untere Leiste bei schmalem Fenster
    // -----------------------------------------------------------------
    private void LeisteUnten_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (e.WidthChanged) UntereLeisteAnpassen();
    }

    private void KnopfAnzeigen_Click(object sender, RoutedEventArgs e) => AnzeigenPopup.IsOpen = !AnzeigenPopup.IsOpen;

    /// <summary>Wie viele KW-Knöpfe passen? Unter 9: Haken ins Menü, notfalls nur die KW-Zahl.</summary>
    private void UntereLeisteAnpassen()
    {
        if (!IsLoaded || LeisteUnten.ActualWidth <= 0) return;

        // Breite der Haken, wenn sie in der Leiste stehen (gemessen, wo sie gerade sind)
        double hakenBreite = HakenBreite();
        double rest = LeisteUnten.ActualWidth - Breite(KnopfEinstellungen) - Breite(KnopfModus) - 16;
        double kwVoll = KwKnopfBreite("KW 52");

        bool insMenue = rest - hakenBreite < 9 * kwVoll;
        double fuerKw = insMenue ? rest - Breite(KnopfAnzeigen, 110) : rest - hakenBreite;
        bool nurZahl = fuerKw < 9 * kwVoll;   // bei noch weniger Platz werden es weniger KWs (KwKnoepfeKuerzen)

        HakenUmstellen(insMenue);
        if (nurZahl != _kwNurZahl)
        {
            _kwNurZahl = nurZahl;
            if (_db != null && _angezeigterMontag != default) KwLeisteAufbauen(_angezeigterMontag);
        }
    }

    /// <summary>Breite eines Elements mit Rand (oder ein Schätzwert, solange es nicht zu sehen ist).</summary>
    private static double Breite(FrameworkElement element, double schaetzung = 0)
    {
        if (element.Visibility != Visibility.Visible)
        {
            if (schaetzung > 0) return schaetzung;
            element.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            return element.DesiredSize.Width;
        }
        return element.ActualWidth + element.Margin.Left + element.Margin.Right;
    }

    /// <summary>So breit wären die Haken nebeneinander in der Leiste.</summary>
    private double HakenBreite()
    {
        double summe = GruppenFilter.Margin.Left;
        foreach (var kind in GruppenFilter.Children.Cast<UIElement>().Concat(AnzeigenListe.Children.Cast<UIElement>()))
        {
            if (kind is not FrameworkElement fe) continue;
            fe.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            // Im Menü stehen die Haken untereinander mit anderem Rand: mit dem Leisten-Rand rechnen
            summe += fe.DesiredSize.Width - fe.Margin.Left - fe.Margin.Right + (fe == _anzeigenText ? 8 : 12);
        }
        if (_anzeigenText != null && _anzeigenText.Parent == null) summe += 70;   // "Anzeigen:" (steckt gerade nirgends)
        return summe;
    }

    private double KwKnopfBreite(string text, double minBreite = 56)
    {
        var probe = new Button { Content = text, Style = (Style)FindResource("KwKnopf"), MinWidth = minBreite };
        probe.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        return probe.DesiredSize.Width;   // DesiredSize enthält den Rand (Margin) schon
    }

    /// <summary>Haken zwischen Leiste und Menü "Anzeigen ▾" umziehen.</summary>
    private void HakenUmstellen(bool insMenue)
    {
        if (insMenue == _hakenImMenue) return;
        _hakenImMenue = insMenue;
        var von = insMenue ? GruppenFilter : AnzeigenListe;
        var nach = insMenue ? AnzeigenListe : GruppenFilter;
        var kinder = von.Children.Cast<UIElement>().ToList();
        von.Children.Clear();
        foreach (var kind in kinder)
        {
            // Das Wort "Anzeigen:" braucht es im Menü nicht (der Knopf heißt ja so), es kommt unten zurück
            if (kind == _anzeigenText) continue;
            if (kind is FrameworkElement fe)
                fe.Margin = insMenue ? new Thickness(0, 3, 0, 3) : new Thickness(0, 0, fe is CheckBox { Content: "Alle" } ? 16 : 12, 0);
            nach.Children.Add(kind);
        }
        if (!insMenue && _anzeigenText != null && _anzeigenText.Parent == null) GruppenFilter.Children.Insert(0, _anzeigenText);
        GruppenFilter.Visibility = insMenue ? Visibility.Collapsed : Visibility.Visible;
        KnopfAnzeigen.Visibility = insMenue ? Visibility.Visible : Visibility.Collapsed;
        if (!insMenue) AnzeigenPopup.IsOpen = false;
    }
}
