// =====================================================================
//  HauptFenster.Menueband.cs – Menüband wie im Excel (Design "Old Robert")
// =====================================================================
//  Wunsch (30.11.2026): Im Old Robert zwischen den Knöpfen oben und
//  dem Plan ein Band wie im Excel, mit Knöpfen für die Textgestaltung,
//  dem, was im Rechtsklickmenü liegt, und den Modus-Funktionen.
//
//  Aufbau wie das Excel-Menüband im dunklen Office-Design:
//    - oben die Reiter "Start" und "Ansicht" (aktiver Reiter mit grünem Strich)
//    - darunter eine hellgraue Fläche mit Gruppen, unter jeder Gruppe ihr Name
//    - rechts ein Pfeil zum Einklappen (wie Strg + F1 im Excel),
//      Doppelklick auf einen Reiter klappt auch ein/aus
//
//  Die Knöpfe rufen genau dieselben Befehle auf wie das Rechtsklickmenü
//  und der Modus-Knopf. Es gibt keine neue Logik, nur einen zweiten Weg.
//  Gilt für die markierten Zellen bzw. die Zeile mit dem Cursor.
//
//  VBA-Vergleich: wie eine eigene Registerkarte per customUI.xml, deren
//  onAction-Makros dieselben Subs aufrufen wie das Kontextmenü.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // Farben wie das Excel (dunkles Office, gemessen am Screenshot vom 30.11.2026)
    private static readonly Brush BandReiterFlaeche = Farbumwandler.Pinsel("#525252")!;
    private static readonly Brush BandFlaeche = Farbumwandler.Pinsel("#BDBDBD")!;
    private static readonly Brush BandSchrift = Farbumwandler.Pinsel("#1F1F1F")!;
    private static readonly Brush BandGruppenName = Farbumwandler.Pinsel("#303030")!;
    private static readonly Brush BandTrenner = Farbumwandler.Pinsel("#9A9A9A")!;
    private static readonly Brush BandReiterStrich = Farbumwandler.Pinsel("#A0D8B9")!;
    private static readonly FontFamily BandSymbole = new("Segoe Fluent Icons, Segoe MDL2 Assets");

    private bool _bandGebaut;
    private bool _bandEingeklappt;
    private string _bandReiter = "Start";
    private readonly Dictionary<string, FrameworkElement> _bandSeiten = new();
    private readonly Dictionary<string, (TextBlock Text, Rectangle Strich)> _bandReiterTeile = new();
    private Border? _bandKoerper;
    private TextBlock? _bandPfeil;

    // Knöpfe, deren Zustand sich mit der Zeile oder dem Modus ändert
    private readonly List<ButtonBase> _bandBearbeiten = new();   // nur wenn die Zeile bearbeitbar ist
    private ButtonBase? _bandLink, _bandLoeschen, _bandWeitere, _bandSkill, _bandSerie, _bandSerieAendern, _bandSerieEntfernen;
    private ToggleButton? _bandMe, _bandListe, _bandGruppen, _bandAbc, _bandHorizontal, _bandPersonen, _bandFahrzeuge, _bandMyPlaner,
                          _bandMeMarkierung, _bandOutlook;
    private readonly List<ToggleButton> _bandBlind = new(), _bandKontrast = new();
    private readonly List<FrameworkElement> _bandBearbeitenFelder = new();
    private TextBlock? _bandSchriftName, _bandGroesseText;
    private Border? _bandGroesseFeld;
    private Rectangle? _bandFarbBalken;
    private string _bandFarbe = "#FF0000";          // zuletzt gewählte Schriftfarbe (wie im Excel anfangs Rot)
    private ToggleButton? _bandPinsel;
    private Rectangle? _bandFuellBalken;
    private Button? _bandFuellPfeil;
    private string _bandFuellung = "#FFFF00";        // zuletzt gewählte Füllfarbe (wie im Excel anfangs Gelb)
    private Hervorhebung? _formatPinsel;             // "Format übertragen": gemerkte Hervorhebung

    /// <summary>Menüband zeigen oder verstecken, je nach Design (aufgerufen beim Design-Wechsel).</summary>
    private void MenuebandSetzen()
    {
        // Wunsch 04.12.2026: im My-Planer kein nachgebautes Excel-Menüband (der Kalender ist kein Excel-Blatt)
        bool an = Wirksam?.Menueband == true && _sicht != "MyPlaner";
        if (an && !_bandGebaut) MenuebandBauen();
        Menueband.Visibility = an ? Visibility.Visible : Visibility.Collapsed;
        if (an) BandAktualisieren();
    }

    // -----------------------------------------------------------------
    //  Aufbau
    // -----------------------------------------------------------------
    private void MenuebandBauen()
    {
        _bandGebaut = true;

        // Reiterzeile
        var reiter = new DockPanel { Margin = new Thickness(6, 2, 6, 0), LastChildFill = false };
        _bandPfeil = new TextBlock
        {
            Text = "", FontFamily = BandSymbole, FontSize = 11, Foreground = Brushes.White,
            Margin = new Thickness(8, 0, 4, 0), VerticalAlignment = VerticalAlignment.Center, Cursor = Cursors.Hand,
            ToolTip = "Menüband einklappen (wie Strg + F1 im Excel). Doppelklick auf einen Reiter geht auch."
        };
        _bandPfeil.MouseLeftButtonUp += (_, _) => BandEinklappen(!_bandEingeklappt);
        DockPanel.SetDock(_bandPfeil, Dock.Right);
        reiter.Children.Add(_bandPfeil);
        reiter.Children.Add(BandReiter("Start"));   // 1.191: alles auf einer Seite (Wunsch), Reiter nur für den Excel-Look

        // Fläche mit den Gruppen
        _bandSeiten["Start"] = BandSeite(StartGruppen().Concat(AnsichtGruppen()).ToList());
        var seiten = new Grid();
        foreach (var s in _bandSeiten.Values) seiten.Children.Add(s);
        _bandKoerper = new Border
        {
            Background = BandFlaeche, CornerRadius = new CornerRadius(6), Margin = new Thickness(4, 2, 4, 5),
            Padding = new Thickness(4, 3, 4, 1), Child = seiten
        };

        var ganz = new DockPanel();
        DockPanel.SetDock(reiter, Dock.Top);
        ganz.Children.Add(reiter);
        ganz.Children.Add(_bandKoerper);
        Menueband.Background = BandReiterFlaeche;
        Menueband.Child = ganz;
        ReiterWaehlen(_bandReiter);
    }

    private FrameworkElement BandReiter(string name)
    {
        var text = new TextBlock { Text = name, Foreground = Brushes.White, FontSize = 13, Margin = new Thickness(8, 3, 8, 1) };
        var strich = new Rectangle { Height = 2, Fill = BandReiterStrich, Margin = new Thickness(8, 0, 8, 0), RadiusX = 1, RadiusY = 1 };
        var teil = new StackPanel { Cursor = Cursors.Hand, Background = Brushes.Transparent };
        teil.Children.Add(text);
        teil.Children.Add(strich);
        teil.MouseLeftButtonDown += (_, e) =>
        {
            if (e.ClickCount == 2) { BandEinklappen(!_bandEingeklappt); return; }
            ReiterWaehlen(name);
            if (_bandEingeklappt) BandEinklappen(false);
        };
        _bandReiterTeile[name] = (text, strich);
        DockPanel.SetDock(teil, Dock.Left);
        return teil;
    }

    private void ReiterWaehlen(string name)
    {
        _bandReiter = name;
        foreach (var (n, seite) in _bandSeiten) seite.Visibility = n == name ? Visibility.Visible : Visibility.Collapsed;
        foreach (var (n, (text, strich)) in _bandReiterTeile)
        {
            text.FontWeight = n == name ? FontWeights.SemiBold : FontWeights.Normal;
            strich.Visibility = n == name ? Visibility.Visible : Visibility.Hidden;
        }
    }

    private void BandEinklappen(bool ein)
    {
        _bandEingeklappt = ein;
        if (_bandKoerper != null) _bandKoerper.Visibility = ein ? Visibility.Collapsed : Visibility.Visible;
        if (_bandPfeil != null)
        {
            _bandPfeil.Text = ein ? "" : "";   // Pfeil runter = ausklappen, hoch = einklappen
            _bandPfeil.ToolTip = ein ? "Menüband wieder zeigen" : "Menüband einklappen (wie Strg + F1 im Excel)";
        }
    }

    /// <summary>Eine Seite: Gruppen nebeneinander, dazwischen ein feiner senkrechter Strich.</summary>
    private static FrameworkElement BandSeite(IEnumerable<FrameworkElement> gruppen)
    {
        var reihe = new StackPanel { Orientation = Orientation.Horizontal };
        bool erste = true;
        foreach (var g in gruppen)
        {
            if (!erste) reihe.Children.Add(new Rectangle { Width = 1, Fill = BandTrenner, Margin = new Thickness(4, 4, 4, 4) });
            erste = false;
            reihe.Children.Add(g);
        }
        // Bei schmalem Fenster seitlich scrollen statt abschneiden
        return new ScrollViewer
        {
            Content = reihe, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false
        };
    }

    /// <summary>Eine Gruppe: oben der Inhalt, unten der Name (wie "Schriftart" im Excel).</summary>
    private static FrameworkElement BandGruppe(string name, UIElement inhalt)
    {
        var g = new Grid { MinHeight = 82 };
        g.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        if (inhalt is FrameworkElement fe) fe.VerticalAlignment = VerticalAlignment.Center;
        g.Children.Add(inhalt);
        var titel = new TextBlock
        {
            Text = name, Foreground = BandGruppenName, HorizontalAlignment = HorizontalAlignment.Center,
            Margin = new Thickness(4, 2, 4, 1)
        };
        Grid.SetRow(titel, 1);
        g.Children.Add(titel);
        return g;
    }

    private static StackPanel Spalte(params UIElement[] teile)
    {
        var s = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
        foreach (var t in teile) s.Children.Add(t);
        return s;
    }

    private static StackPanel Reihe(params UIElement[] teile)
    {
        var s = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        foreach (var t in teile) s.Children.Add(t);
        return s;
    }

    // ---- Knopf-Bausteine ---------------------------------------------

    private T Knopf<T>(T k, object inhalt, string tipp, Action aktion) where T : ButtonBase
    {
        k.Style = (Style)FindResource("BandKnopf");
        k.Content = inhalt;
        k.ToolTip = tipp;
        k.Foreground = BandSchrift;
        k.Click += (_, _) =>
        {
            try { aktion(); }
            catch (Exception fehler) { StatusFehler("Das hat nicht geklappt. " + Fehlertext.Grund(fehler), fehler, "Menüband"); }   // 1.723 (Punkt 11)
            BandAktualisieren();   // Umschalter zeigen den echten Zustand (nicht nur "angeklickt")
        };
        return k;
    }

    /// <summary>Großer Knopf: Symbol oben, Text darunter (wie "Einfügen" im Excel).</summary>
    private Button GrosserKnopf(string symbol, string text, string tipp, Action aktion)
    {
        var inhalt = Spalte(
            new TextBlock { Text = symbol, FontFamily = BandSymbole, FontSize = 22, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 2, 0, 3) },
            new TextBlock { Text = text, TextAlignment = TextAlignment.Center });   // 1.191: nie umbrechen
        var k = Knopf(new Button(), inhalt, tipp, aktion);
        k.HorizontalContentAlignment = HorizontalAlignment.Center;
        k.MinWidth = 50;
        k.Padding = new Thickness(4, 2, 4, 2);
        return k;
    }

    /// <summary>Kleiner Knopf: Symbol links, Text rechts (wie "Kopieren" im Excel).</summary>
    private T KleinerKnopf<T>(T k, string symbol, string text, string tipp, Action aktion) where T : ButtonBase
    {
        var inhalt = Reihe(
            new TextBlock { Text = symbol, FontFamily = BandSymbole, FontSize = 14, Width = 18, VerticalAlignment = VerticalAlignment.Center },
            new TextBlock { Text = text, Margin = new Thickness(4, 0, 2, 0), VerticalAlignment = VerticalAlignment.Center });
        return Knopf(k, inhalt, tipp, aktion);
    }

    /// <summary>Quadratischer Knopf mit einem Zeichen (F, K, U, A+ ...).</summary>
    private Button ZeichenKnopf(UIElement inhalt, string tipp, Action aktion)
    {
        var k = Knopf(new Button(), inhalt, tipp, aktion);
        k.Width = 28; k.Height = 26;
        k.Padding = new Thickness(0);
        k.HorizontalContentAlignment = HorizontalAlignment.Center;
        return k;
    }

    private static TextBlock Zeichen(string text, double groesse = 14, FontWeight? gewicht = null, FontStyle? stil = null,
                                     TextDecorationCollection? deko = null, FontFamily? schrift = null) =>
        new()
        {
            Text = text, FontSize = groesse, FontWeight = gewicht ?? FontWeights.Normal, FontStyle = stil ?? FontStyles.Normal,
            TextDecorations = deko, FontFamily = schrift ?? new FontFamily("Calibri"), HorizontalAlignment = HorizontalAlignment.Center
        };

    // -----------------------------------------------------------------
    //  Reiter "Start": Rückgängig, Schriftart, Eintrag, Serie, Suchen
    // -----------------------------------------------------------------
    private IEnumerable<FrameworkElement> StartGruppen()
    {
        // Zwischenablage wie ganz links im Excel (1.191): Einfügen groß, daneben Ausschneiden, Kopieren, Format übertragen
        var einfuegen = GrosserKnopf("\uE77F", "Einfügen", "Einfügen in die aktuelle Zelle (Strg + V)", Einfuegen);
        var ausschneiden = KleinerKnopf(new Button(), "\uE8C6", "Ausschneiden", "Ausschneiden: markierte Zellen kopieren und leeren",
                                        () => { if (Kopieren()) MarkierteZellenLeeren(); });
        var kopieren = KleinerKnopf(new Button(), "\uE8C8", "Kopieren", "Markierte Zellen kopieren (Strg + C), auch nach Excel", () => Kopieren());
        _bandPinsel = KleinerKnopf(new ToggleButton(), "\uE771", "Format übertragen",
                                   "Hervorhebung (fett, Farbe, Größe ...) der aktuellen Zelle merken, dann die Zielzellen anklicken oder markieren", FormatPinselUmschalten);
        _bandBearbeiten.Add(einfuegen);
        _bandBearbeiten.Add(ausschneiden);
        _bandBearbeiten.Add(_bandPinsel);
        yield return BandGruppe("Zwischenablage", Reihe(einfuegen, Spalte(ausschneiden, kopieren, _bandPinsel)));

        // 1.192 (Wunsch): Rückgängig/Wiederholen nicht im Band (stehen oben links in der Leiste)

        // Schriftart wie das klassische Feld im Excel (1.191):
        //   oben  [Calibri ▾] [14 ▾] [A˄] [A˅]
        //   unten [F] [K] [U]  |  [A Schriftfarbe ▾]  |  [Hervorhebung entfernen]
        // Wirkt auf alle markierten Zellen mit Eintrag. Die Schriftart selbst gilt für den ganzen Plan
        // (aus dem Design), darum ist das Feld nur zum Ansehen; die Größe gilt je Zelle.
        _bandSchriftName = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(5, 0, 0, 0) };
        var schriftFeld = Feld(_bandSchriftName, 118, "Schriftart des Plans (kommt aus dem Design, Ansicht › Designs …)", null);
        _bandGroesseText = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(5, 0, 0, 0) };
        _bandGroesseFeld = Feld(_bandGroesseText, 50, "Schriftgröße der markierten Zellen", GroessenMenue);
        var groesser = ZeichenKnopf(Zeichen("A˄", 15), "Schrift größer (Strg + Umschalt + .)", () => GroesseAendern(+2));
        var kleiner = ZeichenKnopf(Zeichen("A˅", 13), "Schrift kleiner (Strg + Umschalt + ,)", () => GroesseAendern(-2));
        var fett = ZeichenKnopf(Zeichen("F", 15, FontWeights.Bold), "Fett (Strg + Umschalt + F)", FettUmschalten);
        var kursiv = ZeichenKnopf(Zeichen("K", 15, stil: FontStyles.Italic), "Kursiv (Strg + Umschalt + K)", KursivUmschalten);
        var unter = ZeichenKnopf(Zeichen("U", 15, deko: TextDecorations.Underline), "Unterstrichen (Strg + Umschalt + U)", UnterstrichenUmschalten);
        // Schriftfarbe: Hauptteil nimmt die zuletzt gewählte Farbe, der Pfeil öffnet die Farben (wie im Excel)
        _bandFarbBalken = new Rectangle { Width = 16, Height = 4, Fill = Farbumwandler.Pinsel(_bandFarbe), Margin = new Thickness(0, -1, 0, 0) };
        var farbe = ZeichenKnopf(Spalte(Zeichen("A", 14, FontWeights.SemiBold), _bandFarbBalken), "Schriftfarbe", () => SchriftfarbeSetzen(_bandFarbe));
        var farbPfeil = ZeichenKnopf(Zeichen("", 8, schrift: BandSymbole), "Schriftfarbe wählen", () => { });
        farbPfeil.Width = 14;
        farbPfeil.Click += (_, _) => FarbMenue(farbPfeil);
        var entfernen = ZeichenKnopf(Zeichen("", 14, schrift: BandSymbole), "Hervorhebung entfernen", () => Format_Entfernen(this, new RoutedEventArgs()));
        // Füllfarbe (1.191): Eimer mit Farbbalken, Pfeil öffnet die Farben, wie im Excel (Standard Gelb)
        _bandFuellBalken = new Rectangle { Width = 16, Height = 4, Fill = Farbumwandler.Pinsel(_bandFuellung), Margin = new Thickness(0, 0, 0, 0) };
        var fuellen = ZeichenKnopf(Spalte(Zeichen("\uE7E6", 13, schrift: BandSymbole), _bandFuellBalken), "Füllfarbe", () => FuellfarbeSetzen(_bandFuellung));
        var fuellPfeil = ZeichenKnopf(Zeichen("\uE70D", 8, schrift: BandSymbole), "Füllfarbe wählen", () => FuellMenue(_bandFuellPfeil!));
        fuellPfeil.Width = 14;
        _bandFuellPfeil = fuellPfeil;
        foreach (var k in new ButtonBase[] { groesser, kleiner, fett, kursiv, unter, fuellen, fuellPfeil, farbe, farbPfeil, entfernen }) _bandBearbeiten.Add(k);
        _bandBearbeitenFelder.Add(_bandGroesseFeld);
        Rectangle Strich() => new() { Width = 1, Height = 18, Fill = BandTrenner, Margin = new Thickness(5, 0, 5, 0) };
        var oben = Reihe(schriftFeld, _bandGroesseFeld, groesser, kleiner);
        var unten = Reihe(fett, kursiv, unter, Strich(), fuellen, fuellPfeil, farbe, farbPfeil, Strich(), entfernen);
        unten.Margin = new Thickness(0, 4, 0, 0);
        yield return BandGruppe("Schriftart", Spalte(oben, unten));

        // Serie (1.192: vor Eintrag, dann steht sie über dem Knopf "Serie" in der Leiste)
        _bandSerie = GrosserKnopf("", "Serien-\ntermin", "Serientermin eintragen (Strg + S)", () => SerieEintragen(ZeileAmCursor));
        _bandSerieAendern = KleinerKnopf(new Button(), "", "Serie ändern …", "Serie dieses Eintrags ändern", () =>
        {
            if (_db != null && ZeileAmCursor is { SerienterminId: int id } z && _db.LadeSerienVorlage(id) is { } serie) SerieEintragen(z, serie);
        });
        _bandSerieEntfernen = KleinerKnopf(new Button(), "", "Serie entfernen …", "Serie dieses Eintrags entfernen",
                                           () => { if (ZeileAmCursor is { } z) SerieEntfernen(z); });
        yield return BandGruppe("Serie", Reihe(_bandSerie, Spalte(_bandSerieAendern, _bandSerieEntfernen)));

        // Eintrag: was sonst im Rechtsklickmenü steht
        _bandLink = KleinerKnopf(new Button(), "", "Link bearbeiten …", "Link in Ort oder Auftrag bearbeiten (Strg + K)", LinkBearbeiten);
        _bandWeitere = KleinerKnopf(new Button(), "", "Weitere Zeile", "Weitere Zeile für diese Person (Doppelklick auf Name)",
                                    () => { if (ZeileAmCursor is { } z) WeitereZeile(z); });
        _bandLoeschen = KleinerKnopf(new Button(), "", "Eintrag löschen", "Eintrag löschen (Entf auf Name)",
                                     () => { if (ZeileAmCursor is { } z) EintragLoeschen(z); });
        _bandSkill = KleinerKnopf(new Button(), "", "Skill Tree …", "Skill Tree der Person (Doppelklick auf ID)",
                                  () => { if (ZeileAmCursor is { } z) SkillTreeZeigen(z); });
        var suchen = KleinerKnopf(new Button(), "", "Suchen …", "Suchen und Ersetzen", () => SuchenOeffnen());
        var zeigen = KleinerKnopf(new Button(), "", "Heute", "Zur aktuellen Woche", () => Heute_Click(this, new RoutedEventArgs()));
        yield return BandGruppe("Eintrag", Reihe(Spalte(_bandLink, _bandWeitere, _bandLoeschen), Spalte(_bandSkill, suchen, zeigen)));
    }

    // -----------------------------------------------------------------
    //  Reiter "Ansicht": Modus, Sichten, Markierung, Größe, Kontrast, Designs
    // -----------------------------------------------------------------
    private IEnumerable<FrameworkElement> AnsichtGruppen()
    {
        // Modus (wie der Knopf "Modus" unten)
        _bandMe = KleinerKnopf(new ToggleButton(), "", "Me-Modus", "Nur du, dein AV und die anderen, die ihm zugeteilt sind (je Tag)",
                               () => { _meModus = !_meModus; ModusGeaendert(); });
        _bandListe = KleinerKnopf(new ToggleButton(), "", "Liste", "Der normale Plan: Standorte und Gruppen in fester Reihenfolge",
                                  () => { _sicht = null; _sortierung = Sortierung.Liste; ModusGeaendert(); });
        _bandGruppen = KleinerKnopf(new ToggleButton(), "", "Gruppen", "Wer einem AV zugeteilt ist, steht direkt unter seinem AV",
                                    () => { _sicht = null; _sortierung = Sortierung.Gruppen; ModusGeaendert(); });
        _bandAbc = KleinerKnopf(new ToggleButton(), "", "ABC", "Alle Personen eines Tages nach Namen sortiert (nochmal: andersherum)", () =>
        {
            _sicht = null;
            _abcAbwaerts = _sortierung == Sortierung.Abc && !_abcAbwaerts;
            _sortierung = Sortierung.Abc;
            ModusGeaendert();
        });


        // Sichten (beta)
        _bandHorizontal = KleinerKnopf(new ToggleButton(), "", "Horizontal", "Tage nebeneinander, darunter die Teams",
                                       () => SichtSetzen(_sicht == "Horizontal" ? null : "Horizontal"));
        _bandPersonen = KleinerKnopf(new ToggleButton(), "", "Personen-Woche", "Jede Person eine Zeile, die Tage als Spalten",
                                     () => SichtSetzen(_sicht == "Personen" ? null : "Personen"));
        _bandFahrzeuge = KleinerKnopf(new ToggleButton(), "", "Fahrzeug-Woche", "Jedes Fahrzeug eine Zeile: wer hat es an welchem Tag",
                                      () => SichtSetzen(_sicht == "Fahrzeuge" ? null : "Fahrzeuge"));
        _bandMyPlaner = KleinerKnopf(new ToggleButton(), "", "My-Planer", "Meine Termine als Kalender (Monat, Woche, Tag)",
                                     () => SichtSetzen(_sicht == "MyPlaner" ? null : "MyPlaner"));
        _bandMyPlaner.IsEnabled = MyPlanerMoeglich;
        yield return BandGruppe("Sichten (beta)", Spalte(_bandMyPlaner, _bandHorizontal, _bandPersonen, _bandFahrzeuge));

        // Markierung und Outlook
        _bandMeMarkierung = KleinerKnopf(new ToggleButton(), "", "Me-Markierung", "Roter Strich unter mir und meinem AV", () =>
        {
            _meMarkierung = !_meMarkierung;
            MenueMeMarkierung.IsChecked = _meMarkierung;
            ModusGeaendert();
        });
        _bandOutlook = KleinerKnopf(new ToggleButton(), "", "Outlook-Termine", "Unter deiner letzten Zeile je Tag deine Termine aus Outlook (beta, nur du siehst sie)", () =>
        {
            MenueOutlook.IsChecked = !_outlookTermine;
            Menue_OutlookTermine(this, new RoutedEventArgs());
        });
        yield return BandGruppe("Modus", Reihe(Spalte(_bandMe, _bandListe, _bandGruppen), Spalte(_bandAbc, _bandMeMarkierung, _bandOutlook)));

        // Größe (Blindfisch) und Kontrast, wie im Rechtsklickmenü
        var groesse = Reihe();
        double[] a = { 10, 13, 16.5, 20 };
        string[] blindTipp = { "Normale Größe", "Große Ansicht 1 (120 %)", "Große Ansicht 2 (140 %)", "Große Ansicht 3 (165 %)" };
        for (int i = 0; i < 4; i++)
        {
            int stufe = i;
            var k = Knopf(new ToggleButton(), Zeichen("A", a[i], schrift: new FontFamily("Segoe UI")), blindTipp[i],
                          () => { BlindfischSetzen(stufe); AnsichtSpeichern(); });
            k.Width = 22 + 2 * i; k.Height = 24 + i; k.Padding = new Thickness(0);
            k.HorizontalContentAlignment = HorizontalAlignment.Center; k.VerticalAlignment = VerticalAlignment.Bottom;
            _bandBlind.Add(k);
            groesse.Children.Add(k);
        }


        var kontrast = Reihe();
        (string Rand, double Dicke, string Fuellung, string Tipp)[] stufen =
        {
            ("#A8A8A8", 1, "#C8D8E8", "Kontrast normal"), ("#404040", 1, "#C8D8E8", "Kontrast 1: Linien dunkler"),
            ("#000000", 2.5, "#C8D8E8", "Kontrast 2: Linien dunkler und fetter"),
            ("#000000", 2.5, "#F2F7FB", "Kontrast 3: dazu alle Hintergrundfarben heller")
        };
        for (int i = 0; i < 4; i++)
        {
            int stufe = i;
            var bild = new Border { Width = 15, Height = 15, Background = Farbumwandler.Pinsel(stufen[i].Fuellung),
                                    BorderBrush = Farbumwandler.Pinsel(stufen[i].Rand), BorderThickness = new Thickness(stufen[i].Dicke) };
            var k = Knopf(new ToggleButton(), bild, stufen[i].Tipp, () => { KontrastSetzen(stufe); AnsichtSpeichern(); });
            k.Width = 26; k.Height = 24; k.Padding = new Thickness(0); k.HorizontalContentAlignment = HorizontalAlignment.Center;
            _bandKontrast.Add(k);
            kontrast.Children.Add(k);
        }
        kontrast.Margin = new Thickness(0, 3, 0, 0);
        yield return BandGruppe("Größe und Kontrast", Spalte(groesse, kontrast));

        yield return BandGruppe("Design", GrosserKnopf("", "Designs …", "Designs und eigene Einstellungen", EigenesDesignOeffnen));
    }

    // -----------------------------------------------------------------
    //  Zustand der Knöpfe (aktuelle Zeile, Modus, Stufen)
    // -----------------------------------------------------------------

    /// <summary>
    /// Knöpfe an/aus und eingedrückt, passend zur Zeile mit dem Cursor und zum Modus.
    /// Gleiche Regeln wie beim Rechtsklickmenü (MenueVorbereiten in HauptFenster.Bearbeiten.cs).
    /// </summary>
    private void BandAktualisieren()
    {
        if (!_bandGebaut || Menueband.Visibility != Visibility.Visible) return;
        var zeile = ZeileAmCursor;
        bool bearbeitbar = !Plan.IsReadOnly && zeile != null && zeile.Art != Zeilenart.Tageskopf && !zeile.IstOutlook;
        bool mitEintrag = bearbeitbar && zeile!.EinsatzId != null;

        foreach (var k in _bandBearbeiten) k.IsEnabled = !Plan.IsReadOnly;
        foreach (var f in _bandBearbeitenFelder) f.IsEnabled = !Plan.IsReadOnly;
        // Schriftart und -größe der aktuellen Zelle anzeigen (Größe in pt wie im Excel)
        if (_bandSchriftName != null) _bandSchriftName.Text = Plan.FontFamily.Source.Split(',')[0].Trim();
        if (_bandGroesseText != null) _bandGroesseText.Text = InPunkt(AktuelleGroesse()).ToString("0.#");
        if (_bandPinsel != null) _bandPinsel.IsChecked = _formatPinsel != null;
        if (_bandLink != null) _bandLink.IsEnabled = mitEintrag && Plan.CurrentCell.Column is PlanSpalte { LinkFeld: not null };
        if (_bandWeitere != null) _bandWeitere.IsEnabled = bearbeitbar && zeile!.Art != Zeilenart.NichtImPlan;
        if (_bandLoeschen != null) _bandLoeschen.IsEnabled = mitEintrag;
        if (_bandSkill != null) _bandSkill.IsEnabled = zeile?.MitarbeiterId != null;
        if (_bandSerie != null) _bandSerie.IsEnabled = bearbeitbar && _darfSerien;
        bool serie = bearbeitbar && _darfSerien && zeile!.SerienterminId != null;
        if (_bandSerieAendern != null) _bandSerieAendern.IsEnabled = serie;
        if (_bandSerieEntfernen != null) _bandSerieEntfernen.IsEnabled = serie;

        void An(ToggleButton? k, bool an) { if (k != null) k.IsChecked = an; }
        An(_bandMe, _meModus);
        if (_bandMe != null) _bandMe.IsEnabled = _benutzer != null;
        An(_bandListe, _sicht == null && _sortierung == Sortierung.Liste);
        An(_bandGruppen, _sicht == null && _sortierung == Sortierung.Gruppen);
        An(_bandAbc, _sicht == null && _sortierung == Sortierung.Abc);
        An(_bandHorizontal, _sicht == "Horizontal");
        An(_bandPersonen, _sicht == "Personen");
        An(_bandMyPlaner, _sicht == "MyPlaner");
        An(_bandFahrzeuge, _sicht == "Fahrzeuge");
        An(_bandMeMarkierung, _meMarkierung);
        An(_bandOutlook, _outlookTermine);
        if (_bandMeMarkierung != null) _bandMeMarkierung.IsEnabled = _benutzer != null;
        if (_bandOutlook != null) _bandOutlook.IsEnabled = _benutzer != null;
        for (int i = 0; i < _bandBlind.Count; i++) _bandBlind[i].IsChecked = _blindStufe == i;
        for (int i = 0; i < _bandKontrast.Count; i++) _bandKontrast[i].IsChecked = _kontrast == i;
    }

    // -----------------------------------------------------------------
    //  Schriftart-Felder wie im Excel (1.191)
    // -----------------------------------------------------------------

    /// <summary>Feld wie das Schriftart-/Größenfeld im Excel: Text und ein kleiner Pfeil, Klick öffnet die Liste.</summary>
    private static Border Feld(TextBlock text, double breite, string tipp, Action<FrameworkElement>? liste)
    {
        var pfeil = new TextBlock { Text = "\uE70D", FontFamily = BandSymbole, FontSize = 8, VerticalAlignment = VerticalAlignment.Center,
                                    Margin = new Thickness(0, 0, 5, 0), Opacity = liste == null ? 0.35 : 1 };
        DockPanel.SetDock(pfeil, Dock.Right);
        var innen = new DockPanel();
        innen.Children.Add(pfeil);
        innen.Children.Add(text);
        text.Foreground = BandSchrift;
        var feld = new Border
        {
            Width = breite, Height = 22, Margin = new Thickness(1, 1, 3, 1), Background = Farbumwandler.Pinsel("#D9D9D9"),
            BorderBrush = Farbumwandler.Pinsel("#8A8A8A"), BorderThickness = new Thickness(1), Child = innen, ToolTip = tipp,
            Cursor = liste == null ? Cursors.Arrow : Cursors.Hand
        };
        if (liste != null) feld.MouseLeftButtonUp += (_, _) => { if (feld.IsEnabled) liste(feld); };
        return feld;
    }

    private static double InPunkt(double pixel) => Math.Round(pixel * 0.75 * 2) / 2;   // 14 px = 10,5 pt

    /// <summary>Schriftgröße der aktuellen Zelle in Pixel: eigene Hervorhebung, sonst Spalte, sonst Plan.</summary>
    private double AktuelleGroesse()
    {
        if (Plan.CurrentCell.Column is PlanSpalte s && Plan.CurrentCell.Item is PlanZeile z)
        {
            if (typeof(PlanZeile).GetProperty(s.Feld + "Format")?.GetValue(z) is Hervorhebung { Groesse: int g }) return g;
            if (s.Schriftgroesse is double sg) return sg;
        }
        return Plan.FontSize;
    }

    /// <summary>Liste der Größen in pt wie im Excel; die Zelle speichert Pixel.</summary>
    private void GroessenMenue(FrameworkElement ziel)
    {
        var menue = new ContextMenu { PlacementTarget = ziel, Placement = PlacementMode.Bottom };
        double jetzt = InPunkt(AktuelleGroesse());
        foreach (double pt in new[] { 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20 })
        {
            double wert = pt;
            var punkt = new MenuItem { Header = pt.ToString("0.#"), IsCheckable = true, IsChecked = Math.Abs(pt - jetzt) < 0.1 };
            punkt.Click += (_, _) =>
            {
                int px = (int)Math.Round(wert / 0.75);
                // Gleich der normalen Größe der Spalte: keine eigene Größe speichern
                double normal = Plan.CurrentCell.Column is PlanSpalte { Schriftgroesse: double sg } ? sg : Plan.FontSize;
                FormatAendern($"Schriftgröße {wert:0.#}", h => h with { Groesse = Math.Abs(px - normal) < 0.6 ? null : px });
                BandAktualisieren();
            };
            menue.Items.Add(punkt);
        }
        menue.IsOpen = true;
    }

    /// <summary>Pfeil neben dem Schriftfarbe-Knopf: Farben zum Auswählen, die gewählte merkt sich der Knopf.</summary>
    private void FarbMenue(FrameworkElement ziel)
    {
        var menue = new ContextMenu { PlacementTarget = ziel, Placement = PlacementMode.Bottom };
        foreach (var (hex, name) in new[] { ("", "Automatisch"), ("#FF0000", "Rot"), ("#C00000", "Dunkelrot"), ("#ED7D31", "Orange"),
                                            ("#00B050", "Grün"), ("#0070C0", "Blau"), ("#7030A0", "Lila") })
        {
            string farbe = hex;
            var bild = new Rectangle { Width = 14, Height = 14, Stroke = Brushes.Gray, Fill = Farbumwandler.Pinsel(hex == "" ? "#000000" : hex) };
            var punkt = new MenuItem { Header = name, Icon = bild };
            punkt.Click += (_, _) =>
            {
                _bandFarbe = farbe;
                if (_bandFarbBalken != null) _bandFarbBalken.Fill = Farbumwandler.Pinsel(farbe == "" ? "#000000" : farbe);
                SchriftfarbeSetzen(farbe);
            };
            menue.Items.Add(punkt);
        }
        menue.IsOpen = true;
    }

    /// <summary>Pfeil neben der Füllfarbe: helle Farben wie die obere Reihe im Excel, dazu "Keine Füllung".</summary>
    private void FuellMenue(FrameworkElement ziel)
    {
        var menue = new ContextMenu { PlacementTarget = ziel, Placement = PlacementMode.Bottom };
        foreach (var (hex, name) in new[] { ("", "Keine Füllung"), ("#FFFF00", "Gelb"), ("#FFF2CC", "Hellgelb"), ("#C6EFCE", "Hellgrün"),
                                            ("#FFC7CE", "Hellrot"), ("#F8CBAD", "Orange hell"), ("#DDEBF7", "Hellblau"), ("#D9D9D9", "Grau") })
        {
            string farbe = hex;
            var bild = new Rectangle { Width = 14, Height = 14, Stroke = Brushes.Gray, Fill = hex == "" ? Brushes.White : Farbumwandler.Pinsel(hex) };
            var punkt = new MenuItem { Header = name, Icon = bild };
            punkt.Click += (_, _) =>
            {
                if (farbe != "") { _bandFuellung = farbe; if (_bandFuellBalken != null) _bandFuellBalken.Fill = Farbumwandler.Pinsel(farbe); }
                FuellfarbeSetzen(farbe);
            };
            menue.Items.Add(punkt);
        }
        menue.IsOpen = true;
    }

    /// <summary>Hintergrund der markierten Zellen (Hervorhebung.Hintergrund, "" = keine Füllung).</summary>
    private void FuellfarbeSetzen(string farbe)
    {
        string? wert = string.IsNullOrEmpty(farbe) ? null : farbe;
        FormatAendern(wert == null ? "Füllfarbe entfernt" : "Füllfarbe", h => h with { Hintergrund = wert });
    }

    // -----------------------------------------------------------------
    //  Zwischenablage (1.191)
    // -----------------------------------------------------------------

    /// <summary>Markierte Zellen kopieren wie Strg + C (Text mit Tabs, passt auch ins Excel). true = etwas kopiert.</summary>
    private bool Kopieren()
    {
        if (Plan.SelectedCells.Count == 0) return false;
        Plan.Focus();
        ApplicationCommands.Copy.Execute(null, Plan);
        Statuszeile.Text = Plan.SelectedCells.Count == 1 ? "1 Zelle kopiert." : $"{Plan.SelectedCells.Count} Zellen kopiert.";
        return true;
    }

    /// <summary>
    /// "Format übertragen" wie der Pinsel im Excel: Hervorhebung der aktuellen Zelle merken; die nächsten
    /// angeklickten oder markierten Zellen bekommen sie (Plan_MausLosgelassen). Nochmal klicken = abbrechen.
    /// Einzelne formatierte Wörter (Html) werden nicht übertragen, nur fett, kursiv, unterstrichen, Farbe, Größe.
    /// </summary>
    private void FormatPinselUmschalten()
    {
        if (_formatPinsel != null) { _formatPinsel = null; Plan.ClearValue(CursorProperty); Statuszeile.Text = "Format übertragen abgebrochen."; return; }
        var quelle = FormatZellen().FirstOrDefault();
        if (quelle.Zeile == null) { Statuszeile.Text = "Format übertragen: erst eine Zelle mit Eintrag markieren (Tätigkeit, Ort, Hinweis ...)."; return; }
        _formatPinsel = quelle.Jetzt with { Html = null };
        Plan.Cursor = Cursors.Pen;
        Statuszeile.Text = "Format übertragen: jetzt die Zielzellen anklicken oder markieren.";
    }

    /// <summary>Nach dem Markieren mit der Maus: gemerktes Format auf die markierten Zellen (aus Plan_MausLosgelassen).</summary>
    private void FormatPinselAnwenden()
    {
        if (_formatPinsel is not { } pinsel) return;
        _formatPinsel = null;
        Plan.ClearValue(CursorProperty);
        FormatAendern("Format übertragen", _ => pinsel);
        BandAktualisieren();
    }

    /// <summary>Schriftfarbe wie die Farbknöpfe im Rechtsklickmenü ("" = automatisch schwarz).</summary>
    private void SchriftfarbeSetzen(string farbe) => Format_Farbe(new Button { Tag = farbe }, new RoutedEventArgs());
}
