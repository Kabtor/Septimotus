// =====================================================================
//  AbwesenheitsPlaner.cs – alle Mitarbeiter, je Tag eine Spalte
// =====================================================================
//  Aufbau:
//    [◀ Woche zurück] [Heute] [Woche vor ▶]  Datum [__] 📅   KW 49 – KW 05
//    ┌──────────────┬──┬──┬──┬──┬──┬──┬──┬── … (12 Wochen, seitlich scrollen)
//    │              │KW 49              │KW 50
//    │              │Mo│Di│Mi│Do│Fr│Sa│So│Mo …
//    │ Nordhafen    │ 2│ 3│ 1│  │  │  │  │      <- so viele fehlen (Farbe = Stufe)
//    │  Müller      │██│██│  │  │  │  │  │      <- dunkelblau = abwesend
//    │  Huber       │  │░░│░░│  │  │  │  │      <- hellblau = beantragt
//    └──────────────┴──┴──┴──┴──┴──┴──┴──┴──
//  * Personen und Reihenfolge wie im Wochenplan (nach Plangruppe).
//  * Samstag, Sonntag und Feiertage grau, Urlaubssperren mit rotem Kopf.
//  * Die Namen bleiben links stehen, wenn man seitlich scrollt
//    (wie "Fenster fixieren" in Excel). Seitlich scrollen: Mausrad kippen,
//    Umschalt + Mausrad oder die Bildlaufleiste. Strg + Mausrad = Zoom,
//    Strg + 0 = wieder 100 %. 1.365: Mausrad-Klick = Steuerkreuz, dann
//    rollt es in alle Richtungen (wie im Plan).
//  * In der Gruppenzeile steht rechts, wie viele Leute zur Gruppe gehören.
//  * Beantragter Urlaub ist nur für Steuerer (und den Antragsteller) zu
//    sehen. Doppelklick darauf (Steuerer): genehmigen oder ablehnen.
//  * Datenschutz: es steht nur "abwesend", nie warum.
//  * Links oben (über der ersten Gruppe, vor den Tagen) steht für Steuerer
//    ein deutlicher Hinweis "⚠ 3 neue Urlaubsanträge" mit ◀ ▶: damit
//    springt man von Antrag zu Antrag, auch wenn er weit in der Zukunft
//    liegt (Wunsch 28.11.2026). Nach jeder Entscheidung zählt er neu.
//
//  VBA-Vergleich: ein Blatt mit Namen in Spalte A und den Tagen als
//  Spalten, eingefärbt per bedingter Formatierung.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class AbwesenheitsPlaner : Window
{
    private const int Wochen = 12;   // Wunsch 26.11.2026: 4 Wochen mehr
    private const double ZellBreite = 26, ZeilenHoehe = 20, NamenBreite = 170;

    private readonly PlanerDatenbank _db;
    private readonly UrlaubSicht _sicht;
    private readonly UrlaubRegeln _regeln;
    private DateOnly _montag;

    private readonly TextBox _datum;
    private readonly TextBlock _zeitraum;
    private readonly Grid _kopf = new(), _namen = new(), _inhalt = new();
    private readonly ScrollViewer _kopfRollen, _namenRollen, _inhaltRollen;

    /// <summary>Doppelklick auf beantragten Urlaub (nur Steuerer): Antrag entscheiden. true = geändert.</summary>
    public Func<int, DateOnly, bool>? AntragEntscheiden { get; set; }
    private bool _entscheidetGerade;   // Dialog offen: beim Zurückkommen nicht doppelt neu laden

    private static Brush Schrift => (Brush)Application.Current.FindResource("LeisteSchrift");
    private static Brush SchriftLeise => (Brush)Application.Current.FindResource("LeisteSchriftLeise");
    private static Brush Linie => Rahmenfarben.Pinsel("MenueRand");   // 1.83: aus dem Rahmenstil
    private static readonly Brush Abwesend = Farbumwandler.Pinsel("#305496")!;
    private static readonly Brush Beantragt = Farbumwandler.Pinsel(Wochenplan.BeantragtFarbe)!;
    private static Brush Frei => Rahmenfarben.Pinsel("FeldHintergrund");
    private static Brush Arbeitstag => Rahmenfarben.Pinsel("FlaecheHintergrund");
    private static readonly Brush Gesperrt = Farbumwandler.Pinsel("#5A3030")!;
    private static Brush HeuteRand => Rahmenfarben.Pinsel("AktivFarbe");

    public AbwesenheitsPlaner(PlanerDatenbank db, UrlaubSicht sicht, UrlaubRegeln regeln, DateOnly start)
    {
        _db = db;
        _sicht = sicht;
        _regeln = regeln;
        _montag = Datumshilfe.Montag(start);

        // 1.66: doppelte beantragte Tage aufräumen (nur Steuerer), Ergebnis nach dem Öffnen melden
        if (_sicht.DarfUrlaub)
        {
            List<string> aufgeraeumt;
            try { aufgeraeumt = _db.DoppelteUrlaubstageAufraeumen(); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); aufgeraeumt = new(); }   // z. B. nur Lesen: dann eben nicht
            if (aufgeraeumt.Count > 0)
                ContentRendered += (_, _) => Meldung.Show(this,
                    "Doppelte Urlaubsanträge aufgeräumt (der Tag war schon eingetragen oder genehmigt):\n\n" +
                    string.Join("\n", aufgeraeumt), "Abwesenheitsplaner", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        Title = "Abwesenheitsplaner";
        Width = 1200;
        Height = 760;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        // ---- Leiste oben: wie im Hauptfenster -----------------------------
        Button Knopf(string text, string tipp, Action aktion, double rechts = 6)
        {
            var k = new Button { Content = text, Style = knopfStil, ToolTip = tipp, Margin = new Thickness(0, 0, rechts, 0) };
            k.Click += (_, _) => aktion();
            return k;
        }
        _datum = new TextBox { Width = 95, VerticalContentAlignment = VerticalAlignment.Center, Padding = new Thickness(3, 2, 3, 2),
                               ToolTip = "TT.MM.JJJJ, auch kurz: 5.10.26 oder 0510. Enter springt hin." };
        _datum.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter && Datumshilfe.VersucheEingabe(_datum.Text, Datumshilfe.Heute, out var d))
                Zeigen(d);
        };
        _zeitraum = new TextBlock { FontSize = 16, FontWeight = FontWeights.Bold, Foreground = Schrift,
                                    VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(16, 0, 0, 0) };
        var leiste = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(10, 8, 10, 8) };
        _zurueck = Knopf("◀  Woche zurück", "Eine Woche zurück (Strg + Bild auf)", () => Zeigen(_montag.AddDays(-7)));
        _vor = Knopf("Woche vor  ▶", "Eine Woche vor (Strg + Bild ab)", () => Zeigen(_montag.AddDays(7)), 22);
        leiste.Children.Add(_zurueck);
        leiste.Children.Add(Knopf("Heute", "Zur aktuellen Woche (Strg + H)", () => Zeigen(Datumshilfe.Heute)));
        leiste.Children.Add(_vor);
        _datumText = new TextBlock { Text = "Datum:", Foreground = Schrift, VerticalAlignment = VerticalAlignment.Center,
                                     Margin = new Thickness(0, 0, 6, 0) };
        leiste.Children.Add(_datumText);
        _datumFeld = KalenderFeld.Bauen(_datum, (a, b) => _db.LadeFeiertage(a, b), () => _montag, Zeigen);
        leiste.Children.Add(_datumFeld);
        leiste.Children.Add(_zeitraum);
        _leiste = leiste;

        // Legende rechts (bleibt immer stehen, wird bei wenig Platz kürzer und zweizeilig)
        _legende = new StackPanel { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 10, 0) };
        LegendeBauen(0);
        var oben = _oben = new DockPanel();
        DockPanel.SetDock(_legende, Dock.Right);
        oben.Children.Add(_legende);
        oben.Children.Add(leiste);
        // Fenster schmaler/breiter: Leiste wie im Wochenplaner Stufe für Stufe zusammenrücken
        SizeChanged += (_, e) => { if (e.WidthChanged) LeisteAnpassen(); };

        // ---- Tabelle: Kopf, Namen, Inhalt (drei Teile, gemeinsam gescrollt) ----
        _kopfRollen = new ScrollViewer { Content = _kopf, HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden,
                                         VerticalScrollBarVisibility = ScrollBarVisibility.Disabled };
        _namenRollen = new ScrollViewer { Content = _namen, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                                          VerticalScrollBarVisibility = ScrollBarVisibility.Hidden };
        _inhaltRollen = new ScrollViewer { Content = _inhalt, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                                           VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        // Scrollt der Inhalt, ziehen Kopf (seitlich) und Namen (nach unten) mit
        _inhaltRollen.ScrollChanged += (_, e) =>
        {
            _kopfRollen.ScrollToHorizontalOffset(e.HorizontalOffset);
            _namenRollen.ScrollToVerticalOffset(e.VerticalOffset);
        };
        // Umschalt + Mausrad = seitlich (Strg + Mausrad = Zoom, siehe unten)
        _inhaltRollen.PreviewMouseWheel += (_, e) =>
        {
            if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) || Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            _inhaltRollen.ScrollToHorizontalOffset(_inhaltRollen.HorizontalOffset - e.Delta / 2.0);
            e.Handled = true;
        };
        // Mausrad über den Namen scrollt auch den Inhalt
        _namenRollen.PreviewMouseWheel += (_, e) =>
        {
            if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            _inhaltRollen.ScrollToVerticalOffset(_inhaltRollen.VerticalOffset - e.Delta / 3.0);
            e.Handled = true;
        };

        var tabelle = new Grid { Margin = new Thickness(10, 0, 10, 10) };
        tabelle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(NamenBreite) });
        tabelle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        tabelle.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        tabelle.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        Grid.SetColumn(_kopfRollen, 1);
        Grid.SetRow(_namenRollen, 1);
        Grid.SetRow(_inhaltRollen, 1);
        Grid.SetColumn(_inhaltRollen, 1);
        tabelle.Children.Add(_kopfRollen);
        tabelle.Children.Add(AntragsHinweisBauen());   // Zeile 0, Spalte 0: über den Namen, vor den Tagen
        tabelle.Children.Add(_namenRollen);
        tabelle.Children.Add(_inhaltRollen);
        _namenSpalte = tabelle.ColumnDefinitions[0];

        // ---- Zoom: Strg + Mausrad (wie im Wochenplan), Strg + 0 = 100 % ----
        // Kopf, Namen und Inhalt bekommen dieselbe Vergrößerung (LayoutTransform =
        // alles wird größer gezeichnet UND braucht mehr Platz, die Bildlaufleisten passen sich an).
        _kopf.LayoutTransform = _namen.LayoutTransform = _inhalt.LayoutTransform = _antragHinweis.LayoutTransform = _zoom;
        PreviewMouseWheel += (_, e) =>
        {
            if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            ZoomSetzen(_zoom.ScaleX * (e.Delta > 0 ? 1.1 : 1 / 1.1));
            e.Handled = true;
        };

        var alles = new DockPanel();
        DockPanel.SetDock(oben, Dock.Top);
        alles.Children.Add(oben);
        alles.Children.Add(tabelle);
        Content = alles;

        PreviewKeyDown += (_, e) =>
        {
            if (Keyboard.Modifiers != ModifierKeys.Control) return;
            if (e.Key == Key.PageUp) { Zeigen(_montag.AddDays(-7)); e.Handled = true; }
            else if (e.Key == Key.PageDown) { Zeigen(_montag.AddDays(7)); e.Handled = true; }
            else if (e.Key == Key.H) { Zeigen(Datumshilfe.Heute); e.Handled = true; }
            else if (e.Key is Key.D0 or Key.NumPad0) { ZoomSetzen(1); e.Handled = true; }
        };
        Loaded += (_, _) => { Zeigen(_montag); LeisteAnpassen(); };
        // Holt man das Fenster wieder nach vorn (z. B. nach einem neuen Antrag im Hauptfenster),
        // neu aus der Datenbank laden. Sonst zeigt es den Stand vom Öffnen.
        Activated += (_, _) =>
        {
            if (!IsLoaded || _entscheidetGerade) return;
            double x = _inhaltRollen.HorizontalOffset, y = _inhaltRollen.VerticalOffset;
            Zeigen(_montag);
            _inhaltRollen.ScrollToHorizontalOffset(x);   // an derselben Stelle bleiben
            _inhaltRollen.ScrollToVerticalOffset(y);
        };
    }

    // ---- Zoom ------------------------------------------------------------
    private readonly ScaleTransform _zoom = new(1, 1);
    private DockPanel _oben = null!;

    // =================================================================
    //  Leiste oben bei wenig Platz (Wunsch 28.11.2026: "ähnlich wie beim Wochenplaner")
    //  Die Legende bleibt immer stehen. Reihenfolge (Wunsch 28.11.2026, 2. Fassung: nach den
    //  Daten erst die Legende, dann der Rest, und die KW-Anzeige erst ganz am Schluss weiter):
    //   1  "KW 48 – KW 07" (ohne die Daten in Klammern)
    //   2  "beantragt (Doppelklick: genehmigen)"   (ohne "/ablehnen")
    //   3  "beantragt"                             (ohne Klammer)
    //   4  Legende zweizeilig
    //   5  Beschriftung "Datum:" weg
    //   6  Datumsfeld weg (der Kalenderknopf 📅 bleibt immer)
    //   7  "◀  KW zurück" / "KW vor  ▶"
    //   8  nur noch "◀" / "▶"
    //   9  "48 – 07"
    //  10  "48–07"
    //  11–13  Schrift der KW in drei Schritten bis auf die halbe Größe
    //  VBA-Vergleich: wie bei Application.Width prüfen und Beschriftungen kürzen.
    // =================================================================
    private const int LetzteStufe = 13;
    private int _stufe;
    /// <summary>Schrift der KW-Anzeige je Stufe (16 = normal, 8 = halb).</summary>
    private static readonly double[] ZeitraumSchrift = { 16, 13, 11, 8 };
    private StackPanel _leiste = null!, _legende = null!;
    private Button _zurueck = null!, _vor = null!;
    private TextBlock _datumText = null!;
    private FrameworkElement _datumFeld = null!;

    private void LeisteAnpassen()
    {
        if (!IsLoaded || _oben.ActualWidth <= 0) return;
        for (int stufe = 0; stufe <= LetzteStufe; stufe++)
        {
            StufeSetzen(stufe);
            // Alles neu messen lassen (sonst merkt sich WPF die alte Breite, siehe HauptFenster.Leiste.cs)
            HauptFenster.NeuMessen(_leiste);
            HauptFenster.NeuMessen(_legende);
            _leiste.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            _legende.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            if (_leiste.DesiredSize.Width + _legende.DesiredSize.Width + 4 <= _oben.ActualWidth) return;
        }
    }

    private void StufeSetzen(int stufe)
    {
        _stufe = stufe;
        ZeitraumSetzen();
        LegendeBauen(Math.Clamp(stufe - 1, 0, 3));   // Legende Stufe 2, 3, 4 -> 1, 2, 3 (= zweizeilig)
        _datumText.Visibility = stufe >= 5 ? Visibility.Collapsed : Visibility.Visible;
        // Nur das Eingabefeld ausblenden, der Kalenderknopf daneben bleibt (KalenderFeld hängt
        // den Kalender dann an den Knopf)
        _datum.Visibility = stufe >= 6 ? Visibility.Collapsed : Visibility.Visible;
        (_zurueck.Content, _vor.Content) = stufe switch
        {
            <= 6 => ("◀  Woche zurück", "Woche vor  ▶"),
            7    => ("◀  KW zurück", "KW vor  ▶"),
            _     => ("◀", "▶")
        };
    }

    /// <summary>"KW 48 – KW 07   (23.11.2026 – 14.02.2027)", je nach Stufe kürzer und kleiner.</summary>
    private void ZeitraumSetzen()
    {
        DateOnly bis = _montag.AddDays(7 * Wochen - 1);
        int von = Datumshilfe.Kalenderwoche(_montag).Woche, bisKw = Datumshilfe.Kalenderwoche(bis).Woche;
        string daten = $"({Datumshilfe.Anzeige(_montag)} – {Datumshilfe.Anzeige(bis)})";
        string kw = _stufe >= 9 ? "" : "KW ";
        string strich = _stufe >= 10 ? "–" : " – ";
        _zeitraum.Text = $"{kw}{von:00}{strich}{kw}{bisKw:00}" + (_stufe >= 1 ? "" : "   " + daten);
        _zeitraum.FontSize = ZeitraumSchrift[Math.Clamp(_stufe - 10, 0, 3)];
        _zeitraum.ToolTip = _stufe >= 1 ? $"Kalenderwoche {von} bis {bisKw}  {daten}" : null;
    }

    /// <summary>Legende je nach Stufe: Text kürzer (ab 1, 2) und ab Stufe 3 in zwei Zeilen.</summary>
    private void LegendeBauen(int stufe)
    {
        _legende.Children.Clear();
        string beantragt = stufe switch
        {
            0 => "beantragt (Doppelklick: genehmigen/ablehnen)",
            1 => "beantragt (Doppelklick: genehmigen)",
            _ => "beantragt"
        };
        var eintraege = new List<(Brush Farbe, string Text)> { (Abwesend, "abwesend") };
        if (_sicht.DarfUrlaub) eintraege.Add((Beantragt, beantragt));
        eintraege.Add((Gesperrt, "Urlaubssperre"));

        // Zweizeilig: oben die ersten beiden, unten der Rest
        var zeilen = stufe >= 3 ? new[] { eintraege.Take(2).ToList(), eintraege.Skip(2).ToList() }
                                : new[] { eintraege };
        foreach (var zeile in zeilen.Where(z => z.Count > 0))
        {
            var reihe = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 1, 0, 1) };
            foreach (var (farbe, text) in zeile)
            {
                reihe.Children.Add(new Border { Width = 14, Height = 14, Background = farbe, Margin = new Thickness(10, 0, 4, 0) });
                reihe.Children.Add(new TextBlock { Text = text, Foreground = SchriftLeise, FontSize = 12, VerticalAlignment = VerticalAlignment.Center });
            }
            _legende.Children.Add(reihe);
        }
    }

    /// <summary>
    /// Blindfischmodus des Hauptfensters übernehmen: Leiste oben und Tabelle größer,
    /// Fenster mitwachsen lassen, aber höchstens 95 % des Bildschirms.
    /// Die Tabelle hat eigene Scrollbalken, darum reicht das.
    /// </summary>
    public void Vergroessern(double faktor)
    {
        Rect b = SystemParameters.WorkArea;
        Width = Math.Min(Width * faktor, b.Width * 0.95);
        Height = Math.Min(Height * faktor, b.Height * 0.95);
        if (faktor == 1) return;
        _oben.LayoutTransform = new ScaleTransform(faktor, faktor);
        ZoomSetzen(faktor);
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, LeisteAnpassen);   // größere Schrift braucht mehr Platz
    }
    private ColumnDefinition _namenSpalte = null!;

    /// <summary>
    /// 1.365 (Wunsch 05.12.2026): Für das Rollen mit dem Mausrad-Klick (Steuerkreuz wie im Plan und im Auftragspool,
    /// HauptFenster.AutoRollen.cs): Steht die Maus über der Tabelle (Kopf, Namen oder Tage)? Dann rollt der Inhalt,
    /// Kopf und Namen ziehen von selbst mit. null = nicht über der Tabelle.
    /// VBA-Vergleich: wie ActiveWindow.SmallScroll auf dem Blatt, über dem die Maus steht.
    /// </summary>
    internal ScrollViewer? RollerUnter(MouseEventArgs e)
    {
        static bool Drueber(FrameworkElement f, MouseEventArgs m)
        {
            var p = m.GetPosition(f);
            return f.IsVisible && p.X >= 0 && p.Y >= 0 && p.X <= f.ActualWidth && p.Y <= f.ActualHeight;
        }
        return Drueber(_inhaltRollen, e) || Drueber(_namenRollen, e) || Drueber(_kopfRollen, e) ? _inhaltRollen : null;
    }

    /// <summary>Vergrößerung setzen (50 % bis 250 %). Die Namensspalte wächst mit.</summary>
    private void ZoomSetzen(double faktor)
    {
        faktor = Math.Clamp(faktor, 0.5, 2.5);
        if (Math.Abs(faktor - 1) < 0.03) faktor = 1;   // nahe 100 % einrasten
        _zoom.ScaleX = _zoom.ScaleY = faktor;
        _namenSpalte.Width = new GridLength(NamenBreite * faktor);
        Title = faktor == 1 ? "Abwesenheitsplaner" : $"Abwesenheitsplaner ({Math.Round(faktor * 100)} %)";
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
        // Mausrad seitlich kippen: WPF kennt die Nachricht nicht, darum direkt beim Fenster abhören
        // (genau wie im Hauptfenster, siehe HauptFenster.xaml.cs "Seitlich scrollen")
        if (PresentationSource.FromVisual(this) is System.Windows.Interop.HwndSource quelle)
            quelle.AddHook(FensterNachricht);
    }

    private const int WM_MOUSEHWHEEL = 0x020E;

    private IntPtr FensterNachricht(IntPtr hwnd, int nachricht, IntPtr wParam, IntPtr lParam, ref bool erledigt)
    {
        if (nachricht != WM_MOUSEHWHEEL) return IntPtr.Zero;
        int weite = (short)((wParam.ToInt64() >> 16) & 0xFFFF);   // 120 = eine Raste, positiv = nach rechts
        _inhaltRollen.ScrollToHorizontalOffset(_inhaltRollen.HorizontalOffset + weite / 2.0);
        erledigt = true;
        return (IntPtr)1;
    }

    // =================================================================
    //  Aufbauen
    // =================================================================

    private void Zeigen(DateOnly tag)
    {
        _montag = Datumshilfe.Montag(tag);
        DateOnly bis = _montag.AddDays(7 * Wochen - 1);
        _datum.Text = Datumshilfe.Anzeige(tag);
        ZeitraumSetzen();
        LeisteAnpassen();   // neuer Zeitraum-Text kann anders breit sein

        List<PlanerZeile> zeilen;
        Dictionary<DateOnly, Feiertag> feiertage;
        List<Urlaubssperre> sperren;
        try
        {
            zeilen = Abwesenheit.PlanerLaden(_db, _montag, bis, _sicht);
            // 1.525 (Regeln 2.5): Zeile „Team-Rotation“ ganz oben, nur wenn die faire Verteilung dafür an ist
            _rotation = null;
            try { _rotation = _db.TeamVerfuegbarkeit(_montag, bis, Datumshilfe.Heute); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            if (_rotation is { } rot)
                zeilen.Insert(0, new PlanerZeile(rot.Name + "-Rotation", true, null, RotationsZeile, null, new()));
            feiertage = _db.LadeFeiertage(_montag, bis);
            sperren = _db.LadeUrlaubssperren(_montag, bis);
        }
        catch (Exception fehler)
        {
            Meldung.Show(this, "Die Abwesenheiten konnten nicht geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Abwesenheitsplaner",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var tage = Enumerable.Range(0, 7 * Wochen).Select(i => _montag.AddDays(i)).ToList();
        var heute = Datumshilfe.Heute;
        KopfBauen(tage, feiertage, sperren, heute);
        TabelleBauen(zeilen, tage, feiertage, sperren, heute);
        AntragsHinweisAktualisieren();
        if (_markieren is { } m) { _markieren = null; AntragMarkieren(m); }
    }

    // =================================================================
    //  Hinweis auf offene Urlaubsanträge (nur Steuerer)
    // =================================================================
    private Border _antragHinweis = null!;
    private TextBlock _antragText = null!, _antragNummer = null!;
    private List<OffenerAntrag> _offen = new();
    private int _antragIndex = -1;
    private OffenerAntrag? _markieren;                                // nach dem Neuaufbau markieren
    private readonly Dictionary<int, int> _personZeile = new();       // Mitarbeiter -> Zeile in der Tabelle

    private FrameworkElement AntragsHinweisBauen()
    {
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        Button Pfeil(string text, int richtung, string tipp)
        {
            var k = new Button { Content = text, Style = knopfStil, Padding = new Thickness(10, 1, 10, 1), ToolTip = tipp,
                                 Margin = new Thickness(0, 0, 4, 0) };
            k.Click += (_, _) => AntragSpringen(richtung);
            return k;
        }
        _antragText = new TextBlock { FontWeight = FontWeights.Bold, FontSize = 13, Foreground = Farbumwandler.Pinsel("#1F1F1F"),
                                      TextWrapping = TextWrapping.Wrap };
        _antragNummer = new TextBlock { FontSize = 12, Foreground = Farbumwandler.Pinsel("#1F1F1F"),
                                        VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 0, 0) };
        var pfeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 3, 0, 0) };
        pfeile.Children.Add(Pfeil("◀", -1, "Voriger Antrag"));
        pfeile.Children.Add(Pfeil("▶", +1, "Nächster Antrag (springt zum Datum)"));
        pfeile.Children.Add(_antragNummer);
        var inhalt = new StackPanel();
        inhalt.Children.Add(_antragText);
        inhalt.Children.Add(pfeile);
        _antragHinweis = new Border
        {
            Child = inhalt, Background = Farbumwandler.Pinsel("#FFC000"), CornerRadius = new CornerRadius(3),
            Padding = new Thickness(6, 3, 6, 4), Margin = new Thickness(0, 0, 4, 2), VerticalAlignment = VerticalAlignment.Bottom,
            Visibility = Visibility.Collapsed,
            ToolTip = "Urlaubsanträge, über die noch nicht entschieden ist. Mit ◀ ▶ von Antrag zu Antrag springen, " +
                      "Doppelklick auf die hellblauen Tage: genehmigen oder ablehnen."
        };
        return _antragHinweis;
    }

    /// <summary>Zählt die offenen Anträge neu (nach jedem Laden, also auch nach jeder Entscheidung).</summary>
    private void AntragsHinweisAktualisieren()
    {
        if (!_sicht.DarfUrlaub) { _antragHinweis.Visibility = Visibility.Collapsed; return; }
        try { _offen = _db.LadeOffeneAntraegeKurz(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); _offen = new(); }
        if (_offen.Count == 0) { _antragHinweis.Visibility = Visibility.Collapsed; _antragIndex = -1; return; }
        _antragHinweis.Visibility = Visibility.Visible;
        _antragText.Text = _offen.Count == 1 ? "⚠ 1 neuer Urlaubsantrag" : $"⚠ {_offen.Count} neue Urlaubsanträge";
        if (_antragIndex >= _offen.Count) _antragIndex = _offen.Count - 1;
        _antragNummer.Text = _antragIndex >= 0 ? $"{_antragIndex + 1} / {_offen.Count}" : "";
    }

    /// <summary>1.810 (Wunsch Anwender 02.01.2027): gleich beim Öffnen zum ersten offenen Antrag springen
    /// (Steuerer klickt „Urlaub !“). VBA-Vergleich: Application.Goto auf die erste markierte Zelle.</summary>
    public void ErstenAntragZeigen()
    {
        if (IsLoaded) { AntragSpringen(+1); return; }
        Loaded += (_, _) => Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, () => AntragSpringen(+1));
    }

    /// <summary>Zum nächsten (+1) oder vorigen (-1) offenen Antrag springen.</summary>
    private void AntragSpringen(int richtung)
    {
        AntragsHinweisAktualisieren();
        if (_offen.Count == 0) return;
        _antragIndex = _antragIndex < 0 ? (richtung > 0 ? 0 : _offen.Count - 1)
                                        : (_antragIndex + richtung + _offen.Count) % _offen.Count;
        var a = _offen[_antragIndex];
        _antragNummer.Text = $"{_antragIndex + 1} / {_offen.Count}";
        DateOnly bis = _montag.AddDays(7 * Wochen - 1);
        if (a.Von < _montag || a.Von > bis) { _markieren = a; Zeigen(a.Von); }   // andere Wochen laden, danach markieren
        else AntragMarkieren(a);
    }

    /// <summary>Den Antrag in die Mitte holen und orange umrahmen.</summary>
    private void AntragMarkieren(OffenerAntrag a)
    {
        int spalte = a.Von.DayNumber - _montag.DayNumber;
        int breite = Math.Min(a.Bis.DayNumber - a.Von.DayNumber + 1, 7 * Wochen - spalte);
        if (spalte < 0 || breite <= 0 || !_personZeile.TryGetValue(a.MitarbeiterId, out int zeile)) return;
        var rahmen = new Border
        {
            BorderBrush = Farbumwandler.Pinsel("#FF8C00"), BorderThickness = new Thickness(3),
            IsHitTestVisible = false, Tag = "Markierung"
        };
        foreach (var alt in _inhalt.Children.OfType<Border>().Where(b => Equals(b.Tag, "Markierung")).ToList())
            _inhalt.Children.Remove(alt);
        Grid.SetRow(rahmen, zeile);
        Grid.SetColumn(rahmen, spalte);
        Grid.SetColumnSpan(rahmen, breite);
        Panel.SetZIndex(rahmen, 10);
        _inhalt.Children.Add(rahmen);
        // Sichtbar machen: Tag ein Stück vom linken Rand, Person etwa in der Mitte
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () =>
        {
            double f = _zoom.ScaleX;
            _inhaltRollen.ScrollToHorizontalOffset(Math.Max(0, (spalte - 3) * ZellBreite * f));
            _inhaltRollen.ScrollToVerticalOffset(Math.Max(0, zeile * ZeilenHoehe * f - _inhaltRollen.ViewportHeight / 2));
        });
    }

    private static readonly string[] TagKurz = { "So", "Mo", "Di", "Mi", "Do", "Fr", "Sa" };

    private void KopfBauen(List<DateOnly> tage, Dictionary<DateOnly, Feiertag> feiertage, List<Urlaubssperre> sperren, DateOnly heute)
    {
        _kopf.Children.Clear();
        _kopf.ColumnDefinitions.Clear();
        _kopf.RowDefinitions.Clear();
        _kopf.RowDefinitions.Add(new RowDefinition { Height = new GridLength(20) });
        _kopf.RowDefinitions.Add(new RowDefinition { Height = new GridLength(34) });
        foreach (var _ in tage) _kopf.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(ZellBreite) });
        // Platz für die senkrechte Bildlaufleiste des Inhalts, damit die Spalten genau übereinander stehen
        _kopf.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(SystemParameters.VerticalScrollBarWidth) });

        for (int i = 0; i < tage.Count; i++)
        {
            var tag = tage[i];
            if (tag.DayOfWeek == DayOfWeek.Monday)
            {
                var kw = new TextBlock { Text = $"KW {Datumshilfe.Kalenderwoche(tag).Woche:00}", Foreground = Schrift, FontWeight = FontWeights.SemiBold,
                                         FontSize = 12, Margin = new Thickness(3, 2, 0, 0) };
                var rahmen = new Border { Child = kw, BorderBrush = Linie, BorderThickness = new Thickness(1, 0, 0, 0) };
                Grid.SetColumn(rahmen, i);
                Grid.SetColumnSpan(rahmen, Math.Min(7, tage.Count - i));
                _kopf.Children.Add(rahmen);
            }
            bool frei = !Abwesenheit.IstArbeitstag(tag, feiertage);
            var sperre = sperren.FirstOrDefault(s => tag >= s.Von && tag <= s.Bis);
            var zelle = new Border
            {
                Background = sperre != null ? Farbumwandler.Pinsel("#C00000") : frei ? Frei : Arbeitstag,
                BorderBrush = tag == heute ? HeuteRand : Linie,
                BorderThickness = tag == heute ? new Thickness(2) : new Thickness(tag.DayOfWeek == DayOfWeek.Monday ? 1 : 0, 0, 1, 1),
                ToolTip = Datumshilfe.Wochentag(tag) + ", " + Datumshilfe.Anzeige(tag)
                          + (feiertage.TryGetValue(tag, out var f) ? "\n" + f.Name : "")
                          + (sperre != null ? "\nUrlaubssperre" + (sperre.Plangruppe != null ? $" ({sperre.Plangruppe})" : "")
                                              + (string.IsNullOrWhiteSpace(sperre.Grund) ? "" : ": " + sperre.Grund) : ""),
                Child = new TextBlock
                {
                    Text = $"{TagKurz[(int)tag.DayOfWeek]}\n{tag.Day:00}", FontSize = 11, TextAlignment = TextAlignment.Center,
                    Foreground = frei ? SchriftLeise : Schrift, VerticalAlignment = VerticalAlignment.Center
                }
            };
            Grid.SetRow(zelle, 1);
            Grid.SetColumn(zelle, i);
            _kopf.Children.Add(zelle);
        }
    }

    /// <summary>1.525: Kennung der Zeile „Team-Rotation“ (keine echte Plangruppe).</summary>
    private const int RotationsZeile = int.MinValue;
    private (string Name, int Soll, int Mitglieder, Dictionary<DateOnly, int> Verfuegbar)? _rotation;

    private void TabelleBauen(List<PlanerZeile> zeilen, List<DateOnly> tage, Dictionary<DateOnly, Feiertag> feiertage,
                              List<Urlaubssperre> sperren, DateOnly heute)
    {
        _namen.Children.Clear(); _namen.RowDefinitions.Clear();
        _inhalt.Children.Clear(); _inhalt.RowDefinitions.Clear(); _inhalt.ColumnDefinitions.Clear();
        foreach (var _ in tage) _inhalt.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(ZellBreite) });

        _personZeile.Clear();
        for (int i = 0; i < zeilen.Count; i++)
            if (!zeilen[i].IstGruppe && zeilen[i].MitarbeiterId is int ma) _personZeile.TryAdd(ma, i);

        // Für die Gruppenzeilen: wer gehört zur Gruppe (Personenzeilen darunter)
        var gruppenLeute = zeilen.Where(z => !z.IstGruppe).GroupBy(z => z.PlangruppeId).ToDictionary(g => g.Key, g => g.ToList());

        for (int r = 0; r < zeilen.Count; r++)
        {
            var z = zeilen[r];
            _namen.RowDefinitions.Add(new RowDefinition { Height = new GridLength(ZeilenHoehe) });
            _inhalt.RowDefinitions.Add(new RowDefinition { Height = new GridLength(ZeilenHoehe) });
            var gruppenFarbe = Farbumwandler.Pinsel(z.Farbe ?? "#808080");

            // ---- Name links (Gruppe: rechts die Anzahl der Leute) --------
            var nameText = new TextBlock
            {
                Text = z.Text, FontSize = 12, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis,
                Margin = new Thickness(z.IstGruppe ? 4 : 10, 0, 4, 0),
                FontWeight = z.IstGruppe ? FontWeights.Bold : FontWeights.Normal,
                Foreground = z.IstGruppe ? Schrift : Brushes.Black
            };
            var nameZeile = new DockPanel();
            if (z.IstGruppe)
            {
                int anzahl = z.PlangruppeId == RotationsZeile ? _rotation?.Mitglieder ?? 0
                           : gruppenLeute.TryGetValue(z.PlangruppeId, out var l) ? l.Count : 0;
                var zahl = new TextBlock { Text = anzahl.ToString(), FontSize = 12, FontWeight = FontWeights.Bold, Foreground = Schrift,
                                           VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 6, 0),
                                           ToolTip = $"{anzahl} Personen in {z.Text}" };
                DockPanel.SetDock(zahl, Dock.Right);
                nameZeile.Children.Add(zahl);
            }
            nameZeile.Children.Add(nameText);
            var name = new Border
            {
                Background = z.IstGruppe ? Rahmenfarben.Pinsel("FlaecheHintergrund") : gruppenFarbe,
                BorderBrush = Linie, BorderThickness = new Thickness(0, 0, 1, 1),
                Child = nameZeile
            };
            Grid.SetRow(name, r);
            _namen.Children.Add(name);

            // ---- Tage ---------------------------------------------------
            for (int c = 0; c < tage.Count; c++)
            {
                var tag = tage[c];
                bool frei = !Abwesenheit.IstArbeitstag(tag, feiertage);
                var sperre = Abwesenheit.SperreAm(tag, z.PlangruppeId, z.MitarbeiterId, sperren);
                var zelle = new Border
                {
                    BorderBrush = Linie,
                    BorderThickness = new Thickness(tag.DayOfWeek == DayOfWeek.Monday ? 1 : 0, 0, 1, 1),
                    Background = sperre != null && !frei ? Gesperrt : frei ? Frei : Arbeitstag
                };

                if (z.PlangruppeId == RotationsZeile)
                {
                    // 1.525: Wie viele feste Mitglieder der Rotation sind da? Weniger als die Teamgröße: dunkelrot
                    if (!frei && _rotation is { } rot && rot.Verfuegbar.TryGetValue(tag, out int da))
                    {
                        if (da < rot.Soll)
                        {
                            var (hinter, schrift) = UrlaubFenster.StufenFarbe(UrlaubStufe.Dunkelrot);
                            zelle.Background = Farbumwandler.Pinsel(hinter);
                            zelle.Child = new TextBlock { Text = da.ToString(), FontSize = 11, Foreground = Farbumwandler.Pinsel(schrift),
                                                          HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
                        }
                        zelle.ToolTip = $"{z.Text}, {Datumshilfe.Anzeige(tag)}: {da} von {rot.Mitglieder} festen Mitgliedern verfügbar" +
                                        (da < rot.Soll ? $" (weniger als {rot.Soll})" : "");
                    }
                }
                else if (z.IstGruppe)
                {
                    // Wie viele der Gruppe fehlen? Farbe wie im Urlaubsfenster
                    if (!frei && gruppenLeute.TryGetValue(z.PlangruppeId, out var leute) && leute.Count > 0)
                    {
                        int fehlen = leute.Count(l => l.Tage.ContainsKey(tag));
                        int prozent = (int)Math.Round(100.0 * fehlen / leute.Count);
                        bool steuerer = z.Text.Equals(Abwesenheit.SteuererGruppe, StringComparison.OrdinalIgnoreCase);
                        var stufe = Abwesenheit.Stufe(steuerer, fehlen, prozent, leute.Count - fehlen, sperre != null, _regeln);
                        if (fehlen > 0 || sperre != null)
                        {
                            var (hinter, schrift) = UrlaubFenster.StufenFarbe(stufe);
                            zelle.Background = Farbumwandler.Pinsel(hinter);
                            zelle.Child = new TextBlock { Text = fehlen > 0 ? fehlen.ToString() : "", FontSize = 11,
                                                          Foreground = Farbumwandler.Pinsel(schrift),
                                                          HorizontalAlignment = HorizontalAlignment.Center,
                                                          VerticalAlignment = VerticalAlignment.Center };
                        }
                        zelle.ToolTip = $"{z.Text}, {Datumshilfe.Anzeige(tag)}: {fehlen} von {leute.Count} abwesend ({prozent} %)";
                    }
                }
                else if (z.Tage.TryGetValue(tag, out var eintrag))
                {
                    zelle.Background = eintrag.AntragId != null ? Beantragt : Abwesend;
                    zelle.ToolTip = $"{z.Text}, {Datumshilfe.Wochentag(tag)} {Datumshilfe.Anzeige(tag)}: " +
                                    (eintrag.AntragId != null ? "Urlaub beantragt" + (_sicht.DarfUrlaub ? " (Doppelklick: genehmigen oder ablehnen)" : "")
                                                              : "abwesend");
                    if (eintrag.AntragId is int antrag && _sicht.DarfUrlaub && AntragEntscheiden != null)
                    {
                        zelle.Cursor = Cursors.Hand;
                        zelle.MouseLeftButtonDown += (_, e) =>
                        {
                            if (e.ClickCount != 2) return;
                            e.Handled = true;
                            _entscheidetGerade = true;
                            bool entschieden;
                            try { entschieden = AntragEntscheiden(antrag, tag); }
                            finally { _entscheidetGerade = false; }
                            if (entschieden) Zeigen(_montag);
                        };
                    }
                }
                if (tag == heute)
                {
                    zelle.BorderBrush = HeuteRand;
                    zelle.BorderThickness = new Thickness(1, 0, 1, 0);
                }
                Grid.SetRow(zelle, r);
                Grid.SetColumn(zelle, c);
                _inhalt.Children.Add(zelle);
            }
        }
    }
}
