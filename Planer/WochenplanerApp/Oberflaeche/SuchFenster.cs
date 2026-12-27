// =====================================================================
//  SuchFenster.cs – "Suchen und Ersetzen" (Strg + F), wie in Excel
// =====================================================================
//
//    Suchen nach:    [Kabel                    ]
//    Ersetzen durch: [Leitung                  ]   (nach Klick auf "Ersetzen ▸")
//    Wo: [Ganzer Plan ▾]  □ Groß/klein beachten  □ Ganzer Zellinhalt
//    [Alle suchen] [◀ Zurück] [Weitersuchen ▶]   [Ersetzen] [Alle ersetzen]
//    ┌ 12 Zellen gefunden ─────────────────────────────────┐
//    │ Datum        Name        Spalte     Inhalt          │
//    │ Mo 30.11.26  Huber       Tätigkeit  Kabel prüfen    │
//    └─────────────────────────────────────────────────────┘
//
//  Das Fenster ist nicht modal: man kann im Plan weiterarbeiten.
//  Es sucht und springt nicht selbst, sondern fragt das Hauptfenster
//  (HauptFenster.Suchen.cs). Dort ist auch Strg + Z für "Ersetzen".
//
//  Tasten: Enter = Weitersuchen, Umschalt + Enter = Zurück,
//          F3 / Umschalt + F3 ebenso (auch im Hauptfenster), Esc = schließen.
// =====================================================================
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class SuchFenster : Window
{
    // ---- Was das Hauptfenster einsetzt --------------------------------
    /// <summary>Alle Funde holen (für die Liste). Läuft im Hintergrund, das Fenster bleibt bedienbar.</summary>
    public Func<SuchAnfrage, Task<List<SuchTreffer>>>? AlleSuchen { get; init; }
    /// <summary>Zum nächsten (true) bzw. vorigen (false) Fund im Plan springen.</summary>
    public Action<SuchAnfrage, bool>? Weitersuchen { get; init; }
    /// <summary>Zu einem Fund aus der Liste springen.</summary>
    public Action<SuchTreffer>? Springen { get; init; }
    /// <summary>Den markierten Fund ersetzen und weitersuchen.</summary>
    public Action<SuchAnfrage, string>? Ersetzen { get; init; }
    /// <summary>
    /// Alle Funde ersetzen. Dritter Wert: nur diese Funde (Liste gefiltert), null = alle.
    /// Ergebnis: true = es wurde etwas ersetzt (Liste neu laden).
    /// </summary>
    public Func<SuchAnfrage, string, List<SuchTreffer>?, bool>? AlleErsetzen { get; init; }
    /// <summary>Genau diesen einen Fund ersetzen (Liste gefiltert). true = ersetzt.</summary>
    public Func<SuchAnfrage, string, SuchTreffer, bool>? TrefferErsetzen { get; init; }
    /// <summary>Montag der angezeigten Woche (für "Diese Woche").</summary>
    public Func<DateOnly>? AngezeigterMontag { get; init; }

    private readonly TextBox _suchtext, _ersatz;
    private readonly ComboBox _bereich;
    private readonly CheckBox _grossKlein, _ganzeZelle;
    private readonly FrameworkElement _ersatzZeile, _ersatzKnoepfe;
    private readonly Button _ersetzenUmschalten;
    private readonly TextBlock _anzahl;
    private readonly ListBox _liste;
    private readonly Border _listeRahmen;
    private bool _listeWirdGefuellt;
    private readonly Grid _kopf;
    private readonly FrameworkElement _laufBalken;
    private int _laeuft;      // wie viele Suchen gerade laufen
    private int _suchNr;      // nur das Ergebnis der letzten Suche zählt

    // ---- 1.436: Fundliste sortieren und filtern wie in Excel ------------------
    //  Klick auf eine Überschrift = sortieren (nochmal = andersherum), ▾ daneben = Filter
    //  mit Häkchen je Wert. Ist ein Filter gesetzt, wirken Ersetzen, Alle ersetzen,
    //  Weitersuchen und Zurück nur auf das, was in der Liste zu sehen ist.
    //  VBA-Vergleich: wie AutoFilter auf einer Liste, und "Ersetzen" nur über
    //  SpecialCells(xlCellTypeVisible).
    private List<SuchTreffer> _alleTreffer = new();
    private List<SuchTreffer> _sichtbar = new();
    private string? _listenText;                                   // für welchen Suchtext die Liste gilt
    private int _sortSpalte = -1;                                  // -1 = wie gefunden (nach Datum)
    private bool _sortAbsteigend;
    private readonly Dictionary<int, HashSet<string>> _filter = new();   // Spalte -> erlaubte Werte
    private static readonly string[] Ueberschriften = { "Datum", "Name", "Spalte", "Inhalt" };

    /// <summary>Ist ein Filter gesetzt (und die Liste zu sehen)?</summary>
    private bool FilterAktiv => _filter.Count > 0 && _listeRahmen.Visibility == Visibility.Visible;

    private static Brush Schrift => (Brush)Application.Current.FindResource("LeisteSchrift");
    private static Brush SchriftLeise => (Brush)Application.Current.FindResource("LeisteSchriftLeise");

    /// <summary>Anzeigenamen der Spalten (Feld -> Überschrift im Plan).</summary>
    private static readonly Dictionary<string, string> SpaltenNamen = new()
    {
        ["Name"] = "Name", ["Org"] = "Org", ["Fahrzeug"] = "Fahrzeug", ["Taetigkeit"] = "Tätigkeit",
        ["Ort"] = "Ort", ["Hinweis"] = "Hinweis", ["Zeit"] = "Zeit", ["Auftrag"] = "Auftrag",
        ["Produkt"] = "Produkt", ["Gruende"] = "Gründe",
    };

    // Breiten der Listenspalten (Kopf und Zeilen gleich)
    private static readonly double[] Breiten = { 92, 140, 80 };

    public SuchFenster(string vorgabe, bool darfErsetzen, bool ersetzenOffen)
    {
        Title = "Suchen";
        Width = 640;
        MinWidth = 420;
        SizeToContent = SizeToContent.Height;
        // 1.436: breiter (und höher) ziehbar. Öffnet weiter in der gewohnten Größe.
        ResizeMode = ResizeMode.CanResizeWithGrip;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        Button Knopf(string text, string tipp, RoutedEventHandler klick, double links = 6)
        {
            var k = new Button { Content = text, Style = knopfStil, ToolTip = tipp,
                                 Margin = new Thickness(0, 4, 6, 4) };
            Knoepfe.Normal(k);
            k.Click += klick;
            return k;
        }

        // ---- Eingaben -----------------------------------------------------
        _suchtext = new TextBox { Text = vorgabe, FontSize = 13, Padding = new Thickness(3) };
        _ersatz = new TextBox { FontSize = 13, Padding = new Thickness(3) };
        var raster = new Grid();
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(110) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        raster.RowDefinitions.Add(new RowDefinition());
        raster.RowDefinitions.Add(new RowDefinition());
        void Zeile(int nr, string text, UIElement feld)
        {
            var wort = new TextBlock { Text = text, Foreground = Schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center };
            Grid.SetRow(wort, nr);
            Grid.SetRow(feld, nr);
            Grid.SetColumn(feld, 1);
            raster.Children.Add(wort);
            raster.Children.Add(feld);
        }
        Zeile(0, "Suchen nach:", _suchtext);
        _ersetzenUmschalten = Knopf("Ersetzen ▸", "Ersetzen ein- oder ausklappen", (_, _) => ErsetzenZeigen(_ersatzZeile!.Visibility != Visibility.Visible), 8);
        _ersetzenUmschalten.Margin = new Thickness(8, 0, 0, 0);   // steht neben dem Suchfeld
        _ersetzenUmschalten.IsEnabled = darfErsetzen;
        if (!darfErsetzen) { _ersetzenUmschalten.ToolTip = "Ersetzen geht nur, wenn du bearbeiten darfst"; ToolTipService.SetShowOnDisabled(_ersetzenUmschalten, true); }
        Grid.SetColumn(_ersetzenUmschalten, 2);
        raster.Children.Add(_ersetzenUmschalten);
        var ersatzRahmen = new Border { Child = _ersatz, Margin = new Thickness(0, 6, 0, 0) };
        Zeile(1, "Ersetzen durch:", ersatzRahmen);
        var ersatzWort = raster.Children.OfType<TextBlock>().Last();
        ersatzWort.Margin = new Thickness(0, 6, 0, 0);
        _ersatzZeile = ersatzRahmen;

        // ---- Optionen -----------------------------------------------------
        _bereich = new ComboBox { Width = 150, FontSize = 13, VerticalAlignment = VerticalAlignment.Center };
        foreach (var b in new[] { "Ganzer Plan", "Ab heute", "Angezeigte Woche" }) _bereich.Items.Add(b);
        _bereich.SelectedIndex = 0;
        _grossKlein = new CheckBox { Content = "Groß/klein beachten", Foreground = Schrift, FontSize = 13,
                                     Margin = new Thickness(0, 4, 16, 4), VerticalAlignment = VerticalAlignment.Center };
        _ganzeZelle = new CheckBox { Content = "Ganzer Zellinhalt", Foreground = Schrift, FontSize = 13,
                                     Margin = new Thickness(0, 4, 16, 4), VerticalAlignment = VerticalAlignment.Center,
                                     ToolTip = "Nur Zellen, in denen genau dieser Text steht (wie in Excel)" };
        // WrapPanel = "Zeilenumbruch für Steuerelemente": passt etwas nicht mehr daneben
        // (schmaler Bildschirm, Laptop hochkant, Blindfisch), rutscht es in die nächste Zeile
        // wie ein Wort im Text. Vorher wird das Suchfeld oben schmaler (es nimmt den Rest der Breite).
        var optionen = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        var bereichTeil = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 16, 4) };
        bereichTeil.Children.Add(new TextBlock { Text = "Suchen in:", Foreground = Schrift, FontSize = 13, Width = 110,
                                                 VerticalAlignment = VerticalAlignment.Center });
        bereichTeil.Children.Add(_bereich);
        optionen.Children.Add(bereichTeil);
        optionen.Children.Add(_grossKlein);
        optionen.Children.Add(_ganzeZelle);

        // ---- Knöpfe -------------------------------------------------------
        // Auch die Knöpfe brechen bei Platzmangel um: erst die Ersetzen-Gruppe in die nächste Zeile,
        // bei noch weniger Platz auch einzelne Knöpfe.
        var knoepfe = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        var links = new WrapPanel { Margin = new Thickness(0, 0, 18, 0) };
        links.Children.Add(Knopf("Alle suchen", "Liste aller Funde zeigen (Enter im Suchfeld)", async (_, _) => await ListeFuellen(), 0));
        links.Children.Add(Knopf("◀ Zurück", "Voriger Fund (Umschalt + F3, Umschalt + Enter)", (_, _) => Los(false)));
        links.Children.Add(Knopf("Weitersuchen ▶", "Nächster Fund (F3, Enter)", (_, _) => Los(true)));
        // 1.437 (Wunsch): kleiner laufender Balken wie unten in der Statusleiste, solange gesucht wird
        _laufBalken = LaufBalken();
        links.Children.Add(_laufBalken);
        var rechts = new WrapPanel();
        rechts.Children.Add(Knopf("Ersetzen", "Den markierten Fund ersetzen und zum nächsten gehen",
            (_, _) => EinenErsetzen(), 0));
        rechts.Children.Add(Knopf("Alle ersetzen", "Alle Funde im gewählten Bereich ersetzen, bei gesetztem Filter nur die sichtbaren (Strg + Z nimmt alles zurück)",
            (_, _) => AllesErsetzen()));
        _ersatzKnoepfe = rechts;
        knoepfe.Children.Add(links);
        knoepfe.Children.Add(rechts);

        // ---- Liste "Alle suchen" -----------------------------------------
        _anzahl = new TextBlock { Foreground = SchriftLeise, FontSize = 12, Margin = new Thickness(2, 12, 0, 4) };
        _kopf = new Grid { Margin = new Thickness(6, 0, 6, 2) };
        KopfBauen();
        _liste = new ListBox
        {
            MaxHeight = 320, MinHeight = 60, Background = Rahmenfarben.Pinsel("FeldHintergrund"),
            Foreground = Schrift, BorderThickness = new Thickness(0)
        };
        ScrollViewer.SetHorizontalScrollBarVisibility(_liste, ScrollBarVisibility.Disabled);
        _liste.SelectionChanged += (_, _) =>
        {
            if (!_listeWirdGefuellt && _liste.SelectedItem is ListBoxItem { Tag: SuchTreffer t }) Springen?.Invoke(t);
        };
        var listenTeil = new StackPanel();
        listenTeil.Children.Add(_anzahl);
        listenTeil.Children.Add(_kopf);
        listenTeil.Children.Add(_liste);
        _listeRahmen = new Border { Child = listenTeil, Visibility = Visibility.Collapsed };

        var alles = new StackPanel { Margin = new Thickness(16, 14, 16, 14) };
        alles.Children.Add(raster);
        alles.Children.Add(optionen);
        alles.Children.Add(knoepfe);
        alles.Children.Add(_listeRahmen);
        Content = alles;

        ErsetzenZeigen(ersetzenOffen && darfErsetzen);

        // ---- Tasten ---------------------------------------------------------
        PreviewKeyDown += async (_, e) =>
        {
            bool umschalt = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
            if (_filterPopup is { IsOpen: true }) return;   // Tasten im Filter-Fenster gehören dorthin
            if (e.Key == Key.Escape) { Close(); e.Handled = true; }
            else if (e.Key == Key.F3) { Los(!umschalt); e.Handled = true; }
            else if (e.Key == Key.Enter && (Keyboard.FocusedElement == _suchtext || Keyboard.FocusedElement == _ersatz))
            {
                // 1.436 (Wunsch): Enter nach neuer Eingabe = gleich "Alle suchen" und zum ersten Fund.
                // Weitere Enter gehen wie bisher von Fund zu Fund.
                e.Handled = true;
                if (_listeRahmen.Visibility != Visibility.Visible || _listenText != _suchtext.Text) await ListeFuellen();
                Los(!umschalt);
            }
        };
        Loaded += (_, _) => SuchfeldFokus();
        // Von Hand größer gezogen: die Liste nimmt die gewonnene Höhe
        SizeChanged += (_, _) => { if (SizeToContent == SizeToContent.Manual) ListeEinpassen(); };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    /// <summary>Fenster ist schon offen und man drückt nochmal Strg + F: Suchfeld markieren.</summary>
    public void SuchfeldFokus(string? neuerText = null)
    {
        if (!string.IsNullOrEmpty(neuerText)) _suchtext.Text = neuerText;
        _suchtext.Focus();
        _suchtext.SelectAll();
    }

    private void ErsetzenZeigen(bool an)
    {
        var sicht = an ? Visibility.Visible : Visibility.Collapsed;
        _ersatzZeile.Visibility = sicht;
        if (_ersatzZeile.Parent is Grid g)
            foreach (var t in g.Children.OfType<TextBlock>().Where(t => Grid.GetRow(t) == 1)) t.Visibility = sicht;
        _ersatzKnoepfe.Visibility = sicht;
        _ersetzenUmschalten.Content = an ? "Ersetzen ◂" : "Ersetzen ▸";
        Title = an ? "Suchen und Ersetzen" : "Suchen";
        if (an && IsLoaded) _ersatz.Focus();
        if (IsLoaded) Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, ListeEinpassen);
    }

    /// <summary>Die Suche aus den Feldern. null = kein Suchtext.</summary>
    private SuchAnfrage? Anfrage()
    {
        string text = _suchtext.Text;
        if (string.IsNullOrWhiteSpace(text))
        {
            _suchtext.Focus();
            return null;
        }
        DateOnly heute = Datumshilfe.Heute;
        DateOnly montag = AngezeigterMontag?.Invoke() ?? Datumshilfe.Montag(heute);
        (DateOnly? von, DateOnly? bis) = _bereich.SelectedIndex switch
        {
            1 => (heute, (DateOnly?)null),
            2 => (montag, montag.AddDays(6)),
            _ => ((DateOnly?)null, (DateOnly?)null)
        };
        return new SuchAnfrage(text, von, bis, _grossKlein.IsChecked == true, _ganzeZelle.IsChecked == true);
    }

    private void Los(bool vorwaerts)
    {
        if (FilterAktiv) { InListeWeiter(vorwaerts ? 1 : -1); return; }   // nur durch die sichtbaren Funde
        if (Anfrage() is { } a) Weitersuchen?.Invoke(a, vorwaerts);
    }

    /// <summary>Mit Filter: in der Liste eine Zeile weiter (springt dorthin), am Ende wieder vorne.</summary>
    private void InListeWeiter(int schritt)
    {
        if (_liste.Items.Count == 0) return;
        int i = _liste.SelectedIndex < 0 ? (schritt > 0 ? 0 : _liste.Items.Count - 1)
                                         : (_liste.SelectedIndex + schritt + _liste.Items.Count) % _liste.Items.Count;
        _liste.SelectedIndex = i;
        _liste.ScrollIntoView(_liste.Items[i]);
    }

    /// <summary>"Ersetzen": mit Filter den markierten (sonst ersten) sichtbaren Fund, ohne Filter wie bisher im Plan.</summary>
    private async void EinenErsetzen()
    {
        if (Anfrage() is not { } a) return;
        if (!FilterAktiv) { Ersetzen?.Invoke(a, _ersatz.Text); return; }
        if (_sichtbar.Count == 0) return;
        int i = Math.Max(0, _liste.SelectedIndex);
        if (TrefferErsetzen?.Invoke(a, _ersatz.Text, _sichtbar[i]) != true) return;
        await ListeFuellen();                 // gleiche Suche: Filter und Sortierung bleiben
        if (_liste.Items.Count > 0) { _liste.SelectedIndex = Math.Min(i, _liste.Items.Count - 1); _liste.ScrollIntoView(_liste.SelectedItem); }
    }

    /// <summary>"Alle ersetzen": mit Filter nur die sichtbaren Funde.</summary>
    private async void AllesErsetzen()
    {
        if (Anfrage() is not { } a) return;
        bool ersetzt = AlleErsetzen?.Invoke(a, _ersatz.Text, FilterAktiv ? _sichtbar.ToList() : null) == true;
        if (ersetzt && _listeRahmen.Visibility == Visibility.Visible) await ListeFuellen();
    }

    /// <summary>"Alle suchen": Funde holen. Neuer Suchtext = Filter und Sortierung zurücksetzen.</summary>
    private async Task ListeFuellen()
    {
        if (Anfrage() is not { } a || AlleSuchen == null) return;
        int nr = ++_suchNr;
        List<SuchTreffer> treffer;
        Laeuft(true);
        try { treffer = await AlleSuchen(a); }
        finally { Laeuft(false); }
        if (nr != _suchNr || !IsLoaded) return;   // inzwischen neu gesucht oder Fenster zu
        _alleTreffer = treffer;
        if (_listenText != a.Text) { _filter.Clear(); _sortSpalte = -1; _sortAbsteigend = false; }
        _listenText = a.Text;
        ListeZeigen();
        _listeRahmen.Visibility = Visibility.Visible;
        ListeSpaeterEinpassen();
    }

    /// <summary>
    /// 1.437: Höhe erst nach dem Aufbau der neuen Zeilen rechnen, und zur Sicherheit ein zweites Mal,
    /// wenn alles gezeichnet ist (Fehler: nach „Nichts gefunden“ blieb die Liste danach zu kurz).
    /// </summary>
    private void ListeSpaeterEinpassen()
    {
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, ListeEinpassen);
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle, ListeEinpassen);
    }

    private static readonly System.Globalization.CultureInfo De = System.Globalization.CultureInfo.GetCultureInfo("de-DE");

    /// <summary>Text eines Funds in einer Spalte (0 Datum, 1 Name, 2 Spalte, 3 Inhalt), wie in der Liste.</summary>
    private static string Wert(SuchTreffer t, int spalte) => spalte switch
    {
        0 => t.Datum.ToString("ddd dd.MM.yy", De),
        1 => t.Wer,
        2 => SpaltenNamen.GetValueOrDefault(t.Feld, t.Feld),
        _ => t.Text.Replace("\r", "").Replace('\n', ' ')
    };

    /// <summary>Gefiltert und sortiert in die Liste (höchstens 2000 Zeilen).</summary>
    private void ListeZeigen()
    {
        IEnumerable<SuchTreffer> menge = _alleTreffer.Where(t => _filter.All(f => f.Value.Contains(Wert(t, f.Key))));
        if (_sortSpalte >= 0)
        {
            int sp = _sortSpalte;
            menge = sp == 0
                ? (_sortAbsteigend ? menge.OrderByDescending(t => t.Datum) : menge.OrderBy(t => t.Datum))
                : (_sortAbsteigend ? menge.OrderByDescending(t => Wert(t, sp), StringComparer.Create(De, true))
                                   : menge.OrderBy(t => Wert(t, sp), StringComparer.Create(De, true)));
        }
        _sichtbar = menge.ToList();

        _listeWirdGefuellt = true;
        _liste.Items.Clear();
        const int Hoechstens = 2000;
        foreach (var t in _sichtbar.Take(Hoechstens))
        {
            var zeile = ListenZeile(Wert(t, 0), Wert(t, 1), Wert(t, 2), Wert(t, 3), fett: false);
            _liste.Items.Add(new ListBoxItem { Content = zeile, Tag = t, Foreground = Schrift, ToolTip = t.Text });
        }
        _listeWirdGefuellt = false;
        KopfBauen();
        if (IsLoaded && _listeRahmen.Visibility == Visibility.Visible) ListeSpaeterEinpassen();

        int eintraege = _alleTreffer.Select(t => t.EinsatzId).Distinct().Count();
        _anzahl.Text = _alleTreffer.Count == 0
            ? "Nichts gefunden."
            : $"{_alleTreffer.Count} Zelle{(_alleTreffer.Count == 1 ? "" : "n")} gefunden (in {eintraege} Eintr{(eintraege == 1 ? "ag" : "ägen")})" +
              (_filter.Count > 0 ? $", nach Filter zu sehen: {_sichtbar.Count}. Ersetzen wirkt nur auf diese" : "") +
              (_sichtbar.Count > Hoechstens ? $", die ersten {Hoechstens} stehen in der Liste" : "") +
              ". Klick auf eine Zeile springt dorthin.";
    }

    // ---- Laufanzeige -----------------------------------------------------------

    /// <summary>Sucht gerade etwas? Zeigt bzw. versteckt den laufenden Balken. Auch vom Hauptfenster (Weitersuchen).</summary>
    public void Laeuft(bool an)
    {
        _laeuft = Math.Max(0, _laeuft + (an ? 1 : -1));
        _laufBalken.Visibility = _laeuft > 0 ? Visibility.Visible : Visibility.Hidden;
    }

    /// <summary>Balken 60 × 4 mit einem Stück in der Akzentfarbe, das hin und her läuft (wie unten in der Statusleiste).</summary>
    private static FrameworkElement LaufBalken()
    {
        var lauf = new Border { Width = 18, Height = 4, CornerRadius = new CornerRadius(2), HorizontalAlignment = HorizontalAlignment.Left };
        lauf.SetResourceReference(Border.BackgroundProperty, "Akzent");
        var schieben = new TranslateTransform();
        lauf.RenderTransform = schieben;
        schieben.BeginAnimation(TranslateTransform.XProperty,
            new System.Windows.Media.Animation.DoubleAnimation(-18, 60, TimeSpan.FromSeconds(1.1))
                { RepeatBehavior = System.Windows.Media.Animation.RepeatBehavior.Forever });
        return new Border
        {
            Width = 60, Height = 4, CornerRadius = new CornerRadius(2), Margin = new Thickness(6, 0, 6, 0),
            VerticalAlignment = VerticalAlignment.Center, ClipToBounds = true, Child = lauf, ToolTip = "Sucht …",
            Background = new SolidColorBrush(Color.FromArgb(50, 128, 128, 128)), Visibility = Visibility.Hidden
        };
    }

    // ---- Überschriften: sortieren und filtern ---------------------------------

    private System.Windows.Controls.Primitives.Popup? _filterPopup;

    /// <summary>Überschriften neu bauen (zeigt ▲/▼ für die Sortierung und ein volles ▼ bei gesetztem Filter).</summary>
    private void KopfBauen()
    {
        _kopf.Children.Clear();
        _kopf.ColumnDefinitions.Clear();
        foreach (var b in Breiten) _kopf.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(b) });
        _kopf.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        for (int i = 0; i < Ueberschriften.Length; i++)
        {
            int spalte = i;
            bool gefiltert = _filter.ContainsKey(i);
            var text = new TextBlock
            {
                Text = Ueberschriften[i] + (_sortSpalte == i ? (_sortAbsteigend ? " ▼" : " ▲") : ""),
                FontSize = 12, FontWeight = FontWeights.SemiBold, Foreground = SchriftLeise,
                Cursor = Cursors.Hand, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis,
                ToolTip = "Klick: danach sortieren (nochmal: andersherum)", Background = Brushes.Transparent
            };
            text.MouseLeftButtonUp += (_, _) => Sortieren(spalte, _sortSpalte == spalte ? !_sortAbsteigend : false);
            var pfeil = new Button
            {
                Content = gefiltert ? "▼" : "▾", Padding = new Thickness(4, 0, 4, 0), Margin = new Thickness(2, 0, 6, 0),
                FontSize = 11, MinWidth = 0, MinHeight = 0, Cursor = Cursors.Hand, BorderThickness = new Thickness(gefiltert ? 1 : 0),
                Background = Brushes.Transparent, Foreground = gefiltert ? (Rahmenfarben.Pinsel("Akzent") ?? Schrift) : SchriftLeise,
                BorderBrush = Rahmenfarben.Pinsel("Akzent") ?? Schrift,
                ToolTip = gefiltert ? "Filter gesetzt – Klick zum Ändern" : "Filtern (wie in Excel)"
            };
            pfeil.Click += (_, _) => FilterOeffnen(spalte, pfeil);
            var zelle = new DockPanel { LastChildFill = true };
            DockPanel.SetDock(pfeil, Dock.Right);
            zelle.Children.Add(pfeil);
            zelle.Children.Add(text);
            Grid.SetColumn(zelle, i);
            _kopf.Children.Add(zelle);
        }
    }

    private void Sortieren(int spalte, bool absteigend)
    {
        _sortSpalte = spalte;
        _sortAbsteigend = absteigend;
        ListeZeigen();
    }

    /// <summary>Filter einer Spalte: Liste aller Werte mit Häkchen, Suchfeld, Sortierknöpfe – wie der Excel-Filter.</summary>
    private void FilterOeffnen(int spalte, FrameworkElement anker)
    {
        // Werte aus den Funden, die die ANDEREN Filter durchlassen (wie Excel)
        var basis = _alleTreffer.Where(t => _filter.Where(f => f.Key != spalte).All(f => f.Value.Contains(Wert(t, f.Key))));
        var werte = (spalte == 0
                ? basis.OrderBy(t => t.Datum).Select(t => Wert(t, 0))
                : basis.Select(t => Wert(t, spalte)).OrderBy(w => w, StringComparer.Create(De, true)))
            .Distinct().ToList();
        _filter.TryGetValue(spalte, out var erlaubt);

        var feld = Rahmenfarben.Pinsel("FeldHintergrund") ?? Brushes.White;
        var inhalt = new StackPanel { Margin = new Thickness(8), Width = 260 };
        var sortAuf = new Button { Content = spalte == 0 ? "Älteste zuerst" : "A → Z sortieren", Margin = new Thickness(0, 0, 6, 0) };
        var sortAb = new Button { Content = spalte == 0 ? "Neueste zuerst" : "Z → A sortieren" };
        var stil = (Style)Application.Current.FindResource("DunklerKnopf");
        sortAuf.Style = stil; sortAb.Style = stil;
        Knoepfe.Klein(sortAuf); Knoepfe.Klein(sortAb);
        var sortZeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6) };
        sortZeile.Children.Add(sortAuf);
        sortZeile.Children.Add(sortAb);
        inhalt.Children.Add(sortZeile);

        var suche = new TextBox { FontSize = 12, Padding = new Thickness(3), Margin = new Thickness(0, 0, 0, 4), ToolTip = "Werte in der Liste suchen" };
        inhalt.Children.Add(suche);
        var alle = new CheckBox { Content = "(Alle auswählen)", Foreground = Schrift, FontSize = 12, Margin = new Thickness(0, 2, 0, 2) };
        inhalt.Children.Add(alle);
        var haken = new StackPanel();
        var kaestchen = new List<CheckBox>();
        foreach (var w in werte)
        {
            var c = new CheckBox { Content = w.Length == 0 ? "(leer)" : w, Tag = w, Foreground = Schrift, FontSize = 12,
                                   Margin = new Thickness(0, 1, 0, 1), IsChecked = erlaubt == null || erlaubt.Contains(w) };
            kaestchen.Add(c);
            haken.Children.Add(c);
        }
        inhalt.Children.Add(new ScrollViewer { Content = haken, MaxHeight = 260, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });

        bool setzt = false;
        void AlleStand()
        {
            setzt = true;
            var sichtbar = kaestchen.Where(c => c.Visibility == Visibility.Visible).ToList();
            alle.IsChecked = sichtbar.All(c => c.IsChecked == true) ? true : sichtbar.Any(c => c.IsChecked == true) ? null : false;
            setzt = false;
        }
        foreach (var c in kaestchen) { c.Checked += (_, _) => { if (!setzt) AlleStand(); }; c.Unchecked += (_, _) => { if (!setzt) AlleStand(); }; }
        alle.Click += (_, _) =>
        {
            bool an = alle.IsChecked == true;
            setzt = true;
            foreach (var c in kaestchen.Where(c => c.Visibility == Visibility.Visible)) c.IsChecked = an;
            setzt = false;
            AlleStand();
        };
        // Suchfeld: wie in Excel nur passende Werte zeigen und diese ankreuzen
        suche.TextChanged += (_, _) =>
        {
            string s = suche.Text.Trim();
            setzt = true;
            foreach (var c in kaestchen)
            {
                bool passt = s.Length == 0 || ((string)c.Tag).Contains(s, StringComparison.CurrentCultureIgnoreCase);
                c.Visibility = passt ? Visibility.Visible : Visibility.Collapsed;
                if (s.Length > 0) c.IsChecked = passt;
            }
            setzt = false;
            AlleStand();
        };
        AlleStand();

        var ok = new Button { Content = "Filtern", IsDefault = true, Margin = new Thickness(0, 0, 6, 0) };   // 1.723 (Punkt 11)
        var weg = new Button { Content = "Filter entfernen", Margin = new Thickness(0, 0, 6, 0) };
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true };
        ok.Style = stil; weg.Style = stil; abbrechen.Style = stil;
        Knoepfe.Haupt(ok); Knoepfe.Normal(weg); Knoepfe.Normal(abbrechen);
        var knoepfe = new WrapPanel { Margin = new Thickness(0, 8, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(weg);
        knoepfe.Children.Add(abbrechen);
        inhalt.Children.Add(knoepfe);

        var popup = new System.Windows.Controls.Primitives.Popup
        {
            PlacementTarget = anker, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom, StaysOpen = false,
            AllowsTransparency = true,
            Child = new Border { Child = inhalt, Background = feld, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(4),
                                 BorderBrush = Rahmenfarben.Pinsel("Akzent") ?? Brushes.Gray }
        };
        // Gleiche Blindfischstufe wie das Fenster
        double f = FensterGroesse.FaktorVon(this);
        if (f != 1) inhalt.LayoutTransform = new ScaleTransform(f, f);
        void Zu() { popup.IsOpen = false; _filterPopup = null; }
        sortAuf.Click += (_, _) => { Zu(); Sortieren(spalte, false); };
        sortAb.Click += (_, _) => { Zu(); Sortieren(spalte, true); };
        abbrechen.Click += (_, _) => Zu();
        weg.Click += (_, _) => { Zu(); _filter.Remove(spalte); ListeZeigen(); };
        ok.Click += (_, _) =>
        {
            Zu();
            var an = kaestchen.Where(c => c.IsChecked == true && c.Visibility == Visibility.Visible).Select(c => (string)c.Tag).ToHashSet();
            if (an.Count == werte.Count) _filter.Remove(spalte);       // alles angehakt = kein Filter
            else _filter[spalte] = an;
            ListeZeigen();
        };
        popup.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { Zu(); e.Handled = true; }
            else if (e.Key == Key.Enter) { ok.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent)); e.Handled = true; }
        };
        popup.Closed += (_, _) => { if (_filterPopup == popup) _filterPopup = null; };
        _filterPopup = popup;
        popup.IsOpen = true;
        suche.Focus();
    }

    /// <summary>
    /// Die Fundliste so hoch, wie der Bildschirm erlaubt (höchstens 320, mindestens 60 Punkte).
    /// Bei großer Blindfischstufe oder kleinem Bildschirm wird also die Liste kürzer,
    /// statt dass das ganze Fenster scrollt. Das Hauptfenster ruft das auch nach einer
    /// neuen Blindfischstufe auf.
    /// </summary>
    public void ListeEinpassen()
    {
        if (_listeRahmen.Visibility != Visibility.Visible) return;
        // Alte Grenze erst lösen: sonst rechnet die neue Höhe mit der Liste von der vorigen Suche
        _liste.MaxHeight = SizeToContent == SizeToContent.Manual ? double.PositiveInfinity : 320;
        UpdateLayout();
        double neu;
        if (SizeToContent == SizeToContent.Manual && Content is ScrollViewer { Content: FrameworkElement inhalt } rollen)
        {
            // 1.436: von Hand größer gezogen: die Liste füllt die Höhe des Fensters
            double f = FensterGroesse.FaktorVon(this);
            neu = Math.Max(60, rollen.ActualHeight / f - (inhalt.ActualHeight - _liste.ActualHeight) - 2);
        }
        else neu = Math.Clamp(FensterGroesse.PlatzFuer(this, _liste), 60, 320);
        _liste.MaxHeight = neu;
    }

    private static Grid ListenZeile(string datum, string name, string spalte, string inhalt, bool fett)
    {
        var g = new Grid();
        foreach (var b in Breiten) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(b) });
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        string[] texte = { datum, name, spalte, inhalt };
        for (int i = 0; i < texte.Length; i++)
        {
            var t = new TextBlock
            {
                Text = texte[i], FontSize = 12, TextTrimming = TextTrimming.CharacterEllipsis, Margin = new Thickness(0, 1, 8, 1),
                Foreground = fett ? SchriftLeise : Schrift, FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal
            };
            Grid.SetColumn(t, i);
            g.Children.Add(t);
        }
        return g;
    }
}
