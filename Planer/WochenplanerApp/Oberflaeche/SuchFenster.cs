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
    /// <summary>Alle Funde holen (für die Liste).</summary>
    public Func<SuchAnfrage, List<SuchTreffer>>? AlleSuchen { get; init; }
    /// <summary>Zum nächsten (true) bzw. vorigen (false) Fund im Plan springen.</summary>
    public Action<SuchAnfrage, bool>? Weitersuchen { get; init; }
    /// <summary>Zu einem Fund aus der Liste springen.</summary>
    public Action<SuchTreffer>? Springen { get; init; }
    /// <summary>Den markierten Fund ersetzen und weitersuchen.</summary>
    public Action<SuchAnfrage, string>? Ersetzen { get; init; }
    /// <summary>Alle Funde ersetzen. Ergebnis: true = es wurde etwas ersetzt (Liste neu laden).</summary>
    public Func<SuchAnfrage, string, bool>? AlleErsetzen { get; init; }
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
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.CanMinimize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        Button Knopf(string text, string tipp, RoutedEventHandler klick, double links = 6)
        {
            var k = new Button { Content = text, Style = knopfStil, ToolTip = tipp, Padding = new Thickness(12, 5, 12, 5),
                                 Margin = new Thickness(0, 4, 6, 4) };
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
        links.Children.Add(Knopf("Alle suchen", "Liste aller Funde zeigen", (_, _) => ListeFuellen(), 0));
        links.Children.Add(Knopf("◀ Zurück", "Voriger Fund (Umschalt + F3, Umschalt + Enter)", (_, _) => Los(false)));
        links.Children.Add(Knopf("Weitersuchen ▶", "Nächster Fund (F3, Enter)", (_, _) => Los(true)));
        var rechts = new WrapPanel();
        rechts.Children.Add(Knopf("Ersetzen", "Den markierten Fund ersetzen und zum nächsten gehen",
            (_, _) => { if (Anfrage() is { } a) Ersetzen?.Invoke(a, _ersatz.Text); }, 0));
        rechts.Children.Add(Knopf("Alle ersetzen", "Alle Funde im gewählten Bereich ersetzen (Strg + Z nimmt alles zurück)",
            (_, _) => { if (Anfrage() is { } a && AlleErsetzen?.Invoke(a, _ersatz.Text) == true && _listeRahmen!.Visibility == Visibility.Visible) ListeFuellen(); }));
        _ersatzKnoepfe = rechts;
        knoepfe.Children.Add(links);
        knoepfe.Children.Add(rechts);

        // ---- Liste "Alle suchen" -----------------------------------------
        _anzahl = new TextBlock { Foreground = SchriftLeise, FontSize = 12, Margin = new Thickness(2, 12, 0, 4) };
        var kopf = ListenZeile("Datum", "Name", "Spalte", "Inhalt", fett: true);
        kopf.Margin = new Thickness(6, 0, 6, 2);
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
        listenTeil.Children.Add(kopf);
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
        PreviewKeyDown += (_, e) =>
        {
            bool umschalt = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
            if (e.Key == Key.Escape) { Close(); e.Handled = true; }
            else if (e.Key == Key.F3) { Los(!umschalt); e.Handled = true; }
            else if (e.Key == Key.Enter && Keyboard.FocusedElement is TextBox) { Los(!umschalt); e.Handled = true; }
        };
        Loaded += (_, _) => SuchfeldFokus();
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
        DateOnly heute = DateOnly.FromDateTime(DateTime.Today);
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
        if (Anfrage() is { } a) Weitersuchen?.Invoke(a, vorwaerts);
    }

    /// <summary>"Alle suchen": Liste unten füllen (höchstens 2000 Zeilen, wie viele es insgesamt sind, steht drüber).</summary>
    private void ListeFuellen()
    {
        if (Anfrage() is not { } a || AlleSuchen == null) return;
        var treffer = AlleSuchen(a);
        _listeWirdGefuellt = true;
        _liste.Items.Clear();
        const int Hoechstens = 2000;
        foreach (var t in treffer.Take(Hoechstens))
        {
            string inhalt = t.Text.Replace("\r", "").Replace('\n', ' ');
            var zeile = ListenZeile(t.Datum.ToString("ddd dd.MM.yy", System.Globalization.CultureInfo.GetCultureInfo("de-DE")), t.Wer,
                                    SpaltenNamen.GetValueOrDefault(t.Feld, t.Feld), inhalt, fett: false);
            _liste.Items.Add(new ListBoxItem { Content = zeile, Tag = t, Foreground = Schrift, ToolTip = t.Text });
        }
        _listeWirdGefuellt = false;
        int eintraege = treffer.Select(t => t.EinsatzId).Distinct().Count();
        _anzahl.Text = treffer.Count == 0
            ? "Nichts gefunden."
            : $"{treffer.Count} Zelle{(treffer.Count == 1 ? "" : "n")} gefunden (in {eintraege} Eintr{(eintraege == 1 ? "ag" : "ägen")})" +
              (treffer.Count > Hoechstens ? $", die ersten {Hoechstens} stehen in der Liste" : "") +
              ". Klick auf eine Zeile springt dorthin.";
        _listeRahmen.Visibility = Visibility.Visible;
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, ListeEinpassen);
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
        UpdateLayout();
        double platz = FensterGroesse.PlatzFuer(this, _liste);
        double neu = Math.Clamp(platz, 60, 320);
        if (Math.Abs(_liste.MaxHeight - neu) > 1) _liste.MaxHeight = neu;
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
