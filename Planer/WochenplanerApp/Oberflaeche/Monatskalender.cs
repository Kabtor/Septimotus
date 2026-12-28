// =====================================================================
//  Monatskalender.cs – kleiner Kalender zum Auswählen eines Tages
// =====================================================================
//  Klappt unter dem Datumsfeld auf (Knopf 📅). Zeigt einen Monat:
//    * oben ◀ Monat Jahr ▶ (Monat und Jahr auch direkt auswählbar)
//    * links die KW als Nummer (Klick = Montag dieser Woche)
//    * Arbeitstage fett, Samstag normal, Sonn- und Feiertage rot,
//      Tage aus dem Nachbarmonat blass, heute mit orangem Rahmen,
//      die angezeigte Woche hellblau hinterlegt
//  Ein Klick auf einen Tag meldet ihn mit dem Ereignis "TagGewaehlt".
//
//  Das WPF-eigene Calendar-Steuerelement kann keine KW-Nummern und keine
//  Feiertage, deshalb ist dieser Kalender selbst gebaut (ohne XAML,
//  alles in Code). VBA-Vergleich: wie ein UserForm, auf dem man die
//  42 Tages-Knöpfe in einer Schleife selbst anlegt.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class Monatskalender : Border
{
    /// <summary>Wird ausgelöst, wenn ein Tag angeklickt wurde.</summary>
    public event Action<DateOnly>? TagGewaehlt;

    /// <summary>Holt die Feiertage eines Zeitraums (setzt das Hauptfenster, meist db.LadeFeiertage).</summary>
    public Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>>? FeiertageLaden { get; set; }

    private static readonly CultureInfo Deutsch = new("de-DE");
    private static readonly Brush Rot = new SolidColorBrush(Color.FromRgb(0xC0, 0x00, 0x00));
    private static readonly Brush Blass = new SolidColorBrush(Color.FromRgb(0xA0, 0xA0, 0xA0));
    private static readonly Brush WocheHinterlegt = new SolidColorBrush(Color.FromRgb(0xDD, 0xEB, 0xF7));
    private static readonly Brush HeuteRahmen = new SolidColorBrush(Color.FromRgb(0xED, 0x7D, 0x31));
    private static Brush KwHintergrund => Rahmenfarben.Pinsel("FlaecheHintergrund");
    private static Brush KwSchrift => Rahmenfarben.Pinsel("LeisteSchriftLeise");

    private readonly ComboBox _monatAuswahl = new() { Width = 100, Margin = new Thickness(4, 0, 4, 0) };
    private readonly ComboBox _jahrAuswahl  = new() { Width = 70 };
    private readonly Grid _tage = new();

    private DateOnly _monat;          // immer der 1. des angezeigten Monats
    private DateOnly _markiert;       // ein Tag der Woche, die gerade im Plan steht
    private bool _wirdGefuellt;       // verhindert, dass die Auswahllisten sich gegenseitig auslösen

    public Monatskalender()
    {
        // Farben passend zu den dunklen Leisten: dunkelgrauer Rahmen,
        // die Tage auf Weiß, die KW-Spalte dunkel abgesetzt
        var dunkel = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var dunklerKnopf = (Style)Application.Current.FindResource("DunklerKnopf");
        Background = dunkel;
        BorderBrush = (Brush)Application.Current.FindResource("LeisteRand");
        BorderThickness = new Thickness(1);

        // ---- Kopf: ◀ Monat Jahr ▶ -------------------------------------
        var zurueck = new Button { Content = "◀", Style = dunklerKnopf, Padding = new Thickness(8, 2, 8, 2), ToolTip = "Monat zurück" };
        var vor     = new Button { Content = "▶", Style = dunklerKnopf, Padding = new Thickness(8, 2, 8, 2),
                                   Margin = new Thickness(4, 0, 0, 0), ToolTip = "Monat vor" };
        zurueck.Click += (_, _) => ZeigeMonat(_monat.AddMonths(-1));
        vor.Click     += (_, _) => ZeigeMonat(_monat.AddMonths(1));

        for (int m = 1; m <= 12; m++)
            _monatAuswahl.Items.Add(Deutsch.DateTimeFormat.GetMonthName(m));
        int diesesJahr = Datumshilfe.Heute.Year;
        for (int j = diesesJahr - 5; j <= diesesJahr + 5; j++)
            _jahrAuswahl.Items.Add(j);

        _monatAuswahl.SelectionChanged += (_, _) => AuswahlGeaendert();
        _jahrAuswahl.SelectionChanged  += (_, _) => AuswahlGeaendert();

        var kopf = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center };
        kopf.Children.Add(zurueck);
        kopf.Children.Add(_monatAuswahl);
        kopf.Children.Add(_jahrAuswahl);
        kopf.Children.Add(vor);

        // ---- Raster: 8 Spalten (KW + Mo..So), 7 Zeilen (Kopf + 6 Wochen) ----
        for (int s = 0; s < 8; s++) _tage.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        for (int z = 0; z < 7; z++) _tage.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        // ---- Fuß: Heute -------------------------------------------------
        var heute = new Button { Content = "Heute", Style = dunklerKnopf, Padding = new Thickness(12, 2, 12, 2),
                                 Margin = new Thickness(0, 6, 0, 0), HorizontalAlignment = HorizontalAlignment.Center };
        heute.Click += (_, _) => TagGewaehlt?.Invoke(Datumshilfe.Heute);

        // Aufbau von oben nach unten: Kopf, weiße Tagesfläche, "Heute" (alles im dunklen Rahmen)
        var tagesFlaeche = new Border
        {
            Background = Brushes.White, CornerRadius = new CornerRadius(3),
            Margin = new Thickness(0, 6, 0, 0), Child = _tage, ClipToBounds = true
        };
        var alles = new StackPanel { Margin = new Thickness(8) };
        alles.Children.Add(kopf);
        alles.Children.Add(tagesFlaeche);
        alles.Children.Add(heute);
        Child = alles;
    }

    /// <summary>Kalender auf den Monat von "tag" stellen; "markiert" = Woche im Plan.</summary>
    /// <summary>Nachttest 28.12.2026: gewählter Tag (z. B. „Einplanen am“) in der Akzentfarbe, null = keiner.</summary>
    public DateOnly? GewaehlterTag { get; set; }

    public void Zeigen(DateOnly tag, DateOnly markiert)
    {
        _markiert = markiert;
        ZeigeMonat(tag);
    }

    private void AuswahlGeaendert()
    {
        if (_wirdGefuellt || _monatAuswahl.SelectedIndex < 0 || _jahrAuswahl.SelectedItem is not int jahr) return;
        ZeigeMonat(new DateOnly(jahr, _monatAuswahl.SelectedIndex + 1, 1));
    }

    /// <summary>Baut die Tage des Monats auf, in dem "tag" liegt.</summary>
    private void ZeigeMonat(DateOnly tag)
    {
        _monat = new DateOnly(tag.Year, tag.Month, 1);

        // Auswahllisten nachziehen, ohne dass sie ZeigeMonat erneut auslösen
        _wirdGefuellt = true;
        _monatAuswahl.SelectedIndex = _monat.Month - 1;
        if (!_jahrAuswahl.Items.Contains(_monat.Year)) _jahrAuswahl.Items.Add(_monat.Year);
        _jahrAuswahl.SelectedItem = _monat.Year;
        _wirdGefuellt = false;

        _tage.Children.Clear();

        // Dunkler Hintergrund für die KW-Spalte (liegt hinter den KW-Knöpfen, über alle 7 Zeilen)
        var kwStreifen = new Border { Background = KwHintergrund };
        Grid.SetRowSpan(kwStreifen, 7);
        Platziere(kwStreifen, 0, 0);

        // Kopfzeile: KW Mo Di Mi Do Fr Sa So
        string[] kopf = { "KW", "Mo", "Di", "Mi", "Do", "Fr", "Sa", "So" };
        for (int s = 0; s < 8; s++)
        {
            var t = new TextBlock
            {
                Text = kopf[s], FontWeight = FontWeights.SemiBold, HorizontalAlignment = HorizontalAlignment.Center,
                Foreground = s == 0 ? KwSchrift : s == 7 ? Rot : Brushes.Black, Margin = new Thickness(0, 3, 0, 3)
            };
            Platziere(t, 0, s);
        }

        // Erster angezeigter Tag = Montag der Woche, in der der 1. liegt; 6 Wochen = 42 Tage
        DateOnly start = Datumshilfe.Montag(_monat);
        DateOnly ende = start.AddDays(41);
        var feiertage = FeiertageLaden?.Invoke(start, ende) ?? new Dictionary<DateOnly, Feiertag>();
        DateOnly heute = Datumshilfe.Heute;
        DateOnly markiertMontag = Datumshilfe.Montag(_markiert);

        for (int woche = 0; woche < 6; woche++)
        {
            DateOnly montag = start.AddDays(7 * woche);

            // KW-Nummer: Klick springt auf den Montag
            var kwKnopf = new Button
            {
                Content = Datumshilfe.Kalenderwoche(montag).Woche.ToString(),
                Style = (Style)Application.Current.FindResource("KalenderTag"),
                Foreground = KwSchrift, Tag = montag, ToolTip = "Diese Woche zeigen"
            };
            kwKnopf.Click += TagKnopf_Click;
            System.Windows.Automation.AutomationProperties.SetName(kwKnopf, "Kalenderwoche " + kwKnopf.Content);
            Platziere(kwKnopf, woche + 1, 0);

            for (int t = 0; t < 7; t++)
            {
                DateOnly datum = montag.AddDays(t);
                feiertage.TryGetValue(datum, out var feiertag);
                bool frei = datum.DayOfWeek == DayOfWeek.Sunday || feiertag?.IstFrei == true;
                bool arbeitstag = datum.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday) && !frei;

                var knopf = new Button
                {
                    Content = datum.Day.ToString(),
                    Style = (Style)Application.Current.FindResource("KalenderTag"),
                    Tag = datum,
                    FontWeight = arbeitstag ? FontWeights.Bold : FontWeights.Normal,
                    Foreground = datum.Month != _monat.Month ? Blass : frei ? Rot : Brushes.Black,
                    ToolTip = Datumshilfe.AnzeigeMitWochentag(datum) + (feiertag != null ? "\n" + feiertag.Name : "")
                };
                if (montag == markiertMontag) knopf.Background = WocheHinterlegt;
                if (datum == heute) { knopf.BorderBrush = HeuteRahmen; knopf.BorderThickness = new Thickness(2); }
                if (datum == GewaehlterTag) { knopf.SetResourceReference(BackgroundProperty, "Akzent"); knopf.Foreground = Brushes.White; }
                // Name für Bildschirmleser: ganzes Datum statt nur „29“ (Nachttest 28.12.2026, Punkt 58)
                System.Windows.Automation.AutomationProperties.SetName(knopf, Datumshilfe.AnzeigeMitWochentag(datum)
                    + (feiertag != null ? ", " + feiertag.Name : "") + (datum == heute ? ", heute" : "") + (datum == GewaehlterTag ? ", gewählt" : ""));
                knopf.Click += TagKnopf_Click;
                Platziere(knopf, woche + 1, t + 1);
            }
        }
    }

    private void TagKnopf_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button { Tag: DateOnly tag })
            TagGewaehlt?.Invoke(tag);
    }

    /// <summary>Setzt ein Element in Zeile/Spalte des Rasters (wie Cells(zeile, spalte)).</summary>
    private void Platziere(UIElement element, int zeile, int spalte)
    {
        Grid.SetRow(element, zeile);
        Grid.SetColumn(element, spalte);
        _tage.Children.Add(element);
    }
}
