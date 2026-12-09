// =====================================================================
//  UrlaubFenster.cs – Fenster "Urlaub beantragen"
// =====================================================================
//  Jeder beantragt hier seinen eigenen Urlaub (erkannt am Windows-Benutzer):
//
//    Von [01.12.2026] 📅    Bis [11.12.2026] 📅
//    ┌──────────────────────────────────────────────┐
//    │ Durchschnittlich 18 % schon abwesend (NOR).   │
//    │ Höchster Tag: Mi 09.12. mit 33 %.            │
//    └──────────────────────────────────────────────┘
//    ■ Mo 07.12.  3 von 14 abwesend (21 %)
//    ■ Di 08.12.  Urlaubssperre: Inventur           (hellrot)
//    ...
//    [Abwesenheitsplaner …]          [Abbrechen] [Anmelden]
//
//  Farben siehe Plan/Abwesenheit.cs. An Tagen mit Urlaubssperre geht kein
//  Antrag (auch nicht über einen Umweg); das Fenster fragt dann, ob die
//  Tage davor und danach beantragt werden sollen.
//  Gespeichert wird im Hauptfenster (HauptFenster.Urlaub.cs), damit
//  Strg + Z dort bleibt. Ganz in Code gebaut, wie das Serienfenster.
//
//  1.499 (Anwender 09.12.2026): Unten stehen "Deine offenen Anträge"
//  (noch nicht entschieden) mit "Ändern" und "Zurückziehen". Ändern
//  schaltet das Fenster um ("Urlaubsantrag ändern"), der Antrag behält
//  seine Nummer. Steuerer sehen oben, wie viele Anträge warten.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class UrlaubFenster : Window
{
    // ---- Ergebnis (gilt nur, wenn Bestaetigt = true) ----------------
    // Das Fenster ist seit 1.30 NICHT mehr modal (Show statt ShowDialog): man kann nebenher
    // im Plan weiterarbeiten. Darum gibt es statt DialogResult die Eigenschaft Bestaetigt,
    // und das Hauptfenster macht beim Schließen (Ereignis Closed) weiter.
    // VBA-Vergleich: UserForm.Show vbModeless statt .Show vbModal.
    /// <summary>true = mit "Termine eintragen"/"Anmelden" geschlossen, false = Abbrechen oder ✕.</summary>
    public bool Bestaetigt { get; private set; }
    /// <summary>Die Tage, die beantragt werden (Arbeitstage ohne Sperre, an denen man noch nicht fehlt).</summary>
    public List<DateOnly> Tage { get; private set; } = new();
    /// <summary>1.499: Nummer des Antrags, der geändert wird (null = neuer Antrag).</summary>
    public int? AendernAntragId { get; private set; }

    private readonly PlanerDatenbank _db;
    private readonly int _mitarbeiterId;
    private readonly UrlaubRegeln _regeln;
    private readonly TextBox _von, _bis;
    private readonly TextBlock _zusammenfassung, _sperrHinweis;
    private readonly Border _zusammenfassungRahmen;
    private readonly StackPanel _tage = new();
    private readonly Button _anmelden;
    private List<TagesLage> _lage = new();
    private FrameworkElement[] _legendeSperre = Array.Empty<FrameworkElement>();

    /// <summary>Knopf "Abwesenheitsplaner …": öffnet ihn ab diesem Tag (setzt das Hauptfenster).</summary>
    public Action<DateOnly>? PlanerOeffnen { get; set; }
    /// <summary>1.499: Antrag zurückziehen (setzt das Hauptfenster, wegen Strg + Z). true = hat geklappt.</summary>
    public Func<int, bool>? Zurueckziehen { get; set; }

    private readonly StackPanel _offen = new();
    private readonly TextBlock _steuererHinweis;
    private readonly string _name;

    private static Brush Schrift => (Brush)Application.Current.FindResource("LeisteSchrift");
    private static Brush SchriftLeise => (Brush)Application.Current.FindResource("LeisteSchriftLeise");

    /// <summary>Farbe je Stufe (Hintergrund, Schrift). Auch für den Abwesenheitsplaner.</summary>
    public static (string Hinter, string Schrift) StufenFarbe(UrlaubStufe stufe) => stufe switch
    {
        UrlaubStufe.Gruen     => ("#63BE7B", "#000000"),
        UrlaubStufe.Hellgruen => ("#C6E5A3", "#000000"),
        UrlaubStufe.Gelb      => ("#FFE066", "#000000"),
        UrlaubStufe.Orange    => ("#F4A340", "#000000"),
        UrlaubStufe.Dunkelrot => ("#A50021", "#FFFFFF"),
        UrlaubStufe.Hellrot   => ("#FF9C9C", "#000000"),
        _                     => ("#4A4A50", "#BBBBBB"),
    };

    public UrlaubFenster(PlanerDatenbank db, int mitarbeiterId, string name, DateOnly vorschlagVon, UrlaubRegeln regeln)
    {
        _db = db;
        _mitarbeiterId = mitarbeiterId;
        _regeln = regeln;
        _name = name;

        Title = "Urlaub beantragen – " + name;
        Width = 560;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        // ---- Von / Bis --------------------------------------------------
        _von = Feld(Datumshilfe.Anzeige(vorschlagVon));
        _bis = Feld("");
        Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>> feiertage = (a, b) => _db.LadeFeiertage(a, b);
        var heute = DateOnly.FromDateTime(DateTime.Today);
        var datum = new Grid();
        datum.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        datum.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        var vonTeil = Beschriftet("Erster Urlaubstag", KalenderFeld.Bauen(_von, feiertage, () => vorschlagVon));
        var bisTeil = Beschriftet("Letzter Urlaubstag (leer = nur ein Tag)", KalenderFeld.Bauen(_bis, feiertage,
                            () => Datumshilfe.VersucheEingabe(_von.Text, heute, out var v) ? v : vorschlagVon));
        vonTeil.Margin = new Thickness(0, 0, 12, 0);
        Grid.SetColumn(bisTeil, 1);
        datum.Children.Add(vonTeil);
        datum.Children.Add(bisTeil);

        // ---- Zusammenfassung (Durchschnitt, höchster Tag) ---------------
        _zusammenfassung = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 13 };
        _zusammenfassungRahmen = new Border
        {
            Child = _zusammenfassung, Padding = new Thickness(10, 7, 10, 7), Margin = new Thickness(0, 12, 0, 8),
            CornerRadius = new CornerRadius(3)
        };
        _sperrHinweis = new TextBlock
        {
            TextWrapping = TextWrapping.Wrap, FontSize = 13, Foreground = Farbumwandler.Pinsel(Rahmenfarben.Aktuell.Dunkel ? "#FF8A8A" : "#B00000"),
            Margin = new Thickness(0, 0, 0, 8), Visibility = Visibility.Collapsed
        };

        // ---- Liste der Tage ---------------------------------------------
        var liste = new ScrollViewer
        {
            Content = _tage, MaxHeight = 330, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Background = Rahmenfarben.Pinsel("FeldHintergrund"), Padding = new Thickness(6, 4, 6, 4)
        };

        // ---- Legende ----------------------------------------------------
        var legende = new WrapPanel { Margin = new Thickness(0, 8, 0, 0) };
        var g = regeln.Grenzen;
        foreach (var (stufe, text) in new[]
                 {
                     (UrlaubStufe.Gruen, $"bis {g[0]} %"), (UrlaubStufe.Hellgruen, $"bis {g[1]} %"),
                     (UrlaubStufe.Gelb, $"bis {g[2]} %"), (UrlaubStufe.Orange, $"bis {g[3]} %"),
                     (UrlaubStufe.Dunkelrot, $"über {g[3]} % oder weniger als {regeln.MindestensDa} da"),
                     (UrlaubStufe.Hellrot, "Urlaubssperre"),
                 })
        {
            var kaestchen = Kaestchen(stufe);
            var wort = new TextBlock { Text = text, Foreground = SchriftLeise, FontSize = 11,
                                       Margin = new Thickness(4, 0, 12, 2), VerticalAlignment = VerticalAlignment.Center };
            legende.Children.Add(kaestchen);
            legende.Children.Add(wort);
            // "Urlaubssperre" steht nur da, wenn im Zeitraum wirklich eine Sperre ist (siehe Aktualisieren)
            if (stufe == UrlaubStufe.Hellrot) _legendeSperre = new FrameworkElement[] { kaestchen, wort };
        }
        legende.ToolTip = "Steuerer: alle da = grün, einer fehlt = gelb, zwei oder mehr = orange, bliebe keiner = dunkelrot.";

        // ---- Knöpfe -----------------------------------------------------
        var planer = new Button { Content = "Abwesenheitsplaner …", Style = knopfStil,
                                  ToolTip = "Alle Mitarbeiter mit ihren Abwesenheiten, je Tag eine Spalte" };
        Knoepfe.Normal(planer);
        planer.Click += (_, _) =>
            PlanerOeffnen?.Invoke(Datumshilfe.VersucheEingabe(_von.Text, heute, out var v) ? v : vorschlagVon);
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil };
        Knoepfe.Normal(abbrechen);
        abbrechen.Click += (_, _) => Close();   // nicht modal: IsCancel allein schließt nicht (Esc löst diesen Klick aus)
        _anmelden = new Button { Content = "Anmelden", IsDefault = true, Style = knopfStil,
                                 Margin = new Thickness(10, 0, 0, 0),
                                 ToolTip = "Urlaub beantragen. Ein Steuerer muss ihn noch genehmigen." };
        Knoepfe.Haupt(_anmelden);
        _anmelden.Click += (_, _) => Anmelden();
        var knoepfe = new DockPanel { Margin = new Thickness(0, 14, 0, 0), LastChildFill = false };
        DockPanel.SetDock(planer, Dock.Left);
        DockPanel.SetDock(_anmelden, Dock.Right);
        DockPanel.SetDock(abbrechen, Dock.Right);
        knoepfe.Children.Add(planer);
        knoepfe.Children.Add(_anmelden);
        knoepfe.Children.Add(abbrechen);

        // 1.499: Steuerer: wie viele Anträge warten (setzt das Hauptfenster über OffeneZeigen)
        _steuererHinweis = new TextBlock
        {
            TextWrapping = TextWrapping.Wrap, FontSize = 13, FontWeight = FontWeights.SemiBold, Foreground = Schrift,
            Margin = new Thickness(0, 0, 0, 10), Visibility = Visibility.Collapsed
        };

        var alles = new StackPanel { Margin = new Thickness(14) };
        alles.Children.Add(_steuererHinweis);
        alles.Children.Add(datum);
        alles.Children.Add(_zusammenfassungRahmen);
        alles.Children.Add(_sperrHinweis);
        alles.Children.Add(liste);
        alles.Children.Add(legende);
        alles.Children.Add(new TextBlock
        {
            Text = "Gezählt werden alle Abwesenden deiner Gruppe (auch beantragter Urlaub). " +
                   "Samstag, Sonntag und Feiertage werden nicht beantragt.",
            Foreground = SchriftLeise, FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 0)
        });
        alles.Children.Add(_offen);
        alles.Children.Add(knoepfe);
        Content = alles;

        _von.TextChanged += (_, _) => Aktualisieren();
        _bis.TextChanged += (_, _) => Aktualisieren();
        Loaded += (_, _) => { Aktualisieren(); OffeneAuffrischen(); _bis.Focus(); };
    }

    // =================================================================
    //  1.499: offene Anträge (eigene) und Hinweis für Steuerer
    // =================================================================

    /// <summary>Steuerer: "3 Urlaubsanträge warten auf Entscheidung" mit Link zum Abwesenheitsplaner.</summary>
    public void OffeneZeigen(int anzahl, DateOnly? ersterTag)
    {
        _steuererHinweis.Inlines.Clear();
        if (anzahl <= 0) { _steuererHinweis.Visibility = Visibility.Collapsed; return; }
        _steuererHinweis.Inlines.Add(new System.Windows.Documents.Run(
            $"❗ {anzahl} Urlaubsantr{(anzahl == 1 ? "ag wartet" : "äge warten")} auf deine Entscheidung.  "));
        var link = new System.Windows.Documents.Hyperlink(new System.Windows.Documents.Run("Im Abwesenheitsplaner zeigen …"))
        {
            Foreground = Schrift
        };
        link.Click += (_, _) => PlanerOeffnen?.Invoke(ersterTag ?? DateOnly.FromDateTime(DateTime.Today));
        _steuererHinweis.Inlines.Add(link);
        _steuererHinweis.Visibility = Visibility.Visible;
    }

    /// <summary>Liste "Deine offenen Anträge" neu aufbauen.</summary>
    private void OffeneAuffrischen()
    {
        _offen.Children.Clear();
        List<OffenerUrlaubsantrag> antraege;
        try { antraege = _db.MeineOffenenUrlaubsantraege(_mitarbeiterId); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return; }
        if (antraege.Count == 0) return;

        _offen.Margin = new Thickness(0, 12, 0, 0);
        _offen.Children.Add(new TextBlock
        {
            Text = "Deine offenen Anträge (noch nicht genehmigt)", FontSize = 13, FontWeight = FontWeights.SemiBold,
            Foreground = Schrift, Margin = new Thickness(0, 0, 0, 4)
        });
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        foreach (var a in antraege)
        {
            var zeile = new DockPanel { Margin = new Thickness(0, 2, 0, 2), LastChildFill = true };
            var weg = new Button { Content = "Zurückziehen", Style = knopfStil, Margin = new Thickness(6, 0, 0, 0),
                                   ToolTip = "Den Antrag ganz zurücknehmen (Strg + Z im Plan holt ihn zurück)" };
            Knoepfe.Normal(weg);
            weg.Click += (_, _) =>
            {
                if (Meldung.Show(this, $"Den Antrag {Zeitraum(a)} zurückziehen?", "Urlaub", MessageBoxButton.YesNo,
                                 MessageBoxImage.Question, new[] { "Zurückziehen", "Abbrechen" }) != MessageBoxResult.Yes) return;
                if (Zurueckziehen?.Invoke(a.Id) == true)
                {
                    if (AendernAntragId == a.Id) AendernBeenden();
                    OffeneAuffrischen();
                    Aktualisieren();
                }
            };
            var aendern = new Button { Content = AendernAntragId == a.Id ? "wird geändert" : "Ändern", Style = knopfStil,
                                       IsEnabled = AendernAntragId != a.Id,
                                       ToolTip = "Andere Tage wählen. Oben Von/Bis ändern, dann „Ändern“." };
            Knoepfe.Normal(aendern);
            aendern.Click += (_, _) => AendernBeginnen(a);
            DockPanel.SetDock(weg, Dock.Right);
            DockPanel.SetDock(aendern, Dock.Right);
            zeile.Children.Add(weg);
            zeile.Children.Add(aendern);
            zeile.Children.Add(new TextBlock
            {
                Text = $"{Zeitraum(a)}  ({a.Tage} Tag{(a.Tage == 1 ? "" : "e")})" +
                       (a.BeantragtAm is { } am ? $", beantragt am {am:dd.MM.yyyy}" : ""),
                FontSize = 13, Foreground = Schrift, VerticalAlignment = VerticalAlignment.Center
            });
            _offen.Children.Add(zeile);
        }
    }

    private static string Zeitraum(OffenerUrlaubsantrag a) =>
        a.Von == a.Bis ? Kurz(a.Von) : $"{Kurz(a.Von)} bis {Kurz(a.Bis)}";

    /// <summary>Fenster auf "Antrag ändern" umschalten (Von/Bis des Antrags vorbelegen).</summary>
    public void AendernBeginnen(OffenerUrlaubsantrag a)
    {
        AendernAntragId = a.Id;
        Title = "Urlaubsantrag ändern – " + _name;
        _anmelden.Content = "Ändern";
        _anmelden.ToolTip = "Den Antrag mit den neuen Tagen speichern. Ein Steuerer muss ihn noch genehmigen.";
        _von.Text = Datumshilfe.Anzeige(a.Von < Heute ? Heute : a.Von);
        _bis.Text = a.Bis == a.Von ? "" : Datumshilfe.Anzeige(a.Bis);
        Symbole.Pruefen(_anmelden);
        OffeneAuffrischen();
        Aktualisieren();
    }

    private void AendernBeenden()
    {
        AendernAntragId = null;
        Title = "Urlaub beantragen – " + _name;
        _anmelden.Content = "Anmelden";
        _anmelden.ToolTip = "Urlaub beantragen. Ein Steuerer muss ihn noch genehmigen.";
        Symbole.Pruefen(_anmelden);
    }

    private static DateOnly Heute => DateOnly.FromDateTime(DateTime.Today);

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    // =================================================================
    //  Rechnen und anzeigen
    // =================================================================

    private bool Zeitraum(out DateOnly von, out DateOnly bis, out string? fehler)
    {
        var heute = DateOnly.FromDateTime(DateTime.Today);
        fehler = null;
        bis = default;
        if (!Datumshilfe.VersucheEingabe(_von.Text, heute, out von)) { fehler = "Bitte den ersten Urlaubstag eintragen (TT.MM.JJJJ)."; return false; }
        if (string.IsNullOrWhiteSpace(_bis.Text)) bis = von;   // nur ein Tag
        else if (!Datumshilfe.VersucheEingabe(_bis.Text, heute, out bis)) { fehler = "Bitte den letzten Urlaubstag eintragen (TT.MM.JJJJ)."; return false; }
        if (bis < von) { fehler = "Der letzte Tag liegt vor dem ersten."; return false; }
        // 1.482 (Anwender 08.12.2026): Urlaub für vergangene Tage zu beantragen ist sinnlos, frühestens heute
        if (von < heute) { fehler = $"Urlaub kann frühestens ab heute ({Datumshilfe.Anzeige(heute)}) beantragt werden."; return false; }
        if (bis.DayNumber - von.DayNumber > 120) { fehler = "Bitte höchstens 120 Tage auf einmal beantragen."; return false; }
        return true;
    }

    private void Aktualisieren()
    {
        if (!IsLoaded) return;
        _tage.Children.Clear();
        _sperrHinweis.Visibility = Visibility.Collapsed;
        foreach (var teil in _legendeSperre) teil.Visibility = Visibility.Collapsed;
        _anmelden.IsEnabled = false;

        if (!Zeitraum(out var von, out var bis, out var fehler))
        {
            Zusammenfassung("⚠ " + fehler, UrlaubStufe.KeinArbeitstag);
            _lage = new();
            return;
        }
        try { _lage = Abwesenheit.Berechnen(_db, _mitarbeiterId, von, bis, _regeln, AendernAntragId); }
        catch (Exception f) { Zusammenfassung("⚠ " + Fehlerprotokoll.VerstaendlichKurz(f), UrlaubStufe.KeinArbeitstag); return; }

        foreach (var t in _lage) _tage.Children.Add(TagZeile(t));

        var arbeitstage = _lage.Where(t => t.Arbeitstag).ToList();
        if (arbeitstage.Count == 0)
        {
            Zusammenfassung("In diesem Zeitraum gibt es keinen Arbeitstag.", UrlaubStufe.KeinArbeitstag);
            return;
        }

        // Durchschnitt und höchster Tag (ohne gesperrte Tage, die gehen ja sowieso nicht)
        var zaehlen = arbeitstage.Where(t => t.Sperre == null).ToList();
        string gruppe = arbeitstage.First().Gruppe;
        bool steuerer = gruppe.Equals(Abwesenheit.SteuererGruppe, StringComparison.OrdinalIgnoreCase);
        if (zaehlen.Count > 0)
        {
            double schnitt = zaehlen.Average(t => t.Prozent);
            var hoechster = zaehlen.OrderByDescending(t => t.Prozent).ThenBy(t => t.Tag).First();
            var schlechteste = zaehlen.Max(t => t.Stufe);
            string text = steuerer
                ? $"Steuerer: im Schnitt fehlen {zaehlen.Average(t => t.Abwesend):0.#} von {zaehlen.Max(t => t.Gesamt)}. " +
                  $"Meiste Abwesende: {Kurz(hoechster.Tag)} ({hoechster.Abwesend} fehlen)."
                : $"Durchschnittlich {schnitt:0} % schon abwesend ({gruppe}). " +
                  $"Höchster Tag: {Kurz(hoechster.Tag)} mit {hoechster.Prozent} % ({hoechster.Abwesend} von {hoechster.Gesamt}).";
            if (zaehlen.Any(t => t.DanachDa < (steuerer ? 1 : _regeln.MindestensDa)))
                text += steuerer ? "\nAn manchen Tagen wäre kein Steuerer mehr da."
                                 : $"\nAn manchen Tagen wären weniger als {_regeln.MindestensDa} da.";
            Zusammenfassung(text, schlechteste);
        }
        else Zusammenfassung("Alle Tage liegen in einer Urlaubssperre.", UrlaubStufe.Hellrot);

        var gesperrt = arbeitstage.Where(t => t.Sperre != null).ToList();
        if (gesperrt.Count > 0)
        {
            foreach (var teil in _legendeSperre) teil.Visibility = Visibility.Visible;
            _sperrHinweis.Text = "⛔ Urlaubssperre: " + string.Join(", ", gesperrt.GroupBy(t => t.Sperre!.Id).Select(gr =>
                                     $"{SperrText(gr.First().Sperre!)}")) +
                                 ". Für diese Tage geht kein Antrag.";
            _sperrHinweis.Visibility = Visibility.Visible;
        }
        _anmelden.IsEnabled = arbeitstage.Any(t => t.Sperre == null && !t.SelbstAbwesend);
    }

    private void Zusammenfassung(string text, UrlaubStufe stufe)
    {
        var (hinter, schrift) = StufenFarbe(stufe);
        _zusammenfassung.Text = text;
        _zusammenfassung.Foreground = Farbumwandler.Pinsel(schrift)!;
        _zusammenfassungRahmen.Background = Farbumwandler.Pinsel(hinter)!;
    }

    /// <summary>Eine Zeile in der Tagesliste: Farbkästchen, Tag, Zahlen oder Hinweis.</summary>
    private FrameworkElement TagZeile(TagesLage t)
    {
        string text = !t.Arbeitstag ? (t.Feiertag ?? (t.Tag.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday ? "Wochenende" : ""))
                    : t.Sperre != null ? "Urlaubssperre" + (string.IsNullOrWhiteSpace(t.Sperre.Grund) ? "" : ": " + t.Sperre.Grund)
                    : t.Gesamt == 0 ? "steht an diesem Tag nicht im Plan"
                    : (t.Gruppe.Equals(Abwesenheit.SteuererGruppe, StringComparison.OrdinalIgnoreCase)
                        ? $"{t.Abwesend} von {t.Gesamt} Steuerern fehlen"
                        : $"{t.Abwesend} von {t.Gesamt} abwesend ({t.Prozent} %)")
                      + (t.SelbstAbwesend ? " – du bist schon eingetragen" : "");
        var zeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 0, 2) };
        zeile.Children.Add(Kaestchen(t.Stufe));
        zeile.Children.Add(new TextBlock
        {
            Text = Kurz(t.Tag), Width = 92, FontSize = 13, Margin = new Thickness(8, 0, 0, 0),
            Foreground = t.Arbeitstag ? Schrift : SchriftLeise, FontWeight = t.Arbeitstag ? FontWeights.SemiBold : FontWeights.Normal
        });
        zeile.Children.Add(new TextBlock { Text = text, FontSize = 13, Foreground = t.Arbeitstag ? Schrift : SchriftLeise });
        return zeile;
    }

    private static Border Kaestchen(UrlaubStufe stufe) => new()
    {
        Width = 16, Height = 16, CornerRadius = new CornerRadius(2), VerticalAlignment = VerticalAlignment.Center,
        Background = Farbumwandler.Pinsel(StufenFarbe(stufe).Hinter)!
    };

    private static readonly string[] TagKurz = { "So", "Mo", "Di", "Mi", "Do", "Fr", "Sa" };
    private static string Kurz(DateOnly tag) => $"{TagKurz[(int)tag.DayOfWeek]} {tag:dd.MM.yyyy}";

    private static string SperrText(Urlaubssperre s) =>
        (s.Von == s.Bis ? Datumshilfe.Anzeige(s.Von) : $"{Datumshilfe.Anzeige(s.Von)} bis {Datumshilfe.Anzeige(s.Bis)}") +
        (string.IsNullOrWhiteSpace(s.Grund) ? "" : $" ({s.Grund})");

    // =================================================================
    //  Anmelden
    // =================================================================

    private void Anmelden()
    {
        Aktualisieren();
        var moeglich = _lage.Where(t => t.Arbeitstag && t.Sperre == null && !t.SelbstAbwesend).Select(t => t.Tag).ToList();
        var gesperrt = _lage.Where(t => t.Arbeitstag && t.Sperre != null).ToList();
        if (moeglich.Count == 0) return;

        if (gesperrt.Count > 0)
        {
            // Für die gesperrten Tage gibt es keinen Weg. Nur die übrigen Tage anbieten.
            string frage = $"An {gesperrt.Count} Tag{(gesperrt.Count == 1 ? "" : "en")} ist Urlaubssperre " +
                           $"({string.Join(", ", gesperrt.Select(t => Kurz(t.Tag)))}). Für diese Tage geht kein Antrag.\n\n" +
                           $"Sollen die Tage davor und danach beantragt werden ({moeglich.Count} Tag{(moeglich.Count == 1 ? "" : "e")})?";
            if (Meldung.Show(this, frage, "Urlaubssperre", MessageBoxButton.YesNo, MessageBoxImage.Warning, new[] { "Übrige Tage beantragen", "Abbrechen" }) != MessageBoxResult.Yes)
                return;
        }
        Tage = moeglich;
        Bestaetigt = true;
        Close();
    }

    // ---- kleine Bauhelfer ----------------------------------------------
    private static TextBox Feld(string text) => new() { Text = text, FontSize = 13, Padding = new Thickness(3) };

    private static FrameworkElement Beschriftet(string text, FrameworkElement inhalt)
    {
        var teil = new StackPanel();
        teil.Children.Add(new TextBlock { Text = text, Foreground = SchriftLeise, FontSize = 12, Margin = new Thickness(1, 0, 0, 2) });
        teil.Children.Add(inhalt);
        return teil;
    }
}
