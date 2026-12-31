// =====================================================================
//  MyPlaner.cs – My-Planer: Kalender wie in Outlook (1.292, Modus seit 1.294)
// =====================================================================
//  Wunsch 04.12.2026:
//   * Ein Modus im Hauptfenster (wie Horizontal), kein eigenes Fenster:
//     KW-Leiste, Zahnrad und Zoom (Strg + Mausrad) gelten wie im Plan.
//   * Ansichten Tag, Arbeitswoche, Woche, Monat (endlos nach oben und
//     unten scrollend, links schmal die KW). Planungsansicht: MyPlaner.Planung.cs.
//   * Strg + Mausrad kippen oder Pfeil links/rechts: in die Länge
//     strecken oder kürzen (Monat: Zeilenhöhe, Tag/Woche: Stundenhöhe).
//   * Neuer Termin: Tag anklicken, lostippen, Enter – oder Doppelklick.
//     Das Terminfenster (TerminFenster.cs) sperrt die anderen Fenster nicht.
//   * Termine packen und auf einen anderen Tag oder eine andere Uhrzeit
//     ziehen; in Tag/Woche am oberen/unteren Rand länger oder kürzer
//     ziehen. Die Uhrzeit landet als Text in "Zeit" (Regel 9.1).
//   * Samstag, Sonntag und Feiertage mit eigenem Hintergrund (Farben aus
//     dem Design), Samstag/Sonntag schmaler, Wochentagsfarben oben und im
//     Tag nur klein in der Ecke.
//   * Laden: zuerst die sichtbaren Wochen, eine nach der anderen im
//     Hintergrund; jede erscheint, sobald sie da ist.
//  Die Daten kommen über das Hauptfenster (HauptFenster.MyPlaner.cs).
//  VBA-Vergleich: ein Blatt, dessen Inhalt ein Makro per Code aufbaut.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class MyPlaner : DockPanel
{
    // Wunsch 04.12.2026: Tag, Woche, 3 Wochen, Monat, Planungsansicht. Ob Sa/So mit zu sehen sind,
    // schaltet ein eigener Knopf hinter dem Datum um (_nurArbeitstage), für Woche, 3 Wochen und Monat.
    private enum Art { Tag, Woche, DreiWochen, Monat, Planung }

    /// <summary>Nur Montag bis Freitag zeigen (Woche, 3 Wochen, Monat). Wird gemerkt.</summary>
    private bool _nurArbeitstage;

    /// <summary>Monat und 3 Wochen sind dasselbe Kästchen-Gitter (Wochen untereinander, endlos scrollbar).</summary>
    private bool Gitter => _art is Art.Monat or Art.DreiWochen;

    /// <summary>Welche Wochentage (0 = Montag … 6 = Sonntag) als Spalte erscheinen.</summary>
    private int[] TagSpalten => _nurArbeitstage ? new[] { 0, 1, 2, 3, 4 } : new[] { 0, 1, 2, 3, 4, 5, 6 };

    private Button? _arbeitstageKnopf;
    private ComboBox? _personWahl;

    /// <summary>Woran man beim Ziehen erkennt, über welchem Tag die Maus ist (Tag-Eigenschaft der Flächen).</summary>
    /// Planungsansicht: Person = Zeile der Person, Fahrzeug = Fahrzeugstreifen.
    private sealed record TagZiel(DateOnly Tag, bool Raster, int? Person = null, int? Fahrzeug = null);

    /// <summary>Ein laufendes Ziehen: Verschieben (Modus 0) oder oberen (1) / unteren (2) Rand ziehen.</summary>
    private sealed class Zug
    {
        public required PlanZeile Z;
        public required Border Karte;
        public Point Start;
        public int Modus;
        public double Greif;              // Stunden zwischen Kartenoberkante und Mauspunkt
        public TimeSpan? Von, Bis;        // Uhrzeit vorher (null = Tagestermin)
        public bool Laeuft, HatZiel, ZielRaster;
        public DateOnly ZielTag;
        public int? ZielPerson, ZielFahrzeug;   // Planungsansicht
        public TimeSpan NeuVon, NeuBis;
    }

    private static readonly CultureInfo De = CultureInfo.GetCultureInfo("de-DE");
    private readonly HauptFenster _plan;
    private Func<DateOnly, List<PlanZeile>>? _lader;
    /// <summary>Mit welchem Design/Benutzer die Wochen geladen sind (siehe PlanGeladen).</summary>
    private string? _ladeSchluessel;
    private int _personId;
    private string _personName;
    private Art _art;

    /// <summary>1.786: gerade gezeigte Ansicht für die F1-Hilfe (Tag, Woche, DreiWochen, Monat, Planung).</summary>
    internal string AnsichtName => _art.ToString();
    private DateOnly _anker;
    private DateOnly _planMontag;
    private double _streckung;
    private bool _gebaut;

    // Geladene Wochen (Montag -> Zeilen wie im Plan); veraltete werden im Hintergrund frisch geholt
    private readonly Dictionary<DateOnly, List<PlanZeile>> _wochen = new();
    private readonly HashSet<DateOnly> _veraltet = new();
    private readonly List<DateOnly> _schlange = new();

    private readonly Grid _wurzel = new();
    private readonly Grid _flaeche = new();

    // Bild hinter dem Kalender wie hinter dem Plan (Blaupause: Mast-Zeichnung), gleiche Lage wie im Plan
    private readonly Image _bild = new()
    {
        Stretch = Stretch.Uniform, StretchDirection = StretchDirection.Both, IsHitTestVisible = false,
        HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
        Margin = new Thickness(60, 80, 60, 60)
    };

    /// <summary>
    /// Hintergrund, Bild und Schriftfarbe aus dem Design (beim Start und nach jedem Laden, Design kann
    /// gewechselt haben). Der Hintergrund liegt unter dem Bild, die Kalenderfläche darüber ist durchsichtig.
    /// </summary>
    private void HintergrundSetzen()
    {
        var grund = _plan.MyPlanHintergrund;
        // Grundfarbe: bei Muster/Bild die erste Farbe des Designs (Blaupause: das Papierblau), nicht Weiß
        _kartenGrund = grund is SolidColorBrush ? Grundfarbe(grund) : _plan.MyPlanGrundfarbe ?? Grundfarbe(grund);
        var ruhig = Gedaempft(_kartenGrund);
        // Wunsch 04.12.2026: einfarbige Hintergründe bekommen einen ganz leichten Verlauf (oben heller, unten dunkler)
        _wurzel.Background = grund is SolidColorBrush ? Verlauf(ruhig) : grund;
        // Wunsch 04.12.2026: Muster, Verlauf und großes Bild (Blaupause, Glas, Bento ...) wirkten im
        // Kalender viel kräftiger als im Plan, weil hier große freie Flächen sind. Darüber liegt
        // deshalb ein Schleier aus der (gedämpften) Grundfarbe.
        bool muster = grund is not SolidColorBrush || _plan.MyPlanBild != null;
        _flaeche.Background = muster ? new SolidColorBrush(Color.FromArgb(0xB3, ruhig.R, ruhig.G, ruhig.B)) : Brushes.Transparent;
        _flaeche.SetValue(TextElement.ForegroundProperty, _plan.MyPlanSchrift);
        _bild.Source = _plan.MyPlanBild;
        _bild.Stretch = _plan.MyPlanBildFuellen ? Stretch.UniformToFill : Stretch.Uniform;   // wie im Plan
        _bild.Margin = _plan.MyPlanBildFuellen ? new Thickness(0) : new Thickness(60, 80, 60, 60);
        _bild.Visibility = _bild.Source == null ? Visibility.Collapsed : Visibility.Visible;
    }
    private readonly Canvas _ueber = new() { IsHitTestVisible = false };
    private ScrollViewer? _roller;
    private readonly TextBlock _titel = new() { FontSize = 16, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(14, 0, 14, 0) };
    private readonly Dictionary<Art, Button> _artKnoepfe = new();

    private DateOnly? _gewaehlt;
    private readonly Dictionary<DateOnly, Panel> _tagPlatz = new();
    private readonly Dictionary<DateOnly, Border> _tagRahmen = new();
    private readonly Dictionary<DateOnly, FrameworkElement> _spalten = new();   // Tag/Woche: Stundenspalte je Tag
    private TextBox? _schnell;
    private Zug? _zug;

    /// <summary>1.522: Merker, die das Neuzeichnen aufhalten, als Text für den Wachhund (HauptFenster.Wachhund.cs).</summary>
    internal string Zustand() =>
        $"Ansicht {_art}, Ziehen {_zug != null}, Balken ziehen {_balkenZug != null}, Mausrad-Rollen {_mitteLaeuft}, " +
        $"baut gerade {_bautGerade}, Neuzeichnen geplant {_neuzeichnenGeplant}, Vorladen {_vorladenLaeuft}, markiert {_planMehr.Count}";
    private Border? _geist;

    // Monat: erste gezeigte Woche, Anzahl Wochen (wächst beim Scrollen), Zeilen je Montag
    private DateOnly _monatErste;
    private int _monatWochen;
    private readonly Dictionary<DateOnly, Grid> _monatReihen = new();
    private Grid? _monatKopf;
    private bool _bautGerade;

    // Monat: Höhe einer Woche. Wunsch: genau ein Monat im Bild wie in Outlook (5 oder 6 Wochen), mal Streckung
    private double _monatPlatz;
    private int _monatZeilen = 5;
    private double ZeilenHoehe => Math.Max(60, _monatPlatz > 200 ? _monatPlatz / _monatZeilen : 132) * _streckung;

    /// <summary>Wie viele Wochen (Zeilen) der Monat von diesem Tag hat: 5 oder 6 (Februar auch 4).</summary>
    private static int WochenImMonat(DateOnly tag)
    {
        var erster = new DateOnly(tag.Year, tag.Month, 1);
        var letzter = erster.AddMonths(1).AddDays(-1);
        return (Datumshilfe.Montag(letzter).DayNumber - Datumshilfe.Montag(erster).DayNumber) / 7 + 1;
    }

    /// <summary>Monat: erster Montag des Monats von "tag" (die Zeile, die oben stehen soll).</summary>
    private static DateOnly MonatsAnfang(DateOnly tag) => Datumshilfe.Montag(new DateOnly(tag.Year, tag.Month, 1));
    // Tag/Woche: gezeigte Stunden (Wunsch: 6 bis 17 Uhr, Rechtsklick auf die Uhrzeiten links ändert es).
    // Eine Stunde ist so hoch, dass die gezeigten Stunden ins Bild passen (mal Streckung).
    private int _vonStunde, _bisStunde;
    private double _platzHoehe;
    private double _ganzHoehe;   // Ganztägig-Zeile: gezogene Höhe, 0 = automatisch
    private double _platzKorrektur;        // Unterschied geschätzte/echte Höhe für die Stunden
    private bool _hoeheNachgerechnet;      // gerade wegen der Höhe neu gezeichnet (nicht noch einmal)
    private int Stunden => Math.Max(1, _bisStunde - _vonStunde);
    private double StundenHoehe => Math.Max(30, _platzHoehe > 200 ? _platzHoehe / Stunden : 44) * _streckung;
    private double Y(TimeSpan t) => (t.TotalHours - _vonStunde) * StundenHoehe;
    private double StundeBei(double y) => y / StundenHoehe + _vonStunde;
    private TimeSpan Anfang => TimeSpan.FromHours(_vonStunde);
    private TimeSpan Ende => TimeSpan.FromHours(_bisStunde);
    private static DateOnly Heute => Datumshilfe.Heute;
    private const double Lineal = 56, KwBreite = 22;

    public MyPlaner(HauptFenster plan, int personId, string personName)
    {
        _plan = plan;
        _personId = personId;
        _personName = personName;
        var gemerkt = HauptFenster.MyPlanerGemerkt;
        // Früher gab es "Arbeitswoche" als eigene Ansicht: wird zu Woche mit nur Arbeitstagen
        // 1.431: Arbeitswoche ist jetzt die Vorgabe. Gemerkte Werte von vor 1.431 (Stand unter 3)
        // einmal auf Arbeitswoche stellen; wer danach "Ganze Woche" wählt, behält das.
        _nurArbeitstage = gemerkt.NurArbeitstage || gemerkt.Ansicht == "Arbeitswoche" || gemerkt.Stand < 3;
        _art = gemerkt.Ansicht == "Arbeitswoche" ? Art.Woche
             : Enum.TryParse<Art>(gemerkt.Ansicht, out var a) ? a : Art.Monat;
        // 1.312: In 1.306/1.307 hat Strecken in der Planungsansicht die gemeinsame Streckung verstellt
        // (danach zeigten 3 Wochen nur eine, Monat zwei Wochen, Woche nur 6–10 Uhr). Einmal zurück auf normal.
        _streckung = gemerkt.Stand < 2 ? 1.0 : Math.Clamp(gemerkt.Streckung, 0.5, 3.0);   // 1.344: versehentliche Streckung einmal zurücksetzen
        _vonStunde = Math.Clamp(gemerkt.VonStunde, 0, 23);
        _bisStunde = Math.Clamp(gemerkt.BisStunde, _vonStunde + 1, 24);
        _ganzHoehe = Math.Clamp(gemerkt.GanzHoehe, 0, 2000);
        _planTagBreite = Math.Clamp(gemerkt.PlanTagBreite, 0, PlanTagMax);
        _anker = Heute;
        Focusable = true;
        FocusVisualStyle = null;

        var leiste = LeisteBauen();
        _leiste = leiste;
        LeisteZoomen();
        SetDock(leiste, Dock.Top);
        Children.Add(leiste);
        _wurzel.Children.Add(_bild);
        HintergrundSetzen();
        _wurzel.Children.Add(_flaeche);
        _wurzel.Children.Add(_ueber);
        Children.Add(_wurzel);

        PreviewKeyDown += Taste;
        PreviewTextInput += Getippt;
        PoolZiehenEinrichten();
        // Tag/Woche: Stunden passen ins Bild; Fenster größer/kleiner (oder erstes Anzeigen) = neu einpassen
        SizeChanged += (_, e) =>
        {
            if (!_gebaut) return;
            // Planungsansicht: Zeitstrahl passt sich der Breite an
            // 1.313: Beim Zoomen (Strg + Mausrad) ändert sich die Breite bei jedem Rasten. Nicht jedes Mal neu
            // bauen (das ruckelte stark), sondern erst, wenn 0,3 Sekunden Ruhe ist.
            if (_art == Art.Planung && e.WidthChanged && Math.Abs(e.NewSize.Width - _planBreiteGebaut) > 20) { PlanungSpaeterBauen(); return; }
            if (!e.HeightChanged || Math.Abs(e.NewSize.Height - e.PreviousSize.Height) <= 20) return;
            // 1.365 (Wunsch 05.12.2026): Zoomen mit zwei Fingern / Strg + Mausrad war hakelig, weil Tag, Woche,
            // 3 Wochen und Monat bei JEDEM Zoomschritt komplett neu gebaut wurden. Jetzt wie bei der Planungsansicht
            // (1.313) erst, wenn 0,3 Sekunden Ruhe ist. VBA-Vergleich: Application.OnTime statt bei jedem Ereignis rechnen.
            EinpassenSpaeter();
        };
        // Klick in den Kalender: Tastatur zum Kalender (für Strg+Z, Tippen ...). NICHT bei Klicks in die
        // Knopfleiste oder in die aufgeklappte Personenliste, sonst klappt die Liste sofort wieder zu
        // und man kann keine andere Person wählen.
        PreviewMouseDown += MitteGedrueckt;   // Scrollen mit gedrücktem Mausrad (unten)
        PreviewMouseUp += MitteLosgelassen;
        PreviewMouseDown += (_, e) =>
        {
            if (e.OriginalSource is not DependencyObject quelle) return;
            // Text-Stücke (Run) sind kein Visual: zum umgebenden Element hochgehen
            while (quelle is not Visual && LogicalTreeHelper.GetParent(quelle) is { } eltern) quelle = eltern;
            if (quelle is not Visual || !_wurzel.IsAncestorOf(quelle)) return;
            if (Keyboard.FocusedElement is not TextBox and not ComboBox) Focus();
        };
    }

    // =================================================================
    //  Vom Hauptfenster: Woche geladen (Start, KW-Leiste, Speichern, Kollegen)
    // =================================================================

    /// <summary>
    /// Das Hauptfenster hat eine Woche geladen. Neue Woche (KW-Leiste, Strg + Bild): dorthin springen.
    /// Gleiche Woche (gespeichert, Kollege hat etwas geändert): sichtbare Wochen frisch holen.
    /// </summary>
    public void PlanGeladen(DateOnly montag, List<PlanZeile> zeilen)
    {
        // Design kann gewechselt haben: Hintergrund und Schrift neu
        HintergrundSetzen();
        bool neueWoche = montag != _planMontag;
        _planMontag = montag;
        _lader = _plan.MyWochenLader();
        // Design gewechselt (andere Wochentags-/Zeilenfarben)? Dann sind ALLE anderen Wochen mit den
        // alten Farben geladen, auch die, die gerade noch im Hintergrund laden. Diese Ladungen zählen
        // nicht mehr (_verlangt +1), alle Wochen werden mit dem neuen Design frisch geholt.
        // VBA-Vergleich: nach dem Wechsel der Designvorlage alle Blätter neu berechnen lassen.
        string schluessel = _plan.MyLadeSchluessel();
        if (_ladeSchluessel != null && schluessel != _ladeSchluessel)
            foreach (var m in _wochen.Keys.Concat(_laeuft).Distinct().ToList())
                if (m != montag) _verlangt[m] = _verlangt.GetValueOrDefault(m) + 1;
        _ladeSchluessel = schluessel;
        _wochen[montag] = zeilen.Where(z => !z.IstOutlook).ToList();
        _veraltet.Remove(montag);
        _ausGemerkt.Remove(montag);   // 1.368
        if (!_gebaut)
        {
            _gebaut = true;
            _anker = Datumshilfe.Montag(Heute) == montag ? Heute : montag;
            Zeigen(zuAnker: true);
            Dispatcher.BeginInvoke(DispatcherPriority.Input, FokusHolen);
            return;
        }
        if (neueWoche)
        {
            if (Gitter && !SichtbareWochen().Contains(montag)) { _anker = montag; Zeigen(zuAnker: true); return; }
            // 1.517: Planungsansicht: liegt die Woche schon im Bild (seitlich gerollt, Hauptfenster zieht nach), nicht springen
            if (!Gitter && Datumshilfe.Montag(_anker) != montag && !(_art == Art.Planung && PlanungWochen().Contains(montag)))
            {
                _anker = montag.AddDays(((int)_anker.DayOfWeek + 6) % 7);
                Zeigen(zuAnker: true);
                return;
            }
        }
        // Daten können sich geändert haben: andere gemerkte Wochen gelten als veraltet
        foreach (var m in _wochen.Keys) if (m != montag) _veraltet.Add(m);
        WocheNeuZeichnen(montag);
        Sicherstellen(SichtbareWochen(), vorne: true);
    }

    // =================================================================
    //  Leiste oben
    // =================================================================

    private FrameworkElement LeisteBauen()
    {
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        Button Knopf(string text, string tipp, Action klick)
        {
            var k = new Button { Content = text, Style = knopfStil, Padding = new Thickness(12, 4, 12, 4), Margin = new Thickness(3, 6, 3, 6), ToolTip = tipp };
            k.Click += (_, _) => klick();
            return k;
        }
        // 1.365 (Wunsch 05.12.2026): durchsichtiger Hintergrund, damit auch die Lücken zwischen den Knöpfen zur
        // Leiste gehören. Ohne Hintergrund "traf" man dort die Kalenderfläche dahinter, und Strg + Mausrad oder
        // zwei Finger zoomten den Plan statt die Blindfischstufe zu ändern.
        var leiste = new DockPanel { LastChildFill = true, Background = Brushes.Transparent };
        var links = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(8, 0, 0, 0) };
        foreach (var (art, text, tipp) in new[]
                 {
                     (Art.Tag, "Tag", "Ein Tag mit Uhrzeiten"),
                     (Art.Woche, "Woche", "Eine Woche mit Uhrzeiten"),
                     (Art.DreiWochen, "3 Wochen", "Drei Wochen untereinander, viel Platz je Tag (endlos scrollbar)"),
                     (Art.Monat, "Monat", "Ein Monat, Wochen untereinander, endlos nach oben und unten"),
                     (Art.Planung, "Planungsansicht", "Eine Woche: alle Leute untereinander, darunter die Fahrzeuge (wer hat es, grau = nicht verfügbar)")
                 })
        {
            var k = Knopf(text, tipp, () => ArtSetzen(art));
            _artKnoepfe[art] = k;
            links.Children.Add(k);
        }
        links.Children.Add(new Border { Width = 16 });
        // Wunsch 04.12.2026: "Heute" zwischen den Pfeilen
        var nav = new StackPanel { Orientation = Orientation.Horizontal };
        nav.Children.Add(Knopf("◀", "Zurück", () => Blaettern(-1)));
        nav.Children.Add(Knopf("Heute", "Zum heutigen Tag", ZuHeute));
        nav.Children.Add(Knopf("▶", "Weiter", () => Blaettern(1)));
        _titel.TextTrimming = TextTrimming.CharacterEllipsis;
        // Wunsch 04.12.2026: Klick auf Datum/KW = KW-Übersicht wie im Listenplan (Klick auf den farbigen Rand)
        _titel.Background = Brushes.Transparent;
        _titel.Cursor = Cursors.Hand;
        _titel.ToolTip = "Klick: Kalenderwoche auswählen";
        _titel.MouseLeftButtonUp += (_, e) =>
        {
            e.Handled = true;
            _plan.MyKwAuswahl(_anker, montag =>
            {
                // gleicher Wochentag in der gewählten Woche (bei Arbeitswoche höchstens Freitag)
                int tag = (int)_anker.DayOfWeek == 0 ? 6 : (int)_anker.DayOfWeek - 1;
                if (_nurArbeitstage) tag = Math.Min(tag, 4);
                _anker = montag.AddDays(tag);
                _gewaehlt = null;
                _plan.MyZeigeWoche(_anker);
                Zeigen(zuAnker: true);
            });
        };
        // Hinter dem Datum: ganze Woche oder nur Arbeitstage (bei Woche, 3 Wochen, Monat, Planung)
        _arbeitstageKnopf = Knopf("", "Umschalten: Arbeitswoche (Mo–Fr) oder ganze Woche (Mo–So)", () =>
        {
            if (Gitter && _roller != null && _gewaehlt == null) _anker = _art == Art.Monat ? MonatImBild() : ObersterMonatsTag();
            _nurArbeitstage = !_nurArbeitstage;
            Merken();
            Zeigen(zuAnker: true);
        });

        var rechts = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center };
        SetDock(rechts, Dock.Right);
        if (_plan.MyDarfAndere)
        {
            var personen = _plan.MyPersonen().Select(p => new PersonWahl(p.Id, p.Name)).ToList();
            if (!personen.Any(p => p.Id == _personId)) personen.Insert(0, new PersonWahl(_personId, _personName));
            var wahl = _personWahl = new ComboBox { ItemsSource = personen, MinWidth = 170, Margin = new Thickness(4, 8, 4, 8), VerticalContentAlignment = VerticalAlignment.Center,
                                      ToolTip = "Wessen Termine? (Steuerer können andere Personen ansehen)" };
            wahl.SelectedItem = personen.First(p => p.Id == _personId);
            wahl.SelectionChanged += (_, _) =>
            {
                if (wahl.SelectedItem is not PersonWahl p) return;
                _personId = p.Id; _personName = p.Name;
                Neuzeichnen();
            };
            // Rechtsklick auf den Namen: Grunddaten der gewählten Person (wie im Plan)
            wahl.PreviewMouseRightButtonUp += (_, e) => { _plan.MyNameRechtsklick(_personId); e.Handled = true; };
            rechts.Children.Add(wahl);
        }

        // Wunsch 04.12.2026: Reicht der Platz nicht (Fenster schmal, Blindfischmodus), rutschen
        // ◀ Heute ▶ und der Arbeitswoche-Knopf in eine zweite Zeile, das Datum wird gekürzt (…).
        // Einzeilig:  [Tag Woche …] [◀ Heute ▶] Datum [Arbeitswoche]
        // Zweizeilig: [Tag Woche …] Datum
        //             [◀ Heute ▶ Arbeitswoche]
        // VBA-Vergleich: Steuerelemente im Resize-Ereignis per .Top/.Left neu anordnen.
        var oben = new Grid();
        for (int i = 0; i < 4; i++) oben.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        oben.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        oben.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        oben.Children.Add(links);
        oben.Children.Add(nav);
        oben.Children.Add(_titel);
        oben.Children.Add(_arbeitstageKnopf);
        bool? zweizeilig = null;
        void Anordnen()
        {
            var unendlich = new Size(double.PositiveInfinity, double.PositiveInfinity);
            links.Measure(unendlich); nav.Measure(unendlich); _arbeitstageKnopf.Measure(unendlich); rechts.Measure(unendlich);
            // Breite der Personenauswahl immer mitrechnen, egal in welcher Zeile sie gerade steht
            double personBreite = rechts.Children.Count > 0 && rechts.Visibility == Visibility.Visible ? rechts.DesiredSize.Width : 0;
            double navBreite = nav.DesiredSize.Width - (nav.Children.Contains(rechts) ? personBreite : 0)
                               - (nav.Children.Contains(_arbeitstageKnopf) ? _arbeitstageKnopf.DesiredSize.Width : 0);
            double platz = leiste.ActualWidth - personBreite - 4;
            if (platz <= 0) return;
            double knopf = _arbeitstageKnopf.Visibility == Visibility.Visible ? _arbeitstageKnopf.DesiredSize.Width : 0;
            bool zwei = links.DesiredSize.Width + navBreite + knopf + 160 > platz;
            if (zwei != zweizeilig)
            {
                zweizeilig = zwei;
                void Setzen(UIElement e, int zeile, int spalte, int breit = 1) { Grid.SetRow(e, zeile); Grid.SetColumn(e, spalte); Grid.SetColumnSpan(e, breit); }
                if (zwei)
                {
                    oben.Children.Remove(_arbeitstageKnopf);
                    if (!nav.Children.Contains(_arbeitstageKnopf)) nav.Children.Add(_arbeitstageKnopf);
                    // Wunsch 04.12.2026: Personenauswahl dann unten neben den Blätterknöpfen (statt über zwei Zeilen gestreckt)
                    leiste.Children.Remove(rechts);
                    if (!nav.Children.Contains(rechts)) nav.Children.Add(rechts);
                    Setzen(links, 0, 0); Setzen(_titel, 0, 1, 3); Setzen(nav, 1, 0, 4);
                    nav.Margin = new Thickness(8, -4, 0, 0);
                }
                else
                {
                    nav.Children.Remove(_arbeitstageKnopf);
                    if (!oben.Children.Contains(_arbeitstageKnopf)) oben.Children.Add(_arbeitstageKnopf);
                    nav.Children.Remove(rechts);
                    if (!leiste.Children.Contains(rechts)) leiste.Children.Insert(0, rechts);   // rechts angedockt: vor dem Rest
                    Setzen(links, 0, 0); Setzen(nav, 0, 1); Setzen(_titel, 0, 2); Setzen(_arbeitstageKnopf, 0, 3);
                    nav.Margin = new Thickness(0);
                }
                // Leiste ist höher/niedriger geworden: Kalender neu einpassen
                if (_gebaut) Dispatcher.BeginInvoke(DispatcherPriority.Loaded, NeuEinpassen);
            }
            // Datum bekommt den Rest (wird gekürzt statt die Knöpfe zu verdrängen)
            double rest = (zwei ? leiste.ActualWidth - 4 : platz) - links.DesiredSize.Width - (zwei ? 0 : navBreite + knopf) - _titel.Margin.Left - _titel.Margin.Right;
            _titel.MaxWidth = Math.Max(40, rest);
        }
        _leisteAnordnen = Anordnen;
        leiste.SizeChanged += (_, e) => { if (e.WidthChanged) Anordnen(); };
        rechts.SizeChanged += (_, _) => Anordnen();
        leiste.Children.Add(rechts);
        leiste.Children.Add(oben);
        return leiste;
    }

    /// <summary>Leiste neu anordnen (z. B. wenn der Arbeitswoche-Knopf erscheint oder verschwindet).</summary>
    private Action? _leisteAnordnen;

    // 1.365 (Wunsch 05.12.2026): Neu einpassen nach Größenänderung erst nach 0,3 s Ruhe (siehe SizeChanged)
    private DispatcherTimer? _einpassTimer;
    private void EinpassenSpaeter()
    {
        if (_einpassTimer == null)
        {
            _einpassTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
            _einpassTimer.Tick += (_, _) =>
            {
                _einpassTimer!.Stop();
                // nicht mitten im Ziehen eines Termins umbauen, dann später noch einmal
                if (_zug != null || _balkenZug != null) { _einpassTimer.Start(); return; }
                NeuEinpassen();
            };
        }
        _einpassTimer.Stop();
        _einpassTimer.Start();
    }

    /// <summary>Nach Größenänderung den Kalender wieder genau einpassen.</summary>
    private void NeuEinpassen()
    {
        if (!_gebaut) return;
        if (Gitter) { _anker = _art == Art.Monat ? MonatImBild() : ObersterMonatsTag(); Zeigen(zuAnker: true); }   // wieder genau einpassen
        else Neuzeichnen();
    }

    // Die Knopfleiste (Tag, Arbeitswoche ...) soll NICHT mit dem Plan-Zoom wachsen,
    // sondern so groß bleiben wie die übrigen Knöpfe oben. Der Plan-Zoom vergrößert
    // alles in der Planfläche, also bekommt die Leiste den umgekehrten Zoom
    // (bei 150 % also 1/1,5), das hebt sich auf; Blindfischmodus bleibt wie im Plan.
    // VBA-Vergleich: wie ein Steuerelement, das beim Zoomen gegengerechnet wird.
    private FrameworkElement? _leiste;

    /// <summary>1.331: Liegt diese Stelle in der Knopfleiste (Tag, Woche ...)? Dann zoomen zwei Finger die Knöpfe.</summary>
    internal bool InLeiste(DependencyObject? d) =>
        _leiste != null && d is System.Windows.Media.Visual v && (v == _leiste || v.IsDescendantOf(_leiste));

    /// <summary>
    /// 1.365 (Wunsch 05.12.2026): Liegt der Punkt (in Koordinaten von "bezug") innerhalb der Knopfleiste?
    /// Zählt nach der Lage statt nach dem getroffenen Element, so gehören auch Ränder und Lücken dazu.
    /// VBA-Vergleich: prüfen, ob X/Y innerhalb von .Left/.Top/.Width/.Height eines Rahmens liegt.
    /// </summary>
    internal bool InLeiste(Visual bezug, Point p)
    {
        if (_leiste is not { IsVisible: true } l) return false;
        try
        {
            var q = bezug.TransformToVisual(l).Transform(p);
            return q.X >= 0 && q.Y >= 0 && q.X <= l.ActualWidth && q.Y <= l.ActualHeight;
        }
        catch (InvalidOperationException) { return false; }   // nicht im selben Fenster
    }

    internal void LeisteZoomen()
    {
        if (_leiste == null) return;
        double f = _plan.MyBlindFaktor / _plan.MyPlanZoom;
        _leiste.LayoutTransform = Math.Abs(f - 1.0) < 0.001 ? Transform.Identity : new ScaleTransform(f, f);
    }

    // Höhe der Knopfleiste in Plan-Bildpunkten (ändert sich mit dem Gegen-Zoom)
    private double LeisteHoehe => _leiste?.DesiredSize.Height is double h && h > 0 ? h : 44;

    private sealed record PersonWahl(int Id, string Name)
    {
        public override string ToString() => Name;
    }

    private void ArtKnoepfeMarkieren()
    {
        if (_arbeitstageKnopf != null)
        {
            _arbeitstageKnopf.Visibility = _art is Art.Woche or Art.DreiWochen or Art.Monat or Art.Planung ? Visibility.Visible : Visibility.Collapsed;
            // Wunsch 04.12.2026: der Knopf sagt, wohin er umschaltet
            _arbeitstageKnopf.Content = _nurArbeitstage ? "Ganze Woche" : "Arbeitswoche";
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => _leisteAnordnen?.Invoke());
        }
        foreach (var (art, k) in _artKnoepfe)
        {
            bool aktiv = art == _art;
            k.FontWeight = aktiv ? FontWeights.Bold : FontWeights.Normal;
            if (aktiv) k.Foreground = Rahmenfarben.Pinsel("AktivKnopfSchrift"); else k.ClearValue(Control.ForegroundProperty);
        }
        // Planungsansicht zeigt alle Leute: die Personenwahl oben braucht es dort nicht
        if (_personWahl != null) _personWahl.Visibility = _art == Art.Planung ? Visibility.Collapsed : Visibility.Visible;
    }

    private void ArtSetzen(Art art)
    {
        if (Gitter && _roller != null && _gewaehlt == null) _anker = ObersterMonatsTag().AddDays(3);
        if (_gewaehlt is DateOnly g) _anker = g;
        _art = art;
        Merken();
        if (art is Art.Tag or Art.Woche or Art.Planung) _plan.MyZeigeWoche(_anker);   // KW-Leiste zeigt dieselbe Woche
        Zeigen(zuAnker: true);
    }

    /// <summary>
    /// 1.371 (Wunsch 05.12.2026): Knopf "Tag" im Terminfenster: Tagesansicht dieses Tages. Gehört der Termin
    /// einer anderen Person (Planungsansicht) und darf man andere ansehen, wird oben diese Person gewählt,
    /// sonst stünde der Termin gar nicht in der Tagesansicht. VBA-Vergleich: Sheets("Tag").Activate mit Datum.
    /// </summary>
    internal void TagZeigen(DateOnly tag, int personId)
    {
        if (personId != _personId && _personWahl?.ItemsSource is IEnumerable<PersonWahl> personen)
        {
            // 1.462 (Anwender 06.12.2026): Steht die Person nicht in der Auswahlliste (die Liste stammt aus der
            // Woche, in der der My-Planer geöffnet wurde), wird sie ergänzt, damit wirklich sie gewählt ist.
            // VBA-Vergleich: ComboBox.AddItem, wenn der Wert fehlt, dann .Value setzen.
            var liste = personen.ToList();
            var wahl = liste.FirstOrDefault(p => p.Id == personId);
            if (wahl == null)
            {
                wahl = new PersonWahl(personId, _plan.MyPersonName(personId));
                liste.Add(wahl);
                liste.Sort((a, b) => StringComparer.CurrentCultureIgnoreCase.Compare(a.Name, b.Name));
                _personWahl.ItemsSource = liste;
            }
            _personId = wahl.Id; _personName = wahl.Name;
            _personWahl.SelectedItem = wahl;   // zeichnet neu (SelectionChanged)
        }
        _gewaehlt = tag;
        _anker = tag;
        ArtSetzen(Art.Tag);
    }

    /// <summary>
    /// 1.454 (Wunsch 06.12.2026): Beim Wechsel aus der Liste den dort markierten Tag zeigen (Ansicht bleibt).
    /// In der Planungsansicht wird außerdem die Person dieser Zeile gewählt und ihre Zeile in die Mitte gerollt.
    /// VBA-Vergleich: Application.Goto auf die passende Zelle im anderen Blatt.
    /// </summary>
    internal void ZuTagAusListe(DateOnly tag, int? personId)
    {
        // Mo–Fr eingestellt, aber Samstag/Sonntag markiert: dann ganze Woche, sonst wäre der Tag nicht zu sehen
        if (_nurArbeitstage && tag.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday && _art is Art.Woche)
        {
            _nurArbeitstage = false;
            Merken();
        }
        _anker = tag;
        _gewaehlt = tag;
        if (_art == Art.Planung && personId is int p) { _planPerson = p; _planZielPerson = p; }
        Zeigen(zuAnker: true);
    }

    private void ZuHeute()
    {
        // Wunsch 04.12.2026: Samstag/Sonntag bei "Arbeitswoche" (Mo–Fr): dann ganze Woche, sonst wäre heute gar nicht zu sehen
        if (_nurArbeitstage && Heute.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday)
        {
            _nurArbeitstage = false;
            Merken();
        }
        _anker = Heute;
        _gewaehlt = Heute;
        _plan.MyZeigeWoche(Heute);
        Zeigen(zuAnker: true);
    }

    private void Blaettern(int richtung)
    {
        switch (_art)
        {
            case Art.Tag: _anker = _anker.AddDays(richtung); break;
            case Art.Woche: case Art.Planung: _anker = _anker.AddDays(7 * richtung); break;
            case Art.DreiWochen:
                // drei Wochen weiter (eine Seite), von der Woche aus, die gerade oben steht
                _anker = ObersterMonatsTag().AddDays(21 * richtung);
                Zeigen(zuAnker: true);
                _plan.MyZeigeWoche(_anker);   // 1.723 (Punkt 26): KW-Leiste oben blättert mit
                return;
            case Art.Monat:
                // einen Monat weiter: der Monat, der gerade oben steht, plus/minus eins
                _anker = new DateOnly(MonatImBild().Year, MonatImBild().Month, 1).AddMonths(richtung);
                Zeigen(zuAnker: true);
                _plan.MyZeigeWoche(_anker);   // 1.723 (Punkt 26)
                return;
        }
        _plan.MyZeigeWoche(_anker);
        Zeigen(zuAnker: true);
    }

    // 1.723 (Bericht Bedienbarkeit, Punkt 26): Rollt man im Monat/3 Wochen, zeigt die KW-Leiste oben (und der
    // Plan dahinter) kurz danach die oberste Woche im Bild. Erst nach einer kleinen Pause, damit beim Rollen
    // nicht jede überflogene Woche geladen wird. VBA-Vergleich: Application.OnTime Now + 0,4 s, neu gestellt bei jeder Bewegung.
    private DispatcherTimer? _kwNachziehen;
    private DateTime _nutzerRollt = DateTime.MinValue;
    private void KwLeisteNachziehen()
    {
        _kwNachziehen ??= new DispatcherTimer(TimeSpan.FromMilliseconds(400), DispatcherPriority.Background, (_, _) =>
        {
            _kwNachziehen!.Stop();
            if (Gitter && _roller != null && _zug == null) _plan.MyZeigeWoche(ObersterMonatsTag());
        }, Dispatcher);
        _kwNachziehen.Stop();
        _kwNachziehen.Start();
    }

    private void Merken()
    {
        try { HauptFenster.MyPlanerMerken(new MyPlanerDaten { Ansicht = _art.ToString(), NurArbeitstage = _nurArbeitstage, Streckung = Math.Round(_streckung, 3), VonStunde = _vonStunde, BisStunde = _bisStunde, GanzHoehe = Math.Round(_ganzHoehe), PlanTagBreite = Math.Round(_planTagBreite), Stand = 3 }); }
        catch (Exception f) { Fehlerprotokoll.Schreiben("My-Planer merken", f); }
    }

    // =================================================================
    //  Strecken, Tasten, Schnell-Eintippen
    // =================================================================

    /// <summary>In die Länge strecken (faktor > 1) oder kürzen; die Stelle im Bild bleibt.</summary>
    private void Strecken(double faktor)
    {
        if (_art == Art.Planung) { PlanungStrecken(faktor); return; }   // MyPlaner.Planung.cs
        double neu = Math.Clamp(_streckung * faktor, 0.5, 3.0);
        if (Math.Abs(neu - _streckung) < 0.001) return;
        double verhaeltnis = neu / _streckung;
        _streckung = neu;
        double? oben = _roller?.VerticalOffset;
        Zeigen(zuAnker: false);
        if (oben is double o) NachAufbau(() => _roller?.ScrollToVerticalOffset(o * verhaeltnis), sofort: true);   // 1.368
        Merken();
    }

    /// <summary>Mausrad seitlich gekippt (vom Hauptfenster): Strg = strecken, sonst seitlich rollen.</summary>
    public void Gekippt(int weite)
    {
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) { Strecken(weite > 0 ? 1.1 : 1 / 1.1); return; }
        if (_art == Art.Planung || _roller == null)
        {
            // Planungsansicht: Zeitstrahl ist breiter als das Fenster, also seitlich rollen
            _roller?.ScrollToHorizontalOffset(_roller.HorizontalOffset + weite / 2.0);
            return;
        }

        // 1.358 (Wunsch 05.12.2026): Tag, Woche, 3 Wochen, Monat passen ganz ins Fenster, seitliches
        // Rollen tat dort nichts. Jetzt blättert Kippen wie die Pfeiltasten: Tag/Woche einen Tag bzw.
        // eine Woche, Monat/3 Wochen eine Woche (wie Pfeil runter/hoch). Rechts = vor, links = zurück.
        // Windows schickt beim Festhalten viele kleine Meldungen hintereinander. Darum erst bei einer
        // vollen Raste (120) einen Schritt und höchstens alle 250 ms, sonst rast es durch die Wochen.
        // VBA-Vergleich: wie ein Zähler in einem OnTime-Makro, das erst ab einem Schwellwert reagiert.
        if (Math.Sign(weite) != Math.Sign(_kippSumme)) _kippSumme = 0;   // Richtung gewechselt: neu zählen
        _kippSumme += weite;
        if (Math.Abs(_kippSumme) < 120 || (DateTime.Now - _kippZuletzt).TotalMilliseconds < 250) return;
        int richtung = Math.Sign(_kippSumme);
        _kippSumme = 0;
        _kippZuletzt = DateTime.Now;

        if (Gitter)
        {
            double ziel = _roller.VerticalOffset + richtung * ZeilenHoehe;
            _roller.ScrollToVerticalOffset(Math.Round(Math.Max(0, ziel) / ZeilenHoehe) * ZeilenHoehe);
        }
        else Blaettern(richtung);
    }

    /// <summary>Gesammelte Kipp-Weite seit dem letzten Schritt (120 = eine Raste).</summary>
    private int _kippSumme;
    /// <summary>Wann Kippen zuletzt geblättert hat.</summary>
    private DateTime _kippZuletzt;

    // =================================================================
    //  Scrollen mit gedrücktem Mausrad (Wunsch 04.12.2026, wie in Excel/Browser)
    // =================================================================
    //  Mausrad drücken und halten: je weiter die Maus vom Startpunkt weg ist, desto schneller rollt
    //  es in diese Richtung (hoch/runter und seitlich). Nur kurz geklickt: läuft weiter, bis man
    //  wieder klickt. VBA-Vergleich: ein Timer, der ScrollRow/ScrollColumn je nach Mausabstand erhöht.

    // 1.326 (Anwender: "hakt sehr, besonders wenn ein Stresstest läuft"): statt eines Timers mit festem
    // Schritt je Takt rollt es jetzt bei jedem gezeichneten Bild (CompositionTarget.Rendering) um
    // Tempo × vergangene Zeit. Kommt ein Bild zu spät (Programm beschäftigt), rollt es entsprechend
    // weiter statt zu stocken, die Geschwindigkeit bleibt gleich.
    // VBA-Vergleich: statt "je Timer-Aufruf 3 Zeilen" rechnet man "Zeilen pro Sekunde × Sekunden seit letztem Mal".
    private readonly System.Diagnostics.Stopwatch _mitteUhr = new();
    private bool _mitteAngemeldet;
    /// <summary>Wochen, die während des Rollens neu gezeichnet werden wollten.</summary>
    private readonly HashSet<DateOnly> _nachDemRollen = new();
    private Point _mitteStart;
    private DateTime _mitteSeit;
    private bool _mitteLaeuft, _mitteHaelt;

    private void MitteGedrueckt(object sender, MouseButtonEventArgs e)
    {
        if (_mitteLaeuft) { MitteStopp(); e.Handled = true; return; }   // jeder Klick beendet das Rollen
        if (e.ChangedButton != MouseButton.Middle || _roller == null) return;
        _mitteStart = e.GetPosition(this);
        _mitteSeit = DateTime.Now;
        _mitteLaeuft = _mitteHaelt = true;
        Mouse.OverrideCursor = Cursors.ScrollAll;
        CaptureMouse();
        _mitteUhr.Restart();
        _mitteRoller = null;   // Startstelle beim ersten Bild frisch übernehmen
        if (!_mitteAngemeldet) { System.Windows.Media.CompositionTarget.Rendering += MitteRollen; _mitteAngemeldet = true; }
        e.Handled = true;
    }

    /// <summary>Bei jedem Bild: so weit rollen, wie es Tempo und vergangene Zeit ergeben.</summary>
    private void MitteRollen(object? sender, EventArgs e)
    {
        if (!_mitteLaeuft) { MitteStopp(); return; }
        // 1.338: Wird die Ansicht gerade neu gebaut ("Woche wird geladen …"), gibt es kurz keinen Bildlauf.
        // Dann nur dieses Bild auslassen, statt das Rollen zu beenden (vorher blieb es am Sonntag stehen).
        if (_roller == null) { _mitteUhr.Restart(); return; }
        // Sekunden seit dem letzten Bild, höchstens 0,1 s (nach einem langen Hänger kein Riesensprung)
        double sek = Math.Min(_mitteUhr.Elapsed.TotalSeconds, 0.1);
        _mitteUhr.Restart();
        var d = Mouse.GetPosition(this) - _mitteStart;
        // Pixel pro Sekunde: 10 px Ruhezone um den Startpunkt, danach je Pixel Abstand 12 px/s (wie bisher)
        static double Tempo(double v) => Math.Abs(v) < 10 ? 0 : (v - Math.Sign(v) * 10) * 12.5;
        double dx = Tempo(d.X) * sek, dy = Tempo(d.Y) * sek;
        // 1.337 (Anwender 05.12.2026: abwärts ging in der Planungsansicht nicht): Pro Bild sind das oft nur
        // Bruchteile eines Pixels. Die Bildlaufleiste rundet die Stelle aber auf ganze Pixel, dann ging
        // abwärts jedes Stückchen verloren. Darum die Wunschstelle selbst mitzählen (mit Kommastellen) und
        // nur abgleichen, wenn die Ansicht von außen woanders hinsprang (neu gebaut, Woche nachgeladen).
        // VBA-Vergleich: eine Double-Variable mitführen statt jedes Mal ActiveWindow.ScrollRow zu lesen.
        // (Spielraum: die Leiste darf ein, zwei Bilder hinterherhängen, das ist kein Sprung)
        if (_mitteRoller != _roller || Math.Abs(_roller.HorizontalOffset - _mitteX) > 2 + 3 * Math.Abs(dx)) _mitteX = _roller.HorizontalOffset;
        if (_mitteRoller != _roller || Math.Abs(_roller.VerticalOffset - _mitteY) > 2 + 3 * Math.Abs(dy)) _mitteY = _roller.VerticalOffset;
        _mitteRoller = _roller;
        if (dx != 0)
        {
            _mitteX = Math.Clamp(_mitteX + dx, 0, Math.Max(0, _roller.ScrollableWidth));
            _roller.ScrollToHorizontalOffset(_mitteX);
        }
        if (dy != 0)
        {
            _mitteY = Math.Clamp(_mitteY + dy, 0, Math.Max(0, _roller.ScrollableHeight));
            _roller.ScrollToVerticalOffset(_mitteY);
        }
        // 1.338: Zur Fehlersuche (nur mit eingeschaltetem Messprotokoll): einmal je Sekunde die Werte des Bildlaufs
        if (DateTime.Now - _mitteNotiz > TimeSpan.FromSeconds(1))
        {
            _mitteNotiz = DateTime.Now;
            Leistungsprotokoll.Notiz($"Mausrad-Rollen {_art}: Maus {d.X:0}/{d.Y:0}, waagrecht {_roller.HorizontalOffset:0}/{_roller.ScrollableWidth:0}, "
                + $"senkrecht {_roller.VerticalOffset:0}/{_roller.ScrollableHeight:0} (Ziel {_mitteY:0}, Fenster {_roller.ViewportHeight:0}, Inhalt {_roller.ExtentHeight:0})");
        }
    }
    private DateTime _mitteNotiz;
    private ScrollViewer? _mitteRoller;
    private double _mitteX, _mitteY;

    private void MitteLosgelassen(object sender, MouseButtonEventArgs e)
    {
        if (e.ChangedButton != MouseButton.Middle || !_mitteLaeuft || !_mitteHaelt) return;
        _mitteHaelt = false;
        // Kurz geklickt und kaum bewegt: weiterlaufen lassen, bis zum nächsten Klick
        bool kurz = DateTime.Now - _mitteSeit < TimeSpan.FromMilliseconds(300) && (e.GetPosition(this) - _mitteStart).Length < 10;
        if (!kurz) MitteStopp();
        e.Handled = true;
    }

    private void MitteStopp()
    {
        if (_mitteLaeuft) Leistungsprotokoll.Notiz("Mausrad-Rollen beendet");
        if (_mitteAngemeldet) { System.Windows.Media.CompositionTarget.Rendering -= MitteRollen; _mitteAngemeldet = false; }
        _mitteUhr.Stop();
        _mitteLaeuft = _mitteHaelt = false;
        Mouse.OverrideCursor = null;
        if (IsMouseCaptured) ReleaseMouseCapture();
        // Liegengebliebenes Neuzeichnen nachholen
        var offen = _nachDemRollen.ToList();
        _nachDemRollen.Clear();
        if (offen.Count > 0 && !Gitter) Neuzeichnen();   // Tag/Woche/Planung: einmal alles
        else foreach (var m in offen) WocheNeuZeichnen(m);
    }

    // ---- Mitrollen beim Ziehen eines Termins (1.365) ------------------------
    // Wunsch 05.12.2026: Zieht man einen Termin (Maus oder Finger) an den oberen oder unteren Rand des sichtbaren
    // Bereichs (in der Planungsansicht auch links/rechts), rollt das Bild weich mit: je näher am Rand (oder schon
    // darüber hinaus), desto schneller. Wie beim Mausrad-Rollen bei jedem gezeichneten Bild um Tempo × Zeit.
    // Nach jedem Stück Rollen wird das Ziel (Tag, Uhrzeit, Person) unter dem Finger neu bestimmt.
    // VBA-Vergleich: wie Excel, das beim Ziehen einer Markierung über den Fensterrand von selbst weiterrollt.
    private const double ZiehRand = 48;      // so nah am Rand beginnt das Mitrollen (Pixel)
    private const double ZiehTempo = 900;    // Pixel pro Sekunde, wenn man genau am Rand ist
    private readonly System.Diagnostics.Stopwatch _ziehUhr = new();
    private bool _ziehAngemeldet, _ziehGerollt;
    private ScrollViewer? _ziehRoller;
    private double _ziehX, _ziehY;

    private bool ZiehtGerade => _zug is { Laeuft: true } || _balkenZug is { Laeuft: true };

    private void ZiehRollenStarten()
    {
        if (_ziehAngemeldet) return;
        _ziehAngemeldet = true;
        _ziehRoller = null;
        _ziehGerollt = false;
        _ziehUhr.Restart();
        CompositionTarget.Rendering += ZiehRollen;
    }

    private void ZiehRollenStopp()
    {
        if (!_ziehAngemeldet) return;
        CompositionTarget.Rendering -= ZiehRollen;
        _ziehAngemeldet = false;
        _ziehUhr.Stop();
    }

    private void ZiehRollen(object? sender, EventArgs e)
    {
        if (!ZiehtGerade) { ZiehRollenStopp(); return; }
        double sek = Math.Min(_ziehUhr.Elapsed.TotalSeconds, 0.1);   // nach einem Hänger kein Riesensprung
        _ziehUhr.Restart();
        // Im letzten Bild gerollt: unter der Maus liegt jetzt etwas anderes, also das Ziel nachführen
        if (_ziehGerollt)
        {
            _ziehGerollt = false;
            if (_zug is { Laeuft: true }) ZugZeigen();
            else if (_balkenZug is { Laeuft: true } bz) BalkenZugZeigen(bz, false);
        }
        var r = _roller;
        if (r == null || !r.IsVisible || r.ViewportHeight <= 0) return;
        var p = Mouse.GetPosition(r);
        double rand = Math.Min(ZiehRand, Math.Min(r.ViewportWidth, r.ViewportHeight) / 4);
        // Stärke 0 bis 1,5: 0 = außerhalb der Randzone, 1 = genau am Rand, darüber hinaus bis 1,5
        double Staerke(double abstand) => abstand >= rand ? 0 : Math.Min(1.5, (rand - abstand) / rand);
        double hoch = Staerke(p.Y), runter = Staerke(r.ViewportHeight - p.Y);
        // Tag/Woche: über dem Stundenraster liegt die Ganztägig-Zeile, dorthin zieht man absichtlich (kein Rollen)
        if (!Gitter && _art != Art.Planung && p.Y < 0) hoch = 0;
        double links = Staerke(p.X), rechts = Staerke(r.ViewportWidth - p.X);
        double dy = r.ScrollableHeight > 0 ? (runter - hoch) * ZiehTempo * sek : 0;
        double dx = r.ScrollableWidth > 0 ? (rechts - links) * ZiehTempo * sek : 0;
        // Wunschstelle mit Kommastellen mitzählen (sonst verschluckt das Runden langsames Rollen, wie bei MitteRollen)
        if (_ziehRoller != r || Math.Abs(r.HorizontalOffset - _ziehX) > 2 + 3 * Math.Abs(dx)) _ziehX = r.HorizontalOffset;
        if (_ziehRoller != r || Math.Abs(r.VerticalOffset - _ziehY) > 2 + 3 * Math.Abs(dy)) _ziehY = r.VerticalOffset;
        _ziehRoller = r;
        if (dy != 0)
        {
            double y = Math.Clamp(_ziehY + dy, 0, Math.Max(0, r.ScrollableHeight));
            if (Math.Abs(y - _ziehY) > 0.001) { _ziehY = y; r.ScrollToVerticalOffset(y); _ziehGerollt = true; }
        }
        if (dx != 0)
        {
            double x = Math.Clamp(_ziehX + dx, 0, Math.Max(0, r.ScrollableWidth));
            if (Math.Abs(x - _ziehX) > 0.001) { _ziehX = x; r.ScrollToHorizontalOffset(x); _ziehGerollt = true; }
        }
    }

    // ---- Weich rollen (Pfeiltasten), 1.331 ---------------------------------
    // Ziel merken und bei jedem gezeichneten Bild ein Stück (ein Viertel des Rests) näher heran.
    // Weitere Tastendrücke verschieben nur das Ziel. VBA-Vergleich: eine Schleife mit DoEvents, die
    // ScrollColumn in kleinen Schritten erhöht, statt auf einmal zu springen.
    private double _zielX = double.NaN, _zielY = double.NaN;
    private bool _sanftAngemeldet;
    private ScrollViewer? _sanftRoller;
    private (double, double) _sanftLetzt;
    private int _sanftStillstand;
    private double _sanftBreite;

    private void SanftRollen(double dx, double dy)
    {
        if (_roller == null) return;
        if (!_sanftAngemeldet || _sanftRoller != _roller)
        {
            _zielX = _roller.HorizontalOffset; _zielY = _roller.VerticalOffset; _sanftStillstand = 0;
            _sanftRoller = _roller; _sanftBreite = _roller.ExtentWidth; _sanftLetzt = (double.NaN, double.NaN);
        }
        _zielX = Math.Clamp(_zielX + dx, 0, Math.Max(0, _roller.ScrollableWidth));
        _zielY = Math.Clamp(_zielY + dy, 0, Math.Max(0, _roller.ScrollableHeight));
        if (!_sanftAngemeldet) { System.Windows.Media.CompositionTarget.Rendering += SanftSchritt; _sanftAngemeldet = true; }
    }

    /// <summary>Waagrecht auf ein festes Ziel (Pixel) gleiten, senkrecht bleibt das bisherige Ziel.</summary>
    private void SanftRollenX(double ziel)
    {
        if (_roller == null) return;
        double basis = _sanftAngemeldet && _sanftRoller == _roller && !double.IsNaN(_zielX) ? _zielX : _roller.HorizontalOffset;
        SanftRollen(ziel - basis, 0);
    }

    private void SanftSchritt(object? sender, EventArgs e)
    {
        if (_roller == null) { SanftEnde(); return; }
        // 1.335: Wurde inzwischen neu gebaut (Woche am Rand nachgeladen, Tagesbreite geändert), passt das alte
        // Pixel-Ziel nicht mehr zur neuen Fläche: aufhören. Sonst rollte es Wochen zurück (Anwender 05.12.2026).
        if (_sanftRoller != null && (_sanftRoller != _roller || Math.Abs(_roller.ExtentWidth - _sanftBreite) > 0.5)) { SanftEnde(); return; }
        double restX = _zielX - _roller.HorizontalOffset, restY = _zielY - _roller.VerticalOffset;
        if (Math.Abs(restX) < 1 && Math.Abs(restY) < 1)
        {
            _roller.ScrollToHorizontalOffset(_zielX); _roller.ScrollToVerticalOffset(_zielY);
            SanftEnde();
            return;
        }
        // Kommt es nicht mehr voran (Rand erreicht, Ansicht neu gebaut), aufhören statt ewig weiterzulaufen
        var jetzt = (_roller.HorizontalOffset, _roller.VerticalOffset);
        if (_sanftRoller == _roller && jetzt == _sanftLetzt && ++_sanftStillstand > 3) { SanftEnde(); return; }
        if (_sanftRoller != _roller || jetzt != _sanftLetzt) _sanftStillstand = 0;
        _sanftRoller = _roller; _sanftLetzt = jetzt;
        if (Math.Abs(restX) >= 1) _roller.ScrollToHorizontalOffset(_roller.HorizontalOffset + restX * 0.25);
        if (Math.Abs(restY) >= 1) _roller.ScrollToVerticalOffset(_roller.VerticalOffset + restY * 0.25);
    }

    private void SanftEnde()
    {
        if (_sanftAngemeldet) { System.Windows.Media.CompositionTarget.Rendering -= SanftSchritt; _sanftAngemeldet = false; }
        _sanftRoller = null;
    }

    /// <summary>
    /// 1.365 (Wunsch 05.12.2026): Seitliche Maustasten vom Hauptfenster: zurück = Rückgängig (wie Strg + Z),
    /// vor = Wiederholen (wie Strg + Y). Nicht beim Tippen in einem Feld und nicht mitten im Ziehen.
    /// </summary>
    internal bool SeitenTaste(bool vor)
    {
        if (Keyboard.FocusedElement is TextBox || _zug != null || _balkenZug != null) return false;
        RueckgaengigSchritt(vor);
        return true;
    }

    /// <summary>
    /// 1.368 (Meldung 05.12.2026): Rückgängig (vor = false) bzw. Wiederholen (vor = true), ruhig. Vorher wurden ALLE
    /// Wochen auf einmal veraltet erklärt und der versteckte Plan wechselte zur Woche der Änderung: der My-Planer
    /// sprang, baute je eintreffender Woche neu auf und zeigte dabei jedes Mal kurz die Vorwoche. Jetzt kommt die
    /// Woche der Änderung zuerst; die anderen sichtbaren Wochen werden nur zur Sicherheit nachgeholt (ein Verschieben
    /// kann zwei Wochen betreffen) und nur neu gezeichnet, wenn sich darin wirklich etwas geändert hat.
    /// VBA-Vergleich: nach dem Rückgängig nur das betroffene Blatt neu berechnen, Application.ScreenUpdating bleibt ruhig.
    /// </summary>
    internal void RueckgaengigSchritt(bool vor)
    {
        if (_zug != null) ZugAbbrechen();
        if ((vor ? _plan.MyWiederholen() : _plan.MyRueckgaengig()) is not DateOnly tag) return;
        var montag = Datumshilfe.Montag(tag);
        // Was gerade noch lädt, wurde VOR dem Schritt gelesen: zählt nicht, wird gleich noch einmal geholt
        foreach (var m in _laeuft) _verlangt[m] = _verlangt.GetValueOrDefault(m) + 1;
        // Lag die Änderung in der Woche des Plans, hat der Plan sie eben frisch geliefert (PlanGeladen)
        bool schonFrisch = montag == _planMontag && !_veraltet.Contains(montag) && !_laeuft.Contains(montag);
        if (!schonFrisch) WocheVeraltet(montag);   // zuerst, vorne in der Schlange
        foreach (var m in _wochen.Keys) if (m != montag) _veraltet.Add(m);
        Sicherstellen(SichtbareWochen());           // hinten anstellen, nicht vor die Woche der Änderung
    }

    private void Taste(object sender, KeyEventArgs e)
    {
        bool strg = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        bool imText = Keyboard.FocusedElement is TextBox;
        if (e.Key == Key.Escape && _zug != null) { ZugAbbrechen(); e.Handled = true; }
        // 1.434: Esc bricht auch das Ziehen eines Balkens in der Planungsansicht ab (Wunsch Anwender)
        else if (e.Key == Key.Escape && _balkenZug != null) { BalkenZugAbbrechen(); e.Handled = true; }
        else if (e.Key == Key.Escape && _planMehr.Count > 0) { MehrfachAufheben(); e.Handled = true; }   // 1.483: Markierung weg
        // 1.494 (Anwender 09.12.2026): Planungsansicht: Entf löscht den gewählten Termin bzw. alle markierten (Strg + Klick)
        else if (!imText && _art == Art.Planung && e.Key == Key.Delete && _zug == null && _balkenZug == null && PlanGewaehlte() is { Count: > 0 } weg)
        {
            _plan.MyLoeschen(weg, t => WocheVeraltet(Datumshilfe.Montag(t)));
            MehrfachAufheben();
            e.Handled = true;
        }
        else if (strg && e.Key == Key.Z && !imText) { RueckgaengigSchritt(vor: false); e.Handled = true; }   // 1.368
        else if (strg && e.Key == Key.Y && !imText) { RueckgaengigSchritt(vor: true); e.Handled = true; }
        // Strg + 0: Streckung zurück auf normal (Planungsansicht: Tagesbreite ab Werk)
        else if (strg && !imText && (e.Key == Key.D0 || e.Key == Key.NumPad0))
        {
            if (_art == Art.Planung) PlanTagBreiteAbWerk();
            else { _streckung = 1; Merken(); Zeigen(zuAnker: true); }
            e.Handled = true;
        }
        // 1.723 (Bericht Bedienbarkeit, Punkt 16): Monat/3 Wochen mit gewähltem Tag: Pfeile wählen den Tag
        // (hoch/runter = Woche), Tab den Termin im Tag, dann Pfeil hoch/runter den nächsten Termin; Enter öffnet.
        else if (!imText && !strg && Gitter && TastaturImGitter(e.Key)) e.Handled = true;
        // 1.328: Monat/3 Wochen: Pfeil hoch/runter = eine Woche, Bild auf/ab = ein ganzes Bild weiter.
        // Selbst gerollt (statt der Bildlaufleiste zu überlassen), damit Titel und Tage immer mitkommen.
        else if (!imText && Gitter && _roller != null && e.Key is Key.Up or Key.Down or Key.PageUp or Key.PageDown)
        {
            double schritt = e.Key is Key.Up or Key.Down ? ZeilenHoehe : Math.Max(ZeilenHoehe, _monatZeilen * ZeilenHoehe);
            double ziel = _roller.VerticalOffset + (e.Key is Key.Up or Key.PageUp ? -schritt : schritt);
            _roller.ScrollToVerticalOffset(Math.Round(Math.Max(0, ziel) / ZeilenHoehe) * ZeilenHoehe);
            e.Handled = true;
        }
        // 1.329 (Anwender 05.12.2026): Planungsansicht: Pfeil links/rechts = einen Tag zurück/vor,
        // hoch/runter = einige Zeilen; strecken dort nur mit Strg. 1.331: weich gleitend statt springend
        // (Taste halten = läuft weiter).
        else if (!imText && _art == Art.Planung && _roller != null && !strg && e.Key is Key.Left or Key.Right)
        {
            // 1.335: Ziel ist immer ein Tagesanfang (vom aktuellen Ziel aus gezählt), nicht "ein Tag Pixel
            // weiter" - sonst blieb nach mehrmaligem Hin und Her der Tag halb unter der Namensspalte stehen
            double b = Math.Max(20, _tagBreite);
            double basis = _sanftAngemeldet && _sanftRoller == _roller && !double.IsNaN(_zielX) ? _zielX : _roller.HorizontalOffset;
            double tagNr = Math.Round(basis / b) + (e.Key == Key.Right ? 1 : -1);
            SanftRollenX(tagNr * b);
            e.Handled = true;
        }
        else if (!imText && _art == Art.Planung && _roller != null && e.Key is Key.Up or Key.Down or Key.PageUp or Key.PageDown)
        {
            double schritt = e.Key is Key.Up or Key.Down ? 150 : Math.Max(150, _roller.ViewportHeight - 60);
            SanftRollen(0, e.Key is Key.Up or Key.PageUp ? -schritt : schritt);
            e.Handled = true;
        }
        // 1.341 (Anwender 05.12.2026): Tag/Woche: Pfeil hoch/runter rollt die Stunden. Vorher landete die Taste
        // in der Personenauswahl (behielt nach der Wahl die Tastatur) und wechselte den Mitarbeiter.
        // Nur bei aufgeklappter Liste bleiben die Pfeile dort.
        else if (!imText && _roller != null && !Gitter && _art != Art.Planung && e.Key is Key.Up or Key.Down or Key.PageUp or Key.PageDown
                 && !(_personWahl?.IsDropDownOpen ?? false))
        {
            double schritt = e.Key is Key.Up or Key.Down ? 60 : Math.Max(60, _roller.ViewportHeight - 60);
            SanftRollen(0, e.Key is Key.Up or Key.PageUp ? -schritt : schritt);
            e.Handled = true;
        }
        // 1.343 (Anwender 05.12.2026): Strecken nur mit Strg; Pfeil links/rechts allein blättert in Tag/Woche
        // einen Tag bzw. eine Woche (wie die Knöpfe ◀ ▶). In Monat/3 Wochen strecken die Pfeile weiter auch ohne Strg.
        else if (!imText && !strg && _art is Art.Tag or Art.Woche && e.Key is Key.Left or Key.Right)
        {
            Blaettern(e.Key == Key.Right ? 1 : -1);
            e.Handled = true;
        }
        // 1.344 (Anwender 05.12.2026): Strecken überall NUR mit Strg. Ohne Strg hatten die Pfeile beim
        // Blättern unbemerkt bis aufs Dreifache gestreckt (gemerkt): halber Monat, halber Tag im Bild.
        else if (!imText && strg && e.Key == Key.Right) { Strecken(1.1); e.Handled = true; }
        else if (!imText && strg && e.Key == Key.Left) { Strecken(1 / 1.1); e.Handled = true; }
        else if (!imText && e.Key == Key.Enter && _gewaehlt is DateOnly tag) { Bearbeiten(tag, null, null, null); e.Handled = true; }
    }

    // ---- 1.723 (Bericht Bedienbarkeit, Punkt 16): Tag und Termin mit der Tastatur -------------------
    // VBA-Vergleich: wie ActiveCell.Offset(0, 1).Select im Kalenderblatt, Tab springt durch die Termine der Zelle.
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<Border, PlanZeile> _karteZeile = new();
    private Border? _tastenKarte;
    private (Brush? Rand, Thickness Dicke) _tastenKarteVorher;

    /// <summary>Taste im Monat/3 Wochen auswerten. true = erledigt.</summary>
    private bool TastaturImGitter(Key taste)
    {
        // Tab ohne gewählten Tag: erst einen Tag wählen (heute, sonst den ersten sichtbaren), dann gleich weiter
        // zum ersten Termin (Live-Test 27.12.2026: mit Tab war sonst nichts zu sehen)
        if (_gewaehlt == null && taste == Key.Tab && _tagRahmen.Count > 0)
        {
            var start = _tagRahmen.ContainsKey(Datumshilfe.Heute) ? Datumshilfe.Heute : MonatImBildErsterTag();
            if (_tagRahmen.TryGetValue(start, out var r)) { TagWaehlen(start); r.BringIntoView(); }
        }
        if (_gewaehlt is not DateOnly tag) return false;
        var stapel = _tagPlatz.TryGetValue(tag, out var platz) ? platz as KartenStapel : null;
        // Nur sichtbare Termine; versteckte erreicht man über „+ n weitere“ (eigener Tab-Halt am Ende).
        var karten = platz == null ? new List<Border>()
            : (stapel != null ? stapel.SichtbareKarten.OfType<Border>() : platz.Children.OfType<Border>())
              .Where(k => _karteZeile.TryGetValue(k, out _)).ToList();
        bool mehrHalt = stapel is { Versteckt: > 0 };
        int halte = karten.Count + (mehrHalt ? 1 : 0);
        int pos = stapel is { MehrMarkiert: true } ? karten.Count : _tastenKarte != null ? karten.IndexOf(_tastenKarte) : -1;
        switch (taste)
        {
            case Key.Tab when halte > 0:
                bool zurueck = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
                int naechst = ((pos < 0 ? (zurueck ? 0 : -1) : pos) + (zurueck ? -1 : 1) + halte) % halte;
                if (naechst == karten.Count) { TastenKarteSetzen(null); stapel!.MehrMarkieren(true); }
                else TastenKarteSetzen(karten[naechst]);
                return true;
            case Key.Enter when stapel is { MehrMarkiert: true }:
                stapel.MehrMarkieren(false);
                stapel.MehrOeffnen();
                return true;
            case Key.Escape when stapel is { MehrMarkiert: true }:
                stapel.MehrMarkieren(false);
                return true;
            case Key.Up or Key.Down when pos >= karten.Count:
                if (taste == Key.Up && karten.Count > 0) TastenKarteSetzen(karten[^1]);
                return true;
            case Key.Up or Key.Down when pos >= 0:
                int neu = pos + (taste == Key.Down ? 1 : -1);
                if (neu >= 0 && neu < karten.Count) TastenKarteSetzen(karten[neu]);
                else if (neu == karten.Count && mehrHalt) { TastenKarteSetzen(null); stapel!.MehrMarkieren(true); }
                return true;   // am Rand bleibt der Termin gewählt
            case Key.Enter when pos >= 0 && _karteZeile.TryGetValue(karten[pos], out var z):
                if (z.IstOutlook) Bearbeiten(z.Datum, null, z.Taetigkeit, z.Zeit);
                else Bearbeiten(z.Datum, z.EinsatzId, null, null);
                return true;
            case Key.Escape when pos >= 0:
                TastenKarteSetzen(null);
                return true;
            case Key.Left or Key.Right or Key.Up or Key.Down:
                int schritt = taste switch { Key.Left => -1, Key.Right => 1, Key.Up => -7, _ => 7 };
                var ziel = tag.AddDays(schritt);
                if (_nurArbeitstage)   // Sa/So sind dann nicht zu sehen: überspringen
                    while (ziel.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday) ziel = ziel.AddDays(schritt > 0 ? 1 : -1);
                if (!_tagRahmen.TryGetValue(ziel, out var rahmen)) return false;   // noch nicht gebaut: wie bisher rollen
                TastenKarteSetzen(null);
                TagWaehlen(ziel);
                rahmen.BringIntoView();
                return true;
        }
        return false;
    }

    /// <summary>Termin per Tastatur markieren (dicker Rand in der Auswahlfarbe), null = keiner.</summary>
    private void TastenKarteSetzen(Border? karte)
    {
        foreach (var s in _tagPlatz.Values.OfType<KartenStapel>()) s.MehrMarkieren(false);
        if (_tastenKarte != null)
        {
            _tastenKarte.BorderBrush = _tastenKarteVorher.Rand;
            _tastenKarte.BorderThickness = _tastenKarteVorher.Dicke;
        }
        _tastenKarte = karte;
        if (karte == null) return;
        _tastenKarteVorher = (karte.BorderBrush, karte.BorderThickness);
        // Deutlich: dicker Rand in der Farbe des Tastatur-Rahmens (wie bei Knöpfen)
        karte.BorderBrush = Rahmenfarben.Pinsel("FokusFarbe");
        karte.BorderThickness = new Thickness(3);
        karte.BringIntoView();
        if (_karteZeile.TryGetValue(karte, out var z))   // Bildschirmleser: welcher Termin markiert ist
            Vorlesen.Sagen(karte, $"{z.Datum:dddd, dd.MM.}, {z.Zeit} {z.Taetigkeit}".Replace("  ", " ").Trim());
    }

    /// <summary>Tag gewählt und losgetippt: kleines Eingabefeld im Tag, Enter öffnet das Terminfenster.</summary>
    private void Getippt(object sender, TextCompositionEventArgs e)
    {
        if (_schnell != null || _gewaehlt is not DateOnly tag || Keyboard.FocusedElement is TextBox || Keyboard.FocusedElement is ComboBox) return;
        if (string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        if (!_tagPlatz.TryGetValue(tag, out var platz)) return;
        var feld = new TextBox { Text = e.Text, FontSize = 12, Margin = new Thickness(2), Padding = new Thickness(2) };
        feld.KeyDown += (_, k) =>
        {
            if (k.Key == Key.Enter)
            {
                string text = feld.Text.Trim();
                SchnellWeg();
                k.Handled = true;
                if (text.Length > 0) Bearbeiten(tag, null, text, null);
            }
            else if (k.Key == Key.Escape) { SchnellWeg(); k.Handled = true; }
        };
        feld.LostKeyboardFocus += (_, _) => { if (feld.Text.Trim().Length == 0) SchnellWeg(); };
        platz.Children.Insert(0, feld);
        _schnell = feld;
        feld.Focus();
        feld.CaretIndex = feld.Text.Length;
        e.Handled = true;
    }

    private void SchnellWeg()
    {
        if (_schnell?.Parent is Panel p) p.Children.Remove(_schnell);
        _schnell = null;
    }

    private void TagWaehlen(DateOnly tag)
    {
        if (_gewaehlt is DateOnly alt && _tagRahmen.TryGetValue(alt, out var altRahmen)) RahmenNormal(altRahmen, alt);
        _gewaehlt = tag;
        if (_tagRahmen.TryGetValue(tag, out var r))
        {
            r.BorderBrush = Rahmenfarben.Pinsel("AktivFarbe");
            r.BorderThickness = new Thickness(2);
        }
        FokusHolen();
    }

    /// <summary>
    /// Tastatur zum Kalender holen, außer jemand tippt gerade (Textfeld) oder hat oben die
    /// Personenliste offen. Vorher klappte die Liste beim Nachladen einer Woche immer wieder zu.
    /// </summary>
    private void FokusHolen()
    {
        if (_personWahl is { IsDropDownOpen: true }) return;
        if (Keyboard.FocusedElement is TextBox or ComboBox or ComboBoxItem) return;
        Focus();
    }

    private static void RahmenNormal(Border r, DateOnly tag)
    {
        if (tag == Heute) { r.BorderBrush = Rahmenfarben.Pinsel("Akzent"); r.BorderThickness = new Thickness(2); return; }
        r.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
        r.BorderThickness = new Thickness(0, 0, 1, 1);
    }

    // =================================================================
    //  Bearbeiten (über das Hauptfenster) und neu laden
    // =================================================================

    // Planungsansicht: ein neuer Termin gehört der Person der gewählten Zeile (_planPerson)
    private void Bearbeiten(DateOnly tag, int? einsatzId, string? vorgabe, string? vorgabeZeit) =>
        _plan.MyBearbeiten(tag, _art == Art.Planung && _planPerson is int p ? p : _personId, einsatzId, vorgabe, vorgabeZeit,
                           t => WocheVeraltet(Datumshilfe.Montag(t)));

    private void WocheVeraltet(DateOnly montag)
    {
        _verlangt[montag] = _verlangt.GetValueOrDefault(montag) + 1;
        _veraltet.Add(montag);
        Sicherstellen(new[] { montag }, vorne: true);
    }

    // =================================================================
    //  Daten: eine Woche nach der anderen im Hintergrund, sichtbare zuerst
    // =================================================================

    private void Sicherstellen(IEnumerable<DateOnly> montage, bool vorne = false)
    {
        var liste = montage.Distinct().ToList();
        int einfuegen = 0;
        foreach (var m in liste)
        {
            bool fehlt = !_wochen.ContainsKey(m);
            if (!fehlt && !_veraltet.Contains(m)) continue;
            // Schon einmal im Plan geladen? Dann sofort zeigen und trotzdem frisch holen
            if (fehlt && _plan.MyGemerkteWoche(m) is { } gemerkt) { _wochen[m] = gemerkt; _veraltet.Add(m); _ausGemerkt.Add(m); }
            if (_laeuft.Contains(m)) continue;
            if (_schlange.Contains(m))
            {
                if (!vorne) continue;
                _schlange.Remove(m);
            }
            if (vorne) _schlange.Insert(Math.Min(einfuegen++, _schlange.Count), m);
            else _schlange.Add(m);
        }
        while (_schlange.Count > 24) _schlange.RemoveAt(_schlange.Count - 1);   // weit weg gescrollt: später
        Weiterladen();
    }

    // 04.12.2026: bis zu drei Wochen gleichzeitig laden. Jede Woche braucht viele kleine Abfragen;
    // auf Azure/Netzlaufwerk wartet man dabei vor allem auf die Leitung, nicht auf den Rechner.
    // Drei gleichzeitig = ein Monat ist etwa dreimal so schnell da.
    // VBA-Vergleich: drei Abfragen gleichzeitig abschicken statt nacheinander auf jede zu warten.
    private const int GleichzeitigLaden = 3;
    private readonly HashSet<DateOnly> _laeuft = new();

    private void Weiterladen()
    {
        if (_vorladenLaeuft) return;   // erst warten, bis das gemeinsame Vorladen fertig ist
        // 1.423 (Tempo-Prüfung T5): Warten mehrere Wochen, erst alle zusammen in EINEM Durchgang
        // vorladen (ein Monat: ~15 statt ~70 Abfragen). Die einzelnen Wochen kommen danach aus dem
        // Gedächtnis. Klappt das Vorladen nicht, lädt jede Woche wie bisher selbst.
        var vorlader = _plan.MyWochenVorlader();
        var buendel = _schlange.Where(m => !_laeuft.Contains(m)).Take(6).ToList();
        if (vorlader != null && buendel.Count >= 2 && !_vorgeladen.IsSupersetOf(buendel))
        {
            _vorladenLaeuft = true;
            foreach (var m in buendel) _vorgeladen.Add(m);
            _plan.LadenAn();
            Task.Run(() => vorlader(buendel)).ContinueWith(t =>
            {
                _plan.LadenAus();
                _vorladenLaeuft = false;
                if (t.Exception != null) Fehlerprotokoll.Schreiben("My-Planer Wochen vorladen", t.Exception.GetBaseException());
                Weiterladen();
            }, TaskScheduler.FromCurrentSynchronizationContext());
            return;
        }
        while (_laeuft.Count < GleichzeitigLaden && _schlange.Count > 0 && _lader != null) EineWocheLaden();
        if (_schlange.Count == 0 && _laeuft.Count == 0) _vorgeladen.Clear();   // alles da: beim nächsten Mal wieder bündeln
    }
    private bool _vorladenLaeuft;
    /// <summary>Wochen, die schon einmal im Bündel vorgeladen wurden (nicht gleich noch einmal bündeln).</summary>
    private readonly HashSet<DateOnly> _vorgeladen = new();

    private void EineWocheLaden()
    {
        var m = _schlange[0];
        _schlange.RemoveAt(0);
        _laeuft.Add(m);
        var lader = _lader!;
        int stand = _verlangt.GetValueOrDefault(m);
        _plan.LadenAn();   // kleine Ladeanzeige unten in der Statusleiste
        Task.Run(() => lader(m)).ContinueWith(t =>
        {
            _plan.LadenAus();
            _laeuft.Remove(m);
            if (t.Status == TaskStatus.RanToCompletion)
            {
                var neu = _plan.MyAufbereiten(t.Result).Where(z => !z.IstOutlook).ToList();
                // Wurde während des Ladens gespeichert, sind diese Daten schon wieder alt: gleich noch einmal
                if (_verlangt.GetValueOrDefault(m) == stand)
                {
                    // 1.368 (Meldung 05.12.2026): Nur neu zeichnen, wenn sich wirklich etwas geändert hat (oder bisher nur
                    // der gemerkte Stand bzw. gar nichts gezeigt war, oder ein blasser Termin jetzt frei wird). Vorher
                    // baute jede nachgeladene Woche die ganze Ansicht neu auf, auch wenn alles gleich war.
                    // VBA-Vergleich: vor dem Schreiben vergleichen, ob sich der Zellwert überhaupt ändert.
                    bool warGemerkt = _ausGemerkt.Remove(m);
                    bool gleich = !warGemerkt && _wochen.TryGetValue(m, out var alt) && alt.SequenceEqual(neu);
                    _wochen[m] = neu;
                    _veraltet.Remove(m);
                    bool frei = WocheFrisch(m);
                    if (!gleich || frei) WocheNeuZeichnen(m);
                }
                else
                {
                    // 1.368: Die alten Daten NICHT zeigen, wenn schon etwas da ist (sonst sprang z. B. ein eben
                    // zurückgenommener oder gezogener Termin kurz an die alte Stelle und dann wieder zurück)
                    if (!_wochen.ContainsKey(m)) { _wochen[m] = neu; WocheNeuZeichnen(m); }
                    Sicherstellen(new[] { m }, vorne: true);
                }
            }
            else
            {
                if (t.Exception != null) Fehlerprotokoll.Schreiben("My-Planer Woche laden", t.Exception.GetBaseException());
                WocheFrisch(m);   // nicht für immer gesperrt lassen
            }
            Weiterladen();
        }, TaskScheduler.FromCurrentSynchronizationContext());
    }

    /// <summary>Outlook hat für eine Woche geantwortet: diese Woche neu zeichnen (die Daten sind schon da).</summary>
    internal void OutlookDa(DateOnly montag)
    {
        if (_wochen.ContainsKey(montag)) WocheNeuZeichnen(montag);
    }

    /// <summary>Eine Woche ist (neu) da: nur ihren Teil neu zeichnen.</summary>
    private void WocheNeuZeichnen(DateOnly montag)
    {
        if (_zug != null) return;   // nicht mitten im Ziehen umbauen
        // 1.326: nicht mitten im Rollen mit gedrücktem Mausrad umbauen (bei Stresstest/Kollegen kommen
        // ständig neue Daten, jedes Umbauen ließ das Rollen stocken). Nachgeholt in MitteStopp.
        if (_mitteLaeuft) { _nachDemRollen.Add(montag); return; }
        if (Gitter)
        {
            if (_monatReihen.TryGetValue(montag, out var reihe)) MonatReiheFuellen(reihe, montag);
            if (_monatKopf != null) MonatKopfFuellen(_monatKopf);
            if (_gewaehlt is DateOnly g && _tagRahmen.ContainsKey(g)) TagWaehlen(g);
            return;
        }
        if (Datumshilfe.Montag(_anker) == montag || (_art == Art.Planung && PlanungWochen().Contains(montag))) NeuzeichnenGesammelt();
    }

    /// <summary>
    /// 1.368 (Meldung 05.12.2026): Kommen mehrere Wochen kurz nacheinander (Planungsansicht: drei bis viele Wochen
    /// gleichzeitig geladen), wird nur EINMAL neu aufgebaut statt je Woche. Läuft nach dem Zeichnen und nach dem
    /// Zurechtrücken des Bildlaufs (Priorität "Hintergrund"). VBA-Vergleich: ScreenUpdating aus, alle Blätter
    /// füllen, am Ende einmal zeichnen.
    /// </summary>
    private void NeuzeichnenGesammelt()
    {
        if (_neuzeichnenGeplant) return;
        _neuzeichnenGeplant = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _neuzeichnenGeplant = false;
            if (_zug != null || Gitter) return;   // wie bisher: nicht mitten im Ziehen; Monat zeichnet je Reihe selbst
            if (_mitteLaeuft) { _nachDemRollen.Add(Datumshilfe.Montag(_anker)); return; }
            Neuzeichnen();
        });
    }
    private bool _neuzeichnenGeplant;

    /// <summary>1.368: Wochen, die bisher nur mit dem gemerkten Stand aus dem Plan gezeigt sind.</summary>
    private readonly HashSet<DateOnly> _ausGemerkt = new();

    /// <summary>Montage der Wochen, die gerade im Bild sind (Monat) bzw. die gezeigte Woche.</summary>
    private List<DateOnly> SichtbareWochen()
    {
        if (_art == Art.Planung) return PlanungWochen();
        if (!Gitter) return new List<DateOnly> { Datumshilfe.Montag(_anker) };
        if (_roller == null || _monatWochen == 0) return new List<DateOnly> { Datumshilfe.Montag(_anker) };
        int erste = Math.Max(0, (int)(_roller.VerticalOffset / Math.Max(1, ZeilenHoehe)) - 1);
        int anzahl = (int)(Math.Max(_roller.ViewportHeight, 400) / Math.Max(1, ZeilenHoehe)) + 3;
        return Enumerable.Range(erste, anzahl).Where(i => i < _monatWochen).Select(i => _monatErste.AddDays(7 * i)).ToList();
    }

    /// <summary>Termine der gezeigten Person an einem Tag (eigene und die anderer Abteilungen).</summary>
    private List<PlanZeile> Termine(DateOnly tag)
    {
        if (!_wochen.TryGetValue(Datumshilfe.Montag(tag), out var w)) return new List<PlanZeile>();
        var liste = w.Where(z => z.Datum == tag && z.MitarbeiterId == _personId && z.EinsatzId != null)
                     .GroupBy(z => z.EinsatzId).Select(g => g.First()).ToList();
        // Wunsch 04.12.2026: Outlook-Termine auch hier (nur die eigenen, wenn "Outlook-Termine" an ist).
        // Jeder Termin eine eigene blaue Karte an seiner Uhrzeit; nur Anzeige, Doppelklick = in den Plan eintragen.
        var vorlage = w.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == _personId);
        if (vorlage != null)
        {
            int lauf = -9000;
            foreach (var (betreff, ort, zeit) in _plan.MyOutlookTermine(tag, _personId))
            {
                if (liste.Any(x => (x.Taetigkeit ?? "").Trim() == betreff && (x.Zeit ?? "").Trim() == zeit)) continue;   // schon übernommen
                liste.Add(vorlage with
                {
                    Laufnummer = lauf--, IstOutlook = true, EinsatzId = null, Version = null, SerienterminId = null,
                    UrlaubsantragId = null, UrlaubBeantragt = false, FremdeAbteilung = null,
                    Org = "Outlook", OrgFarbe = "#0078D4", OrgSchrift = "#FFFFFF",
                    Taetigkeit = betreff, Ort = ort == "" ? null : ort, Zeit = zeit, Hinweis = null,
                    Fahrzeug = null, FahrzeugFarbe = null, FahrzeugSchrift = null, Auftrag = null, Produkt = null
                });
            }
        }
        return liste;
    }

    /// <summary>Kopfzeile des Tages aus dem Plan (Wochentagsfarbe, Feiertag).</summary>
    private PlanZeile? TagKopf(DateOnly tag) =>
        _wochen.TryGetValue(Datumshilfe.Montag(tag), out var w) ? w.FirstOrDefault(z => z.Datum == tag && z.Art == Zeilenart.Tageskopf) : null;

    /// <summary>Wochentagsfarbe aus irgendeiner geladenen Woche (für die Kopfzeile im Monat).</summary>
    private (string Farbe, string Schrift)? WochentagFarbe(DayOfWeek tag)
    {
        // Zuerst die Woche aus dem Plan (immer im aktuellen Design), dann irgendeine andere
        var reihenfolge = _wochen.TryGetValue(_planMontag, out var plan) ? new[] { plan }.Concat(_wochen.Values) : _wochen.Values;
        foreach (var w in reihenfolge)
            if (w.FirstOrDefault(z => z.Art == Zeilenart.Tageskopf && z.Datum.DayOfWeek == tag) is { } k)
                return (k.TagFarbe, k.TagSchrift ?? "#FFFFFF");
        return null;
    }

    /// <summary>Farbe der Feiertage (Schild im Plan), aus den geladenen Wochen; sonst Rot.</summary>
    private string FeiertagFarbe()
    {
        foreach (var w in _wochen.Values)
            if (w.FirstOrDefault(z => z.Art == Zeilenart.Tageskopf && !string.IsNullOrEmpty(z.Feiertag)) is { } k) return k.TagKopfFarbe;
        return "#C00000";
    }

    /// <summary>Hintergrund für Samstag (Samstagsfarbe), Sonntag und Feiertage (Feiertagsfarbe), leicht durchscheinend.</summary>
    private Brush? TagGrund(DateOnly tag)
    {
        var k = TagKopf(tag);
        string? hex = !string.IsNullOrEmpty(k?.Feiertag) ? k!.TagKopfFarbe
                    : tag.DayOfWeek == DayOfWeek.Sunday ? FeiertagFarbe()
                    : tag.DayOfWeek == DayOfWeek.Saturday ? (k?.TagFarbe ?? WochentagFarbe(DayOfWeek.Saturday)?.Farbe ?? "#8B7F4D")
                    : null;
        if (hex == null || Farbumwandler.Pinsel(hex) is not SolidColorBrush b) return null;
        byte alpha = tag.DayOfWeek == DayOfWeek.Saturday && string.IsNullOrEmpty(k?.Feiertag) ? (byte)0x2C : (byte)0x40;
        return new SolidColorBrush(Color.FromArgb(alpha, b.Color.R, b.Color.G, b.Color.B));
    }

    /// <summary>Uhrzeit aus dem Zeit-Text (Regel in Plan/Zeittext.cs). null = Tagestermin.</summary>
    internal static (TimeSpan Von, TimeSpan Bis)? Zeitspanne(string? text) => Zeittext.Erkennen(text);

    // =================================================================
    //  Aufbau
    // =================================================================

    private void Neuzeichnen()
    {
        // 1.368: Wartet ein eben gebauter Bildlauf noch auf seine Stelle, zählt diese (der neue steht noch auf 0)
        double? oben = _wartendOben ?? _roller?.VerticalOffset, seite = _wartendSeite ?? _roller?.HorizontalOffset;
        // Planungsansicht: Die Zahl der Wochen kann sich ändern (Fensterbreite), also den Tag links merken statt der Pixel
        if (_art == Art.Planung && _roller != null && _tagBreite > 0 && _planTage.Length > 0)
        {
            seite = null;
            // Ein Sprung (Start, Heute, Weiterrücken) wartet noch auf den Bildlauf: dieses Ziel gilt weiter
            if (_planLinks == null)
            {
                double pos = _roller.HorizontalOffset / _tagBreite;
                int i = Math.Clamp((int)pos, 0, _planTage.Length - 1);
                _planLinks = (_planTage[i], pos - i);
            }
        }
        Zeigen(zuAnker: false);
        (_wartendOben, _wartendSeite) = (oben, seite);
        NachAufbau(() =>
        {
            if (oben is double o) _roller?.ScrollToVerticalOffset(o);
            if (seite is double s) _roller?.ScrollToHorizontalOffset(s);
        }, sofort: true);
    }

    /// <summary>1.368: Bildlauf, den Neuzeichnen gerade herstellt (bis "Loaded" durch ist; Zeigen löscht ihn).</summary>
    private double? _wartendOben, _wartendSeite;

    /// <summary>
    /// Nach dem Neuaufbau den Bildlauf zurechtrücken. 1.368 (Meldung 05.12.2026): sofort = true stellt den Bildlauf
    /// schon VOR dem ersten Zeichnen ein (WPF erledigt das im selben Layout-Durchgang). Vorher kam er erst mit
    /// "Loaded", also NACH dem ersten Bild: die neue Fläche stand ein Bild lang ganz links/oben (Planungsansicht:
    /// die Vorwoche) und sprang dann zurück. Bei mehreren nachgeladenen Wochen blitzte das mehrmals hin und her.
    /// Zur Sicherheit läuft die Aktion bei "Loaded" noch einmal (dann ändert sie nichts mehr).
    /// VBA-Vergleich: ScrollRow/ScrollColumn setzen, solange ScreenUpdating noch aus ist.
    /// </summary>
    private void NachAufbau(Action aktion, bool sofort = false)
    {
        _bautGerade = true;
        if (sofort) aktion();
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            aktion();
            _bautGerade = false;
            _wartendOben = _wartendSeite = null;
        });
    }

    private void Zeigen(bool zuAnker)
    {
        _wartendOben = _wartendSeite = null;   // 1.368: neuer Aufbau, ein älteres Ziel gilt nicht mehr
        _schnell = null;
        _roller = null;
        _flaeche.Children.Clear();
        _tagPlatz.Clear();
        _tagRahmen.Clear();
        _spalten.Clear();
        _monatReihen.Clear();
        _monatKopf = null;
        _kartenJeEintrag.Clear();
        _umrandet.Clear();
        _tastenKarte = null;
        _ganzNeu = null;   // 1.377: gehört zur alten Tag-/Wochenansicht
        ArtKnoepfeMarkieren();
        switch (_art)
        {
            case Art.Monat: case Art.DreiWochen: MonatBauen(zuAnker); break;
            case Art.Tag: WocheBauen(new[] { _anker }, zuAnker); break;
            case Art.Planung: PlanungBauen(zuAnker); break;
            default: WocheBauen(TagSpalten.Select(i => Datumshilfe.Montag(_anker).AddDays(i)).ToArray(), zuAnker); break;
        }
        if (_gewaehlt is DateOnly g && _tagRahmen.ContainsKey(g)) TagWaehlen(g);
        // Eckbild unten rechts neben die Bildlaufleisten dieser Ansicht stellen (wie im Listenmodus)
        if (_roller is { } roller)
            roller.ScrollChanged += (_, e) =>
            {
                if (e.ViewportWidthChange != 0 || e.ViewportHeightChange != 0 || e.ExtentWidthChange != 0 || e.ExtentHeightChange != 0)
                    _plan.MyEckbildAnpassen();
            };
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, _plan.MyEckbildAnpassen);
        // Kollegen-Schilder: nach dem Aufbau und beim Rollen neu setzen (sie liegen auf der Ebene darüber)
        if (_roller is { } r2)
            r2.ScrollChanged += (_, e) => { if (e.HorizontalChange != 0 || e.VerticalChange != 0) AndereZeichnen(); };
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, AndereZeichnen);
    }

    // Wunsch 04.12.2026 ("die Scrollleiste hat oben eine Lücke"): Die Kopfzeilen stehen fest über
    // dem Bildlauf, rechts daneben war ein leeres Stück, so breit wie die Bildlaufleiste. Dort steht
    // jetzt ein Stück in der Farbe der Leiste, so geht sie optisch bis ganz nach oben.
    // VBA-Vergleich: eine leere Zelle in der Farbe der Nachbarzellen einfärben.

    /// <summary>Teil oben (Kopfzeile) mit einem Eckstück rechts in der Farbe der Bildlaufleiste.</summary>
    private static Grid MitEcke(FrameworkElement oben, out Border ecke)
    {
        var g = new Grid();
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        g.Children.Add(oben);
        ecke = new Border { Width = 0 };
        ecke.SetResourceReference(Border.BackgroundProperty, "LeisteHintergrund");
        Grid.SetColumn(ecke, 1);
        g.Children.Add(ecke);
        return g;
    }

    /// <summary>
    /// Eckstück so breit wie die senkrechte Leiste des Bildlaufs darunter. Hat der Teil oben selbst
    /// eine Leiste (Ganztägig-Zeile mit vielen Terminen), braucht es das Eckstück nicht.
    /// </summary>
    private static void EckeAnbinden(Border ecke, ScrollViewer roller, ScrollViewer? eigen = null)
    {
        static double Leiste(ScrollViewer? r) =>
            r == null || r.ViewportWidth <= 0 || r.ComputedVerticalScrollBarVisibility != Visibility.Visible ? 0 : Math.Clamp(r.ActualWidth - r.ViewportWidth, 0, 40);
        void Messen() => ecke.Width = Math.Max(0, Leiste(roller) - Leiste(eigen));
        roller.ScrollChanged += (_, e) => { if (e.ViewportWidthChange != 0 || e.ExtentHeightChange != 0 || e.ViewportHeightChange != 0) Messen(); };
        roller.Loaded += (_, _) => Messen();
        if (eigen != null) eigen.ScrollChanged += (_, e) => { if (e.ViewportWidthChange != 0 || e.ExtentHeightChange != 0 || e.ViewportHeightChange != 0) Messen(); };
    }

    /// <summary>Bildlauf der gerade gezeigten Ansicht (für das Eckbild unten rechts).</summary>
    internal ScrollViewer? Roller => _roller;

    private static Brush Pinsel(string? hex, string ersatz) =>
        Farbumwandler.Pinsel(string.IsNullOrWhiteSpace(hex) ? ersatz : hex) ?? Brushes.Transparent;

    /// <summary>
    /// Kartenfarbe immer deckend (Wunsch 04.12.2026): Manche Designs haben durchscheinende
    /// Zeilenfarben, dann schimmerte das Hintergrundbild durch die Termine. Durchscheinend =
    /// auf die Grundfarbe des Kalenders gemischt (sieht aus wie vorher, nur ohne Muster/Bild
    /// dahinter). Wird es dabei zu dunkel für die dunkle Kartenschrift, wird aufgehellt.
    /// VBA-Vergleich: Farbe per RGB() aus zwei Farben mischen.
    /// </summary>
    /// <summary>
    /// Schrift auf einer Karte/einem Balken: die Farbe aus dem Plan, wenn sie auf dem Hintergrund lesbar ist
    /// (Kontrast mindestens 3 : 1), sonst Schwarz oder Weiß, je nachdem, was besser lesbar ist.
    /// </summary>
    private Brush Lesbar(string? hex, string ersatz, Brush grund)
    {
        var schrift = Pinsel(hex, ersatz);
        if (schrift is not SolidColorBrush { Color: var s } || grund is not SolidColorBrush { Color: var g }) return schrift;
        string sh = Farben.Hex(s), gh = Farben.Hex(g);
        if (Rahmenfarben.Kontrast(sh, gh) >= 3) return schrift;
        return Rahmenfarben.Kontrast("#000000", gh) >= Rahmenfarben.Kontrast("#FFFFFF", gh) ? Brushes.Black : Brushes.White;
    }

    private Brush Deckend(string? hex, string ersatz)
    {
        var p = Pinsel(hex, ersatz);
        if (p is not SolidColorBrush { Color: var c } || c.A == 255) return p;
        if (c.A < 20) c = (Pinsel(ersatz, "#FFFFFF") as SolidColorBrush)?.Color ?? Colors.White;
        var g = _kartenGrund;
        byte Mischen(byte f, byte h) => (byte)((f * c.A + h * (255 - c.A)) / 255);
        var m = Color.FromRgb(Mischen(c.R, g.R), Mischen(c.G, g.G), Mischen(c.B, g.B));
        double hell = 0.299 * m.R + 0.587 * m.G + 0.114 * m.B;
        if (hell < 170)
        {
            double anteil = Math.Min(1, (170 - hell) / Math.Max(1, 255 - hell));   // so viel Weiß dazu, dass die Schrift lesbar bleibt
            byte Weiss(byte f) => (byte)(f + (255 - f) * anteil);
            m = Color.FromRgb(Weiss(m.R), Weiss(m.G), Weiss(m.B));
        }
        return new SolidColorBrush(m);
    }

    /// <summary>Grundfarbe des Kalenders (bei Verlauf/Muster: deren mittlere Farbe), auf die durchscheinende Karten gemischt werden.</summary>
    private Color _kartenGrund = Colors.White;

    /// <summary>Sehr helle (grelle) Farben etwas abdunkeln, Richtung Grau; andere bleiben.</summary>
    private static Color Gedaempft(Color c)
    {
        double hell = 0.299 * c.R + 0.587 * c.G + 0.114 * c.B;
        if (hell < 225) return c;
        double anteil = Math.Min(0.10, (hell - 225) / 300);   // höchstens 10 % Grau dazu
        byte M(byte f) => (byte)(f + (150 - f) * anteil);
        return Color.FromRgb(M(c.R), M(c.G), M(c.B));
    }

    /// <summary>Ganz leichter senkrechter Verlauf aus einer Farbe: oben 4 % heller, unten 6 % dunkler.</summary>
    private static Brush Verlauf(Color c)
    {
        byte Hell(byte f) => (byte)(f + (255 - f) * 0.04);
        byte Dunkel(byte f) => (byte)(f * 0.94);
        var v = new LinearGradientBrush(Color.FromRgb(Hell(c.R), Hell(c.G), Hell(c.B)), Color.FromRgb(Dunkel(c.R), Dunkel(c.G), Dunkel(c.B)), 90);
        v.Freeze();
        return v;
    }

    private static Color Grundfarbe(Brush? b)
    {
        switch (b)
        {
            case SolidColorBrush s when s.Color.A > 0: return s.Color;
            case GradientBrush v when v.GradientStops.Count > 0:
                return Color.FromRgb((byte)v.GradientStops.Average(x => x.Color.R), (byte)v.GradientStops.Average(x => x.Color.G),
                                     (byte)v.GradientStops.Average(x => x.Color.B));
            default: return Colors.White;
        }
    }

    private static string ErsteZeile(string? text) => Texte.ErsteZeile(text) ?? "";

    /// <summary>Spalten der oberen Teile genau so breit wie die darunter (sonst passen sie nicht übereinander).</summary>
    private static void BreitenAbgleichen(Grid quelle, params Grid[] ziele)
    {
        quelle.SizeChanged += (_, _) =>
        {
            for (int i = 0; i < quelle.ColumnDefinitions.Count; i++)
                foreach (var z in ziele)
                    if (i < z.ColumnDefinitions.Count) z.ColumnDefinitions[i].Width = new GridLength(quelle.ColumnDefinitions[i].ActualWidth);
        };
    }

    // ---- Ein Termin --------------------------------------------------

    /// <summary>
    /// Ein Termin als Kärtchen: oben die Org (kräftig), fett die Tätigkeit, darunter Ort und Hinweis,
    /// unten das Fahrzeug als Leiste. klein = Monatsansicht. raster = Tag/Woche mit Uhrzeit (Ränder ziehbar).
    /// </summary>
    private Border Karte(PlanZeile z, bool klein, bool raster = false, GanzKarte? ganz = null)
    {
        var schrift = new SolidColorBrush(Color.FromRgb(0x1A, 0x1A, 0x1A));
        var karte = new Border
        {
            CornerRadius = new CornerRadius(4), BorderThickness = new Thickness(1),
            BorderBrush = new SolidColorBrush(Color.FromArgb(70, 0, 0, 0)),
            Background = Deckend(z.ZeilenFarbe, "#FFFFFF"), Margin = klein ? new Thickness(2, 1, 2, 1) : new Thickness(1),
            ClipToBounds = true, Cursor = Ziehbar(z) ? Cursors.SizeAll : Cursors.Hand, ToolTip = Tipp(z)
        };
        var dock = new DockPanel { LastChildFill = true };
        if (!string.IsNullOrWhiteSpace(z.Org))
        {
            var org = new Border
            {
                Background = Deckend(z.OrgFarbe, "#D9D9D9"), Padding = new Thickness(4, 0, 4, 1),
                Child = OrgZeile(z, klein)
            };
            SetDock(org, Dock.Top);
            dock.Children.Add(org);
            if (ganz != null) { ganz.Org = org; ganz.OrgText = org.Child as TextBlock; }
        }
        if (!string.IsNullOrWhiteSpace(z.Fahrzeug))
        {
            var fz = new Border
            {
                Background = Deckend(z.FahrzeugFarbe, "#D6C1B5"), CornerRadius = new CornerRadius(3),
                Margin = new Thickness(2, 1, 2, 2), Padding = new Thickness(4, 0, 4, 0),
                BorderThickness = new Thickness(0, 0, 0, 1.5), BorderBrush = new SolidColorBrush(Color.FromArgb(90, 0, 0, 0)),
                Child = new TextBlock
                {
                    Text = string.Join(" · ", z.Fahrzeug.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)),
                    FontSize = klein ? 10 : 11, Foreground = Lesbar(z.FahrzeugSchrift, "#000000", Deckend(z.FahrzeugFarbe, "#D6C1B5")),
                    TextTrimming = TextTrimming.CharacterEllipsis, HorizontalAlignment = HorizontalAlignment.Center
                }
            };
            SetDock(fz, Dock.Bottom);
            dock.Children.Add(fz);
            if (ganz != null) ganz.Fahrzeug = fz;
        }
        var mitte = new StackPanel { Margin = new Thickness(4, 1, 4, 1) };
        TextBlock Text(string? t, bool fett, double groesse, double deckkraft = 1)
        {
            var tb = new TextBlock
            {
                Text = t ?? "", FontSize = groesse, Foreground = schrift, Opacity = deckkraft,
                FontWeight = fett ? FontWeights.Bold : FontWeights.Normal,
                TextWrapping = klein ? TextWrapping.NoWrap : TextWrapping.Wrap, TextTrimming = TextTrimming.CharacterEllipsis
            };
            if (z.FremdeAbteilung != null) tb.FontStyle = FontStyles.Italic;
            return tb;
        }
        TextBlock? taetigkeit = null, ort = null, hinweis = null;
        // 1.481 (Wunsch 08.12.2026): Team-Org: Tätigkeiten der anderen im Team mit anzeigen (eigene zuerst),
        // weil oft nur bei einem die Tätigkeit steht. Nur Anzeige, gespeichert wird nichts.
        string? zeigeTaetigkeit = string.Join(klein ? " · " : "\n",
            new[] { z.Taetigkeit?.Trim() }.Concat(TeamTaetigkeiten(z)).Where(t => !string.IsNullOrWhiteSpace(t)));
        if (!string.IsNullOrWhiteSpace(zeigeTaetigkeit)) mitte.Children.Add(taetigkeit = Text(zeigeTaetigkeit, true, klein ? 11.5 : 13));
        if (!string.IsNullOrWhiteSpace(z.Ort)) mitte.Children.Add(ort = Text(z.Ort, false, klein ? 10.5 : 12));
        // 1.481 (Wunsch 08.12.2026): Team-Org (z. B. Spezialteam): wer am Tag noch im Team ist, direkt auf der Karte
        if (TeamKollegen(z) is { Length: > 0 } team) mitte.Children.Add(Text("mit " + team, false, klein ? 10.5 : 11.5, 0.85));
        if (!klein && !string.IsNullOrWhiteSpace(z.Hinweis)) mitte.Children.Add(hinweis = Text(z.Hinweis, false, 11, 0.75));
        if (ganz != null)
        {
            // 1.377 (Wunsch 05.12.2026): Karte in der Ganztägig-Zeile. Alle Teile werden EINMAL gebaut und
            // gemerkt; je nach Platz blendet GanzStufeSetzen sie ein oder aus (kein Neubau beim Ziehen).
            // Dazu kommen Auftrag/Produkt (nur bei viel Platz) und eine einzeilige Kurzform (bei sehr wenig Platz).
            ganz.Karte = karte;
            ganz.Mitte = mitte;
            ganz.Taetigkeit = taetigkeit;
            ganz.Ort = ort;
            ganz.Hinweis = hinweis;
            var extra = string.Join(" · ", new[] { ("Auftrag", z.Auftrag), ("Produkt", z.Produkt) }
                .Where(x => !string.IsNullOrWhiteSpace(x.Item2)).Select(x => $"{x.Item1}: {x.Item2!.Trim().Replace("\n", ", ")}"));
            if (extra.Length > 0) mitte.Children.Add(ganz.Extra = Text(extra, false, 11, 0.75));
            // Kurzform: Org-Kürzel als kleines Schild in der Org-Farbe, daneben die Tätigkeit (gekürzt)
            var kurz = new DockPanel { LastChildFill = true, Margin = new Thickness(2, 1, 4, 1), IsHitTestVisible = false, Visibility = Visibility.Collapsed };
            if (!string.IsNullOrWhiteSpace(z.Org))
            {
                var schild = new Border
                {
                    Background = Deckend(z.OrgFarbe, "#D9D9D9"), CornerRadius = new CornerRadius(2), Padding = new Thickness(3, 0, 3, 0),
                    Margin = new Thickness(0, 0, 4, 0), MaxWidth = 70, VerticalAlignment = VerticalAlignment.Center,
                    Child = new TextBlock { Text = ErsteZeile(z.Org), FontSize = 11, FontWeight = FontWeights.Bold, Foreground = Lesbar(z.OrgSchrift, "#000000", Deckend(z.OrgFarbe, "#D9D9D9")),
                                            TextTrimming = TextTrimming.CharacterEllipsis }
                };
                SetDock(schild, Dock.Left);
                kurz.Children.Add(schild);
                ganz.KurzOrg = schild;
            }
            var kurzText = Text(ErsteZeile(string.IsNullOrWhiteSpace(z.Taetigkeit) ? z.Ort : z.Taetigkeit), true, 12);
            kurzText.TextWrapping = TextWrapping.NoWrap;
            kurzText.VerticalAlignment = VerticalAlignment.Center;
            kurz.Children.Add(kurzText);
            SetDock(kurz, Dock.Top);
            dock.Children.Insert(0, kurz);
            ganz.Kurz = kurz;
        }
        dock.Children.Add(mitte);
        karte.Child = dock;
        KarteZiehbar(karte, z, raster);
        if (WirdGespeichert(z)) { karte.Opacity = 0.55; karte.Cursor = Cursors.Wait; karte.ToolTip = "Wird gespeichert …"; }
        // Rechtsklick: Fahrzeug, Anhänger/Geräte, bearbeiten, im Plan zeigen, löschen (Menü baut das Hauptfenster)
        karte.MouseRightButtonUp += (_, e) =>
        {
            if (_art != Art.Planung) TagWaehlen(z.Datum);
            if (z.IstOutlook) { e.Handled = true; return; }   // Outlook: nur Anzeige
            var menue = _plan.MyKontextmenue(z, () => Bearbeiten(z.Datum, z.EinsatzId, null, null), t => WocheVeraltet(Datumshilfe.Montag(t)));
            menue.PlacementTarget = karte;
            menue.IsOpen = true;
            e.Handled = true;
        };
        KarteMerken(z, karte);
        return karte;
    }

    // =================================================================
    //  Kollegen im selben Termin (Wunsch 04.12.2026, wie im Plan)
    // =================================================================
    //  Das Hauptfenster fragt alle 3 Sekunden, wer wo steht (HauptFenster.Mehrnutzer.cs) und gibt
    //  hier die Liste "Eintrag, Name, Farbe, tippt" weiter. Die Karte/der Balken dieses Eintrags
    //  bekommt einen Rahmen in der Farbe der Person und darüber ein Namensschild ("✎" = bearbeitet).
    //  VBA-Vergleich: Zellen per Schleife umranden, deren ID in einer zweiten Liste steht.

    private readonly Dictionary<int, List<Border>> _kartenJeEintrag = new();
    private List<(int EinsatzId, string Name, Brush Farbe, bool Tippt)> _andere = new();
    private readonly Dictionary<Border, (Brush Rand, Thickness Dicke)> _umrandet = new();
    private readonly List<Border> _andereSchilder = new();

    private void KarteMerken(PlanZeile z, Border karte)
    {
        if (z.EinsatzId is not int id || z.IstOutlook) return;
        if (!_kartenJeEintrag.TryGetValue(id, out var liste)) _kartenJeEintrag[id] = liste = new List<Border>();
        liste.Add(karte);
    }

    /// <summary>Vom Hauptfenster: wer steht gerade in welchem Eintrag.</summary>
    internal void AndereSetzen(List<(int EinsatzId, string Name, Brush Farbe, bool Tippt)> andere)
    {
        _andere = andere;
        AndereZeichnen();
    }

    /// <summary>Angeklickter Termin (zum Melden an die Kollegen), null = keiner.</summary>
    internal PlanZeile? GewaehlterEintrag =>
        _planAuswahl is int id ? _wochen.Values.SelectMany(w => w).FirstOrDefault(z => z.EinsatzId == id) : null;

    private void AndereZeichnen()
    {
        foreach (var (b, alt) in _umrandet) { b.BorderBrush = alt.Rand; b.BorderThickness = alt.Dicke; }
        _umrandet.Clear();
        foreach (var s in _andereSchilder) _ueber.Children.Remove(s);
        _andereSchilder.Clear();
        if (_andere.Count == 0) return;
        var belegt = new Dictionary<Border, int>();   // mehrere Kollegen im selben Termin: Schilder nebeneinander
        foreach (var (id, name, farbe, tippt) in _andere)
        {
            if (!_kartenJeEintrag.TryGetValue(id, out var karten)) continue;
            foreach (var k in karten)
            {
                if (!k.IsVisible || PresentationSource.FromVisual(k) == null) continue;
                if (!_umrandet.ContainsKey(k)) _umrandet[k] = (k.BorderBrush, k.BorderThickness);
                k.BorderBrush = farbe;
                k.BorderThickness = new Thickness(2);
                Point p;
                try { p = k.TranslatePoint(new Point(0, 0), _ueber); } catch { continue; }
                // außerhalb des sichtbaren Bereichs: kein Schild
                if (p.Y < 0 || p.Y > _ueber.ActualHeight || p.X + k.ActualWidth < 0 || p.X > _ueber.ActualWidth) continue;
                var schild = new Border
                {
                    Background = farbe, CornerRadius = new CornerRadius(3, 3, 3, 0), Padding = new Thickness(4, 0, 4, 1), IsHitTestVisible = false,
                    Child = new TextBlock { Text = (tippt ? "✎ " : "") + name, Foreground = Brushes.White, FontSize = 11, FontWeight = FontWeights.SemiBold },
                    ToolTip = tippt ? $"{name} bearbeitet diesen Termin gerade" : $"{name} steht gerade in diesem Termin"
                };
                schild.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                int nr = belegt.TryGetValue(k, out var n) ? n : 0;
                belegt[k] = nr + 1;
                double x = Math.Max(0, p.X) + nr * (schild.DesiredSize.Width + 2);
                double y = p.Y - schild.DesiredSize.Height + 1;
                if (y < 0) y = p.Y + 1;   // ganz oben: in die Karte hinein
                Canvas.SetLeft(schild, x);
                Canvas.SetTop(schild, y);
                _ueber.Children.Add(schild);
                _andereSchilder.Add(schild);
            }
        }
    }

    /// <summary>
    /// Oberste Zeile der Karte: Org (fett), Uhrzeit, dahinter das Team des Tages (Wunsch 04.12.2026):
    /// bei "Mitarbeit" (zugeteilt) der AV fett + die anderen seiner Leute, beim AV nur seine Leute.
    /// Die Namen kommen aus derselben Woche (Spalte Gruppe = AvMitarbeiterId), keine extra Abfrage.
    /// VBA-Vergleich: ZÄHLENWENN/Verketten über die Spalte Gruppe des Tages.
    /// </summary>
    private TextBlock OrgZeile(PlanZeile z, bool klein)
    {
        var tb = new TextBlock
        {
            FontSize = klein ? 11 : 12, Foreground = Lesbar(z.OrgSchrift, "#000000", Deckend(z.OrgFarbe, "#D9D9D9")), TextTrimming = TextTrimming.CharacterEllipsis,
            // 1.305: Klicks gehen an die Karte, nicht an die einzelnen Textstücke (Run). Ein Run ist kein
            // "Visual"; Programmteile, die vom angeklickten Element aus nach oben suchen, stürzten daran ab.
            IsHitTestVisible = false
        };
        tb.Inlines.Add(new Run(ErsteZeile(z.Org)) { FontWeight = FontWeights.Bold });
        if (!klein && z.Zeit != null) tb.Inlines.Add(new Run("   " + ErsteZeile(z.Zeit)) { FontWeight = FontWeights.Bold });
        var (av, leute) = Team(z);
        if (av != null || leute.Count > 0)
        {
            tb.Inlines.Add(new Run("  "));
            if (av != null) tb.Inlines.Add(new Run(av) { FontWeight = FontWeights.Bold });
            if (leute.Count > 0) tb.Inlines.Add(new Run((av != null ? " + " : "") + string.Join(", ", leute)) { FontWeight = FontWeights.Normal });
        }
        return tb;
    }

    /// <summary>Team des Tages: (AV, andere Leute). Beim AV selbst ist der AV null.</summary>
    private (string? Av, List<string> Leute) Team(PlanZeile z)
    {
        var leer = (null as string, new List<string>());
        if (z.MitarbeiterId is not int ich || z.IstOutlook || !_wochen.TryGetValue(Datumshilfe.Montag(z.Datum), out var w)) return leer;
        int? av = z.IstAv ? ich : z.AvMitarbeiterId;
        if (av is not int avId) return leer;
        var leute = w.Where(x => x.Datum == z.Datum && x.EinsatzId != null && x.AvMitarbeiterId == avId
                                 && x.MitarbeiterId != ich && x.MitarbeiterId != avId)
                     .Select(x => x.Name).Distinct().ToList();
        if (z.IstAv) return (null, leute);
        string? avName = w.FirstOrDefault(x => x.MitarbeiterId == avId && x.Datum == z.Datum)?.Name
                         ?? w.FirstOrDefault(x => x.MitarbeiterId == avId)?.Name ?? z.GruppeName;
        return (avName, leute);
    }

    /// <summary>
    /// 1.481 (Wunsch 08.12.2026): Hat der Eintrag eine Team-Org (Haken "Team" in Grunddaten › Org, z. B. Spezialteam),
    /// die Namen der anderen, die am selben Tag dieselbe Org haben ("Huber, Maier"). Sonst null.
    /// Gesucht wird in der geladenen Woche (alle Personen), es kommt keine Abfrage dazu.
    /// VBA-Vergleich: in der Wochentabelle alle Zeilen mit gleichem Datum und gleicher Org per Schleife sammeln.
    /// </summary>
    private string? TeamKollegen(PlanZeile z)
    {
        if (!z.IstTeamOrg || string.IsNullOrWhiteSpace(z.Org) || z.IstOutlook) return null;
        if (!_wochen.TryGetValue(Datumshilfe.Montag(z.Datum), out var w)) return null;
        string org = z.Org.Trim();
        var namen = w.Where(x => x.Datum == z.Datum && x.EinsatzId != null && x.MitarbeiterId != null && x.MitarbeiterId != z.MitarbeiterId
                                 && string.Equals(x.Org?.Trim(), org, StringComparison.OrdinalIgnoreCase))
                     .Select(x => x.Name.Trim()).Where(n => n.Length > 0)
                     .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        return namen.Count == 0 ? null : string.Join(", ", namen);
    }

    /// <summary>1.481: Tätigkeiten der anderen im selben Team am selben Tag (ohne doppelte und ohne die eigene).</summary>
    private List<string> TeamTaetigkeiten(PlanZeile z)
    {
        var liste = new List<string>();
        if (!z.IstTeamOrg || string.IsNullOrWhiteSpace(z.Org) || z.IstOutlook) return liste;
        if (!_wochen.TryGetValue(Datumshilfe.Montag(z.Datum), out var w)) return liste;
        string org = z.Org.Trim();
        var gesehen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrWhiteSpace(z.Taetigkeit)) gesehen.Add(z.Taetigkeit.Trim());
        foreach (var x in w.Where(x => x.Datum == z.Datum && x.EinsatzId != null && x.MitarbeiterId != null && x.MitarbeiterId != z.MitarbeiterId
                                      && string.Equals(x.Org?.Trim(), org, StringComparison.OrdinalIgnoreCase))
                           .GroupBy(x => x.EinsatzId).Select(g => g.First()))
            if (x.Taetigkeit?.Trim() is { Length: > 0 } t && gesehen.Add(t)) liste.Add(t);
        return liste;
    }

    private static string Tipp(PlanZeile z)
    {
        var teile = new List<string>();
        void Dazu(string name, string? wert) { if (!string.IsNullOrWhiteSpace(wert)) teile.Add($"{name}: {wert.Trim()}"); }
        Dazu("Org", ErsteZeile(z.Org)); Dazu("Tätigkeit", z.Taetigkeit); Dazu("Ort", z.Ort); Dazu("Hinweis", z.Hinweis);
        Dazu("Zeit", z.Zeit); Dazu("Fahrzeug", z.Fahrzeug?.Replace("\n", ", ")); Dazu("Auftrag", z.Auftrag);
        Dazu("Produkt", z.Produkt);   // 1.377 (Wunsch 05.12.2026): steht jetzt auch auf großen Ganztägig-Karten
        if (z.TeamTipp is { Length: > 0 } team) teile.Add(team.TrimStart('*'));   // 1.481: ganzes Team mit Fahrzeugen
        teile.Add(z.IstOutlook ? "Outlook-Termin (nur du siehst ihn). Doppelklick: in den Plan eintragen"
                               : "Doppelklick: bearbeiten · ziehen: verschieben");
        return string.Join("\n", teile);
    }

    // ---- Ziehen: verschieben, länger/kürzer ------------------------------------

    private bool Ziehbar(PlanZeile z) =>
        !WirdGespeichert(z) && !_plan.MyNurLesen && z.FremdeAbteilung == null && z.UrlaubsantragId == null && !z.UrlaubBeantragt && z.EinsatzId != null;

    private void KarteZiehbar(Border karte, PlanZeile z, bool raster)
    {
        karte.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            if (z.EinsatzId != null && !z.IstOutlook) _planAuswahl = z.EinsatzId;   // an die Kollegen melden
            if (e.ClickCount == 2)
            {
                if (_zug != null) ZugAbbrechen();
                // Outlook-Termin: neuer Eintrag mit Betreff und Uhrzeit (wie Doppelklick auf die Outlook-Zeile im Plan)
                if (z.IstOutlook) Bearbeiten(z.Datum, null, z.Taetigkeit, z.Zeit);
                else Bearbeiten(z.Datum, z.EinsatzId, null, null);
                return;
            }
            if (_art != Art.Planung) TagWaehlen(z.Datum);
            if (!Ziehbar(z)) return;
            var inKarte = e.GetPosition(karte);
            double griff = Griff(e, karte.ActualHeight);   // 1.365: mit dem Finger breiter
            int modus = !raster ? 0 : inKarte.Y < griff ? 1 : inKarte.Y > karte.ActualHeight - griff ? 2 : 0;
            var sp = Zeitspanne(z.Zeit);
            _zug = new Zug
            {
                Z = z, Karte = karte, Start = e.GetPosition(_wurzel), Modus = modus,
                Greif = raster ? inKarte.Y / StundenHoehe : 0, Von = raster ? sp?.Von : null, Bis = raster ? sp?.Bis : null
            };
            karte.CaptureMouse();
        };
        karte.MouseMove += (_, e) =>
        {
            if (_zug == null || _zug.Karte != karte)
            {
                // Mauszeiger: an den Rändern im Stundenraster "länger/kürzer ziehen"
                if (raster && Ziehbar(z))
                {
                    double y = e.GetPosition(karte).Y, griff = Griff(e, karte.ActualHeight);
                    karte.Cursor = y < griff || y > karte.ActualHeight - griff ? Cursors.SizeNS : Cursors.SizeAll;
                }
                return;
            }
            if (e.LeftButton != MouseButtonState.Pressed) return;
            var p = e.GetPosition(_wurzel);
            if (!_zug.Laeuft && (p - _zug.Start).Length < 5) return;
            _zug.Laeuft = true;
            ZugZeigen();
            ZiehRollenStarten();   // 1.365: am Rand mitrollen
        };
        karte.MouseLeftButtonUp += (_, e) =>
        {
            if (_zug == null || _zug.Karte != karte) return;
            var zug = _zug;
            _zug = null;
            karte.ReleaseMouseCapture();
            GeistWeg();
            if (zug.Laeuft) Ablegen(zug);
            e.Handled = true;
        };
        karte.LostMouseCapture += (_, _) =>
        {
            if (_zug?.Karte == karte && Mouse.LeftButton != MouseButtonState.Pressed) { _zug = null; GeistWeg(); }
        };
    }

    private void ZugAbbrechen()
    {
        var zug = _zug;
        _zug = null;
        zug?.Karte.ReleaseMouseCapture();
        GeistWeg();
        if (zug?.Laeuft == true) Neuzeichnen();   // live gezogene Karte zurücksetzen
    }

    /// <summary>Welcher Tag (und welche Fläche) liegt unter der Maus?</summary>
    private (TagZiel Ziel, FrameworkElement Element)? ZielUnter(Point? stelle = null)
    {
        var p = stelle ?? Mouse.GetPosition(_wurzel);
        DependencyObject? d = _wurzel.InputHitTest(p) as DependencyObject;
        while (d != null && d != _wurzel)
        {
            if (d is FrameworkElement fe && fe.Tag is TagZiel ziel) return (ziel, fe);
            d = d is Visual or System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d);
        }
        return null;
    }

    private static TimeSpan Runden(double stunden) => TimeSpan.FromMinutes(Math.Round(stunden * 4) * 15);

    // 1.365 (Wunsch 05.12.2026): Mit dem Finger traf man den Rand zum Länger/kürzer-Ziehen kaum (6 Pixel), dann kam
    // sofort "verschieben". Jetzt ist der Griff mit Finger/Stift 18 Pixel breit, mit der Maus 8 (vorher 6 bzw. 7),
    // höchstens ein Drittel des Termins, damit in der Mitte noch Platz zum Verschieben bleibt.
    // Finger und Stift erkennt man daran, dass das Mausereignis ein StylusDevice mitbringt.
    // VBA-Vergleich: wie eine größere Toleranz beim Prüfen, ob X nahe am Rand eines Shapes liegt.
    private const double GriffMaus = 8, GriffFinger = 18;
    private static double Griff(MouseEventArgs e, double groesse) =>
        Math.Min(e.StylusDevice != null ? GriffFinger : GriffMaus, Math.Max(4, groesse / 3));

    private void ZugZeigen()
    {
        var zug = _zug!;
        if (zug.Modus != 0)
        {
            // Länger/kürzer: nur am eigenen Tag, Karte wächst direkt mit
            if (!_spalten.TryGetValue(zug.Z.Datum, out var spalte) || zug.Von is not TimeSpan von0 || zug.Bis is not TimeSpan bis0) return;
            var t = Runden(StundeBei(Mouse.GetPosition(spalte).Y));
            TimeSpan von = von0, bis = bis0, viertel = TimeSpan.FromMinutes(15);
            if (zug.Modus == 2) bis = t < von + viertel ? von + viertel : t > Ende ? Ende : t;
            else von = t > bis - viertel ? bis - viertel : t < Anfang ? Anfang : t;
            Canvas.SetTop(zug.Karte, Y(von));
            zug.Karte.Height = Math.Max(20, (bis - von).TotalHours * StundenHoehe - 1);
            zug.NeuVon = von; zug.NeuBis = bis; zug.ZielTag = zug.Z.Datum; zug.ZielRaster = true; zug.HatZiel = true;
            GeistText(zug.Karte, $"{Zeittext.Format(von)} - {Zeittext.Format(bis)}");
            return;
        }
        var unter = ZielUnter();
        if (unter == null) { zug.HatZiel = false; GeistWeg(); return; }
        var (ziel, element) = unter.Value;
        zug.HatZiel = true;
        zug.ZielTag = ziel.Tag;
        zug.ZielRaster = ziel.Raster;
        zug.ZielPerson = ziel.Person;
        zug.ZielFahrzeug = ziel.Fahrzeug;
        Point a, b;
        string text = ziel.Tag.ToString("ddd dd.MM.", De);
        if (ziel.Person is int pz && _planNamen.TryGetValue(pz, out var wer)) text += "  " + wer;
        if (ziel.Fahrzeug is int fz && _planFahrzeugNamen.TryGetValue(fz, out var fzName))
            text = ziel.Tag != zug.Z.Datum ? "Fahrzeug nur am selben Tag" : "Fahrzeug: " + fzName;
        if (ziel.Raster)
        {
            double dauer = zug.Von is TimeSpan v && zug.Bis is TimeSpan bb ? (bb - v).TotalHours : 1;
            double greif = zug.Von != null ? zug.Greif : 0.25;
            var start = Runden(StundeBei(Mouse.GetPosition(element).Y) - greif);
            if (start < Anfang) start = Anfang;
            if (start.TotalHours + dauer > _bisStunde) start = TimeSpan.FromHours(Math.Max(_vonStunde, _bisStunde - dauer));
            zug.NeuVon = start;
            zug.NeuBis = start + TimeSpan.FromHours(dauer);
            a = element.TranslatePoint(new Point(0, Y(zug.NeuVon)), _ueber);
            b = element.TranslatePoint(new Point(element.ActualWidth, Y(zug.NeuBis)), _ueber);
            text += $"  {Zeittext.Format(zug.NeuVon)} - {Zeittext.Format(zug.NeuBis)}";
        }
        else
        {
            a = element.TranslatePoint(new Point(0, 0), _ueber);
            b = element.TranslatePoint(new Point(element.ActualWidth, Math.Min(element.ActualHeight, 30)), _ueber);
            if (!Gitter && zug.Von != null) text += "  ganztägig";
        }
        GeistZeigen(new Rect(a, b), text);
    }

    private void GeistZeigen(Rect r, string text)
    {
        if (_geist == null)
        {
            _geist = new Border
            {
                BorderThickness = new Thickness(2), CornerRadius = new CornerRadius(4), Padding = new Thickness(4, 1, 4, 1),
                Child = new TextBlock { FontWeight = FontWeights.SemiBold, FontSize = 12, Foreground = Brushes.White, TextTrimming = TextTrimming.CharacterEllipsis }
            };
            _geist.SetResourceReference(Border.BorderBrushProperty, "Akzent");
            var akzent = Rahmenfarben.Pinsel("Akzent") as SolidColorBrush;
            var c = akzent?.Color ?? Color.FromRgb(0x4F, 0xA3, 0xE0);
            _geist.Background = new SolidColorBrush(Color.FromArgb(0xB0, c.R, c.G, c.B));
            _ueber.Children.Add(_geist);
        }
        ((TextBlock)_geist.Child).Text = text;
        Canvas.SetLeft(_geist, r.Left);
        Canvas.SetTop(_geist, r.Top);
        _geist.Width = Math.Max(30, r.Width);
        _geist.Height = Math.Max(22, r.Height);
        _geist.Visibility = Visibility.Visible;
    }

    /// <summary>Beim Länger/kürzer-Ziehen: Uhrzeit klein über der Karte zeigen.</summary>
    private void GeistText(Border karte, string text)
    {
        var a = karte.TranslatePoint(new Point(0, -24), _ueber);
        GeistZeigen(new Rect(a.X, a.Y, Math.Max(90, karte.ActualWidth), 22), text);
    }

    private void GeistWeg()
    {
        if (_geist != null) _geist.Visibility = Visibility.Collapsed;
    }

    private void Ablegen(Zug zug)
    {
        if (!zug.HatZiel) { Neuzeichnen(); return; }
        var z = zug.Z;
        // Planungsansicht: auf einen Fahrzeugstreifen gezogen = dieses Fahrzeug eintragen (nur am selben Tag)
        if (zug.ZielFahrzeug is int fahrzeug)
        {
            if (zug.ZielTag != z.Datum) { Neuzeichnen(); return; }
            string name = _planFahrzeugNamen.TryGetValue(fahrzeug, out var n) ? n : "";
            ErstZeigenDannSpeichern(z, z with { Fahrzeug = name, FahrzeugSchrift = null }, () => _plan.MyFahrzeugSetzen(z, fahrzeug));
            return;
        }
        string? neueZeit = null;
        bool zeitAendern = false;
        if (zug.ZielRaster)
        {
            neueZeit = Zeittext.Ersetzen(z.Zeit, zug.NeuVon, zug.NeuBis);
            zeitAendern = true;
        }
        else if (!Gitter && Zeitspanne(z.Zeit) != null)
        {
            // In die Ganztägig-Zeile gezogen: Uhrzeit raus, der übrige Text bleibt
            neueZeit = Zeittext.Entfernen(z.Zeit);
            zeitAendern = true;
        }
        int person = zug.ZielPerson ?? _personId;
        var neu = z with { Datum = zug.ZielTag, MitarbeiterId = person, Zeit = zeitAendern ? neueZeit : z.Zeit };
        // Nichts geändert (an dieselbe Stelle zurückgezogen): nur Karte zurücksetzen
        if (neu.Datum == z.Datum && neu.MitarbeiterId == z.MitarbeiterId && (neu.Zeit ?? "") == (z.Zeit ?? "")) { Neuzeichnen(); return; }
        ErstZeigenDannSpeichern(z, neu, () => _plan.MyVerschieben(z, zug.ZielTag, person, neueZeit, zeitAendern));
    }

    // =================================================================
    //  1.297 (Wunsch 04.12.2026): Verschieben fühlte sich träge an. Speichern und Neuladen
    //  dauern auf Azure 1-2 Sekunden, solange stand die Karte noch an der alten Stelle.
    //  Man zog noch einmal und bekam "von jemand anderem geändert" (die Karte hatte den
    //  alten Stand). Jetzt: die Karte springt SOFORT an die neue Stelle (blass = wird
    //  gespeichert), erst danach wird gespeichert. Bis die frischen Daten da sind, lässt
    //  sie sich nicht noch einmal ziehen.
    //  VBA-Vergleich: erst Application.ScreenUpdating zeigen lassen, dann das lange Makro.
    // =================================================================

    /// <summary>Einträge, die gerade gespeichert werden: Id -> Wochen, deren frische Daten noch fehlen.</summary>
    private readonly Dictionary<int, HashSet<DateOnly>> _speichert = new();

    /// <summary>Je Woche: wie oft frische Daten verlangt wurden (ein Laden, das VORHER losging, zählt nicht).</summary>
    private readonly Dictionary<DateOnly, int> _verlangt = new();

    private bool WirdGespeichert(PlanZeile z) => z.EinsatzId is int id && _speichert.ContainsKey(id);

    private void ErstZeigenDannSpeichern(PlanZeile alt, PlanZeile neu, Func<bool> speichern)
    {
        if (alt.EinsatzId is not int id) return;
        var montagAlt = Datumshilfe.Montag(alt.Datum);
        var montagNeu = Datumshilfe.Montag(neu.Datum);
        // Sofort im Kalender umsetzen. Bleibt die Person an dem Tag ohne Eintrag, eine leere Zeile
        // stehen lassen (sonst fehlt sie in der Planungsansicht, bis die Woche frisch da ist).
        if (_wochen.TryGetValue(montagAlt, out var wa))
        {
            int stelle = wa.FindIndex(x => x.EinsatzId == id);
            wa.RemoveAll(x => x.EinsatzId == id);
            if (stelle >= 0 && !wa.Any(x => x.MitarbeiterId == alt.MitarbeiterId && x.Datum == alt.Datum))
                wa.Insert(Math.Min(stelle, wa.Count), alt with { EinsatzId = null, Version = null, Laufnummer = -1 });
        }
        if (_wochen.TryGetValue(montagNeu, out var wn)) wn.Add(neu);
        _speichert[id] = new HashSet<DateOnly> { montagAlt, montagNeu };
        Neuzeichnen();
        // Erst zeichnen lassen (Priorität "Hintergrund" kommt nach dem Zeichnen), dann speichern
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            bool ok = false;
            try { ok = speichern(); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("My-Planer speichern", f); }
            if (!ok) _speichert.Remove(id);
            WocheVeraltet(montagAlt);
            if (montagNeu != montagAlt) WocheVeraltet(montagNeu);
            if (!ok) Neuzeichnen();
        });
    }

    /// <summary>1.483: wie ErstZeigenDannSpeichern, aber für mehrere Termine auf einmal (ein Speichern).</summary>
    private void ErstZeigenDannSpeichernViele(List<(PlanZeile Alt, PlanZeile Neu)> paare, Func<bool> speichern)
    {
        var wochen = new HashSet<DateOnly>();
        var ids = new List<int>();
        foreach (var (alt, neu) in paare)
        {
            if (alt.EinsatzId is not int id) continue;
            var montagAlt = Datumshilfe.Montag(alt.Datum);
            var montagNeu = Datumshilfe.Montag(neu.Datum);
            if (_wochen.TryGetValue(montagAlt, out var wa))
            {
                int stelle = wa.FindIndex(x => x.EinsatzId == id);
                wa.RemoveAll(x => x.EinsatzId == id);
                if (stelle >= 0 && !wa.Any(x => x.MitarbeiterId == alt.MitarbeiterId && x.Datum == alt.Datum))
                    wa.Insert(Math.Min(stelle, wa.Count), alt with { EinsatzId = null, Version = null, Laufnummer = -1 });
            }
            if (_wochen.TryGetValue(montagNeu, out var wn)) wn.Add(neu);
            _speichert[id] = new HashSet<DateOnly> { montagAlt, montagNeu };
            wochen.Add(montagAlt); wochen.Add(montagNeu);
            ids.Add(id);
        }
        Neuzeichnen();
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            bool ok = false;
            try { ok = speichern(); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("My-Planer speichern", f); }
            if (!ok) foreach (var id in ids) _speichert.Remove(id);
            foreach (var w in wochen) WocheVeraltet(w);
            if (!ok) Neuzeichnen();
        });
    }

    /// <summary>Frische Daten einer Woche sind da: Einträge, die nur darauf gewartet haben, wieder freigeben.</summary>
    /// <returns>1.368: true = ein Eintrag ist frei geworden (muss nicht mehr blass gezeichnet werden).</returns>
    private bool WocheFrisch(DateOnly montag)
    {
        bool frei = false;
        foreach (var id in _speichert.Keys.ToList())
            if (_speichert[id].Remove(montag) && _speichert[id].Count == 0) { _speichert.Remove(id); frei = true; }
        return frei;
    }

    // ---- Monat ---------------------------------------------------------

    /// <summary>Spalten im Monat/3 Wochen: links schmal die KW (Spalte 0), dann Mo-Fr breit, Sa/So schmaler (nur wenn gezeigt).</summary>
    private Grid MonatSpalten()
    {
        var g = new Grid();
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(KwBreite) });
        foreach (int i in TagSpalten) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(i < 5 ? 1 : 0.62, GridUnitType.Star) });
        return g;
    }

    private void MonatBauen(bool zuAnker)
    {
        if (zuAnker || _monatWochen == 0)
        {
            _monatErste = Datumshilfe.Montag(_anker).AddDays(-7 * 10);
            _monatWochen = 30;
        }
        var montage = Enumerable.Range(0, _monatWochen).Select(i => _monatErste.AddDays(7 * i)).ToList();
        // Höhe: der Monat (5 oder 6 Wochen) passt genau ins Bild (Leiste oben ~50, Wochentage ~30)
        _monatPlatz = Math.Max(0, ActualHeight - LeisteHoehe - 40);
        if (zuAnker) _monatZeilen = _art == Art.DreiWochen ? 3 : WochenImMonat(_anker);

        var aussen = new DockPanel();
        _monatKopf = MonatSpalten();
        MonatKopfFuellen(_monatKopf);
        var monatOben = MitEcke(_monatKopf, out var monatEcke);
        SetDock(monatOben, Dock.Top);
        aussen.Children.Add(monatOben);

        var liste = new StackPanel();
        Grid? ersteReihe = null;
        foreach (var montag in montage)
        {
            var reihe = MonatSpalten();
            reihe.Height = ZeilenHoehe;
            MonatReiheFuellen(reihe, montag);
            _monatReihen[montag] = reihe;
            liste.Children.Add(reihe);
            ersteReihe ??= reihe;
        }
        if (ersteReihe != null) BreitenAbgleichen(ersteReihe, _monatKopf);
        _roller = new ScrollViewer
        {
            Content = liste, VerticalScrollBarVisibility = ScrollBarVisibility.Visible, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
            PanningMode = PanningMode.VerticalOnly, Focusable = false
        };
        _roller.ScrollChanged += MonatGescrollt;
        // Nur wenn der Nutzer selbst rollt (Mausrad, Bildlaufleiste, Tasten, Wischen), zieht die KW-Leiste nach.
        // Rollt das Programm selbst (Öffnen der Ansicht, Wochen vorne anfügen), bleibt die gewählte Woche.
        _roller.PreviewMouseWheel += (_, _) => _nutzerRollt = DateTime.UtcNow;
        _roller.PreviewMouseLeftButtonDown += (_, _) => _nutzerRollt = DateTime.UtcNow;
        _roller.PreviewMouseMove += (_, me) => { if (me.LeftButton == MouseButtonState.Pressed) _nutzerRollt = DateTime.UtcNow; };
        _roller.PreviewKeyDown += (_, _) => _nutzerRollt = DateTime.UtcNow;
        _roller.PreviewTouchMove += (_, _) => _nutzerRollt = DateTime.UtcNow;
        EckeAnbinden(monatEcke, _roller);
        aussen.Children.Add(_roller);
        _flaeche.Children.Add(aussen);
        var obenWoche = _art == Art.DreiWochen ? Datumshilfe.Montag(_anker) : MonatsAnfang(_anker);
        int index = Math.Max(0, (obenWoche.DayNumber - _monatErste.DayNumber) / 7);
        if (zuAnker) NachAufbau(() => { _roller?.ScrollToVerticalOffset(index * ZeilenHoehe); Sicherstellen(SichtbareWochen(), vorne: true); });
        else Sicherstellen(SichtbareWochen(), vorne: true);
        MonatTitel();
    }

    /// <summary>Kopfzeile im Monat: links "KW", dann die Wochentage in ihrer Wochentagsfarbe.</summary>
    private void MonatKopfFuellen(Grid kopf)
    {
        kopf.Children.Clear();
        string[] namen = { "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag" };
        DayOfWeek[] tage = { DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday, DayOfWeek.Saturday, DayOfWeek.Sunday };
        var spalten = TagSpalten;
        for (int pos = 0; pos < spalten.Length; pos++)
        {
            int i = spalten[pos];
            var farbe = WochentagFarbe(tage[i]);
            var zelle = new Border
            {
                Background = farbe == null ? Brushes.Transparent : Pinsel(farbe.Value.Farbe, "#808080"),
                Margin = new Thickness(1, 1, 1, 2), CornerRadius = new CornerRadius(3), Padding = new Thickness(6, 3, 6, 3),
                Child = new TextBlock
                {
                    Text = i < 5 ? namen[i] : namen[i][..2], FontWeight = FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis,
                    Foreground = farbe == null ? (Brush)GetValue(TextElement.ForegroundProperty) : Pinsel(farbe.Value.Schrift, "#FFFFFF")
                }
            };
            Grid.SetColumn(zelle, pos + 1);
            kopf.Children.Add(zelle);
        }
        var kw = new TextBlock { Text = "KW", FontSize = 10, Opacity = 0.7, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        Grid.SetColumn(kw, 0);
        kopf.Children.Add(kw);
    }

    private void MonatReiheFuellen(Grid reihe, DateOnly montag)
    {
        foreach (var tag in Enumerable.Range(0, 7).Select(i => montag.AddDays(i)))
        {
            _tagPlatz.Remove(tag);
            _tagRahmen.Remove(tag);
        }
        reihe.Children.Clear();
        var spalten = TagSpalten;
        for (int pos = 0; pos < spalten.Length; pos++)
        {
            var zelle = MonatTag(montag.AddDays(spalten[pos]));
            Grid.SetColumn(zelle, pos + 1);
            reihe.Children.Add(zelle);
        }
        // Links schmal die Kalenderwoche; Klick = diese Woche in der Wochenansicht
        int kw = ISOWeek.GetWeekOfYear(montag.ToDateTime(TimeOnly.MinValue));
        var kwZelle = new Border
        {
            Background = Brushes.Transparent, Cursor = Cursors.Hand, ToolTip = $"KW {kw}: Klick zeigt die Woche",
            Child = new TextBlock { Text = kw.ToString(), FontSize = 10, FontWeight = FontWeights.SemiBold, Opacity = 0.75,
                                    HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 4, 0, 0) }
        };
        kwZelle.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
        kwZelle.BorderThickness = new Thickness(0, 0, 0, 1);
        kwZelle.MouseLeftButtonDown += (_, e) => { _gewaehlt = montag; ArtSetzen(Art.Woche); e.Handled = true; };
        Grid.SetColumn(kwZelle, 0);
        reihe.Children.Add(kwZelle);
    }

    /// <summary>
    /// 1.798 (Schnittstelle 32): Rechtsklick auf einen Tageskopf zeigt die Tag-Punkte der Plugins
    /// (z. B. „Meinen Tag in die Arbeitszeiterfassung …“). Ohne solche Punkte bleibt alles wie bisher.
    /// VBA-Vergleich: ein Kontextmenü, das nur angelegt wird, wenn es auch Einträge hat.
    /// </summary>
    private void TagMenueSetzen(FrameworkElement ziel, DateOnly tag)
    {
        if (Erweiterungen.Auftraege.TagMenue.Count == 0) return;
        var menue = new ContextMenu();
        if (_plan.TagMenueAnhaengen(menue, tag)) ziel.ContextMenu = menue;
    }

    private Border MonatTag(DateOnly tag)
    {
        var kopf = TagKopf(tag);
        // Samstag/Sonntag/Feiertag eigener Hintergrund, sonst jeder zweite Monat leicht abgesetzt (wie in Outlook)
        var rand = new Border
        {
            Background = TagGrund(tag) ?? (tag.Month % 2 == 0 ? new SolidColorBrush(Color.FromArgb(22, 128, 128, 128)) : Brushes.Transparent),
            ClipToBounds = true, Tag = new TagZiel(tag, false)
        };
        RahmenNormal(rand, tag);
        var dock = new DockPanel();
        string nummer = tag.Day == 1 ? tag.ToString("d. MMM", De) : tag.Day.ToString();
        if (tag == Heute) nummer += "  Heute";   // 1.723 (Bericht Bedienbarkeit, Punkt 27): nicht nur am Rahmen erkennbar
        // Wochentagsfarbe nur klein in der Ecke (LastChildFill = false, sonst füllt das Schild die Breite)
        var titel = new DockPanel { Margin = new Thickness(0, 0, 0, 1), LastChildFill = false };
        var zahl = new Border
        {
            Background = Pinsel(kopf?.TagFarbe, "#808080"), CornerRadius = new CornerRadius(0, 0, 4, 0), Padding = new Thickness(5, 0, 6, 1),
            Child = new TextBlock { Text = nummer, FontWeight = tag == Heute ? FontWeights.Bold : FontWeights.SemiBold, Foreground = Pinsel(kopf?.TagSchrift, "#FFFFFF") }
        };
        SetDock(zahl, Dock.Left);
        titel.Children.Add(zahl);
        TagMenueSetzen(zahl, tag);
        if (kopf?.Feiertag is { Length: > 0 } feiertag)
        {
            var f = new TextBlock { Text = feiertag, FontSize = 11, FontWeight = FontWeights.SemiBold, Margin = new Thickness(6, 1, 3, 0),
                                    TextTrimming = TextTrimming.CharacterEllipsis };
            SetDock(f, Dock.Left);
            titel.Children.Add(f);
        }
        SetDock(titel, Dock.Top);
        dock.Children.Add(titel);
        // 1.723 (Bericht Bedienbarkeit, Punkt 25): passt nicht alles, „+ n weitere“ statt still abzuschneiden
        var stapel = new KartenStapel(() => { _gewaehlt = tag; ArtSetzen(Art.Tag); });
        foreach (var z in Termine(tag))
        {
            var karte = Karte(z, klein: true);
            _karteZeile.AddOrUpdate(karte, z);   // für die Tastatur (Punkt 16)
            stapel.Children.Add(karte);
        }
        dock.Children.Add(stapel);
        rand.Child = dock;
        _tagPlatz[tag] = stapel;
        _tagRahmen[tag] = rand;
        rand.MouseLeftButtonDown += (_, e) =>
        {
            TagWaehlen(tag);
            if (e.ClickCount == 2) Bearbeiten(tag, null, null, null);
        };
        return rand;
    }

    private void MonatGescrollt(object sender, ScrollChangedEventArgs e)
    {
        MonatTitel();
        if (_bautGerade || _roller == null) return;
        if (e.VerticalChange != 0 && (DateTime.UtcNow - _nutzerRollt).TotalSeconds < 1.5) KwLeisteNachziehen();
        if (e.VerticalChange != 0) Sicherstellen(SichtbareWochen(), vorne: true);
        // 1.365: Während ein Termin gezogen wird (Mitrollen am Rand), nicht umbauen, sonst wäre der gezogene
        // Termin weg. Weitere Wochen kommen beim nächsten Rollen nach dem Loslassen dazu.
        if (_zug != null) return;
        double h = ZeilenHoehe;
        if (e.VerticalOffset < h * 2)
        {
            double o = e.VerticalOffset;
            _monatErste = _monatErste.AddDays(-7 * 8);
            _monatWochen += 8;
            Zeigen(zuAnker: false);
            NachAufbau(() => _roller?.ScrollToVerticalOffset(o + 8 * h), sofort: true);   // 1.368
        }
        else if (e.ExtentHeight > 0 && e.VerticalOffset + e.ViewportHeight > e.ExtentHeight - h * 2)
        {
            double o = e.VerticalOffset;
            _monatWochen += 8;
            Zeigen(zuAnker: false);
            NachAufbau(() => _roller?.ScrollToVerticalOffset(o), sofort: true);   // 1.368
        }
    }

    private DateOnly ObersterMonatsTag()
    {
        if (_roller == null) return _anker;
        // Gerundet statt abgeschnitten: steht die Bildkante knapp über einer Zeilengrenze (z. B. 0,98 Zeilen
        // gerollt), gilt schon die nächste Woche als oberste (Live-Test 27.12.2026: KW-Leiste blieb eine Woche zurück).
        int index = (int)Math.Floor(_roller.VerticalOffset / Math.Max(1, ZeilenHoehe) + 0.5);
        return _monatErste.AddDays(7 * index);
    }

    /// <summary>Welcher Monat steht gerade im Bild? (der Tag eine Woche unter der oberen Zeile)</summary>
    private DateOnly MonatImBild() => ObersterMonatsTag().AddDays(10);

    /// <summary>Erster Tag oben im Bild, der auch gebaut ist (für Tab ohne gewählten Tag).</summary>
    private DateOnly MonatImBildErsterTag()
    {
        var von = ObersterMonatsTag();
        for (int i = 0; i < 7; i++) if (_tagRahmen.ContainsKey(von.AddDays(i))) return von.AddDays(i);
        return _tagRahmen.Keys.Min();
    }

    private void MonatTitel()
    {
        if (!Gitter) return;
        if (_art == Art.DreiWochen)
        {
            var von = ObersterMonatsTag();
            var bis = von.AddDays(_nurArbeitstage ? 18 : 20);
            int kw1 = ISOWeek.GetWeekOfYear(von.ToDateTime(TimeOnly.MinValue)), kw3 = ISOWeek.GetWeekOfYear(von.AddDays(14).ToDateTime(TimeOnly.MinValue));
            _titel.Text = $"{von:dd.MM.} – {bis:dd.MM.yyyy}  (KW {kw1}–{kw3})";
            return;
        }
        _titel.Text = MonatImBild().ToString("MMMM yyyy", De);
    }

    // ---- Tag, Arbeitswoche, Woche ------------------------------------------

    /// <summary>Spalten: links das Lineal, dann je Tag eine Spalte (Sa/So schmaler).</summary>
    private static Grid TageSpalten(DateOnly[] tage)
    {
        var g = new Grid();
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(Lineal) });
        foreach (var t in tage)
        {
            bool we = t.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(we && tage.Length > 1 ? 0.62 : 1, GridUnitType.Star), MinWidth = we ? 80 : 110 });
        }
        return g;
    }

    /// <summary>
    /// Tag/Woche: Breite jeder Tagesspalte in Bildpunkten aus der sichtbaren Breite des Stundenrasters
    /// (ohne dessen Bildlaufleiste) und für Kopf, Ganztägig-Zeile und Raster GLEICH setzen.
    /// Vorher bekam jeder Teil "Stern"-Spalten und die Breiten wurden nachträglich kopiert; das ging
    /// mit eigener Bildlaufleiste oben nicht immer auf. VBA-Vergleich: ColumnWidth für alle drei
    /// Bereiche in einer Schleife aus derselben Rechnung setzen.
    /// </summary>
    private static void SpaltenEinpassen(ScrollViewer roller, DateOnly[] tage, params Grid[] gitter) =>
        SpaltenEinpassen(roller, tage, Lineal, gitter);

    private static void SpaltenEinpassen(ScrollViewer roller, DateOnly[] tage, double links, Grid[] gitter)
    {
        void Rechnen()
        {
            double platz = roller.ViewportWidth;
            if (double.IsNaN(platz) || platz <= 0) return;
            var gewicht = tage.Select(t => t.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday && tage.Length > 1 ? 0.62 : 1.0).ToArray();
            var mindest = tage.Select(t => t.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday ? 80.0 : 110.0).ToArray();
            double einheit = Math.Max(0, platz - links - 1) / gewicht.Sum();
            for (int i = 0; i < tage.Length; i++)
            {
                double breite = Math.Floor(Math.Max(mindest[i], gewicht[i] * einheit));
                foreach (var g in gitter)
                    if (i + 1 < g.ColumnDefinitions.Count)
                    {
                        g.ColumnDefinitions[i + 1].MinWidth = 0;
                        g.ColumnDefinitions[i + 1].Width = new GridLength(breite);
                    }
            }
            foreach (var g in gitter) g.HorizontalAlignment = HorizontalAlignment.Left;
        }
        roller.ScrollChanged += (_, e) => { if (e.ViewportWidthChange != 0 || e.ExtentWidthChange != 0) Rechnen(); };
        roller.Loaded += (_, _) => Rechnen();
        roller.SizeChanged += (_, e) => { if (e.WidthChanged) Rechnen(); };
    }

    /// <summary>
    /// 1.543 (Anwender 13.12.2026, Old Robert): Die oberen Teile (Tageskopf, Ganztägig-Zeile) liegen in einem
    /// Bildlauf ohne Breitengrenze. Hat SpaltenEinpassen die Breiten noch nicht gesetzt, richteten sich die
    /// Spalten dort nach dem längsten Text: die Ganztägig-Spalten passten nicht mehr unter die Tage, und ein Tag
    /// mit zwei Karten sprang laufend zwischen "untereinander" und "nebeneinander" hin und her.
    /// Jetzt sind die oberen Teile immer genau so breit wie das Stundenraster darunter, die Spalten
    /// verteilen sich darin wie unten. VBA-Vergleich: Spaltenbreite fest vorgeben statt "AutoFit".
    /// </summary>
    private static void BreiteWieRaster(Grid raster, params Grid[] oben)
    {
        foreach (var g in oben)
            g.SetBinding(FrameworkElement.WidthProperty,
                new System.Windows.Data.Binding(nameof(FrameworkElement.ActualWidth)) { Source = raster });
    }

    private void WocheBauen(DateOnly[] tage, bool zuAnker)
    {
        Sicherstellen(tage.Select(Datumshilfe.Montag), vorne: true);
        int kw = ISOWeek.GetWeekOfYear(tage[0].ToDateTime(TimeOnly.MinValue));
        _titel.Text = tage.Length == 1
            ? tage[0].ToString("dddd, d. MMMM yyyy", De) + $"  (KW {kw})"
            : $"{tage[0]:dd.MM.} – {tage[^1]:dd.MM.yyyy}  (KW {kw})";

        // Oben: Tageskopf (Wochentagsfarbe) und ganztägige Termine (ohne Uhrzeit)
        var kopf = TageSpalten(tage);
        var ganz = TageSpalten(tage);
        // Bei breiter Design-Schrift wird das Wort kleiner statt umzubrechen ("ganztägi / g")
        var ganzText = new Viewbox
        {
            Child = new TextBlock { Text = "ganztägig", FontSize = 10, Opacity = 0.7 },
            StretchDirection = StretchDirection.DownOnly, HorizontalAlignment = HorizontalAlignment.Left,
            VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(4, 4, 2, 2)
        };
        ganz.Children.Add(ganzText);
        var mitZeit = new Dictionary<DateOnly, List<(PlanZeile Z, TimeSpan Von, TimeSpan Bis)>>();
        var ganzZellen = new List<GanzZelle>();   // 1.377: Karten je Tag, die sich dem Platz anpassen
        for (int i = 0; i < tage.Length; i++)
        {
            var tag = tage[i];
            var k = TagKopf(tag);
            var kopfZelle = new Border
            {
                Background = Pinsel(k?.TagFarbe, "#808080"), Margin = new Thickness(1, 0, 1, 1), Padding = new Thickness(6, 3, 6, 3),
                Child = new TextBlock
                {
                    Text = tag.ToString("ddd dd.MM.", De) + (tag == Heute ? "  Heute" : "") + (k?.Feiertag is { Length: > 0 } f ? "  " + f : ""),
                    Foreground = Pinsel(k?.TagSchrift, "#FFFFFF"), FontWeight = tag == Heute ? FontWeights.Bold : FontWeights.SemiBold,
                    TextTrimming = TextTrimming.CharacterEllipsis
                }
            };
            kopfZelle.MouseLeftButtonDown += (_, e) => { TagWaehlen(tag); if (e.ClickCount == 2) Bearbeiten(tag, null, null, null); };
            TagMenueSetzen(kopfZelle, tag);
            Grid.SetColumn(kopfZelle, i + 1);
            kopf.Children.Add(kopfZelle);

            var ohneZeit = new StackPanel { MinHeight = 26 };
            var zelle = new Border { Background = TagGrund(tag) ?? Brushes.Transparent, Child = ohneZeit, Tag = new TagZiel(tag, false) };
            RahmenNormal(zelle, tag);
            zelle.MouseLeftButtonDown += (_, e) => { TagWaehlen(tag); if (e.ClickCount == 2) Bearbeiten(tag, null, null, null); };
            var liste = new List<(PlanZeile, TimeSpan, TimeSpan)>();
            // 1.377 (Wunsch 05.12.2026): Die Karten ohne Uhrzeit liegen in einem eigenen Gitter, damit sie je nach
            // Platz untereinander ODER nebeneinander stehen können (GanzAnordnen). Das Schnell-Eingabefeld
            // (Getippt) kommt weiter oben in den Stapel "ohneZeit".
            var gz = new GanzZelle { Zelle = zelle };
            ohneZeit.Children.Add(gz.Gitter);
            foreach (var z in Termine(tag))
            {
                if (Zeitspanne(z.Zeit) is { } sp) liste.Add((z, sp.Von, sp.Bis));
                else
                {
                    var teile = new GanzKarte();
                    gz.Gitter.Children.Add(Karte(z, klein: false, ganz: teile));
                    gz.Karten.Add(teile);
                }
            }
            if (gz.Karten.Count > 0) ganzZellen.Add(gz);
            mitZeit[tag] = liste;
            Grid.SetColumn(zelle, i + 1);
            ganz.Children.Add(zelle);
            _tagPlatz[tag] = ohneZeit;
            _tagRahmen[tag] = zelle;
        }
        // Kopf (Wochentage) steht fest. Die Ganztägig-Zeile darunter darf höchstens ein Drittel
        // der Höhe nehmen; sind es mehr Termine, bekommt sie eine EIGENE sichtbare Bildlaufleiste
        // (vorher versteckt, dann waren Termine abgeschnitten). Die Leiste sitzt genau dort, wo
        // unten die Leiste des Stundenrasters sitzt, daher passen die Spalten weiter übereinander.
        // VBA-Vergleich: wie "Fenster fixieren" für die Kopfzeile, darunter ein eigener Bildlauf.
        var kopfRoller = new ScrollViewer { Content = kopf, VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
                                            HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden, Focusable = false };
        var ganzRoller = new ScrollViewer { Content = ganz, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                                            HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden,
                                            MaxHeight = Math.Max(90, ActualHeight / 3 - 30), Focusable = false };
        if (_ganzHoehe > 0) { ganzRoller.MaxHeight = double.PositiveInfinity; ganzRoller.Height = _ganzHoehe; }
        // 1.377 (Wunsch 05.12.2026): Die Karten richten sich nach dem Platz der Ganztägig-Zeile. Neue Breite einer
        // Spalte = sofort neu anordnen (so steht es schon beim ersten Anzeigen richtig da). Neue Höhe (Griff ziehen)
        // = erst nach kurzer Ruhe, damit es beim Ziehen nicht ruckelt (wie EinpassenSpaeter).
        // VBA-Vergleich: wie Application.OnTime, das beim nächsten Ereignis wieder verschoben wird.
        double GanzPlatz() => !double.IsNaN(ganzRoller.Height) ? ganzRoller.Height : ganzRoller.MaxHeight;
        foreach (var gz in ganzZellen)
            gz.Zelle.SizeChanged += (_, e) =>
            {
                if (!e.WidthChanged) return;
                if (_ganzZieht) GanzSpaeter(); else GanzAnordnen(gz, GanzPlatz());
            };
        _ganzNeu = () => { foreach (var gz in ganzZellen) GanzAnordnen(gz, GanzPlatz()); };
        ganzRoller.SizeChanged += (_, e) => { if (e.HeightChanged) GanzSpaeter(); };
        var obenRoller = new StackPanel();
        obenRoller.Children.Add(MitEcke(kopfRoller, out var kopfEcke));
        obenRoller.Children.Add(MitEcke(ganzRoller, out var ganzEcke));
        obenRoller.Children.Add(GanzGriff(ganzRoller));
        SetDock(obenRoller, Dock.Top);

        // Darunter: die gezeigten Stunden (ab Werk 6 bis 17 Uhr), Termine mit Uhrzeit an ihrer Stelle
        // Gezogene Ganztägig-Zeile nimmt den Stunden entsprechend Platz weg
        _platzHoehe = Math.Max(0, ActualHeight - LeisteHoehe - 112 - (_ganzHoehe > 0 ? Math.Max(0, _ganzHoehe - 30) : 0) + _platzKorrektur);
        var raster = TageSpalten(tage);
        raster.Height = Stunden * StundenHoehe;
        // Oben anfangen: mit fester Höhe und "Stretch" setzte WPF das Raster in die MITTE, darüber
        // blieb ein leerer Streifen vor 06:00 (Wunsch 04.12.2026: weg damit)
        raster.VerticalAlignment = VerticalAlignment.Top;
        var lineal = new Canvas { Background = Brushes.Transparent, ToolTip = "Rechtsklick: welche Uhrzeiten gezeigt werden" };
        lineal.MouseRightButtonUp += (_, e) => { StundenMenue(lineal); e.Handled = true; };
        for (int h = _vonStunde; h < _bisStunde; h++)
        {
            var t = new TextBlock { Text = $"{h:00}:00", FontSize = 13, Opacity = 0.85 };
            Canvas.SetTop(t, (h - _vonStunde) * StundenHoehe + 1);
            Canvas.SetLeft(t, 8);
            lineal.Children.Add(t);
        }
        raster.Children.Add(lineal);
        for (int i = 0; i < tage.Length; i++)
        {
            var tag = tage[i];
            var spalte = new Grid { Background = TagGrund(tag) ?? Brushes.Transparent, Tag = new TagZiel(tag, true) };
            var stunden = new StackPanel { IsHitTestVisible = false };
            for (int h = _vonStunde; h < _bisStunde; h++)
            {
                var linie = new Border { Height = StundenHoehe, BorderThickness = new Thickness(0, 0, 1, 1) };
                linie.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
                if (h is < 7 or >= 17) linie.Background = new SolidColorBrush(Color.FromArgb(28, 0, 0, 0));   // außerhalb der Arbeitszeit
                stunden.Children.Add(linie);
            }
            spalte.Children.Add(stunden);
            var flaeche = new Canvas();
            spalte.Children.Add(flaeche);
            var eintraege = mitZeit[tag].OrderBy(x => x.Von).ToList();
            // Überlappende Termine nebeneinander: jeder bekommt die erste freie Bahn
            var bahnEnde = new List<TimeSpan>();
            var karten = new List<(Border Karte, int Bahn)>();
            foreach (var (z, von, bis) in eintraege)
            {
                int bahn = bahnEnde.FindIndex(ende => ende <= von);
                if (bahn < 0) { bahn = bahnEnde.Count; bahnEnde.Add(bis); } else bahnEnde[bahn] = bis;
                var karte = Karte(z, klein: false, raster: true);
                // Außerhalb der gezeigten Stunden: am oberen/unteren Rand (mindestens 20 Punkte hoch)
                double kartenOben = Math.Clamp(Y(von), 0, Math.Max(0, Y(Ende) - 20));
                Canvas.SetTop(karte, kartenOben);
                karte.Height = Math.Max(20, Math.Min(Y(bis), Y(Ende)) - kartenOben - 1);
                flaeche.Children.Add(karte);
                karten.Add((karte, bahn));
            }
            int bahnen = Math.Max(1, bahnEnde.Count);
            flaeche.SizeChanged += (_, _) =>
            {
                double breite = Math.Max(20, flaeche.ActualWidth - 4) / bahnen;
                foreach (var (k, b) in karten) { Canvas.SetLeft(k, 1 + b * breite); k.Width = breite - 2; }
            };
            // Doppelklick ins Raster: neuer Termin zu dieser Uhrzeit (eine Stunde)
            spalte.MouseLeftButtonDown += (_, e) =>
            {
                TagWaehlen(tag);
                if (e.ClickCount != 2) return;
                var von = Runden(Math.Floor(StundeBei(e.GetPosition(spalte).Y) * 2) / 2);
                Bearbeiten(tag, null, null, $"{Zeittext.Format(von)} - {Zeittext.Format(von + TimeSpan.FromHours(1))}");
            };
            Grid.SetColumn(spalte, i + 1);
            raster.Children.Add(spalte);
            _spalten[tag] = spalte;
        }
        _roller = new ScrollViewer
        {
            Content = raster, VerticalScrollBarVisibility = ScrollBarVisibility.Visible, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            Focusable = false, PanningMode = PanningMode.Both   // 1.331: mit dem Finger schieben
        };
        EckeAnbinden(kopfEcke, _roller);
        EckeAnbinden(ganzEcke, _roller, ganzRoller);
        // Die Höhe für die Stunden war geschätzt (Fenster minus Leiste, Kopf, Ganztägig). Passt sie nicht
        // genau zum echten Platz, einmal mit dem gemessenen Platz neu zeichnen; der Unterschied wird
        // gemerkt, dann stimmt es beim nächsten Mal gleich. VBA-Vergleich: Zeilenhöhe nach dem
        // ersten Anzeigen aus dem sichtbaren Bereich nachrechnen.
        var rollerJetzt = _roller;
        rollerJetzt.Loaded += (_, _) => Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            if (_roller != rollerJetzt || _zug != null) return;
            if (_hoeheNachgerechnet) { _hoeheNachgerechnet = false; return; }
            double echt = rollerJetzt.ViewportHeight;
            if (echt <= 100 || Math.Abs(echt - _platzHoehe) <= 2) return;
            _platzKorrektur += echt - _platzHoehe;
            _hoeheNachgerechnet = true;
            Neuzeichnen();
        });
        // Spaltenbreiten selbst ausrechnen und allen drei Teilen (Kopf, Ganztägig, Stunden) gleich geben
        SpaltenEinpassen(_roller, tage, raster, kopf, ganz);
        BreiteWieRaster(raster, kopf, ganz);
        _roller.ScrollChanged += (_, e) =>
        {
            if (e.HorizontalChange == 0) return;
            kopfRoller.ScrollToHorizontalOffset(e.HorizontalOffset);
            ganzRoller.ScrollToHorizontalOffset(e.HorizontalOffset);
        };
        var aussen = new DockPanel();
        aussen.Children.Add(obenRoller);
        aussen.Children.Add(_roller);
        _flaeche.Children.Add(aussen);
        if (zuAnker) NachAufbau(() => _roller?.ScrollToVerticalOffset(0));
    }

    /// <summary>
    /// Griff zwischen Ganztägig-Zeile und Stunden (Wunsch 04.12.2026): mit der Maus ziehen = Ganztägig-Zeile
    /// höher/niedriger, die Stunden passen sich beim Loslassen an. Doppelklick = wieder automatisch.
    /// Die Höhe wird gemerkt. VBA-Vergleich: wie die Trennlinie bei "Fenster teilen" in Excel.
    /// </summary>
    private Border GanzGriff(ScrollViewer ganzRoller)
    {
        var griff = new Border
        {
            Height = 6, Cursor = Cursors.SizeNS, Background = new SolidColorBrush(Color.FromArgb(40, 128, 128, 128)),
            ToolTip = "Ziehen: Ganztägig-Zeile höher oder niedriger. Doppelklick: wieder automatisch"
        };
        griff.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
        griff.BorderThickness = new Thickness(0, 1, 0, 1);
        double startY = 0, startHoehe = 0;
        bool zieht = false;
        griff.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            if (e.ClickCount == 2) { _ganzHoehe = 0; Merken(); Neuzeichnen(); return; }
            zieht = _ganzZieht = true;   // 1.377: solange gezogen wird, Karten erst nach kurzer Ruhe neu anordnen
            startY = e.GetPosition(this).Y;
            startHoehe = ganzRoller.ActualHeight;
            griff.CaptureMouse();
        };
        griff.MouseMove += (_, e) =>
        {
            if (!zieht) return;
            double neu = Math.Clamp(startHoehe + e.GetPosition(this).Y - startY, 26, Math.Max(60, ActualHeight * 0.7));
            ganzRoller.MaxHeight = double.PositiveInfinity;
            ganzRoller.Height = neu;
        };
        griff.MouseLeftButtonUp += (_, e) =>
        {
            if (!zieht) return;
            zieht = _ganzZieht = false;
            griff.ReleaseMouseCapture();
            _ganzHoehe = Math.Round(ganzRoller.Height);
            Merken();
            Neuzeichnen();   // Stunden wieder ins Bild einpassen
            e.Handled = true;
        };
        griff.LostMouseCapture += (_, _) => zieht = _ganzZieht = false;
        return griff;
    }

    // =================================================================
    //  1.377 (Wunsch 05.12.2026): Ganztägig-Karten passen sich dem Platz an
    // =================================================================
    //  Wird die Ganztägig-Zeile mit dem Griff höher gezogen, zeigen die Karten mehr; wird sie niedriger,
    //  immer weniger. Stufen (gleich für alle Karten eines Tages, damit es fair aussieht):
    //    0 = eine Zeile: Org-Kürzel als Schild + Tätigkeit (gekürzt)
    //    1 = Org-Leiste (eine Zeile) + Tätigkeit (eine Zeile)
    //    2 = Tätigkeit bis zwei Zeilen + Ort
    //    3 = alles umbrochen, Team in der Org-Leiste ganz, Fahrzeug-Leiste unten, Hinweis bis zwei Zeilen
    //    4 = Hinweis ganz + Auftrag/Produkt
    //  Es wird die höchste Stufe genommen, bei der alle Karten des Tages in die Höhe passen. Bei breiten
    //  Spalten (Tagesansicht) dürfen die Karten dafür auch nebeneinander stehen. Passt selbst Stufe 0 nicht,
    //  bleibt es wie bisher: Bildlaufleiste in der Ganztägig-Zeile. Der Tooltip zeigt immer alles.
    //  VBA-Vergleich: wie bei einer Zelle mit "Zeilenumbruch" – je höher die Zeile, desto mehr Text sichtbar,
    //  nur dass hier ganze Teile ein- und ausgeblendet werden.

    /// <summary>Teile einer Ganztägig-Karte, die je nach Stufe ein- oder ausgeblendet werden.</summary>
    private sealed class GanzKarte
    {
        public Border Karte = null!;
        public Border? Org, Fahrzeug, KurzOrg;
        public TextBlock? OrgText, Taetigkeit, Ort, Hinweis, Extra;
        public StackPanel Mitte = null!;
        public DockPanel Kurz = null!;
        public int Stufe = -1;
    }

    /// <summary>Ein Tag in der Ganztägig-Zeile: seine Karten und zuletzt gerechneter Platz (nicht doppelt rechnen).</summary>
    private sealed class GanzZelle
    {
        public Border Zelle = null!;
        public Grid Gitter = new();
        public List<GanzKarte> Karten = new();
        public double Breite = -1, Hoehe = -1;
    }

    private const int GanzHoechsteStufe = 4;
    private const double GanzMindestBreite = 170;   // schmaler soll eine Karte nebeneinander nicht werden
    private Action? _ganzNeu;
    private bool _ganzZieht;
    private DispatcherTimer? _ganzTimer;

    /// <summary>Alle Ganztägig-Karten nach kurzer Ruhe (0,12 s) neu anordnen.</summary>
    private void GanzSpaeter()
    {
        if (_ganzTimer == null)
        {
            _ganzTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(120) };
            _ganzTimer.Tick += (_, _) =>
            {
                _ganzTimer!.Stop();
                if (_zug != null) { _ganzTimer.Start(); return; }   // nicht mitten im Ziehen eines Termins
                _ganzNeu?.Invoke();
            };
        }
        _ganzTimer.Stop();
        _ganzTimer.Start();
    }

    /// <summary>Stufe einer Karte setzen (nur ein-/ausblenden und umbrechen, nichts neu bauen).</summary>
    private static void GanzStufeSetzen(GanzKarte g, int s)
    {
        if (g.Stufe == s) return;
        g.Stufe = s;
        static Visibility Zeig(bool an) => an ? Visibility.Visible : Visibility.Collapsed;
        static double Zeilen(TextBlock t, int n) => Math.Ceiling(t.FontSize * t.FontFamily.LineSpacing * n) + 1;
        g.Kurz.Visibility = Zeig(s == 0);
        g.Mitte.Visibility = Zeig(s >= 1);
        if (g.Org != null) g.Org.Visibility = Zeig(s >= 1);
        if (g.OrgText != null) g.OrgText.TextWrapping = s >= 3 ? TextWrapping.Wrap : TextWrapping.NoWrap;
        if (g.Taetigkeit is { } t)
        {
            t.TextWrapping = s >= 2 ? TextWrapping.Wrap : TextWrapping.NoWrap;
            // MaxHeight auch bei einer Zeile: Zeilenumbrüche im Text würden sonst trotzdem mehrere Zeilen zeigen
            t.MaxHeight = s == 1 ? Zeilen(t, 1) : s == 2 ? Zeilen(t, 2) : double.PositiveInfinity;
        }
        if (g.Ort is { } o)
        {
            o.Visibility = Zeig(s >= 2);
            o.TextWrapping = s >= 3 ? TextWrapping.Wrap : TextWrapping.NoWrap;
            o.MaxHeight = s == 2 ? Zeilen(o, 1) : double.PositiveInfinity;
        }
        if (g.Hinweis is { } h)
        {
            h.Visibility = Zeig(s >= 3);
            h.MaxHeight = s == 3 ? Zeilen(h, 2) : double.PositiveInfinity;
        }
        if (g.Extra is { } x) x.Visibility = Zeig(s >= 4);
        if (g.Fahrzeug != null) g.Fahrzeug.Visibility = Zeig(s >= 3);
    }

    /// <summary>
    /// Karten eines Tages in den Platz (Breite der Spalte, Höhe der Ganztägig-Zeile) einpassen:
    /// höchste Stufe, bei der alles passt; bei gleicher Stufe lieber weniger Karten nebeneinander.
    /// </summary>
    private static void GanzAnordnen(GanzZelle gz, double platzHoehe)
    {
        var rand = gz.Zelle.BorderThickness;
        double breite = Math.Floor(gz.Zelle.ActualWidth - rand.Left - rand.Right - gz.Zelle.Padding.Left - gz.Zelle.Padding.Right);
        // etwas Luft lassen (Rahmen des gewählten Tags, Rundung), sonst kippt die Bildlaufleiste hin und her
        double hoehe = Math.Floor(platzHoehe - rand.Top - rand.Bottom - 6);
        var karten = gz.Karten;
        int n = karten.Count;
        if (n == 0 || breite < 20 || double.IsNaN(hoehe)) return;
        if (Math.Abs(breite - gz.Breite) < 1 && Math.Abs(hoehe - gz.Hoehe) < 1) return;
        gz.Breite = breite;
        gz.Hoehe = hoehe;

        // Mögliche Spaltenzahlen (nur solche, die wirklich eine Zeile Karten sparen)
        int meisteSpalten = Math.Clamp((int)(breite / GanzMindestBreite), 1, n);
        var spaltenWahl = new List<int>();
        for (int c = 1, zeilenVorher = -1; c <= meisteSpalten; c++)
        {
            int zeilen = (n + c - 1) / c;
            if (zeilen != zeilenVorher) { spaltenWahl.Add(c); zeilenVorher = zeilen; }
        }
        double Gesamthoehe(int spalten)
        {
            double w = breite / spalten, summe = 0;
            for (int i = 0; i < n; i += spalten)
            {
                double zeile = 0;
                for (int j = i; j < Math.Min(n, i + spalten); j++)
                {
                    karten[j].Karte.Measure(new Size(w, double.PositiveInfinity));
                    zeile = Math.Max(zeile, karten[j].Karte.DesiredSize.Height);
                }
                summe += zeile;
            }
            return summe;
        }
        int stufe = 0, spaltenZahl = spaltenWahl[^1];   // passt gar nichts: kleinste Form, möglichst viele nebeneinander
        bool gefunden = false;
        // Org-Schild der Kurzform höchstens 40 % der Kartenbreite, damit für die Tätigkeit Platz bleibt
        void SchildBreite(int spalten) { foreach (var k in karten) if (k.KurzOrg != null) k.KurzOrg.MaxWidth = Math.Max(24, breite / spalten * 0.4); }
        for (int s = GanzHoechsteStufe; s >= 0 && !gefunden; s--)
        {
            foreach (var k in karten) GanzStufeSetzen(k, s);
            foreach (int c in spaltenWahl)
            {
                SchildBreite(c);
                if (Gesamthoehe(c) <= hoehe) { stufe = s; spaltenZahl = c; gefunden = true; break; }
            }
        }
        SchildBreite(spaltenZahl);
        foreach (var k in karten) GanzStufeSetzen(k, stufe);

        // Ins Gitter legen: Karte i in Zeile i / Spalten, Spalte i % Spalten (Karten einer Zeile gleich hoch)
        var g = gz.Gitter;
        int zeilenZahl = (n + spaltenZahl - 1) / spaltenZahl;
        if (g.ColumnDefinitions.Count != spaltenZahl)
        {
            g.ColumnDefinitions.Clear();
            for (int c = 0; c < spaltenZahl; c++) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        }
        if (g.RowDefinitions.Count != zeilenZahl)
        {
            g.RowDefinitions.Clear();
            for (int r = 0; r < zeilenZahl; r++) g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        }
        for (int i = 0; i < n; i++)
        {
            Grid.SetRow(karten[i].Karte, i / spaltenZahl);
            Grid.SetColumn(karten[i].Karte, i % spaltenZahl);
        }
    }

    /// <summary>Rechtsklick auf die Uhrzeiten links: gezeigte Stunden wählen (wird gemerkt).</summary>
    private void StundenMenue(FrameworkElement ziel)
    {
        var menue = new ContextMenu { PlacementTarget = ziel };
        void Punkt(ItemsControl wo, string text, bool an, Action aktion)
        {
            var p = new MenuItem { Header = text, IsCheckable = true, IsChecked = an };
            p.Click += (_, _) => { aktion(); Merken(); Zeigen(zuAnker: true); };
            wo.Items.Add(p);
        }
        Punkt(menue, "Arbeitszeit 6 bis 17 Uhr", _vonStunde == 6 && _bisStunde == 17, () => { _vonStunde = 6; _bisStunde = 17; });
        Punkt(menue, "5 bis 20 Uhr", _vonStunde == 5 && _bisStunde == 20, () => { _vonStunde = 5; _bisStunde = 20; });
        Punkt(menue, "Ganzer Tag (0 bis 24 Uhr)", _vonStunde == 0 && _bisStunde == 24, () => { _vonStunde = 0; _bisStunde = 24; });
        menue.Items.Add(new Separator());
        var von = new MenuItem { Header = "Beginnt um" };
        for (int h = 0; h <= 12; h++) { int x = h; if (x < _bisStunde) Punkt(von, $"{x}:00", x == _vonStunde, () => _vonStunde = x); }
        menue.Items.Add(von);
        var bis = new MenuItem { Header = "Endet um" };
        for (int h = 12; h <= 24; h++) { int x = h; if (x > _vonStunde) Punkt(bis, $"{x}:00", x == _bisStunde, () => _bisStunde = x); }
        menue.Items.Add(bis);
        menue.Items.Add(new Separator());
        var normal = new MenuItem { Header = "Höhe wieder einpassen (Strecken zurück)" };
        normal.Click += (_, _) => { _streckung = 1; Merken(); Zeigen(zuAnker: true); };
        menue.Items.Add(normal);
        menue.IsOpen = true;
    }

    // =================================================================
    //  1.488 (Wunsch Anwender): Aufträge aus dem Pool hineinziehen
    //  Tag/Woche/3 Wochen/Monat: auf den Tag (in Tag/Woche auf eine Uhrzeit = Termin 1 Stunde),
    //  Planungsansicht: auf die Zeile der Person. Es entsteht immer ein NEUER Termin.
    //  Der Pool zieht mit DoDragDrop (Windows-Ziehen), darum hier DragOver/Drop statt Maus-Ereignisse.
    // =================================================================
    private void PoolZiehenEinrichten()
    {
        AllowDrop = true;
        DragOver += (_, e) =>
        {
            if (!e.Data.GetDataPresent(HauptFenster.PoolFormat)) return;
            e.Handled = true;
            var ziel = PoolZiel(e);
            e.Effects = ziel == null ? DragDropEffects.None : DragDropEffects.Copy;
            if (ziel == null) { GeistWeg(); return; }
            var z = ziel.Value;
            string text = z.Tag.ToString("ddd dd.MM.", De);
            if (_planNamen.TryGetValue(z.Person, out var wer)) text += "  " + wer;
            text += z.Zeit != null ? "  " + z.Zeit : "  ganztägig";
            GeistZeigen(z.Rahmen, text);
        };
        DragLeave += (_, e) => { if (e.Data.GetDataPresent(HauptFenster.PoolFormat)) GeistWeg(); };
        Drop += (_, e) =>
        {
            if (e.Data.GetData(HauptFenster.PoolFormat) is not PoolAuftrag auftrag) return;
            e.Handled = true;
            GeistWeg();
            if (PoolZiel(e) is not { } z) return;
            _plan.MyPoolAblegen(auftrag, z.Tag, z.Person, z.Zeit, t => WocheVeraltet(Datumshilfe.Montag(t)));
        };
    }

    /// <summary>
    /// Wohin würde ein Pool-Auftrag fallen? Tag, Person, Zeit ("8:00 - 9:00" bei Uhrzeit, sonst null = ganztägig)
    /// und das Rechteck für die Vorschau (in _ueber).
    /// </summary>
    private (DateOnly Tag, int Person, string? Zeit, Rect Rahmen)? PoolZiel(DragEventArgs e)
    {
        var stunde1 = TimeSpan.FromHours(1);
        // Planungsansicht (Zeitstrahl): Zeile = Person, waagrecht = Tag und Uhrzeit
        if (_art == Art.Planung)
        {
            if (_planKoerper == null || _planTage.Length == 0) return null;
            var p = e.GetPosition(_planKoerper);
            if (p.X < 0 || p.Y < 0 || p.X > _planKoerper.ActualWidth || p.Y > _planKoerper.ActualHeight) return null;
            var (i, stunde, zeile) = PunktIm(p);
            if (zeile is not { Person: int pid } zz) return null;   // Fahrzeugstreifen oder daneben
            var von = Runden(stunde - 0.25);
            if (von < TimeSpan.FromHours(_planVon)) von = TimeSpan.FromHours(_planVon);
            double x = i * _tagBreite + (von.TotalHours - _planVon) * _stundeBreite;
            var a = _planKoerper.TranslatePoint(new Point(x, zz.Oben), _ueber);
            var b = _planKoerper.TranslatePoint(new Point(x + _stundeBreite, zz.Oben + zz.Hoehe), _ueber);
            return (_planTage[i], pid, $"{Zeittext.Format(von)} - {Zeittext.Format(von + stunde1)}", new Rect(a, b));
        }
        // Tag / Woche / 3 Wochen / Monat: Tag unter der Maus, bei Uhrzeit-Raster mit Zeit
        if (ZielUnter(e.GetPosition(_wurzel)) is not { } unter) return null;
        var (ziel, element) = unter;
        if (ziel.Fahrzeug != null) return null;
        int person = ziel.Person ?? _personId;
        if (ziel.Raster)
        {
            var von = Runden(StundeBei(e.GetPosition(element).Y) - 0.25);
            if (von < Anfang) von = Anfang;
            var a = element.TranslatePoint(new Point(0, Y(von)), _ueber);
            var b = element.TranslatePoint(new Point(element.ActualWidth, Y(von + stunde1)), _ueber);
            return (ziel.Tag, person, $"{Zeittext.Format(von)} - {Zeittext.Format(von + stunde1)}", new Rect(a, b));
        }
        var oben = element.TranslatePoint(new Point(0, 0), _ueber);
        var unten = element.TranslatePoint(new Point(element.ActualWidth, Math.Min(element.ActualHeight, 30)), _ueber);
        return (ziel.Tag, person, null, new Rect(oben, unten));
    }
}
