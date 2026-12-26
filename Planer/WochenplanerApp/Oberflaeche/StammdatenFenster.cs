// =====================================================================
//  StammdatenFenster.cs – Mitarbeiter, Fahrzeuge, Anhänger/Geräte und
//  Einstellungen pflegen (Zahnrad › Grunddaten …)
// =====================================================================
//  Im Programm heißt das Fenster "Grunddaten" (wie das Blatt im alten
//  Planer), im Code weiter StammdatenFenster.
//  Ein Fenster mit acht Reitern (Karteikarten):
//    * Mitarbeiter           StammdatenFenster.Mitarbeiter.cs
//    * Fahrzeuge             StammdatenFenster.Fahrzeuge.cs
//    * Anhänger und Geräte   StammdatenFenster.Ausruestung.cs
//    * Org-Werte, Rollen und Rechte, Standorte und Gruppen
//                            StammdatenFenster.Listen.cs
//    * Einstellungen         StammdatenFenster.Einstellungen.cs
//    * Erweiterungen         StammdatenFenster.Erweiterungen.cs (Plugins)
//  Jeder Reiter hat links eine Liste (mit Suchfeld) und rechts das
//  Formular zum gewählten Eintrag. Gespeichert wird erst mit
//  "Speichern"; die Datenbank-Seite steht in PlanerDatenbank.Stammdaten.cs.
//
//  Diese Datei enthält den Rahmen und kleine Bausteine (Textfeld,
//  Auswahlliste, Formularzeile, Rückfrage-Fenster), die alle Reiter
//  benutzen. Das Fenster wird ganz im Code gebaut, wie die anderen
//  kleinen Fenster des Planers.
//
//  VBA-Vergleich: ein UserForm mit MultiPage; jede Seite hat eine
//  ListBox links und Textfelder rechts, "Speichern" schreibt in die
//  Grunddaten.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster : Window
{
    private readonly PlanerDatenbank _db;
    private readonly Func<DateOnly> _heute;
    private readonly bool _darfRollen;

    private readonly Brush _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
    private readonly Brush _leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
    private readonly Style _knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
    private static Brush ListeHintergrund => Rahmenfarben.Pinsel("FeldHintergrund");   // 1.83: aus dem Rahmenstil
    private static Brush Abschnittslinie => Rahmenfarben.Pinsel("MenueRand");
    private static readonly Brush Entfernt = new SolidColorBrush(Color.FromRgb(0x80, 0x80, 0x80));

    private int? _startMitarbeiter;
    /// <summary>Im schon gebauten Reiter Mitarbeiter eine Person wählen (setzt MitarbeiterBauen, 1.77).</summary>
    private Action<int>? _mitarbeiterWaehlen;

    /// <summary>Reiter Fahrzeuge gleich mit diesem Fahrzeug öffnen (Rechtsklick in der Fahrzeugliste, 1.76).</summary>
    private int? _startFahrzeug;
    /// <summary>Im schon gebauten Reiter Fahrzeuge ein Fahrzeug wählen (setzt FahrzeugeBauen).</summary>
    private Action<int>? _fahrzeugWaehlen;
    private TabControl? _reiter;

    /// <summary>true = es wurde etwas gespeichert; der Planer lädt danach seine Listen neu.</summary>
    public bool Geaendert { get; private set; }

    /// <param name="darfRollen">Recht 'rollen_vergeben': Rollen bei Mitarbeitern ändern</param>
    /// <param name="startReiter">0 Mitarbeiter, 1 Fahrzeuge, 2 Anhänger/Geräte, 3 Org, 4 Rollen, 5 Standorte, 6 Einstellungen, 7 Erweiterungen</param>
    /// <param name="mitarbeiterId">im Reiter Mitarbeiter gleich diese Person zeigen (z. B. aus dem Skill Tree)</param>
    public StammdatenFenster(PlanerDatenbank db, Window besitzer, Func<DateOnly> heute, bool darfRollen, int startReiter = 0,
                             int? mitarbeiterId = null, int? fahrzeugId = null)
    {
        _startMitarbeiter = mitarbeiterId;
        _startFahrzeug = fahrzeugId;
        _db = db;
        _heute = heute;
        _darfRollen = darfRollen;

        Title = "Grunddaten";   // hieß bis 1.23 "Stammdaten" (wie das Blatt "Grunddaten" im alten Planer)
        Owner = besitzer;
        Width = 1120;
        Height = 720;
        MinWidth = 820;
        MinHeight = 520;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);

        var reiter = new TabControl
        {
            Background = Brushes.Transparent, BorderThickness = new Thickness(0, 1, 0, 0),
            BorderBrush = Abschnittslinie, Padding = new Thickness(0), Margin = new Thickness(10, 6, 10, 10)
        };
        var reiterStil = (Style)Application.Current.FindResource("DunklerReiter");
        // Inhalt eines Reiters erst bauen, wenn er zum ersten Mal gezeigt wird (schnellerer Start)
        var bauplaene = new Dictionary<TabItem, Func<FrameworkElement>>();
        void Reiter(string titel, Func<FrameworkElement> bauen)
        {
            var item = new TabItem { Header = titel, Style = reiterStil };
            bauplaene[item] = bauen;
            reiter.Items.Add(item);
        }
        void Zeigen()
        {
            if (reiter.SelectedItem is TabItem { Content: null } item && bauplaene.TryGetValue(item, out var bauen))
                item.Content = Sicher(bauen) ?? new TextBlock { Text = "Konnte nicht geladen werden.", Foreground = _schrift };
        }
        // Mitarbeiter ganz vorne (Wunsch 27.11.2026), dann Fahrzeuge, Anhänger und Geräte
        Reiter("Mitarbeiter", MitarbeiterBauen);
        Reiter("Fahrzeuge", FahrzeugeBauen);
        Reiter("Anhänger und Geräte", AusruestungBauen);
        Reiter("Org-Werte", OrgBauen);
        Reiter("Rollen und Rechte", RollenBauen);
        Reiter("Standorte und Gruppen", StandorteBauen);
        Reiter("Einstellungen", EinstellungenBauen);
        Reiter("Erweiterungen", ErweiterungenBauen);   // 1.256 (StammdatenFenster.Erweiterungen.cs)
        Content = reiter;
        _reiter = reiter;
        reiter.SelectedIndex = Math.Clamp(startReiter, 0, reiter.Items.Count - 1);
        reiter.SelectionChanged += (_, e) => { if (e.Source == reiter) Zeigen(); };
        Zeigen();

        // Esc schließt (wie "Abbrechen")
        PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape && !(e.OriginalSource is ComboBox { IsDropDownOpen: true })) Close(); };
    }

    /// <summary>
    /// 1.707 (Anwender 26.12.2026): Rolle Datenerfasser: nur die Reiter Fahrzeuge und Anhänger/Geräte zeigen.
    /// Die anderen bleiben unsichtbar in der Liste, damit die Reiter-Nummern (1 = Fahrzeuge, 2 = Geräte) gleich bleiben.
    /// </summary>
    public void NurDatenpflege()
    {
        if (_reiter == null) return;
        for (int i = 0; i < _reiter.Items.Count; i++)
            if (_reiter.Items[i] is TabItem t && i is not (1 or 2)) t.Visibility = Visibility.Collapsed;
        if (_reiter.SelectedIndex is not (1 or 2)) _reiter.SelectedIndex = 1;
        Title = "Grunddaten (Fahrzeuge und Geräte)";
    }

    /// <summary>
    /// Fenster ist schon offen und man klickt im Planer ein Fahrzeug mit rechts an:
    /// Reiter Fahrzeuge zeigen und das Fahrzeug wählen (fragt vorher wegen ungespeicherter Änderungen).
    /// </summary>
    public void FahrzeugZeigen(int id)
    {
        if (_reiter == null) return;
        if (_fahrzeugWaehlen is { } waehlen)
        {
            _reiter.SelectedIndex = 1;
            waehlen(id);
        }
        else
        {
            _startFahrzeug = id;          // der Reiter wird gleich gebaut und nimmt es dann
            _reiter.SelectedIndex = 1;
        }
    }

    /// <summary>Wie FahrzeugZeigen, für eine Person (Rechtsklick auf den Namen im Planer, 1.77).</summary>
    public void MitarbeiterZeigen(int id)
    {
        if (_reiter == null) return;
        if (_mitarbeiterWaehlen is { } waehlen)
        {
            _reiter.SelectedIndex = 0;
            waehlen(id);
        }
        else
        {
            _startMitarbeiter = id;
            _reiter.SelectedIndex = 0;
        }
    }

    // =================================================================
    //  Bausteine
    // =================================================================

    /// <summary>Führt etwas aus und zeigt einen Fehler verständlich an, statt abzustürzen.</summary>
    private T? Sicher<T>(Func<T> arbeit) where T : class?
    {
        try { return arbeit(); }
        catch (Exception f) { Fehler(f); return null; }
    }

    private bool Sicher(Action arbeit)
    {
        try { arbeit(); return true; }
        catch (Exception f) { Fehler(f); return false; }
    }

    private void Fehler(Exception f) =>
        Meldung.Show(this, f is InvalidOperationException ? Fehlerprotokoll.Verstaendlich(f) : "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                     "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Warning);

    /// <summary>Frage mit sprechendem Knopf statt "Ja", z. B. FrageMit("Endgültig löschen", …); rechts steht "Abbrechen".</summary>
    private bool FrageMit(string tat, string text, string titel = "Grunddaten") =>
        Meldung.Show(this, text, titel, MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { tat, "Abbrechen" }) == MessageBoxResult.Yes;

    private void Gespeichert()
    {
        Geaendert = true;
        // 1.78: Der Wächter des sichtbaren Reiters ist jetzt "sauber". Sonst fragte das
        // Neuaufbauen der Liste nach dem Speichern gleich wieder "Änderungen speichern?"
        // (bei Ja immer wieder, Wunsch 29.11.2026).
        if (_reiter?.SelectedContent is DependencyObject sichtbar)
            foreach (var w in _waechter) w.GespeichertWennIn(sichtbar);
        // 1.79: Kam das Speichern aus der Frage eines anderen (nicht sichtbaren) Reiters,
        // z. B. Mitarbeiter geändert, zu „Rollen“ gewechselt und dann geschlossen: auch dieser ist sauber.
        _speichertGerade?.Sauber();
    }

    private TextBox Textfeld(string? wert = null, int maxLaenge = 0, bool mehrzeilig = false) => new()
    {
        Text = wert ?? "", FontSize = 13, Padding = new Thickness(3), MaxLength = maxLaenge,
        TextWrapping = mehrzeilig ? TextWrapping.Wrap : TextWrapping.NoWrap, AcceptsReturn = mehrzeilig,
        MinHeight = mehrzeilig ? 54 : 0, VerticalContentAlignment = VerticalAlignment.Center
    };

    private ComboBox Liste(IEnumerable<object> eintraege) => new()
    {
        ItemsSource = eintraege.ToList(), FontSize = 13, Padding = new Thickness(4, 3, 4, 3), MinWidth = 120
    };

    private CheckBox Haken(string text, bool an = false, string? tipp = null) => new()
    {
        Content = text, IsChecked = an, Foreground = _schrift, FontSize = 13, ToolTip = tipp,
        VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 3, 14, 3)
    };

    private Button Knopf(string text, Action aktion, string? tipp = null)
    {
        var k = new Button { Content = text, Style = _knopfStil, Margin = new Thickness(0, 0, 8, 6), ToolTip = tipp };
        Knoepfe.Normal(k);
        k.Click += (_, _) => aktion();
        return k;
    }

    /// <summary>Hauptknopf (Speichern): wie Knopf, aber in der Hauptknopf-Farbe.</summary>
    private Button HauptKnopf(string text, Action aktion, string? tipp = null) => Knoepfe.Haupt(Knopf(text, aktion, tipp));

    /// <summary>Knopf für Schritte ohne Zurück (Endgültig löschen): rot.</summary>
    private Button GefahrKnopf(string text, Action aktion, string? tipp = null) => Knoepfe.Gefahr(Knopf(text, aktion, tipp));

    private TextBlock Hinweis(string text, double groesse = 12) => new()
    {
        Text = text, Foreground = _leise, FontSize = groesse, TextWrapping = TextWrapping.Wrap,
        Margin = new Thickness(0, 2, 0, 6)
    };

    private TextBlock Ueberschrift(string text) => new()
    {
        Text = text, Foreground = _schrift, FontSize = 15, FontWeight = FontWeights.SemiBold,
        Margin = new Thickness(0, 14, 0, 6)
    };

    /// <summary>Ein Formular: links die Beschriftung, rechts das Feld (wie Label + TextBox im UserForm).</summary>
    private sealed class Formular
    {
        public readonly Grid Gitter = new() { Margin = new Thickness(0, 0, 0, 6) };
        private readonly StammdatenFenster _f;
        public Formular(StammdatenFenster f, double beschriftung = 170)
        {
            _f = f;
            Gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(beschriftung) });
            Gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        }

        public T Zeile<T>(string text, T feld, string? tipp = null, double breite = double.NaN) where T : FrameworkElement
        {
            int nr = Gitter.RowDefinitions.Count;
            Gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var label = new TextBlock
            {
                Text = text, Foreground = _f._leise, FontSize = 13, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 3, 8, 3), TextWrapping = TextWrapping.Wrap, ToolTip = tipp
            };
            Grid.SetRow(label, nr);
            Gitter.Children.Add(label);
            feld.Margin = new Thickness(0, 3, 0, 3);
            feld.HorizontalAlignment = double.IsNaN(breite) ? HorizontalAlignment.Stretch : HorizontalAlignment.Left;
            if (!double.IsNaN(breite)) feld.Width = breite;
            if (tipp != null) feld.ToolTip ??= tipp;
            Grid.SetRow(feld, nr);
            Grid.SetColumn(feld, 1);
            Gitter.Children.Add(feld);
            return feld;
        }
    }

    /// <summary>
    /// Die linke Seite eines Reiters: Suchfeld, ein Haken (z. B. "auch entfernte zeigen") und die Liste.
    /// Füllen(): baut die Liste neu, Auswahl merkt sich die Id.
    /// </summary>
    private sealed class Seitenliste
    {
        public readonly DockPanel Teil = new() { Width = 300, Margin = new Thickness(0, 10, 14, 0) };
        public readonly TextBox Suche;
        public readonly CheckBox AuchAlte;
        public readonly ListBox Box;
        public Action? Neu;   // wird bei Suche/Haken aufgerufen

        public Seitenliste(StammdatenFenster f, string auchAlteText)
        {
            Suche = f.Textfeld();
            Suche.ToolTip = "Suchen: einfach tippen (Name, Kennzeichen, Standort ...)";
            var suchZeile = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
            var lupe = new TextBlock { Text = "🔍", Foreground = f._leise, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 6, 0) };
            DockPanel.SetDock(lupe, Dock.Left);
            suchZeile.Children.Add(lupe);
            suchZeile.Children.Add(Suche);
            DockPanel.SetDock(suchZeile, Dock.Top);
            Teil.Children.Add(suchZeile);

            AuchAlte = f.Haken(auchAlteText);
            DockPanel.SetDock(AuchAlte, Dock.Top);
            Teil.Children.Add(AuchAlte);

            Box = new ListBox
            {
                Background = ListeHintergrund, Foreground = f._schrift, BorderBrush = Abschnittslinie,
                FontSize = 13, HorizontalContentAlignment = HorizontalAlignment.Stretch
            };
            ScrollViewer.SetHorizontalScrollBarVisibility(Box, ScrollBarVisibility.Disabled);
            Teil.Children.Add(Box);

            Suche.TextChanged += (_, _) => Neu?.Invoke();
            AuchAlte.Click += (_, _) => Neu?.Invoke();
        }

        /// <summary>Passt der Eintrag zur Suche? (alle Wörter müssen irgendwo vorkommen)</summary>
        public bool Passt(params string?[] texte)
        {
            var woerter = Suche.Text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            string alles = string.Join(" ", texte.Where(t => t != null));
            return woerter.All(w => alles.Contains(w, StringComparison.CurrentCultureIgnoreCase));
        }

        /// <summary>Ein Listeneintrag: oben fett der Name, darunter klein die Details. Tag = Id.</summary>
        public ListBoxItem Eintrag(StammdatenFenster f, int id, string titel, string? details, bool entfernt)
        {
            var inhalt = new StackPanel { Margin = new Thickness(2, 3, 2, 3) };
            inhalt.Children.Add(new TextBlock
            {
                Text = titel, FontWeight = FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis,
                Foreground = entfernt ? Entfernt : f._schrift, TextDecorations = entfernt ? TextDecorations.Strikethrough : null
            });
            if (!string.IsNullOrWhiteSpace(details))
                inhalt.Children.Add(new TextBlock { Text = details, FontSize = 11.5, Foreground = f._leise, TextTrimming = TextTrimming.CharacterEllipsis });
            return new ListBoxItem { Content = inhalt, Tag = id, ToolTip = titel };
        }

        public int? GewaehlteId => (Box.SelectedItem as ListBoxItem)?.Tag as int?;

        public void Waehle(int? id)
        {
            if (id == null) { Box.SelectedItem = null; return; }
            foreach (ListBoxItem item in Box.Items)
                if (item.Tag is int i && i == id) { Box.SelectedItem = item; item.BringIntoView(); return; }
        }
    }

    /// <summary>Der rechte Teil eines Reiters: oben Knöpfe, darunter das Formular mit Bildlauf.</summary>
    private (DockPanel Teil, WrapPanel Knoepfe, StackPanel Inhalt) RechteSeite()
    {
        var teil = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
        var knoepfe = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
        DockPanel.SetDock(knoepfe, Dock.Top);
        teil.Children.Add(knoepfe);
        var inhalt = new StackPanel { Margin = new Thickness(0, 0, 14, 10) };
        teil.Children.Add(new ScrollViewer { Content = inhalt, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        return (teil, knoepfe, inhalt);
    }

    private static DockPanel ZweiTeile(FrameworkElement links, FrameworkElement rechts)
    {
        var teil = new DockPanel();
        DockPanel.SetDock(links, Dock.Left);
        teil.Children.Add(links);
        teil.Children.Add(rechts);
        return teil;
    }

    // ---- Werte aus Feldern lesen ------------------------------------

    /// <summary>Auswahllisten mit "–" für "nichts": so bleibt ein Feld leer.</summary>
    private static readonly Stammwahl Nichts = new(0, "–");

    private static List<object> MitNichts(IEnumerable<Stammwahl> werte) => new List<object> { Nichts }.Concat(werte).ToList();
    private static List<object> MitNichts(IEnumerable<string> werte) => new List<object> { "–" }.Concat(werte).ToList();

    private static void Waehle(ComboBox box, int? id) =>
        box.SelectedItem = box.Items.OfType<Stammwahl>().FirstOrDefault(w => w.Id == (id ?? 0)) ?? box.Items[0];

    private static void Waehle(ComboBox box, string? text) =>
        box.SelectedItem = box.Items.OfType<string>().FirstOrDefault(t => t == text) ?? box.Items[0];

    private static int? IdVon(ComboBox box) => box.SelectedItem is Stammwahl { Id: > 0 } w ? w.Id : null;
    private static string? TextVon(ComboBox box) => box.SelectedItem is string t && t != "–" ? t : null;
    private static string? Wert(TextBox feld) => string.IsNullOrWhiteSpace(feld.Text) ? null : feld.Text.Trim();

    private static int? GanzeZahl(TextBox feld, string name)
    {
        if (string.IsNullOrWhiteSpace(feld.Text)) return null;
        if (int.TryParse(feld.Text.Trim().Replace(".", ""), out int z)) return z;
        throw new InvalidOperationException($"Bei „{name}“ bitte eine ganze Zahl eintragen.");
    }

    private static double? Kommazahl(TextBox feld, string name)
    {
        if (string.IsNullOrWhiteSpace(feld.Text)) return null;
        if (double.TryParse(feld.Text.Trim().Replace(',', '.'), System.Globalization.NumberStyles.Float,
                            System.Globalization.CultureInfo.InvariantCulture, out double z)) return z;
        throw new InvalidOperationException($"Bei „{name}“ bitte eine Zahl eintragen (z. B. 21,5).");
    }

    private static string KommaText(double? z) => z?.ToString("0.#", System.Globalization.CultureInfo.GetCultureInfo("de-DE")) ?? "";

    /// <summary>Datum aus einem Feld (auch Kurzformen wie 1.3. oder 0103); leer = null.</summary>
    private DateOnly? DatumVon(TextBox feld, string name)
    {
        if (string.IsNullOrWhiteSpace(feld.Text)) return null;
        if (Datumshilfe.VersucheEingabe(feld.Text, _heute(), out var d)) return d;
        throw new InvalidOperationException($"Bei „{name}“ ist „{feld.Text}“ kein Datum (TT.MM.JJJJ).");
    }

    /// <summary>Datumsfeld mit Kalenderknopf (wie im Urlaubsfenster).</summary>
    private FrameworkElement Datumsfeld(TextBox feld) =>
        KalenderFeld.Bauen(feld, (a, b) => _db.LadeFeiertage(a, b), _heute);

    // ---- kleines Rückfrage-Fenster mit Feldern ------------------------

    /// <summary>
    /// Zeigt ein kleines Fenster mit Text, Feldern und OK/Abbrechen.
    /// pruefen: liefert eine Fehlermeldung (dann bleibt das Fenster offen) oder null (= OK).
    /// </summary>
    private bool Dialog(string titel, string? text, IEnumerable<(string Beschriftung, FrameworkElement Feld)> felder,
                        Func<string?>? pruefen = null, string okText = "OK")
    {
        var fenster = new Window
        {
            Title = titel, Width = 480, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
            ShowInTaskbar = false, Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = Background
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        var stapel = new StackPanel { Margin = new Thickness(16) };
        if (text != null) stapel.Children.Add(new TextBlock { Text = text, Foreground = _schrift, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 10) });
        var formular = new Formular(this, 150);
        foreach (var (beschriftung, feld) in felder) formular.Zeile(beschriftung, feld);
        stapel.Children.Add(formular.Gitter);

        bool ok = false;
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 10, 0, 0) };
        var okKnopf = new Button { Content = okText, Style = _knopfStil, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
        Knoepfe.Haupt(okKnopf);
        var abbrechen = new Button { Content = "Abbrechen", Style = _knopfStil, IsCancel = true };
        Knoepfe.Normal(abbrechen);
        okKnopf.Click += (_, _) =>
        {
            string? fehler;
            try { fehler = pruefen?.Invoke(); }
            catch (Exception f) { fehler = Fehlerprotokoll.VerstaendlichKurz(f); }
            if (fehler != null) { Meldung.Show(fenster, fehler, titel, MessageBoxButton.OK, MessageBoxImage.Warning); return; }
            ok = true;
            fenster.Close();
        };
        knoepfe.Children.Add(okKnopf);
        knoepfe.Children.Add(abbrechen);
        stapel.Children.Add(knoepfe);
        fenster.Content = stapel;
        fenster.ShowDialog();
        return ok;
    }
}
