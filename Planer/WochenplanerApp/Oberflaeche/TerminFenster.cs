// =====================================================================
//  TerminFenster.cs – Termin im My-Planer bearbeiten, wie in Outlook (1.294)
// =====================================================================
//  Wunsch 04.12.2026: Das Eingabefenster sollte schöner sein, Uhrzeit
//  mit Feldern "von" und "bis", und die anderen Fenster dürfen dabei
//  nicht gesperrt sein.
//   * Oben groß der Betreff (= Tätigkeit), darunter Datum und Uhrzeit,
//     dann Ort, Org/Team, Fahrzeug, Auftrag und unten Platz für den
//     Hinweis. Die Leiste oben hat die Farbe der Org.
//   * "von" und "bis" schreiben in den Text "Zeit" (es gibt keine
//     eigene Uhrzeit-Spalte, Regel 9.1): "8:00 - 12:00", der übrige
//     Text bleibt. Beide leer = Tagestermin.
//   * Das Fenster ist NICHT modal (Show statt ShowDialog): Plan und
//     andere Fenster bleiben bedienbar. Beim Speichern meldet es sich
//     über "Fertig" beim Hauptfenster, das wie im Plan speichert.
//  VBA-Vergleich: UserForm.Show vbModeless statt UserForm.Show.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class TerminFenster : Window
{
    /// <summary>Was nach "Speichern" geschrieben werden soll (nur Geändertes, Spalten der Tabelle einsatz).</summary>
    public List<(string Spalte, object? Wert)> Werte { get; } = new();
    public bool Loeschen { get; private set; }
    public bool ImPlanZeigen { get; private set; }

    /// <summary>Wird beim Speichern, Löschen oder "Im Plan zeigen" aufgerufen (nicht bei Abbrechen).</summary>
    public event Action<TerminFenster>? Fertig;

    private static readonly CultureInfo De = CultureInfo.GetCultureInfo("de-DE");
    private static readonly Auswahlwert Leer = new(0, "");
    private readonly PlanZeile? _zeile;
    private readonly ComboBox _org, _gruppe, _fahrzeug, _status;
    private readonly Auswahlwert _statusVorher;
    private readonly TextBox _betreff, _ort, _hinweis, _zeit, _auftrag, _von, _bis;
    private readonly TextBlock _ganztaegig;
    private readonly Border _kopf;
    private readonly Dictionary<string, string?> _links = new(), _linksVorher = new();
    private readonly IList<Auswahlwert> _orgs;
    private bool _baut;

    /// <param name="zeile">Bestehender Termin; null = neu.</param>
    /// <param name="orgFarben">Org-Name -> Hintergrundfarbe (für die Leiste oben).</param>
    public TerminFenster(string name, DateOnly tag, PlanZeile? zeile, IList<Auswahlwert> orgs, IList<Auswahlwert> gruppen,
                         IList<Auswahlwert> fahrzeuge, IReadOnlyDictionary<string, string> orgFarben,
                         string? vorgabeTaetigkeit = null, string? vorgabeZeit = null, bool nurLesen = false,
                         IList<AusruestungWahl>? geraete = null, ISet<int>? geraeteDran = null, IList<Auswahlwert>? status = null)
    {
        _zeile = zeile;
        _orgs = orgs;
        Title = (zeile == null ? "Neuer Termin – " : "Termin – ") + name;
        Width = 620;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.CanResizeWithGrip;
        MinWidth = 480;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        SetResourceReference(ForegroundProperty, "LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var aussen = new DockPanel();

        // ---- Leiste oben in der Farbe der Org: Person und Tag --------------------
        _kopf = new Border { Padding = new Thickness(18, 10, 18, 10) };
        var kopfText = new StackPanel();
        kopfText.Children.Add(new TextBlock { Text = name, FontSize = 13, FontWeight = FontWeights.SemiBold, Foreground = Brushes.White });
        kopfText.Children.Add(new TextBlock { Text = tag.ToString("dddd, d. MMMM yyyy", De), FontSize = 12, Foreground = Brushes.White, Opacity = 0.85 });
        _kopf.Child = kopfText;
        DockPanel.SetDock(_kopf, Dock.Top);
        aussen.Children.Add(_kopf);

        // ---- Knöpfe unten ----------------------------------------------------
        var knoepfe = new DockPanel { Margin = new Thickness(18, 4, 18, 14), LastChildFill = false };
        Button Knopf(string text, Dock seite, bool betont = false)
        {
            var k = new Button { Content = text, Style = knopfStil, Padding = new Thickness(16, 6, 16, 6), MinWidth = 90,
                                 Margin = new Thickness(seite == Dock.Left ? 0 : 8, 0, seite == Dock.Left ? 8 : 0, 0) };
            if (betont) { k.FontWeight = FontWeights.SemiBold; k.SetResourceReference(BorderBrushProperty, "Akzent"); k.BorderThickness = new Thickness(2); }
            DockPanel.SetDock(k, seite);
            knoepfe.Children.Add(k);
            return k;
        }
        var abbrechen = Knopf("Abbrechen", Dock.Right);
        abbrechen.Click += (_, _) => Close();
        var speichern = Knopf("Speichern", Dock.Right, betont: true);
        speichern.Click += (_, _) => Uebernehmen();
        speichern.IsEnabled = !nurLesen;
        if (zeile != null && !nurLesen)
        {
            var loeschen = Knopf("Löschen", Dock.Left);
            loeschen.Click += (_, _) => { Loeschen = true; Melden(); };
        }
        if (zeile != null)
        {
            var zeigen = Knopf("Im Plan zeigen", Dock.Left);
            zeigen.Click += (_, _) => { ImPlanZeigen = true; Melden(); };
        }
        DockPanel.SetDock(knoepfe, Dock.Bottom);
        aussen.Children.Add(knoepfe);

        // ---- Inhalt ----------------------------------------------------------
        var inhalt = new StackPanel { Margin = new Thickness(18, 14, 18, 8) };

        // Betreff = Tätigkeit, groß wie in Outlook
        _betreff = Textfeld(zeile?.Taetigkeit ?? vorgabeTaetigkeit, 18, mehrzeilig: true);
        _betreff.FontWeight = FontWeights.SemiBold;
        inhalt.Children.Add(MitPlatzhalter(_betreff, "Tätigkeit (Betreff)"));

        var gitter = new Grid { Margin = new Thickness(0, 12, 0, 0) };
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(26) });
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        int reihe = 0;
        void Zeile(string symbol, string beschriftung, FrameworkElement feld)
        {
            gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var s = new TextBlock { Text = symbol, FontSize = 14, VerticalAlignment = VerticalAlignment.Center, Opacity = 0.8 };
            var b = new TextBlock { Text = beschriftung, Margin = new Thickness(0, 0, 12, 0), VerticalAlignment = VerticalAlignment.Center };
            b.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
            feld.Margin = new Thickness(0, 4, 0, 4);
            Grid.SetRow(s, reihe); Grid.SetRow(b, reihe); Grid.SetRow(feld, reihe);
            Grid.SetColumn(b, 1); Grid.SetColumn(feld, 2);
            gitter.Children.Add(s); gitter.Children.Add(b); gitter.Children.Add(feld);
            reihe++;
        }

        // Uhrzeit: von / bis, rechts daneben der Hinweis "ganztägig"
        _zeit = Textfeld(zeile?.Zeit ?? vorgabeZeit, 13);
        _von = Textfeld(null, 14); _von.Width = 70; _von.HorizontalContentAlignment = HorizontalAlignment.Center;
        _bis = Textfeld(null, 14); _bis.Width = 70; _bis.HorizontalContentAlignment = HorizontalAlignment.Center;
        _von.ToolTip = "z. B. 7, 7:30 oder 730"; _bis.ToolTip = "z. B. 12 oder 12:00";
        _ganztaegig = new TextBlock { Margin = new Thickness(12, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center, FontStyle = FontStyles.Italic };
        _ganztaegig.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
        var uhr = new StackPanel { Orientation = Orientation.Horizontal };
        uhr.Children.Add(_von);
        uhr.Children.Add(new TextBlock { Text = "  bis  ", VerticalAlignment = VerticalAlignment.Center });
        uhr.Children.Add(_bis);
        uhr.Children.Add(_ganztaegig);
        Zeile("🕒", "Uhrzeit", uhr);
        _zeit.TextChanged += (_, _) => ZeitInFelder();
        _von.LostKeyboardFocus += (_, _) => FelderInZeit();
        _bis.LostKeyboardFocus += (_, _) => FelderInZeit();
        ZeitInFelder();

        _ort = Textfeld(zeile?.Ort, 13);
        Zeile("📍", "Ort", MitLink(_ort, "Ort", zeile?.OrtLink, knopfStil));

        var orgListe = new List<Auswahlwert> { Leer }; orgListe.AddRange(orgs);
        string? orgJetzt = ErsteZeile(zeile?.Org);
        _org = Liste(orgListe, orgListe.FirstOrDefault(o => o.Id != 0 && string.Equals(o.Text, orgJetzt, StringComparison.OrdinalIgnoreCase)) ?? Leer);
        var gruppenListe = new List<Auswahlwert> { Leer }; gruppenListe.AddRange(gruppen);
        _gruppe = Liste(gruppenListe, gruppenListe.FirstOrDefault(g => g.Id != 0 && g.Id == zeile?.AvMitarbeiterId) ?? Leer);
        var orgUndTeam = new Grid();
        orgUndTeam.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        orgUndTeam.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        orgUndTeam.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.4, GridUnitType.Star) });
        var teamText = new TextBlock { Text = "Team (AV)", Margin = new Thickness(12, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center };
        teamText.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
        Grid.SetColumn(teamText, 1); Grid.SetColumn(_gruppe, 2);
        orgUndTeam.Children.Add(_org); orgUndTeam.Children.Add(teamText); orgUndTeam.Children.Add(_gruppe);
        Zeile("🏷", "Org", orgUndTeam);

        var fzListe = new List<Auswahlwert> { Leer }; fzListe.AddRange(fahrzeuge);
        string? fzJetzt = ErsteZeile(zeile?.Fahrzeug);
        _fahrzeug = Liste(fzListe, fzListe.FirstOrDefault(f => f.Id != 0 && string.Equals(f.Text, fzJetzt, StringComparison.OrdinalIgnoreCase)) ?? Leer);
        // 1.347 (Anwender 05.12.2026): dieselbe Liste wie im Listenmodus: Strich vorne = schon verplant,
        // dickes X = in einer anderen Abteilung verplant, Hintergrund in der Farbe des Standorts, rot = nicht verfügbar
        _fahrzeug.ItemTemplate = PlanSpalte.FahrzeugVorlage;
        _fahrzeug.ItemContainerStyle = PlanSpalte.ListenEintragStil;
        _org.ItemContainerStyle = PlanSpalte.ListenEintragStil;
        Zeile("🚚", "Fahrzeug", _fahrzeug);
        if (geraete != null) Zeile("🔗", "Anhänger/Geräte", GeraeteKnopf(geraete, geraeteDran ?? new HashSet<int>(), knopfStil));

        // 1.347 (Wunsch): Status (Spalte "Erledigt" im Plan): Termin✓, neu planen (Grund) ...
        var statusListe = new List<Auswahlwert> { Leer }; statusListe.AddRange(status ?? new List<Auswahlwert>());
        string? statusJetzt = ErsteZeile(zeile?.Erledigt);
        string? grundJetzt = zeile?.ErledigtTipp;
        // "neu planen" steht in der Liste mit Grund ("neu planen (ausgefallen)"), im Plan nur "neu planen" (Grund im Tipp)
        bool Passt(Auswahlwert w) => PlanerDatenbank.NeuPlanenGrundAus(w.Text) is { } g
            ? grundJetzt?.EndsWith(g, StringComparison.OrdinalIgnoreCase) == true
            : string.Equals(w.Text, statusJetzt, StringComparison.OrdinalIgnoreCase);
        _status = Liste(statusListe, statusListe.FirstOrDefault(w => w.Id != 0 && Passt(w)) ?? Leer);
        _status.ItemContainerStyle = PlanSpalte.ListenEintragStil;
        _statusVorher = _status.SelectedItem as Auswahlwert ?? Leer;
        if (status != null) Zeile("✔", "Status", _status);

        _auftrag = Textfeld(zeile?.Auftrag, 13);
        Zeile("📄", "Auftrag", MitLink(_auftrag, "Auftrag", zeile?.AuftragLink, knopfStil));
        Zeile("✎", "Zeit (Text)", _zeit);
        _zeit.ToolTip = "So steht es im Plan in der Spalte „Zeit“. „von“ und „bis“ schreiben die Uhrzeit hier hinein.";
        inhalt.Children.Add(gitter);

        // Hinweis: großes Feld unten, wie der Notizbereich in Outlook
        _hinweis = Textfeld(zeile?.Hinweis, 13, mehrzeilig: true);
        _hinweis.MinHeight = 110;
        _hinweis.MaxHeight = 400;
        var hinweisRahmen = MitPlatzhalter(_hinweis, "Hinweis");
        hinweisRahmen.Margin = new Thickness(0, 12, 0, 0);
        inhalt.Children.Add(hinweisRahmen);

        aussen.Children.Add(inhalt);
        Content = aussen;

        _org.SelectionChanged += (_, _) => KopfFaerben(orgFarben);
        KopfFaerben(orgFarben);
        if (nurLesen) foreach (var t in new[] { _betreff, _ort, _hinweis, _zeit, _auftrag, _von, _bis }) t.IsReadOnly = true;
        if (nurLesen) { _org.IsEnabled = _gruppe.IsEnabled = _fahrzeug.IsEnabled = _status.IsEnabled = false; }

        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { Close(); e.Handled = true; }
            // Strg + Enter oder Strg + S = Speichern (Enter allein gibt im Betreff/Hinweis eine neue Zeile)
            else if (!nurLesen && Keyboard.Modifiers == ModifierKeys.Control && e.Key is Key.Enter or Key.S) { Uebernehmen(); e.Handled = true; }
            else if (!nurLesen && e.Key == Key.Enter && Keyboard.FocusedElement is TextBox { AcceptsReturn: false }) { Uebernehmen(); e.Handled = true; }
        };
        Loaded += (_, _) =>
        {
            _betreff.Focus();
            _betreff.CaretIndex = _betreff.Text.Length;
        };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    // ---- Bausteine -----------------------------------------------------------

    private static TextBox Textfeld(string? text, double groesse, bool mehrzeilig = false) => new()
    {
        Text = text ?? "", FontSize = groesse, Padding = new Thickness(5, 3, 5, 3),
        AcceptsReturn = mehrzeilig, TextWrapping = mehrzeilig ? TextWrapping.Wrap : TextWrapping.NoWrap,
        VerticalScrollBarVisibility = ScrollBarVisibility.Auto, MaxHeight = mehrzeilig ? 160 : double.PositiveInfinity
    };

    /// <summary>Anhänger/Geräte, die beim Speichern an- oder abgehängt werden (1.345).</summary>
    public List<(AusruestungWahl A, bool Dran)> GeraeteAenderungen { get; } = new();

    /// <summary>
    /// Knopf mit den angehängten Geräten; Klick = Liste zum Anhaken (bleibt offen, mehrere auf einmal).
    /// Gespeichert wird erst mit "Speichern", zusammen mit dem Termin.
    /// </summary>
    private Button GeraeteKnopf(IList<AusruestungWahl> geraete, ISet<int> dranVorher, Style knopfStil)
    {
        var dran = new HashSet<int>(dranVorher);
        var knopf = new Button { Style = knopfStil, HorizontalContentAlignment = HorizontalAlignment.Left, Padding = new Thickness(8, 3, 8, 3) };
        void Beschriften()
        {
            var namen = geraete.Where(a => dran.Contains(a.Id)).Select(a => a.Bezeichnung).ToList();
            knopf.Content = (namen.Count == 0 ? "keine" : string.Join(", ", namen)) + "   ▾";
        }
        Beschriften();
        knopf.Click += (_, _) =>
        {
            var menue = new ContextMenu { PlacementTarget = knopf, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom };
            if (geraete.Count == 0) menue.Items.Add(new MenuItem { Header = "Noch keine Anhänger/Geräte angelegt", IsEnabled = false });
            string? letzteArt = null;
            foreach (var a in geraete.Where(a => !a.Fremd))
            {
                if (letzteArt != null && a.Art != letzteArt) menue.Items.Add(new Separator());
                letzteArt = a.Art;
                var hinweise = new List<string>();
                if (a.FremdBei != null) hinweise.Add("✖ in anderer Abteilung bei " + a.FremdBei);
                if (a.SchonBei != null) hinweise.Add("schon bei " + a.SchonBei);
                if (a.PasstNicht) hinweise.Add("passt nicht an jedes Fahrzeug");
                if (!a.Verfuegbar) hinweise.Add("nicht verfügbar");
                var punkt = new MenuItem
                {
                    Header = a.Bezeichnung + (hinweise.Count > 0 ? "   (" + string.Join(", ", hinweise) + ")" : ""),
                    IsCheckable = true, IsChecked = dran.Contains(a.Id), StaysOpenOnClick = true, ToolTip = a.Art
                };
                if (hinweise.Count > 0) punkt.Foreground = new SolidColorBrush(Color.FromRgb(0xC0, 0x00, 0x00));
                punkt.Click += (_, _) =>
                {
                    if (punkt.IsChecked) dran.Add(a.Id); else dran.Remove(a.Id);
                    GeraeteAenderungen.Clear();
                    foreach (var g in geraete)
                        if (dran.Contains(g.Id) != dranVorher.Contains(g.Id)) GeraeteAenderungen.Add((g, dran.Contains(g.Id)));
                    Beschriften();
                };
                menue.Items.Add(punkt);
            }
            menue.IsOpen = true;
        };
        return knopf;
    }

    private static ComboBox Liste(List<Auswahlwert> eintraege, Auswahlwert gewaehlt) => new()
    {
        ItemsSource = eintraege, SelectedItem = gewaehlt, FontSize = 13, IsEditable = false, Padding = new Thickness(5, 3, 5, 3)
    };

    /// <summary>Grauer Platzhalter-Text im leeren Feld ("Tätigkeit (Betreff)").</summary>
    private static Grid MitPlatzhalter(TextBox feld, string platzhalter)
    {
        var g = new Grid();
        var p = new TextBlock { Text = platzhalter, FontSize = feld.FontSize, Margin = new Thickness(8, 4, 0, 0), IsHitTestVisible = false, Opacity = 0.5,
                                FontStyle = FontStyles.Italic, Foreground = Brushes.Gray };
        void Zeigen() => p.Visibility = feld.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
        feld.TextChanged += (_, _) => Zeigen();
        Zeigen();
        g.Children.Add(feld);
        g.Children.Add(p);
        return g;
    }

    /// <summary>Feld mit Knopf 🔗 dahinter (Link wie Strg + K im Plan).</summary>
    private FrameworkElement MitLink(TextBox feld, string name, string? link, Style knopfStil)
    {
        _links[name] = _linksVorher[name] = link;
        var knopf = new Button { Content = "🔗", Style = knopfStil, Padding = new Thickness(8, 2, 8, 2), Margin = new Thickness(6, 0, 0, 0),
                                 ToolTip = name == "Ort" ? "Link bearbeiten (Google Maps, Koordinaten)" : "Link bearbeiten (SharePoint-Ordner)" };
        void Beschriften() => knopf.FontWeight = string.IsNullOrEmpty(_links[name]) ? FontWeights.Normal : FontWeights.Bold;
        Beschriften();
        knopf.Click += (_, _) =>
        {
            var lf = new LinkFenster(name, feld.Text, _links[name], name == "Ort") { Owner = this };
            if (lf.ShowDialog() != true) return;
            _links[name] = lf.Link;
            feld.Text = lf.Text ?? "";
            Beschriften();
        };
        var d = new DockPanel();
        DockPanel.SetDock(knopf, Dock.Right);
        d.Children.Add(knopf);
        d.Children.Add(feld);
        return d;
    }

    private void KopfFaerben(IReadOnlyDictionary<string, string> orgFarben)
    {
        string? org = (_org.SelectedItem as Auswahlwert)?.Text;
        if (org != null && orgFarben.TryGetValue(org, out var hex) && Farbumwandler.Pinsel(hex) is Brush b)
        {
            _kopf.Background = b;
            // Schrift schwarz oder weiß, je nachdem, was auf der Org-Farbe besser lesbar ist
            var c = (b as SolidColorBrush)?.Color ?? Colors.Gray;
            var schrift = 0.299 * c.R + 0.587 * c.G + 0.114 * c.B > 150 ? Brushes.Black : Brushes.White;
            if (_kopf.Child is Panel p) foreach (var t in p.Children.OfType<TextBlock>()) t.Foreground = schrift;
        }
        else
        {
            _kopf.SetResourceReference(Border.BackgroundProperty, "KopfHintergrund");
            if (_kopf.Child is Panel p) foreach (var t in p.Children.OfType<TextBlock>()) t.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchrift");
        }
    }

    // ---- Uhrzeit <-> Zeit-Text ------------------------------------------------

    private void ZeitInFelder()
    {
        if (_baut) return;
        _baut = true;
        var sp = Zeittext.Erkennen(_zeit.Text);
        _von.Text = sp == null ? "" : Zeittext.Format(sp.Value.Von);
        _bis.Text = sp == null ? "" : Zeittext.Format(sp.Value.Bis);
        _ganztaegig.Text = sp == null ? "ganztägig" : "";
        _baut = false;
    }

    private void FelderInZeit()
    {
        if (_baut) return;
        _baut = true;
        var a = Zeittext.Uhrzeit(_von.Text);
        var b = Zeittext.Uhrzeit(_bis.Text);
        if (_von.Text.Trim().Length == 0 && _bis.Text.Trim().Length == 0)
        {
            _zeit.Text = Zeittext.Entfernen(_zeit.Text);
            _ganztaegig.Text = "ganztägig";
        }
        else if (a is TimeSpan von)
        {
            var bis = b is TimeSpan e && e > von ? e : von + TimeSpan.FromHours(1);
            _zeit.Text = Zeittext.Ersetzen(_zeit.Text, von, bis);
            _von.Text = Zeittext.Format(von);
            _bis.Text = Zeittext.Format(bis);
            _ganztaegig.Text = "";
        }
        else _ganztaegig.Text = "„von“ nicht lesbar";
        _baut = false;
    }

    // ---- Speichern ---------------------------------------------------------------

    private static string? ErsteZeile(string? text) => text?.Split('\n')[0].Trim();

    private void Melden()
    {
        Fertig?.Invoke(this);
        Close();
    }

    private void Uebernehmen()
    {
        FelderInZeit();   // gerade in "von"/"bis" getippt, ohne das Feld zu verlassen
        bool neu = _zeile == null;
        void Auswahl(ComboBox liste, string spalte, string? vorher, Func<Auswahlwert, bool> gleich)
        {
            var w = liste.SelectedItem as Auswahlwert ?? Leer;
            bool warLeer = string.IsNullOrWhiteSpace(vorher);
            if (w.Id == 0 ? (!neu && !warLeer) : (neu || !gleich(w))) Werte.Add((spalte, w.Id == 0 ? null : w.Id));
        }
        Auswahl(_org, "org_id", ErsteZeile(_zeile?.Org), w => string.Equals(w.Text, ErsteZeile(_zeile?.Org), StringComparison.OrdinalIgnoreCase));
        Auswahl(_gruppe, "av_mitarbeiter_id", _zeile?.AvMitarbeiterId?.ToString(), w => w.Id == _zeile?.AvMitarbeiterId);
        Auswahl(_fahrzeug, "fahrzeug_id", ErsteZeile(_zeile?.Fahrzeug), w => string.Equals(w.Text, ErsteZeile(_zeile?.Fahrzeug), StringComparison.OrdinalIgnoreCase));
        // Status: nur wenn anders gewählt als beim Öffnen; "neu planen (Grund)" schreibt den Grund mit (wie im Plan)
        if (_status.SelectedItem is Auswahlwert st && st.Id != _statusVorher.Id)
        {
            Werte.Add(("status_id", st.Id == 0 ? null : st.Id));
            if (st.Id != 0 && PlanerDatenbank.NeuPlanenGrundAus(st.Text) is { } grund) Werte.Add(("neu_planen_grund", grund));
        }

        foreach (var (feld, t, vorher) in new[]
                 {
                     ("Taetigkeit", _betreff, _zeile?.Taetigkeit), ("Ort", _ort, _zeile?.Ort), ("Hinweis", _hinweis, _zeile?.Hinweis),
                     ("Zeit", _zeit, _zeile?.Zeit), ("Auftrag", _auftrag, _zeile?.Auftrag)
                 })
        {
            string jetzt = t.Text.TrimEnd();
            if (feld == "Auftrag" && Auftragssuche.IstLink(jetzt))
            {
                _links["Auftrag"] = jetzt.Trim();
                jetzt = Auftragssuche.NummerAusLink(jetzt) ?? jetzt;
            }
            if (jetzt != (vorher ?? "")) Werte.Add((PlanerDatenbank.Spalten[feld], jetzt.Length == 0 ? null : jetzt));
            if (feld is "Ort" or "Auftrag")
            {
                string linkSpalte = feld == "Ort" ? "ort_link" : "auftrag_link";
                string? link = jetzt.Length == 0 ? null : _links[feld];
                if (link != _linksVorher[feld]) Werte.Add((linkSpalte, link));
            }
        }
        Melden();
    }
}
