// =====================================================================
//  SkillTreeFenster.cs – "Skill Tree" einer Person (wie im alten Planer)
// =====================================================================
//  Doppelklick auf die Spalte ID (oder Strg + Doppelklick bzw. Rechtsklick
//  auf den Namen) öffnet dieses kleine Fenster:
//    * oben, was man nur ansieht: Standort, Rollen, QS-Nummer, Kennung,
//      Eintritt/Austritt und die Zähler (je Zähler-Art der Orgs, Dienste)
//      (aus der Historie gerechnet, wie im Datenbankmodell beschlossen)
//    * darunter, was man hier ändern kann (Recht 'stammdaten'):
//      Führerschein, primäre Fahrzeuge, Qualifikationen mit Stufe
//    * "Alles bearbeiten …" öffnet das Stammdatenfenster bei der Person
//  Ansehen dürfen alle (Recht 'lesen': "Skill Tree ansehen").
//
//  VBA-Vergleich: UserForm SkillTree mit ListBox (Überschrift | Wert) und
//  dem Knopf "… ändern"; hier gleich alles auf einen Blick.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class SkillTreeFenster : Window
{
    private readonly bool _darfAendern;
    private readonly Brush _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
    private readonly Brush _leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
    private readonly Style _knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

    /// <summary>true = es wurde etwas gespeichert (der Planer lädt dann neu).</summary>
    public bool Geaendert { get; private set; }

    /// <summary>
    /// true = im Fenster wurde etwas angeklickt/eingetippt, aber noch nicht gespeichert.
    /// Dann schließt ein Klick in den Planer den Skill Tree NICHT (sonst wäre die Eingabe weg).
    /// </summary>
    public bool Bearbeitet { get; private set; }

    /// <summary>true = "Alles bearbeiten …" gedrückt: der Planer öffnet danach das Stammdatenfenster.</summary>
    public bool AllesBearbeiten { get; private set; }

    public SkillTreeFenster(PlanerDatenbank db, Window besitzer, int mitarbeiterId, DateOnly heute, bool darfAendern, bool wunschZeigen = false)
    {
        _darfAendern = darfAendern && !db.NurLesen;

        var person = db.LadeMitarbeiterStamm().First(m => m.Id == mitarbeiterId);
        Title = "Skill Tree: " + person.Anzeigename + (person.Vorname != null || person.Nachname != null
                    ? $" ({person.Vorname} {person.Nachname})".Replace("( ", "(").Replace(" )", ")") : "");
        Owner = besitzer;
        Width = 640;
        SizeToContent = SizeToContent.Height;
        MaxHeight = SystemParameters.WorkArea.Height - 40;
        ResizeMode = ResizeMode.CanResizeWithGrip;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);

        var stapel = new StackPanel { Margin = new Thickness(18, 14, 18, 14) };

        // ---- Nur ansehen -------------------------------------------------
        var zaehler = Versuch(() => db.LadeZaehler(mitarbeiterId)) ?? new();
        var info = new Grid();
        info.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(150) });
        info.ColumnDefinitions.Add(new ColumnDefinition());
        void Info(string text, string? wert)
        {
            int nr = info.RowDefinitions.Count;
            info.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var a = new TextBlock { Text = text, Foreground = _leise, FontSize = 13, Margin = new Thickness(0, 2, 8, 2) };
            var b = new TextBlock { Text = string.IsNullOrWhiteSpace(wert) ? "–" : wert, Foreground = _schrift, FontSize = 13,
                                    Margin = new Thickness(0, 2, 0, 2), TextWrapping = TextWrapping.Wrap };
            Grid.SetRow(a, nr); Grid.SetRow(b, nr); Grid.SetColumn(b, 1);
            info.Children.Add(a); info.Children.Add(b);
        }
        Info("Standort heute", person.Standort);
        Info("Rollen heute", person.Rollen);
        Info("QS-Nummer (ID)", person.QsNummer);
        Info("Windows-Kennung", person.WindowsUser);
        Info("Im Betrieb", (person.Eintritt is { } v ? "seit " + Datumshilfe.Anzeige(v) : "") +
                           (person.Austritt is { } b2 ? "  bis " + Datumshilfe.Anzeige(b2) : person.Eintritt == null ? "unbefristet" : ""));
        // Je Zähler-Art der Orgs eine Zeile (z. B. Sonderdienst und Team-Quali), auch wenn die Person 0 Tage hat
        var arten = Versuch(() => db.LadeZaehlerArten()) ?? new();
        foreach (var art in zaehler.Keys.Where(k => k != "Bereitschaft" && k != "" && !arten.Contains(k)).OrderBy(k => k)) arten.Add(art);
        foreach (var art in arten)
            Info(art + "-Zähler", zaehler.GetValueOrDefault(art).ToString() + " Tage");
        Info(Erweiterungen.Dienst.Mehrzahl, zaehler.GetValueOrDefault("Bereitschaft").ToString() + " Tage");
        // 1.525: Wunschfaktor der fairen Verteilung als Text (nur eingeschaltete Arten, Regeln 1.6)
        if (wunschZeigen)
            foreach (var (name, faktor, springer) in Versuch(() => db.LadeVerteilungsWunsch(mitarbeiterId, heute)) ?? new())
                Info(name + "-Wunsch", springer ? "Springer – nur wenn sonst niemand kann" : VerteilungsMitglied.WunschText(faktor));
        if (!string.IsNullOrWhiteSpace(person.Bemerkung)) Info("Bemerkung", person.Bemerkung);
        stapel.Children.Add(info);

        // ---- Führerschein und primäre Fahrzeuge --------------------------
        stapel.Children.Add(Ueberschrift("Führerschein und Fahrzeuge"));
        var klassen = new List<string> { "–" };
        klassen.AddRange(Versuch(() => db.LadeFuehrerscheinklassen()) ?? new());
        var fuehrerschein = new ComboBox { ItemsSource = klassen, FontSize = 13, Width = 100, HorizontalAlignment = HorizontalAlignment.Left,
                                           SelectedItem = person.Fuehrerschein ?? "–", IsEnabled = _darfAendern };
        stapel.Children.Add(Zeile("Führerschein", fuehrerschein));

        var fahrzeugListe = new WrapPanel();
        var alleFahrzeuge = (Versuch(() => db.LadeFahrzeugAuswahl()) ?? new()).Select(f => new Stammwahl(f.Id, f.Text)).ToList();
        var dazu = new ComboBox { FontSize = 13, Width = 260, HorizontalAlignment = HorizontalAlignment.Left, IsEnabled = _darfAendern,
                                  ToolTip = "Fahrzeug wählen: diese Person wird dort primärer Fahrer (ein Fahrer darf mehrere Fahrzeuge haben)" };
        void FahrzeugeFuellen()
        {
            fahrzeugListe.Children.Clear();
            var meine = Versuch(() => db.LadePrimaereFahrzeuge(mitarbeiterId)) ?? new();
            if (meine.Count == 0) fahrzeugListe.Children.Add(new TextBlock { Text = "keins", Foreground = _leise, FontSize = 13, Margin = new Thickness(0, 3, 0, 3) });
            foreach (var f in meine)
            {
                var weg = new Button { Content = "✕", Style = _knopfStil, Padding = new Thickness(6, 0, 6, 0), Margin = new Thickness(6, 0, 0, 0),
                                       ToolTip = "Nicht mehr primärer Fahrer", IsEnabled = _darfAendern };
                weg.Click += (_, _) => { if (Speichern(() => db.PrimaererFahrerSetzen(f.Id, null))) FahrzeugeFuellen(); };
                var teil = new Border
                {
                    BorderBrush = (Brush)Application.Current.FindResource("KnopfRand"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(3),
                    Padding = new Thickness(6, 2, 2, 2), Margin = new Thickness(0, 2, 6, 2),
                    Child = new StackPanel { Orientation = Orientation.Horizontal, Children = { new TextBlock { Text = f.Text, Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center }, weg } }
                };
                fahrzeugListe.Children.Add(teil);
            }
            dazu.ItemsSource = alleFahrzeuge.Where(a => meine.All(m => m.Id != a.Id)).ToList();
            dazu.SelectedItem = null;
        }
        dazu.SelectionChanged += (_, _) =>
        {
            if (dazu.SelectedItem is not Stammwahl f) return;
            if (Speichern(() => db.PrimaererFahrerSetzen(f.Id, mitarbeiterId))) FahrzeugeFuellen();
        };
        FahrzeugeFuellen();
        stapel.Children.Add(Zeile("Primäres Fahrzeug", fahrzeugListe));
        stapel.Children.Add(Zeile("Fahrzeug dazu", dazu));

        // ---- Qualifikationen ---------------------------------------------
        stapel.Children.Add(Ueberschrift("Qualifikationen"));
        var vorhanden = Versuch(() => db.LadeMitarbeiterQualifikationen(mitarbeiterId)) ?? new();
        var haken = new Dictionary<int, (CheckBox Haken, TextBox Stufe)>();
        var gitter = new UniformGrid { Columns = 2 };
        foreach (var q in Versuch(() => db.LadeQualifikationWahl()) ?? new())
        {
            var h = new CheckBox { Content = q.Text, IsChecked = vorhanden.ContainsKey(q.Id), Foreground = _schrift, FontSize = 13,
                                   VerticalAlignment = VerticalAlignment.Center, IsEnabled = _darfAendern, Margin = new Thickness(0, 2, 6, 2) };
            var stufe = new TextBox { Text = vorhanden.GetValueOrDefault(q.Id) ?? "", Width = 100, FontSize = 12, MaxLength = 100,
                                      IsEnabled = _darfAendern && h.IsChecked == true, ToolTip = "Stufe (freiwillig), z. B. „mittel“" };
            h.Click += (_, _) => stufe.IsEnabled = h.IsChecked == true;
            var zeile = new DockPanel { Margin = new Thickness(0, 0, 12, 0) };
            DockPanel.SetDock(stufe, Dock.Right);
            zeile.Children.Add(stufe);
            zeile.Children.Add(h);
            haken[q.Id] = (h, stufe);
            gitter.Children.Add(zeile);
        }
        stapel.Children.Add(new ScrollViewer { Content = gitter, MaxHeight = 330, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });

        if (!_darfAendern)
            stapel.Children.Add(new TextBlock { Text = "Nur ansehen: ändern dürfen Steuerer (Recht „Grunddaten“).", Foreground = _leise,
                                                FontSize = 12, Margin = new Thickness(0, 10, 0, 0) });

        // ---- Knöpfe -------------------------------------------------------
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        Button Knopf(string text, Action aktion, bool an = true)
        {
            var k = new Button { Content = text, Style = _knopfStil, Margin = new Thickness(8, 0, 0, 0), IsEnabled = an };
            Knoepfe.Normal(k);
            k.Click += (_, _) => aktion();
            knoepfe.Children.Add(k);
            return k;
        }
        Knopf("Alles bearbeiten …", () => { AllesBearbeiten = true; Close(); }, _darfAendern)
            .ToolTip = "Grunddaten bei dieser Person öffnen (Name, Standort, Rollen, Austritt …)";
        var speichern = Knopf("Speichern", () =>
        {
            bool ok = Speichern(() =>
            {
                string? fs = fuehrerschein.SelectedItem as string is { } t && t != "–" ? t : null;
                if (fs != person.Fuehrerschein) db.MitarbeiterAendern(person with { Fuehrerschein = fs });
                db.QualifikationenSetzen(mitarbeiterId, haken.Where(p => p.Value.Haken.IsChecked == true)
                    .ToDictionary(p => p.Key, p => string.IsNullOrWhiteSpace(p.Value.Stufe.Text) ? null : p.Value.Stufe.Text.Trim()));
            });
            if (ok) Close();
        }, _darfAendern);
        speichern.IsDefault = true;
        Knoepfe.Haupt(speichern);
        // Eingaben merken (erst nach dem Aufbau, das Füllen selbst zählt nicht)
        Loaded += (_, _) =>
        {
            fuehrerschein.SelectionChanged += (_, _) => Bearbeitet = true;
            foreach (var (h, stufe) in haken.Values)
            {
                h.Click += (_, _) => Bearbeitet = true;
                stufe.TextChanged += (_, _) => Bearbeitet = true;
            }
        };
        Knopf("Schließen", Close).IsCancel = true;
        stapel.Children.Add(knoepfe);

        Content = new ScrollViewer { Content = stapel, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
    }

    private FrameworkElement Zeile(string text, FrameworkElement feld)
    {
        var zeile = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
        var label = new TextBlock { Text = text, Width = 150, Foreground = _leise, FontSize = 13, VerticalAlignment = VerticalAlignment.Center };
        DockPanel.SetDock(label, Dock.Left);
        zeile.Children.Add(label);
        zeile.Children.Add(feld);
        return zeile;
    }

    private TextBlock Ueberschrift(string text) => new()
    {
        Text = text, Foreground = _schrift, FontSize = 15, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 14, 0, 6)
    };

    private static T? Versuch<T>(Func<T> lesen) where T : class
    {
        try { return lesen(); } catch { return null; }
    }

    private bool Speichern(Action arbeit)
    {
        try { arbeit(); Geaendert = true; return true; }
        catch (Exception f)
        {
            Meldung.Show(this, f is InvalidOperationException ? Fehlerprotokoll.Verstaendlich(f) : "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                         "Skill Tree", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }
    }
}
