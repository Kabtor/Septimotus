// =====================================================================
//  SichtEintragFenster.cs – einen Eintrag in einer Sicht bearbeiten (1.152)
// =====================================================================
//  Wunsch 29.11.2026: "Eine Planung in Horizontal und Personen-Woche
//  wäre cool". In den Sichten gibt es keine Tabellenzellen zum Reintippen,
//  darum öffnet ein Doppelklick dieses kleine Fenster mit allen Feldern
//  des Eintrags (Org, Team/AV, Fahrzeug, Tätigkeit, Ort, Hinweis, Zeit,
//  Auftrag). Bei einem neuen Eintrag (Horizontal) wählt man oben zuerst
//  die Person aus.
//  Gespeichert wird nur, was sich geändert hat, über dasselbe Speichern
//  wie im Plan (mit Strg + Z, Fahrzeug-Warnungen usw.).
//  VBA-Vergleich: ein UserForm mit Kombinationsfeldern und Textfeldern.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class SichtEintragFenster : Window
{
    /// <summary>Was nach "Speichern" geschrieben werden soll (nur Geändertes, Spalten der Tabelle einsatz).</summary>
    public List<(string Spalte, object? Wert)> Werte { get; } = new();

    /// <summary>Bei neuem Eintrag: die gewählte Person (ihre leere Zeile am Tag).</summary>
    public PlanZeile? Person { get; private set; }

    /// <summary>Knopf "Löschen" gedrückt.</summary>
    public bool Loeschen { get; private set; }

    /// <summary>Knopf "Im Plan zeigen" gedrückt.</summary>
    public bool ImPlanZeigen { get; private set; }

    private readonly PlanZeile? _zeile;
    private readonly ComboBox? _person;
    private readonly ComboBox _org, _gruppe, _fahrzeug;
    private readonly Dictionary<string, TextBox> _texte = new();
    /// <summary>1.154: Links hinter Ort und Auftrag (wie Strg + K im Plan); Schlüssel "Ort"/"Auftrag".</summary>
    private readonly Dictionary<string, string?> _links = new();
    private readonly Dictionary<string, string?> _linksVorher = new();
    private static readonly Auswahlwert Leer = new(0, "");

    /// <param name="zeile">Bestehender Eintrag; null = neu (dann muss personen gefüllt sein).</param>
    /// <param name="personen">Bei neuem Eintrag: wer an dem Tag noch frei ist.</param>
    /// <param name="vorgabeOrg">Bei neuem Eintrag: z. B. "Mitarbeit" oder "Team".</param>
    /// <param name="vorgabeAv">Bei neuem Eintrag im Team: der AV.</param>
    public SichtEintragFenster(string titel, PlanZeile? zeile, IList<PlanZeile>? personen,
                               IList<Auswahlwert> orgs, IList<Auswahlwert> gruppen, IList<Auswahlwert> fahrzeuge,
                               string? vorgabeOrg = null, int? vorgabeAv = null, string? vorgabeTaetigkeit = null)
    {
        _zeile = zeile;
        Title = titel;
        Width = 560;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var gitter = new Grid { Margin = new Thickness(14) };
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        int reihe = 0;
        void Zeile(string beschriftung, FrameworkElement feld)
        {
            gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var b = new TextBlock { Text = beschriftung, Foreground = schrift, Margin = new Thickness(0, 4, 10, 4), VerticalAlignment = VerticalAlignment.Center };
            Grid.SetRow(b, reihe); Grid.SetRow(feld, reihe); Grid.SetColumn(feld, 1);
            feld.Margin = new Thickness(0, 3, 0, 3);
            gitter.Children.Add(b); gitter.Children.Add(feld);
            reihe++;
        }
        ComboBox Liste(IEnumerable<object> eintraege, object? gewaehlt) => new()
        {
            ItemsSource = eintraege.ToList(), SelectedItem = gewaehlt, FontSize = 13, IsEditable = false
        };

        if (zeile == null && personen != null)
        {
            _person = new ComboBox { ItemsSource = personen, DisplayMemberPath = nameof(PlanZeile.Name), FontSize = 13 };
            if (personen.Count == 1) _person.SelectedIndex = 0;
            Zeile("Person", _person);
        }

        string? orgJetzt = zeile != null ? ErsteZeile(zeile.Org) : vorgabeOrg;
        var orgListe = new List<Auswahlwert> { Leer }; orgListe.AddRange(orgs);
        _org = Liste(orgListe, orgListe.FirstOrDefault(o => o.Id != 0 && string.Equals(o.Text, orgJetzt, StringComparison.OrdinalIgnoreCase)) ?? Leer);
        Zeile("Org", _org);

        int? avJetzt = zeile != null ? zeile.AvMitarbeiterId : vorgabeAv;
        var gruppenListe = new List<Auswahlwert> { Leer }; gruppenListe.AddRange(gruppen);
        _gruppe = Liste(gruppenListe, gruppenListe.FirstOrDefault(g => g.Id != 0 && g.Id == avJetzt) ?? Leer);
        Zeile("Team (AV)", _gruppe);

        string? fzJetzt = ErsteZeile(zeile?.Fahrzeug);
        var fzListe = new List<Auswahlwert> { Leer }; fzListe.AddRange(fahrzeuge);
        _fahrzeug = Liste(fzListe, fzListe.FirstOrDefault(f => f.Id != 0 && string.Equals(f.Text, fzJetzt, StringComparison.OrdinalIgnoreCase)) ?? Leer);
        Zeile("Fahrzeug", _fahrzeug);

        foreach (var (feld, name, mehrzeilig) in new[]
                 { ("Taetigkeit", "Tätigkeit", true), ("Ort", "Ort", false), ("Hinweis", "Hinweis", true), ("Zeit", "Zeit", false), ("Auftrag", "Auftrag", false) })
        {
            var t = new TextBox
            {
                // 1.292: Me-Planer: am Tag getippter Text steht schon in "Tätigkeit"
                Text = Feld(zeile, feld) ?? (feld == "Taetigkeit" ? vorgabeTaetigkeit : null) ?? "", FontSize = 13, Padding = new Thickness(3),
                AcceptsReturn = mehrzeilig, TextWrapping = mehrzeilig ? TextWrapping.Wrap : TextWrapping.NoWrap,
                MinHeight = mehrzeilig ? 44 : 0, MaxHeight = 120, VerticalScrollBarVisibility = ScrollBarVisibility.Auto
            };
            _texte[feld] = t;
            if (feld is "Ort" or "Auftrag")
            {
                // 1.154: Link wie im Plan (Strg + K): Knopf 🔗 daneben öffnet das Link-Fenster
                string? link = feld == "Ort" ? zeile?.OrtLink : zeile?.AuftragLink;
                _links[feld] = _linksVorher[feld] = link;
                var knopf = new Button { Content = "🔗", Style = knopfStil, Padding = new Thickness(8, 2, 8, 2), Margin = new Thickness(6, 0, 0, 0),
                                         ToolTip = feld == "Ort" ? "Link bearbeiten (Google Maps, Koordinaten)" : "Link bearbeiten (SharePoint-Ordner)" };
                void Beschriften() => knopf.FontWeight = string.IsNullOrEmpty(_links[feld]) ? FontWeights.Normal : FontWeights.Bold;
                Beschriften();
                string f = feld;
                knopf.Click += (_, _) =>
                {
                    var lf = new LinkFenster(name, t.Text, _links[f], f == "Ort") { Owner = this };
                    if (lf.ShowDialog() != true) return;
                    _links[f] = lf.Link;
                    t.Text = lf.Text ?? "";
                    Beschriften();
                };
                var reihe2 = new DockPanel();
                DockPanel.SetDock(knopf, Dock.Right);
                reihe2.Children.Add(knopf);
                reihe2.Children.Add(t);
                Zeile(name, reihe2);
            }
            else Zeile(name, t);
        }

        // Knöpfe: links Löschen / Im Plan zeigen, rechts Speichern / Abbrechen
        var knoepfe = new DockPanel { Margin = new Thickness(0, 12, 0, 0), LastChildFill = false };
        Button Knopf(string text, Dock seite)
        {
            var k = new Button { Content = text, Style = knopfStil, Margin = new Thickness(seite == Dock.Left ? 0 : 8, 0, seite == Dock.Left ? 8 : 0, 0) };
            Knoepfe.Normal(k);
            DockPanel.SetDock(k, seite);
            knoepfe.Children.Add(k);
            return k;
        }
        var abbrechen = Knopf("Abbrechen", Dock.Right);
        abbrechen.IsCancel = true;
        var speichern = Knopf("Speichern", Dock.Right);
        speichern.IsDefault = true;
        Knoepfe.Haupt(speichern);
        speichern.Click += (_, _) => Uebernehmen();
        if (zeile != null)
        {
            var loeschen = Knopf("Löschen", Dock.Left);
            loeschen.Click += (_, _) => { Loeschen = true; DialogResult = true; };
            var zeigen = Knopf("Im Plan zeigen", Dock.Left);
            zeigen.Click += (_, _) => { ImPlanZeigen = true; DialogResult = true; };
        }
        gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        Grid.SetRow(knoepfe, reihe); Grid.SetColumnSpan(knoepfe, 2);
        gitter.Children.Add(knoepfe);
        Content = gitter;

        Loaded += (_, _) => { if (_person is { SelectedItem: null }) _person.Focus(); else _texte["Taetigkeit"].Focus(); };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    private static string? ErsteZeile(string? text) => text?.Split('\n')[0].Trim();

    private static string? Feld(PlanZeile? z, string feld) => z == null ? null : feld switch
    {
        "Taetigkeit" => z.Taetigkeit, "Ort" => z.Ort, "Hinweis" => z.Hinweis, "Zeit" => z.Zeit, "Auftrag" => z.Auftrag, _ => null
    };

    private void Uebernehmen()
    {
        if (_person != null)
        {
            if (_person.SelectedItem is not PlanZeile p)
            {
                Meldung.Show(this, "Bitte zuerst die Person auswählen.", "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            Person = p;
        }
        bool neu = _zeile == null;
        // Auswahlfelder: geändert (oder bei neuem Eintrag gesetzt)?
        void Auswahl(ComboBox liste, string spalte, string? vorher, Func<Auswahlwert, bool> gleich)
        {
            var w = liste.SelectedItem as Auswahlwert ?? Leer;
            bool warLeer = string.IsNullOrWhiteSpace(vorher);
            if (w.Id == 0 ? (!neu && !warLeer) : (neu || !gleich(w))) Werte.Add((spalte, w.Id == 0 ? null : w.Id));
        }
        Auswahl(_org, "org_id", ErsteZeile(_zeile?.Org), w => string.Equals(w.Text, ErsteZeile(_zeile?.Org), StringComparison.OrdinalIgnoreCase));
        Auswahl(_gruppe, "av_mitarbeiter_id", _zeile?.AvMitarbeiterId?.ToString(), w => w.Id == _zeile?.AvMitarbeiterId);
        Auswahl(_fahrzeug, "fahrzeug_id", ErsteZeile(_zeile?.Fahrzeug), w => string.Equals(w.Text, ErsteZeile(_zeile?.Fahrzeug), StringComparison.OrdinalIgnoreCase));

        foreach (var (feld, t) in _texte)
        {
            string jetzt = t.Text.TrimEnd();
            // 1.154: Link in "Auftrag" getippt/eingefügt: wie im Plan Nummer als Text, Link dahinter
            if (feld == "Auftrag" && Auftragssuche.IstLink(jetzt))
            {
                _links["Auftrag"] = jetzt.Trim();
                jetzt = Auftragssuche.NummerAusLink(jetzt) ?? jetzt;
            }
            if (jetzt != (Feld(_zeile, feld) ?? "")) Werte.Add((PlanerDatenbank.Spalten[feld], jetzt.Length == 0 ? null : jetzt));
            if (feld is "Ort" or "Auftrag")
            {
                string linkSpalte = feld == "Ort" ? "ort_link" : "auftrag_link";
                // Text ganz gelöscht: Link dahinter auch weg (wie im Plan)
                string? link = jetzt.Length == 0 ? null : _links[feld];
                if (link != _linksVorher[feld]) Werte.Add((linkSpalte, link));
            }
        }
        DialogResult = true;
    }
}
