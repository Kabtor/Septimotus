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
    // 1.371 (Wunsch 05.12.2026): Knopf "Tag": im My-Planer die Tagesansicht dieses Tages zeigen
    public bool TagZeigen { get; private set; }

    /// <summary>Wird beim Speichern, Löschen oder "Im Plan zeigen" aufgerufen (nicht bei Abbrechen).</summary>
    public event Action<TerminFenster>? Fertig;

    private static readonly CultureInfo De = CultureInfo.GetCultureInfo("de-DE");
    private static readonly Auswahlwert Leer = new(0, "");
    private readonly PlanZeile? _zeile;
    private readonly bool _nurLesen;
    private readonly ComboBox _org, _gruppe, _fahrzeug, _status;
    private readonly Auswahlwert _statusVorher;
    private readonly TextBox _betreff, _ort, _hinweis, _zeit, _auftrag, _von, _bis, _produkt;
    private readonly TextBlock _ganztaegig;
    private readonly Border _kopf;
    private readonly Dictionary<string, string?> _links = new(), _linksVorher = new();
    private bool _baut;
    // 1.371 (Wunsch 05.12.2026): rechts in der Kopfleiste das Team (AV-Gruppe) des Tages und seine Fahrzeuge
    private readonly string _name;
    private readonly int _personId;
    private readonly Func<int, IList<TeamMitglied>>? _teamVon;

    /// <summary>
    /// 1.487 (Wunsch 08.12.2026): Team über eine Team-Org (z. B. Spezialteam): Org-Text -> die anderen mit dieser Org am Tag
    /// (null = keine Team-Org). Wird nach dem Anlegen gesetzt und zeigt dann gleich die Kopfleiste neu.
    /// </summary>
    private Func<string, IList<TeamMitglied>?>? _teamOrgVon;
    internal Func<string, IList<TeamMitglied>?>? TeamOrgVon { set { _teamOrgVon = value; KopfTeamZeigen(); } }

    // ---- 1.660 (Anwender 22.12.2026): QR-Code des Auftragsordners links neben dem Hinweis ----
    // Das Hauptfenster liefert die Web-Adresse zum Link aus „Auftrag“ (wie der QR-Tooltip an „Produkt“ im Plan).
    // VBA-Vergleich: ein Bild-Steuerelement im UserForm, das beim Verlassen des Feldes neu geladen wird.
    private readonly Border _qrPlatz = new() { VerticalAlignment = VerticalAlignment.Top, HorizontalAlignment = HorizontalAlignment.Left,
                                              Margin = new Thickness(0, 12, 12, 0) };
    private Func<string?, string?>? _ordnerWebLink;
    internal Func<string?, string?>? OrdnerWebLink { set { _ordnerWebLink = value; QrZeigen(); } }

    /// <summary>Link des Auftragsordners: steht im Feld „Auftrag“ selbst ein Link, der, sonst der Link am Feld.</summary>
    private string? AuftragLinkJetzt()
    {
        string a = _auftrag?.Text.Trim() ?? "";
        return Auftragssuche.IstLink(a) ? a : _links.GetValueOrDefault("Auftrag");
    }

    private void QrZeigen()
    {
        _qrPlatz.Child = null;
        string? web = null;
        try { web = _ordnerWebLink?.Invoke(AuftragLinkJetzt()); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (web == null || LinkTipp.QrBild(web, 104) is not { } bild) return;
        var stapel = new StackPanel { Background = Brushes.White, Cursor = Cursors.Hand, ToolTip = "Auftragsordner fürs Handy\n" + web + "\nKlick öffnet ihn im Browser" };
        stapel.Children.Add(bild);
        stapel.Children.Add(new TextBlock { Text = "Ordner fürs Handy", FontSize = 10, Foreground = Brushes.DimGray,
                                            HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 0, 0, 3) });
        stapel.MouseLeftButtonUp += (_, _) =>
        {
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(web) { UseShellExecute = true }); }
            catch (Exception f) { Meldung.Show(Fehlerprotokoll.Verstaendlich(f), "Auftragsordner"); }
        };
        _qrPlatz.Child = stapel;
    }
    private readonly List<TextBlock> _kopfTexte = new();
    private readonly TextBlock _teamZeile, _fahrzeugZeile;
    private readonly StackPanel _teamFeld;
    private IList<AusruestungWahl>? _geraete;
    // 1.445: Nummer nachschlagen wie im Plan (Text, leise) -> Werte für die Felder; null = nichts gefunden
    private readonly Func<string, bool, List<(string Spalte, object? Wert)>?>? _nachschlagen;
    private readonly Dictionary<string, Action> _linkBeschriften = new();
    private string? _schonGefuellt;
    private HashSet<int> _dran = new();
    private string _letztesFeld = "Taetigkeit";

    /// <summary>
    /// 1.466 (Anwender 07.12.2026): Feld, in dem zuletzt geschrieben wurde, mit dem Namen der Plan-Spalte
    /// (z. B. "Ort"). Das melden die Kollegen-Fenster wie eine Zelle im Plan, damit sie genau dort gesperrt ist.
    /// VBA-Vergleich: statt ActiveCell.Column das zuletzt aktive Steuerelement im Formular.
    /// </summary>
    public string AktivesFeld => _letztesFeld;

    /// <summary>1.466: anderes Feld angeklickt -> gleich an die Kollegen melden.</summary>
    public event Action? FeldGewechselt;

    /// <summary>
    /// 1.466: Fragt vor dem Speichern, ob ein Kollege gerade in einer der geänderten Zellen schreibt.
    /// Bekommt die Plan-Spalten der geänderten Felder, liefert (Name, Spalte) oder null = frei.
    /// </summary>
    public Func<IReadOnlyCollection<string>, (string Wer, string Feld)?>? ZelleBelegt { get; set; }

    /// <param name="zeile">Bestehender Termin; null = neu.</param>
    /// <param name="orgFarben">Org-Name -> Hintergrundfarbe (für die Leiste oben).</param>
    /// <param name="personId">Person des Termins (1.371: für die Team-Anzeige oben).</param>
    /// <param name="teamVon">1.371: AV-Nummer -> die anderen Leute seines Teams an diesem Tag (ohne diesen Termin).</param>
    /// <param name="auftragsordner">1.371: öffnet den OneDrive-Auftragsordner zum Link (Doppelklick auf "Produkt").</param>
    public TerminFenster(string name, DateOnly tag, PlanZeile? zeile, IList<Auswahlwert> orgs, IList<Auswahlwert> gruppen,
                         IList<Auswahlwert> fahrzeuge, IReadOnlyDictionary<string, string> orgFarben,
                         string? vorgabeTaetigkeit = null, string? vorgabeZeit = null, bool nurLesen = false,
                         IList<AusruestungWahl>? geraete = null, ISet<int>? geraeteDran = null, IList<Auswahlwert>? status = null,
                         int personId = 0, Func<int, IList<TeamMitglied>>? teamVon = null, Action<string?>? auftragsordner = null,
                         Func<string, bool, List<(string Spalte, object? Wert)>?>? nachschlagen = null,
                         IReadOnlyList<(TimeSpan Von, TimeSpan Bis, string Text)>? belegt = null)
    {
        _nachschlagen = nachschlagen;
        _zeile = zeile;
        _name = name;
        _personId = personId;
        _teamVon = teamVon;
        Title = (zeile == null ? "Neuer Termin – " : "Termin – ") + name;
        Width = 700;   // 1.723 (Bericht Bedienbarkeit, Punkt 29): breiter, der Knopf „Tag“ war abgeschnitten
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.CanResizeWithGrip;
        MinWidth = 540;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        SetResourceReference(ForegroundProperty, "LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var aussen = new DockPanel();

        // ---- Leiste oben in der Farbe der Org: Person und Tag --------------------
        _kopf = new Border { Padding = new Thickness(18, 10, 18, 10) };
        var kopfText = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
        var nameText = new TextBlock { Text = name, FontSize = 13, FontWeight = FontWeights.SemiBold, Foreground = Brushes.White };
        // Barrierefreiheit (Anwender 27.12.2026): Datum, Team und Fahrzeuge halbfett, eine Stufe größer und ohne
        // Durchsichtigkeit, damit die weiße Schrift auf hellen Org-Farben lesbar bleibt (vorher 12 px, 85 % deckend).
        var datumText = new TextBlock { Text = tag.ToString("dddd, d. MMMM yyyy", De), FontSize = 13, FontWeight = FontWeights.SemiBold, Foreground = Brushes.White };
        kopfText.Children.Add(nameText);
        kopfText.Children.Add(datumText);
        // 1.371 (Wunsch 05.12.2026): rechts daneben "Team: A, B, C" und "Fahrzeuge: X, Y" (bei vielen umbrochen,
        // höchstens zwei Zeilen je Angabe; alles steht im Tooltip). VBA-Vergleich: zwei Labels, deren Caption
        // bei jeder Änderung der Team-Liste neu zusammengesetzt wird.
        _teamZeile = new TextBlock { FontSize = 13, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Right,
                                     TextTrimming = TextTrimming.CharacterEllipsis, MaxHeight = 37 };
        _fahrzeugZeile = new TextBlock { FontSize = 13, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Right,
                                         TextTrimming = TextTrimming.CharacterEllipsis, MaxHeight = 37 };
        _teamFeld = new StackPanel { Margin = new Thickness(16, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center,
                                     HorizontalAlignment = HorizontalAlignment.Right };
        _teamFeld.Children.Add(_teamZeile);
        _teamFeld.Children.Add(_fahrzeugZeile);
        ToolTipService.SetShowDuration(_teamFeld, 60000);
        _kopfTexte.AddRange(new[] { nameText, datumText, _teamZeile, _fahrzeugZeile });
        var kopfGitter = new Grid();
        kopfGitter.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        kopfGitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        Grid.SetColumn(_teamFeld, 1);
        kopfGitter.Children.Add(kopfText);
        kopfGitter.Children.Add(_teamFeld);
        _kopf.Child = kopfGitter;
        DockPanel.SetDock(_kopf, Dock.Top);
        aussen.Children.Add(_kopf);

        // ---- Knöpfe unten ----------------------------------------------------
        var knoepfe = new DockPanel { Margin = new Thickness(18, 4, 18, 14), LastChildFill = false };
        Button Knopf(string text, Dock seite, bool betont = false)
        {
            var k = new Button { Content = text, Style = knopfStil, MinWidth = 90,
                                 Margin = new Thickness(seite == Dock.Left ? 0 : 8, 0, seite == Dock.Left ? 8 : 0, 0) };
            if (betont) Knoepfe.Haupt(k); else Knoepfe.Normal(k);
            DockPanel.SetDock(k, seite);
            knoepfe.Children.Add(k);
            return k;
        }
        var abbrechen = Knopf("Abbrechen", Dock.Right);
        abbrechen.Click += (_, _) => Close();
        var speichern = Knopf("Speichern", Dock.Right, betont: true);
        speichern.Click += (_, _) => Uebernehmen();
        speichern.IsEnabled = !nurLesen;
        // 1.660 (Anwender 22.12.2026): „Dokumente“ öffnet den Auftragsordner im Explorer (wie 📂 neben „Produkt“)
        if (auftragsordner != null)
        {
            var dokumente = Knopf("Dokumente", Dock.Right);
            dokumente.ToolTip = "Auftragsordner im OneDrive öffnen (Link aus „Auftrag“)";
            dokumente.Click += (_, _) => auftragsordner(AuftragLinkJetzt());
        }
        if (zeile != null && !nurLesen)
        {
            var loeschen = Knopf("Löschen", Dock.Left);
            loeschen.Click += (_, _) => { Loeschen = true; Melden(); };
        }
        if (zeile != null)
        {
            var zeigen = Knopf("Im Plan zeigen", Dock.Left);
            zeigen.ToolTip = "Speichern, zum Plan wechseln und die Zeile dieses Eintrags kurz hervorheben";
            // 1.375 (Wunsch 05.12.2026): erst speichern, dann springen (nur Ansehen: nichts zu speichern)
            zeigen.Click += (_, _) => { ImPlanZeigen = true; if (nurLesen) Melden(); else Uebernehmen(); };
        }
        // 1.371 (Wunsch 05.12.2026): "Tag" springt im My-Planer zur Tagesansicht dieses Tages. Schließt das
        // Fenster wie "Im Plan zeigen". VBA-Vergleich: wie ein Hyperlink auf das Tagesblatt.
        // 1.375 (Wunsch 05.12.2026): vorher speichern, wie bei "Speichern".
        var tagKnopf = Knopf("Tag", Dock.Left);
        tagKnopf.MinWidth = 60;
        tagKnopf.ToolTip = "Speichern und im My-Planer die Tagesansicht dieses Tages zeigen";
        tagKnopf.Click += (_, _) => { TagZeigen = true; if (nurLesen) Melden(); else Uebernehmen(); };
        DockPanel.SetDock(knoepfe, Dock.Bottom);
        // Tab läuft durch die Knöpfe so, wie man sie sieht: von links nach rechts (sonst käme „Abbrechen“ vor
        // „Speichern“, weil rechts angedockte Knöpfe von außen nach innen eingefügt werden). Die Knöpfe kommen
        // nach den Feldern dran.
        KeyboardNavigation.SetTabNavigation(knoepfe, KeyboardNavigationMode.Local);
        var links = knoepfe.Children.OfType<Button>().Where(b => DockPanel.GetDock(b) == Dock.Left).ToList();
        var rechts = knoepfe.Children.OfType<Button>().Where(b => DockPanel.GetDock(b) == Dock.Right).Reverse().ToList();
        int tabNr = 0;
        foreach (var b in links.Concat(rechts)) KeyboardNavigation.SetTabIndex(b, tabNr++);
        KeyboardNavigation.SetTabIndex(_kopf, 0);
        KeyboardNavigation.SetTabIndex(knoepfe, 2);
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
        // 1.452 (Wunsch 06.12.2026): Doppelklick auf Uhrzeit (von/bis) oder "Zeit im Plan" = Zeit-Balken wie im Plan
        if (!nurLesen)
            foreach (var feld in new[] { _von, _bis, _zeit })
                feld.PreviewMouseDoubleClick += (_, e) =>
                {
                    e.Handled = true;
                    var balken = new ZeitBalken(_zeit.Text, $"Zeit – {name}", belegt) { Owner = this };
                    FensterGroesse.Anpassen(balken, 1);
                    balken.NebenSetzen(feld);
                    // nicht modal: Klick daneben übernimmt (von/bis folgen über ZeitInFelder)
                    balken.Closed += (_, _) => { if (balken.Ergebnis is { } neu) _zeit.Text = neu; };
                    balken.Show();
                };

        _ort = Textfeld(zeile?.Ort, 13);
        // 1.371 (Wunsch 05.12.2026): Ort kürzer, rechts daneben "Produkt" (Spalte Produkt im Plan). Doppelklick
        // oder 📂 öffnet wie im Plan den Auftragsordner im OneDrive (Link aus "Auftrag").
        _produkt = Textfeld(zeile?.Produkt, 13);
        FrameworkElement produktFeld = _produkt;
        if (auftragsordner != null)
        {
            void Oeffnen()
            {
                string a = _auftrag?.Text.Trim() ?? "";
                auftragsordner(Auftragssuche.IstLink(a) ? a : _links.GetValueOrDefault("Auftrag"));
            }
            var ordner = new Button { Content = "📂", Style = knopfStil, Padding = new Thickness(8, 2, 8, 2), Margin = new Thickness(6, 0, 0, 0),
                                      ToolTip = "Auftragsordner im OneDrive öffnen (Link aus „Auftrag“)" };
            ordner.Click += (_, _) => Oeffnen();
            _produkt.ToolTip = "Doppelklick: Auftragsordner im OneDrive öffnen (wie im Plan)";
            _produkt.PreviewMouseDoubleClick += (_, e) => { e.Handled = true; Oeffnen(); };
            var d = new DockPanel();
            DockPanel.SetDock(ordner, Dock.Right);
            d.Children.Add(ordner);
            d.Children.Add(_produkt);
            produktFeld = d;
        }
        var ortUndProdukt = new Grid();
        ortUndProdukt.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.5, GridUnitType.Star) });
        ortUndProdukt.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        ortUndProdukt.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        var ortFeld = MitLink(_ort, "Ort", zeile?.OrtLinkAutomatisch == true ? null : zeile?.OrtLink, knopfStil);   // 1.641: Karten-Link aus der Adresse nicht mitspeichern
        var produktText = new TextBlock { Text = "Produkt", Margin = new Thickness(12, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center };
        produktText.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
        Grid.SetColumn(produktText, 1); Grid.SetColumn(produktFeld, 2);
        ortUndProdukt.Children.Add(ortFeld); ortUndProdukt.Children.Add(produktText); ortUndProdukt.Children.Add(produktFeld);
        Zeile("📍", "Ort", ortUndProdukt);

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
        Zeile("✎", "Zeit im Plan", _zeit);
        _zeit.ToolTip = "So steht es im Plan in der Spalte „Zeit“. „von“ und „bis“ schreiben die Uhrzeit hier hinein.";
        inhalt.Children.Add(gitter);

        // Hinweis: großes Feld unten, wie der Notizbereich in Outlook.
        // 1.660 (Anwender 22.12.2026): so breit wie die Felder darüber; links davon der QR-Code des Auftragsordners.
        _hinweis = Textfeld(zeile?.Hinweis, 13, mehrzeilig: true);
        _hinweis.MinHeight = 110;
        _hinweis.MaxHeight = 400;
        var hinweisRahmen = MitPlatzhalter(_hinweis, "Hinweis");
        hinweisRahmen.Margin = new Thickness(0, 12, 0, 0);
        gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        Grid.SetRow(hinweisRahmen, reihe); Grid.SetColumn(hinweisRahmen, 2);
        Grid.SetRow(_qrPlatz, reihe); Grid.SetColumn(_qrPlatz, 0); Grid.SetColumnSpan(_qrPlatz, 2);
        gitter.Children.Add(_qrPlatz); gitter.Children.Add(hinweisRahmen);
        reihe++;
        _auftrag.LostKeyboardFocus += (_, _) => QrZeigen();

        KeyboardNavigation.SetTabIndex(inhalt, 1);
        aussen.Children.Add(inhalt);
        Content = aussen;

        _org.SelectionChanged += (_, _) => KopfFaerben(orgFarben);
        KopfFaerben(orgFarben);
        // 1.371 (Wunsch 05.12.2026): Team oben neu, sobald Team (AV) oder Fahrzeug im Fenster geändert wird
        _gruppe.SelectionChanged += (_, _) => KopfTeamZeigen();
        _org.SelectionChanged += (_, _) => KopfTeamZeigen();   // 1.487: Team-Org
        _fahrzeug.SelectionChanged += (_, _) => KopfTeamZeigen();
        KopfTeamZeigen();
        if (nurLesen) foreach (var t in new[] { _betreff, _ort, _hinweis, _zeit, _auftrag, _von, _bis, _produkt }) t.IsReadOnly = true;
        if (nurLesen) { _org.IsEnabled = _gruppe.IsEnabled = _fahrzeug.IsEnabled = _status.IsEnabled = false; }
        _nurLesen = nurLesen;
        ContentRendered += (_, _) => _stand ??= Stand();   // Ausgangsstand, nachdem alles gefüllt ist
        Closing += (_, e) => SchliessenPruefen(e);

        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { Close(); e.Handled = true; }
            // 1.445 (Wunsch 06.12.2026): wie im Plan: Nummer in Tätigkeit oder Auftrag + Enter füllt den Termin.
            // In "Auftrag" bleibt eine unbekannte Nummer still stehen und Enter speichert wie bisher.
            else if (!nurLesen && e.Key == Key.Enter && Keyboard.Modifiers == ModifierKeys.None
                     && Keyboard.FocusedElement is TextBox feld && (feld == _betreff || feld == _auftrag)
                     && Nachschlagen(feld)) e.Handled = true;
            // Strg + Enter oder Strg + S = Speichern (Enter allein gibt im Betreff/Hinweis eine neue Zeile)
            else if (!nurLesen && Keyboard.Modifiers == ModifierKeys.Control && e.Key is Key.Enter or Key.S) { Uebernehmen(); e.Handled = true; }
            else if (!nurLesen && e.Key == Key.Enter && Keyboard.FocusedElement is TextBox { AcceptsReturn: false }) { Uebernehmen(); e.Handled = true; }
        };
        // 1.466: merken, in welchem Feld man zuletzt war (für die Zellsperre bei den Kollegen)
        var felder = new (Control Element, string Feld)[]
        {
            (_betreff, "Taetigkeit"), (_ort, "Ort"), (_hinweis, "Hinweis"), (_zeit, "Zeit"), (_von, "Zeit"), (_bis, "Zeit"),
            (_auftrag, "Auftrag"), (_produkt, "Produkt"), (_org, "Org"), (_gruppe, "Gruppe"), (_fahrzeug, "Fahrzeug"), (_status, "Erledigt")
        };
        foreach (var (element, feld) in felder) element.GotKeyboardFocus += (_, _) =>
        {
            if (_letztesFeld == feld) return;
            _letztesFeld = feld;
            FeldGewechselt?.Invoke();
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
        var dran = _dran = new HashSet<int>(dranVorher);
        _geraete = geraete;   // 1.371 (Wunsch 05.12.2026): für die Team-Anzeige oben
        var knopf = new Button { Style = knopfStil, HorizontalContentAlignment = HorizontalAlignment.Left };
        Knoepfe.Klein(knopf);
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
                    KopfTeamZeigen();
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

    /// <summary>Grau des Platzhalters: auf dem weißen Feld Kontrast 4,5 (Anwender 27.12.2026, vorher Grau zu 50 % = 1,8).</summary>
    private static readonly Brush PlatzhalterGrau = Farbumwandler.Pinsel("#767676") ?? Brushes.DimGray;

    /// <summary>Grauer Platzhalter-Text im leeren Feld ("Tätigkeit (Betreff)").</summary>
    private static Grid MitPlatzhalter(TextBox feld, string platzhalter)
    {
        var g = new Grid();
        var p = new TextBlock { Text = platzhalter, FontSize = feld.FontSize, Margin = new Thickness(8, 4, 0, 0), IsHitTestVisible = false,
                                FontStyle = FontStyles.Italic, Foreground = PlatzhalterGrau };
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
        _linkBeschriften[name] = Beschriften;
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

    /// <summary>
    /// 1.445: Steht in "feld" eine Nummer, die der Planer kennt (Nummer eines Plugins, Auftrags- oder Bestellnummer,
    /// auch nur ein Teil), die gefundenen Werte in die Felder schreiben (wie im Plan). Gespeichert wird erst mit
    /// "Speichern". true = gefunden (oder in der Tätigkeit: Enter nicht als neue Zeile nehmen).
    /// VBA-Vergleich: wie Worksheet_Change, das nach der Eingabe die Nachbarzellen füllt, nur hier in der UserForm.
    /// </summary>
    private bool Nachschlagen(TextBox feld)
    {
        if (_nachschlagen == null || feld.IsReadOnly) return false;
        string text = feld.Text.Trim();
        if (text.Length == 0 || text.Contains('\n') || text == _schonGefuellt) return false;
        bool leise = feld == _auftrag;
        var werte = _nachschlagen(text, leise);
        if (werte == null) return false;
        foreach (var (spalte, wert) in werte)
        {
            string? w = wert == null ? null : Convert.ToString(wert, CultureInfo.InvariantCulture);
            switch (spalte)
            {
                case "taetigkeit":   _betreff.Text = w ?? ""; break;
                case "ort":          _ort.Text = w ?? ""; break;
                case "ort_link":     _links["Ort"] = w; break;
                case "hinweis":      _hinweis.Text = w ?? ""; break;
                case "zeit":         _zeit.Text = w ?? ""; break;
                case "auftrag_nr":   _auftrag.Text = w ?? ""; break;
                case "auftrag_link": _links["Auftrag"] = w; break;
                case "produkt":      _produkt.Text = w ?? ""; break;
                case "org_id":
                    if (wert is int orgId && _org.Items.OfType<Auswahlwert>().FirstOrDefault(o => o.Id == orgId) is { } org)
                        _org.SelectedItem = org;
                    break;
            }
        }
        foreach (var b in _linkBeschriften.Values) b();
        _schonGefuellt = feld.Text.Trim();   // noch ein Enter auf demselben Text schlägt nicht erneut nach
        feld.CaretIndex = feld.Text.Length;
        return true;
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
            foreach (var t in _kopfTexte) t.Foreground = schrift;
        }
        else
        {
            // Fläche des Rahmenstils: dort ist die Leistenschrift immer lesbar (Rahmenfarben.Lesbare).
            // "KopfHintergrund" gehört dem Planfenster und fehlt hier, dann kam ein dunkles Grau.
            _kopf.SetResourceReference(Border.BackgroundProperty, "FlaecheHintergrund");
            foreach (var t in _kopfTexte) t.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchrift");
        }
    }

    /// <summary>
    /// 1.371 (Wunsch 05.12.2026): Kopfleiste rechts: wer ist an diesem Tag im selben Team (AV-Gruppe) und mit
    /// welchen Fahrzeugen (plus Anhänger/Geräte). Dieser Termin zählt mit dem, was gerade im Fenster gewählt ist.
    /// Ohne Team: nur das eigene Fahrzeug (oder nichts). Abwesende kommen gar nicht erst in die Liste
    /// (liefert das Hauptfenster), so verrät die Anzeige nichts über Urlaub/Krank.
    /// VBA-Vergleich: wie ein Filter auf "Gruppe = AV" und dann die Namen mit Join zusammensetzen.
    /// </summary>
    private void KopfTeamZeigen()
    {
        var gruppe = _gruppe.SelectedItem as Auswahlwert;
        var eigenesFz = _fahrzeug.SelectedItem is Auswahlwert { Id: > 0 } f ? f.Text : null;
        var eigeneGeraete = _geraete?.Where(a => _dran.Contains(a.Id)).Select(a => a.Bezeichnung).ToList() ?? new List<string>();
        var eigeneFahrzeuge = eigenesFz == null ? new List<(string, IReadOnlyList<string>)>()
                                                : new List<(string, IReadOnlyList<string>)> { (eigenesFz, eigeneGeraete) };

        var mitglieder = new List<TeamMitglied>();
        if (gruppe is { Id: > 0 } && _teamVon != null)
        {
            try { mitglieder.AddRange(_teamVon(gruppe.Id)); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        // 1.487 (Meldung 08.12.2026): Beim AV selbst ist "Team (AV)" meist leer. Sind ihm an dem Tag Leute
        // zugeteilt, ist er der AV dieses Teams: dann seine Leute zeigen (wie beim Mitarbeiter).
        else if (gruppe is not { Id: > 0 } && _teamVon != null && _personId > 0)
        {
            try
            {
                var seine = _teamVon(_personId);
                if (seine.Any(m => m.Id != _personId))
                {
                    mitglieder.AddRange(seine);
                    gruppe = new Auswahlwert(_personId, _name);
                }
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        if (gruppe is { Id: > 0 })
        {
            // dieser Termin selbst (mit der Auswahl im Fenster) dazu
            int i = mitglieder.FindIndex(m => m.Id == _personId);
            if (i >= 0) mitglieder[i] = mitglieder[i] with { Fahrzeuge = mitglieder[i].Fahrzeuge.Concat(eigeneFahrzeuge).ToList() };
            else mitglieder.Add(new TeamMitglied(_personId, _name, gruppe.Id == _personId, eigeneFahrzeuge));
            // Der AV selbst hat an dem Tag (noch) keinen Eintrag in der Liste: Name aus der Auswahl
            if (!mitglieder.Any(m => m.Id == gruppe.Id))
            {
                string avName = (gruppe.Erklaerung ?? gruppe.Text).Replace(", AV", "");
                mitglieder.Add(new TeamMitglied(gruppe.Id, avName, true, new List<(string, IReadOnlyList<string>)>()));
            }
        }

        // 1.487: kein AV-Team, aber eine Team-Org (z. B. Spezialteam): alle mit dieser Org am Tag
        string teamTitel = "Team";
        if (mitglieder.Count == 0 && _teamOrgVon != null && (_org.SelectedItem as Auswahlwert)?.Text is { Length: > 0 } orgText)
        {
            try
            {
                if (_teamOrgVon(orgText) is { } team)
                {
                    mitglieder.AddRange(team.Where(m => m.Id != _personId));
                    mitglieder.Add(new TeamMitglied(_personId, _name, false, eigeneFahrzeuge));
                    teamTitel = orgText.Trim() + "-Team";
                }
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }

        // Fahrzeuge zusammenfassen: gleiches Fahrzeug nur einmal, Geräte vereinigt
        static List<string> FahrzeugTexte(IEnumerable<(string Fahrzeug, IReadOnlyList<string> Geraete)> liste) =>
            liste.GroupBy(x => x.Fahrzeug, StringComparer.CurrentCultureIgnoreCase)
                 .Select(g =>
                 {
                     var ger = g.SelectMany(x => x.Geraete).Distinct(StringComparer.CurrentCultureIgnoreCase).ToList();
                     return g.Key + (ger.Count > 0 ? " (+ " + string.Join(", ", ger) + ")" : "");
                 })
                 .ToList();

        if (mitglieder.Count == 0)
        {
            // kein Team: nur das eigene Fahrzeug
            var eigene = FahrzeugTexte(eigeneFahrzeuge);
            _teamZeile.Visibility = Visibility.Collapsed;
            _fahrzeugZeile.Text = eigene.Count > 0 ? "Fahrzeug: " + eigene[0] : "";
            _fahrzeugZeile.Visibility = eigene.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            _teamFeld.ToolTip = eigene.Count > 0 ? "Kein Team (AV) gewählt.\nFahrzeug: " + eigene[0] : null;
            return;
        }

        var sortiert = mitglieder.OrderByDescending(m => m.Av).ThenBy(m => m.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
        var fahrzeuge = FahrzeugTexte(sortiert.SelectMany(m => m.Fahrzeuge));
        _teamZeile.Text = teamTitel + ": " + string.Join(", ", sortiert.Select(m => m.Av ? m.Name + " (AV)" : m.Name));
        _teamZeile.Visibility = Visibility.Visible;
        _fahrzeugZeile.Text = fahrzeuge.Count == 0 ? "Fahrzeuge: –" : (fahrzeuge.Count == 1 ? "Fahrzeug: " : "Fahrzeuge: ") + string.Join(", ", fahrzeuge);
        _fahrzeugZeile.Visibility = Visibility.Visible;
        // Tooltip: alle, je Person eine Zeile mit ihren Fahrzeugen
        var tipp = new System.Text.StringBuilder($"Team ({sortiert.Count} Personen):");
        foreach (var m in sortiert)
        {
            var fz = FahrzeugTexte(m.Fahrzeuge);
            tipp.Append("\n• ").Append(m.Name).Append(m.Av ? " (AV)" : "").Append(fz.Count > 0 ? " – " + string.Join(", ", fz) : "");
        }
        if (fahrzeuge.Count > 0) tipp.Append("\n\nFahrzeuge:\n• ").Append(string.Join("\n• ", fahrzeuge));
        _teamFeld.ToolTip = tipp.ToString();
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

    private static string? ErsteZeile(string? text) => Texte.ErsteZeile(text);

    private void Melden()
    {
        _ohneFrage = true;
        Fertig?.Invoke(this);
        Close();
    }

    // ---- 1.723 (Bericht Bedienbarkeit, Punkt 1): Esc/Abbrechen nicht still verwerfen ----------
    private bool _ohneFrage;
    private string? _stand;

    /// <summary>Alles, was man eingeben kann, außer Datum und Uhrzeit (die zählen nicht als „eingegeben“).</summary>
    private string Stand() => string.Join("\u001f", new[]
    {
        _betreff.Text, _ort.Text, _hinweis.Text, Zeittext.Entfernen(_zeit.Text), _auftrag.Text, _produkt.Text,
        (_org.SelectedItem as Auswahlwert)?.Id.ToString() ?? _org.Text, (_gruppe.SelectedItem as Auswahlwert)?.Id.ToString() ?? _gruppe.Text,
        (_fahrzeug.SelectedItem as Auswahlwert)?.Id.ToString() ?? _fahrzeug.Text, (_status.SelectedItem as Auswahlwert)?.Id.ToString() ?? _status.Text,
        string.Join("|", _links.Select(l => l.Key + "=" + l.Value)),
    });

    /// <summary>
    /// Beim Schließen ohne Speichern: wurde außer Datum/Uhrzeit etwas eingegeben, fragen (Speichern, Verwerfen, Abbrechen).
    /// VBA-Vergleich: UserForm_QueryClose mit MsgBox vbYesNoCancel und Cancel = True.
    /// </summary>
    private void SchliessenPruefen(System.ComponentModel.CancelEventArgs e)
    {
        if (_ohneFrage || _stand == null || _nurLesen || Stand() == _stand) return;
        var wahl = Meldung.Show(this, "Im Termin wurde etwas eingegeben. Was soll damit passieren?", "Termin schließen",
                                MessageBoxButton.YesNoCancel, MessageBoxImage.Question, new[] { "Speichern", "Verwerfen", "Abbrechen" });
        if (wahl == MessageBoxResult.No) return;          // verwerfen: schließen
        e.Cancel = true;
        if (wahl == MessageBoxResult.Yes) Dispatcher.BeginInvoke(Uebernehmen);   // speichern (schließt selbst, wenn es klappt)
    }

    /// <summary>
    /// 1.518: Vorgabe für einen NEUEN Termin (Sichten: Doppelklick in eine Team-Zeile = Org "Mitarbeit" und dieser AV,
    /// in eine Team-Org-Zeile = diese Org). Gespeichert wird es wie eine Auswahl von Hand.
    /// </summary>
    public void Vorgeben(string? org, int? av)
    {
        if (_zeile != null) return;
        if (org != null && _org.Items.OfType<Auswahlwert>().FirstOrDefault(o => o.Id != 0 && string.Equals(o.Text, org, StringComparison.OrdinalIgnoreCase)) is { } o)
            _org.SelectedItem = o;
        if (av is int a && _gruppe.Items.OfType<Auswahlwert>().FirstOrDefault(g => g.Id == a) is { } g)
            _gruppe.SelectedItem = g;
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
                     ("Zeit", _zeit, _zeile?.Zeit), ("Auftrag", _auftrag, _zeile?.Auftrag),
                     ("Produkt", _produkt, _zeile?.Produkt)   // 1.371 (Wunsch 05.12.2026): Spalte "produkt", gleicher Weg wie die anderen Felder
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
        // 1.466 (Anwender 07.12.2026): wie im Plan. Schreibt ein Kollege gerade in einer Zelle, die hier
        // geändert wurde, wird nicht gespeichert. Das Fenster bleibt offen, die Eingaben bleiben stehen.
        // VBA-Vergleich: If Zelle gesperrt Then MsgBox ...: Exit Sub (UserForm bleibt offen).
        if (_zeile != null && Werte.Count > 0 && ZelleBelegt != null)
        {
            var geaendert = Werte.Select(w => PlanFeld(w.Spalte)).OfType<string>().Distinct().ToList();
            if (ZelleBelegt(geaendert) is { } belegt)
            {
                Werte.Clear();
                ImPlanZeigen = TagZeigen = false;
                Meldung.Show($"{belegt.Wer} schreibt gerade im Feld „{FeldName(belegt.Feld)}“ dieses Termins.\n\n"
                             + $"Deine Eingaben bleiben hier stehen. Speichern geht, sobald {belegt.Wer} fertig ist (Enter oder Esc).",
                             "Gerade in Arbeit", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
        }
        Melden();
    }

    /// <summary>1.466: Datenbank-Spalte -> Plan-Spalte (Links gehören zu Ort/Auftrag, der Grund zu Erledigt).</summary>
    private static string? PlanFeld(string spalte) => spalte switch
    {
        "ort_link" => "Ort",
        "auftrag_link" => "Auftrag",
        "neu_planen_grund" => "Erledigt",
        _ => PlanerDatenbank.Spalten.FirstOrDefault(s => s.Value == spalte).Key
    };

    private static string FeldName(string feld) => feld switch
    {
        "Taetigkeit" => "Tätigkeit",
        "Erledigt" => "Status",
        _ => feld
    };
}

/// <summary>
/// 1.371 (Wunsch 05.12.2026): eine Person im Team (AV-Gruppe) eines Tages mit ihren Fahrzeugen
/// (je Fahrzeug die angehängten Anhänger/Geräte). Für die Kopfleiste im Terminfenster.
/// </summary>
public record TeamMitglied(int Id, string Name, bool Av, IReadOnlyList<(string Fahrzeug, IReadOnlyList<string> Geraete)> Fahrzeuge);
