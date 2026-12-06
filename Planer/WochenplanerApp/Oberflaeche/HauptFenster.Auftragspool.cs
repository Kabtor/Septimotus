// =====================================================================
//  HauptFenster.Auftragspool.cs – Fenster "Auftragspool" (1.199)
// =====================================================================
//  Zahnrad › Auftragspool …
//    * Liste aller Aufträge (Bereichsordner und was Plugins liefern)
//      mit Suche und Filtern; rechts alles, was zum Auftrag bekannt ist.
//    * Ordner und Plugin-Quellen werden automatisch eingelesen (beim Öffnen
//      und wieder, wenn das Fenster nach 5 Minuten aktiv wird; 1.202, Wunsch).
//    * Plugins können oben eigene Knöpfe haben (Erweiterungen/Auftraege.cs).
//    * Doppelklick / "In markierte Zeile": Auftrag in die markierte Planzeile.
//  Daten: Daten/Auftragspool.cs (Lesen, Ordnernamen), Daten/PlanerDatenbank.Auftragspool.cs.
//  1.201 (Wunsch): Filter je Ablage unten (seit 1.263 aus den Ablagen im Pool), Zeilen abwechselnd hell/dunkel
//    nach Design, Auftrag mit der Maus in den Plan ziehen, Historie rechts
//    (Tage im Plan und Verschiebungen), Notiz zur Planung, Status "neu",
//    Masten/Stationen, Werte direkt in der Liste ändern, Rad-Klick-Rollen
//    und seitlich kippen.
//  1.203: Filter unter dem rechten Ende der Liste, Sonne = helle Zeilen (gemerkt
//    in planer.ansicht.json, seit 1.236).
//  VBA-Vergleich: wie eine UserForm mit ListBox, Suchfeld und ein paar Knöpfen.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private Window? _poolFenster;

    /// <summary>1.201: Ein Auftrag wurde in einem Planer-Fenster eingetragen: offene Pool-Fenster laden neu.</summary>
    private static event Action? PoolGeaendert;

    // Filter unten (gelten, solange der Planer läuft): ausgeblendete Ablagen (1.263)
    private static readonly HashSet<string> _poolVerborgen = new(StringComparer.OrdinalIgnoreCase);
    // 1.203: Sonne = helle, dezente Hintergründe der Liste
    private static bool _poolHell;
    private static bool _poolEinstellungGelesen;

    /// <summary>
    /// Filter und Sonne je Benutzer merken. Seit 1.236 in planer.ansicht.json (wie alle anderen
    /// Ansichts-Einstellungen). Die alte Datei %LOCALAPPDATA%\Wochenplaner\pool.ansicht wird
    /// einmal übernommen und dann gelöscht.
    /// </summary>
    private static string AltePoolAnsichtDatei => Path.Combine(Fehlerprotokoll.Ordner, "pool.ansicht");

    private static void PoolAnsichtLesen()
    {
        if (_poolEinstellungGelesen) return;
        _poolEinstellungGelesen = true;
        try
        {
            var pool = _ansicht?.Pool;
            if (pool == null && File.Exists(AltePoolAnsichtDatei))
            {
                // Einmal umziehen: aus der alten Datei nur noch "hell=1" übernehmen
                var w = File.ReadAllLines(AltePoolAnsichtDatei).Select(z => z.Split('=', 2)).Where(t => t.Length == 2)
                            .ToDictionary(t => t[0].Trim(), t => t[1].Trim() == "1");
                pool = new PoolAnsichtDaten { Hell = w.GetValueOrDefault("hell", false) };
                PoolAnsichtUebernehmen(pool);
                PoolAnsichtSchreiben();
                File.Delete(AltePoolAnsichtDatei);
                return;
            }
            if (pool == null) return;
            PoolAnsichtUebernehmen(pool);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    /// <summary>Gemerkte Filter übernehmen.</summary>
    private static void PoolAnsichtUebernehmen(PoolAnsichtDaten pool)
    {
        _poolHell = pool.Hell;
        _poolVerborgen.Clear();
        if (pool.Verborgen != null) { _poolVerborgen.UnionWith(pool.Verborgen); return; }
    }

    private static void PoolAnsichtSchreiben()
    {
        if (_ansicht == null) return;
        _ansicht.Pool = new PoolAnsichtDaten { Verborgen = _poolVerborgen.Order().ToList(), Hell = _poolHell };
        AnsichtDateiSchreiben(null);
    }

    /// <summary>1.207: Wann zuletzt ein Pool-Auftrag in einen Plan gezogen wurde (danach schließt Esc den Pool auch im Planer).</summary>
    private static DateTime _poolAbgelegtUm = DateTime.MinValue;

    /// <summary>Alle offenen Pool-Fenster schließen (Esc nach dem Hineinziehen).</summary>
    private static bool PoolFensterSchliessen()
    {
        var offen = Application.Current.Windows.OfType<Window>().Where(w => w.Title == "Auftragspool").ToList();
        foreach (var w in offen) w.Close();
        return offen.Count > 0;
    }

    /// <summary>
    /// 1.209 (Wunsch): Einträge, die aus dem gerade offenen Pool eingeplant wurden. Verschiebt man sie,
    /// solange der Pool offen ist, ist das nur Zurechtrücken und kommt nicht in die Historie.
    /// Wird geleert, wenn der Pool zugeht.
    /// </summary>
    private static readonly HashSet<int> _ausPoolEingeplant = new();

    private Point? _poolZiehStart;
    private PoolAuftrag? _poolZiehAuftrag;

    /// <summary>Einstellungswerte mit {USERPROFILE} aufgelöst.</summary>
    private static string PoolPfad(string? wert) =>
        (wert ?? "").Trim().Replace("{USERPROFILE}", Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), StringComparison.OrdinalIgnoreCase);

    /// <summary>Die Bereichsordner aus der Einstellung auftragspool_bereiche (Name, Pfad).</summary>
    private List<(string Name, string Pfad)> PoolBereiche(Dictionary<string, string?> einst)
    {
        string benutzer = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        string wert = einst.GetValueOrDefault("auftragspool_bereiche") ?? einst.GetValueOrDefault("auftragsordner_bereiche") ?? "";
        return wert.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(PoolPfad).Where(p => p.Length > 0)
                   .Select(p => OneDriveSuche.Finden(p, benutzer, ordner: true))
                   .Select(p => (Erweiterungen.Auftraege.BereichName(p), p)).ToList();
    }

    private void AuftragspoolZeigen()
    {
        if (_db == null) return;
        if (_poolFenster != null) { _poolFenster.Activate(); return; }
        var db = _db;
        if (!db.HatAuftragspool)
        {
            Hinweis("Die Datenbank hat noch keinen Auftragspool. Bitte den Planer einmal mit Schreibrecht starten (dann wird die Tabelle angelegt).");
            return;
        }
        PoolAnsichtLesen();
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var fenster = new Window
        {
            Title = "Auftragspool", Width = 1250, Height = 760, MinWidth = 700, MinHeight = 400,
            Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        fenster.Closed += (_, _) => _poolFenster = null;
        _poolFenster = fenster;

        Button Knopf(string text, string tipp)
        {
            var k = new Button { Content = text, Style = knopfStil, Margin = new Thickness(0, 0, 6, 0), ToolTip = tipp };
            return Knoepfe.Normal(k);
        }
        TextBlock Leise(string text) => new() { Text = text, Foreground = leise, FontSize = 12, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 4, 0) };

        // ---- oben: Suche und Filter ------------------------------------
        var suche = new TextBox { Width = 260, FontSize = 13, Padding = new Thickness(3), ToolTip = "Sucht in allem: Ort, Nummern, Tätigkeit, Notizen, Text der PDFs …" };
        var status = new ComboBox { Width = 90, ItemsSource = new[] { "Offen", "Neu", "Fertig", "Weg", "Alle" }, SelectedIndex = 0,
                                    ToolTip = "Offen = alles noch nicht Fertige, Neu = offen und noch nie im Plan" };
        var nurFrei = new CheckBox { Content = "nur noch nicht eingeplant", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 0, 0) };
        var filter = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        filter.Children.Add(Leise("Suchen"));
        filter.Children.Add(suche);
        filter.Children.Add(Leise("Status"));
        filter.Children.Add(status);
        filter.Children.Add(nurFrei);

        // 1.263: Knöpfe der Plugins (z. B. heruntergeladene Aufträge anlegen)
        var pluginKnoepfe = Erweiterungen.Auftraege.PoolKnoepfe.Select(k => (Knopf: Knopf("…", ""), k.Beschriftung, k.Klick)).ToList();
        var uebernehmen = Knopf("In markierte Planzeile", "Den markierten Auftrag in die markierte Zeile des Plans eintragen.\n" +
                                "Auch: Doppelklick auf Nummer/Status, oder den Auftrag mit der Maus in den Plan ziehen.");
        var ordnerAuf = Knopf("Ordner öffnen", "Den Auftragsordner im Explorer öffnen");
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        foreach (var k in pluginKnoepfe) knoepfe.Children.Add(k.Knopf);
        if (pluginKnoepfe.Count > 0) knoepfe.Children.Add(new Border { Width = 18 });
        knoepfe.Children.Add(uebernehmen);
        knoepfe.Children.Add(ordnerAuf);

        // ---- Liste ----------------------------------------------------------
        bool darfAendern = !db.NurLesen;
        var liste = new DataGrid
        {
            AutoGenerateColumns = false, IsReadOnly = !darfAendern, SelectionMode = DataGridSelectionMode.Single, HeadersVisibility = DataGridHeadersVisibility.Column,
            CanUserAddRows = false, CanUserDeleteRows = false, GridLinesVisibility = DataGridGridLinesVisibility.None, FontSize = 12.5,
            EnableRowVirtualization = true, RowHeaderWidth = 0, AlternationCount = 2, BorderThickness = new Thickness(1)
        };
        // 1.201: in Pixeln rollen (sonst springt das Rad-Klick-Rollen zeilenweise), Virtualisierung bleibt
        VirtualizingPanel.SetScrollUnit(liste, ScrollUnit.Pixel);
        void Spalte(string kopf, string feld, double breite, bool umbruch = false, bool aenderbar = false)
        {
            var sp = new DataGridTextColumn
            {
                Header = aenderbar
                    ? new TextBlock { Text = kopf, FontStyle = FontStyles.Italic,
                                      ToolTip = "Änderbar: Zelle anklicken und tippen (oder F2). Enter speichert, Esc verwirft." }
                    : kopf,
                Width = breite, IsReadOnly = !aenderbar,
                Binding = new System.Windows.Data.Binding(feld) { Mode = aenderbar ? System.Windows.Data.BindingMode.TwoWay : System.Windows.Data.BindingMode.OneWay }
            };
            var stil = new Style(typeof(TextBlock));
            stil.Setters.Add(new Setter(TextBlock.MarginProperty, new Thickness(3, 2, 3, 2)));
            if (umbruch) stil.Setters.Add(new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap));
            sp.ElementStyle = stil;
            if (aenderbar)
            {
                var feldStil = new Style(typeof(TextBox));
                feldStil.Setters.Add(new Setter(TextBox.TextWrappingProperty, TextWrapping.Wrap));
                feldStil.Setters.Add(new Setter(TextBox.AcceptsReturnProperty, false));
                sp.EditingElementStyle = feldStil;
            }
            liste.Columns.Add(sp);
        }
        Spalte("Ablage", nameof(PoolAuftrag.Bereich), 48);
        Spalte("Status", nameof(PoolAuftrag.StatusText), 50);
        Spalte("Auftrag", nameof(PoolAuftrag.AuftragText), 105);
        Spalte("Ort", nameof(PoolAuftrag.Ort), 110, umbruch: true, aenderbar: true);
        Spalte("Zusatz", nameof(PoolAuftrag.OrtZusatz), 120, umbruch: true, aenderbar: true);
        Spalte("Tätigkeit", nameof(PoolAuftrag.Taetigkeit), 260, umbruch: true, aenderbar: true);
        Spalte("Anlage", nameof(PoolAuftrag.AnlagenText), 110, umbruch: true);
        Spalte("Ausführung", nameof(PoolAuftrag.AusfuehrungText), 115);
        Spalte("Im Plan", nameof(PoolAuftrag.ImPlanText), 120);
        Spalte("Notiz", nameof(PoolAuftrag.Planungsnotiz), 160, umbruch: true, aenderbar: true);
        Spalte("Von", nameof(PoolAuftrag.SteuererKuerzel), 45, aenderbar: true);
        Spalte("Datum", nameof(PoolAuftrag.DatumText), 62);
        Spalte(PoolAuftrag.MarkierungName, nameof(PoolAuftrag.MarkierungText), 52);
        var ausSpalte = liste.Columns[^1];   // 1.263: nur sichtbar, wenn ein Auftrag so markiert ist
        Spalte("Bestellung", nameof(PoolAuftrag.BestellNr), 85);   // 1.208: ganz hinten (Wunsch)

        // ---- rechts: alles zum Auftrag --------------------------------------
        var details = new TextBox
        {
            IsReadOnly = true, TextWrapping = TextWrapping.Wrap, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            FontSize = 12.5, Padding = new Thickness(6), BorderThickness = new Thickness(1)
        };
        details.SetResourceReference(BackgroundProperty, "FeldHintergrund");
        details.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        // 1.201: Notiz zur Planung/Steuerung (alles andere steht im Auftrag selbst)
        var notiz = new TextBox
        {
            TextWrapping = TextWrapping.Wrap, AcceptsReturn = true, Height = 64, FontSize = 12.5, Padding = new Thickness(4),
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, IsEnabled = false, IsReadOnly = !darfAendern,
            ToolTip = "Nur für Planung und Steuerung (z. B. „erst nach Freischaltung“, „mit Kran“). Alles andere steht im Auftrag."
        };
        notiz.SetResourceReference(BackgroundProperty, "FeldHintergrund");
        notiz.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        var historie = new TextBlock { Foreground = schrift, FontSize = 12.5, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(2, 0, 0, 8) };
        var rechts = new DockPanel();
        var notizKopf = new TextBlock { Text = "Notiz zur Planung / Steuerung", Foreground = leise, FontSize = 12, Margin = new Thickness(2, 8, 0, 2) };
        var historieKopf = new TextBlock { Text = "Historie im Plan", Foreground = leise, FontSize = 12, Margin = new Thickness(2, 0, 0, 2) };
        var historieRollen = new ScrollViewer { Content = historie, MaxHeight = 190, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        // oben Historie, unten die Notiz (1.202, Wunsch), dazwischen alles zum Auftrag
        foreach (var t in new FrameworkElement[] { historieKopf, historieRollen }) { DockPanel.SetDock(t, Dock.Top); rechts.Children.Add(t); }
        foreach (var t in new FrameworkElement[] { notiz, notizKopf }) { DockPanel.SetDock(t, Dock.Bottom); rechts.Children.Add(t); }
        rechts.Children.Add(details);
        var mitte = new Grid();
        mitte.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star) });
        mitte.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(6) });
        mitte.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.3, GridUnitType.Star) });
        var listenBereich = new DockPanel();   // Liste mit Statuszeile und Filtern darunter (1.203)
        mitte.Children.Add(listenBereich);
        var trenner = new GridSplitter { Width = 6, HorizontalAlignment = HorizontalAlignment.Stretch, Background = Brushes.Transparent };
        Grid.SetColumn(trenner, 1);
        mitte.Children.Add(trenner);
        Grid.SetColumn(rechts, 2);
        mitte.Children.Add(rechts);

        // ---- unten: Statuszeile mit Filtern (1.201) -------------------------
        var zeile = new TextBlock { Foreground = leise, FontSize = 12, Margin = new Thickness(2, 0, 0, 0), TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        CheckBox Schalter(string text, bool an, string tipp) => new()
        {
            Content = text, IsChecked = an, Foreground = schrift, FontSize = 12.5, Margin = new Thickness(14, 0, 0, 0),
            VerticalAlignment = VerticalAlignment.Center, ToolTip = tipp
        };
        var ablagen = new StackPanel { Orientation = Orientation.Horizontal };   // ein Schalter je Ablage (1.263)
        // Sonne: Hintergründe der Liste hell und dezent (1.203, Wunsch)
        var sonne = new Button
        {
            Content = SonnenBild(out var sonnenKreis), Style = knopfStil, Padding = new Thickness(6, 3, 6, 3), Margin = new Thickness(14, 0, 0, 0),
            ToolTip = "Hintergründe der Liste hell und dezent (nochmal klicken: Farben des Designs)"
        };
        var schalter = new StackPanel { Orientation = Orientation.Horizontal };
        schalter.Children.Add(new TextBlock { Text = "Zeigen:", Foreground = leise, FontSize = 12, VerticalAlignment = VerticalAlignment.Center });
        schalter.Children.Add(ablagen);
        schalter.Children.Add(sonne);
        var unten = new DockPanel { Margin = new Thickness(0, 6, 0, 0) };
        DockPanel.SetDock(schalter, Dock.Right);
        unten.Children.Add(schalter);
        unten.Children.Add(zeile);
        DockPanel.SetDock(unten, Dock.Bottom);
        listenBereich.Children.Add(unten);
        listenBereich.Children.Add(liste);

        void Faerben()
        {
            PoolListeFaerben(liste, _poolHell);
            // 1.206 (Wunsch): an = Sonne ausgefüllt (nicht gelb), aus = nur Umriss
            sonnenKreis.Fill = _poolHell ? schrift : Brushes.Transparent;
        }
        Faerben();
        sonne.Click += (_, _) => { _poolHell = !_poolHell; Faerben(); PoolAnsichtSchreiben(); };

        var aufbau = new DockPanel { Margin = new Thickness(12) };
        DockPanel.SetDock(filter, Dock.Top);
        DockPanel.SetDock(knoepfe, Dock.Top);
        aufbau.Children.Add(filter);
        aufbau.Children.Add(knoepfe);
        aufbau.Children.Add(mitte);
        fenster.Content = aufbau;

        // ---- Daten -----------------------------------------------------------
        var pool = new List<PoolAuftrag>();

        void Filtern()
        {
            // Eine angefangene Änderung in der Liste erst übernehmen (neue Liste während Bearbeiten geht nicht)
            try { liste.CommitEdit(DataGridEditingUnit.Row, true); }
            catch (InvalidOperationException fehler) { Fehlerprotokoll.Schreiben(fehler); liste.CancelEdit(DataGridEditingUnit.Row); }
            string s = suche.Text.Trim();
            var woerter = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            string st = ((string)status.SelectedItem).ToLowerInvariant();
            bool Bereich(PoolAuftrag a) => string.IsNullOrEmpty(a.Bereich) || !_poolVerborgen.Contains(a.Bereich);
            var treffer = pool.Where(a =>
                    Bereich(a)
                    && (st == "alle" || (st == "neu" ? a.StatusText == "neu" : a.Status == st))
                    && (nurFrei.IsChecked != true || a.Eingeplant == 0)
                    && woerter.All(w => Suchtext(a).Contains(w, StringComparison.OrdinalIgnoreCase)))
                .OrderByDescending(a => a.OrdnerDatum ?? a.AusfuehrungVon ?? DateOnly.MinValue)
                .ThenByDescending(a => a.Id).ToList();
            var vorher = liste.SelectedItem as PoolAuftrag;
            liste.ItemsSource = treffer;
            if (vorher != null) liste.SelectedItem = treffer.FirstOrDefault(t => t.Id == vorher.Id);
            zeile.Text = $"{treffer.Count} von {pool.Count} Aufträgen.";
        }
        static string Suchtext(PoolAuftrag a) =>
            string.Join(" ", a.OrdnerName, a.AuftragNr, a.BestellNr, a.ListenNr, a.Ort, a.OrtZusatz, a.PlanOrt, a.Taetigkeit, a.Beschreibung,
                        a.Betreiber, a.Ansprechpartner, a.Notizen, a.Bemerkung, a.Leitung, a.SteuererKuerzel,
                        a.Masten, a.Stationen, a.Planungsnotiz, a.Volltext);

        async void Laden(string? meldung = null)
        {
            using var messung = Leistungsprotokoll.Messen("Auftragspool laden");   // 1.210
            zeile.Text = "Lade den Pool …";
            try
            {
                pool = await Task.Run(db.PoolLaden);
                AblagenSchalter();
                ausSpalte.Visibility = pool.Any(a => a.Markiert) ? Visibility.Visible : Visibility.Collapsed;
                Filtern();
                if (meldung != null) zeile.Text = meldung + "   " + zeile.Text;
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); zeile.Text = "Der Pool konnte nicht geladen werden: " + fehler.Message; }
            KnoepfeBeschriften();
        }

        void KnoepfeBeschriften()
        {
            foreach (var (knopf, beschriftung, _) in pluginKnoepfe)
            {
                try { knopf.Content = beschriftung(); }
                catch (Exception fehler) { Fehlerprotokoll.Schreiben("Pool-Knopf (Plugin)", fehler); }
            }
        }

        // Ein Schalter je Ablage, die im Pool vorkommt (gemerkt wird, was ausgeblendet ist)
        void AblagenSchalter()
        {
            var namen = pool.Where(a => a.Status != "weg").Select(a => a.Bereich)   // 1.264: Ablagen, in denen alles "weg" ist, ohne Schalter
                            .Where(b => !string.IsNullOrEmpty(b)).Select(b => b!)
                            .Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.OrdinalIgnoreCase).ToList();
            ablagen.Children.Clear();
            foreach (var name in namen)
            {
                var c = Schalter(name, !_poolVerborgen.Contains(name), $"Aufträge aus „{name}“ zeigen");
                c.Click += (_, _) =>
                {
                    if (c.IsChecked == true) _poolVerborgen.Remove(name); else _poolVerborgen.Add(name);
                    Filtern();
                    PoolAnsichtSchreiben();
                };
                ablagen.Children.Add(c);
            }
        }

        suche.TextChanged += (_, _) => Filtern();
        status.SelectionChanged += (_, _) => Filtern();
        nurFrei.Click += (_, _) => Filtern();

        // ---- rechts: Details, Notiz, Historie --------------------------------
        PoolAuftrag? gezeigt = null;
        int historieNr = 0;
        void NotizSpeichern()
        {
            if (gezeigt is not { } a || !darfAendern) return;
            string? neu = string.IsNullOrWhiteSpace(notiz.Text) ? null : notiz.Text.Trim();
            if (neu == a.Planungsnotiz) return;
            try { db.PoolNotizSpeichern(a.Id, neu); a.Planungsnotiz = neu; zeile.Text = "Notiz gespeichert."; }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); zeile.Text = "Die Notiz konnte nicht gespeichert werden: " + fehler.Message; }
        }
        async void Zeigen()
        {
            NotizSpeichern();
            gezeigt = liste.SelectedItem as PoolAuftrag;
            details.Text = gezeigt is { } a ? PoolDetails(a) : "";
            notiz.IsEnabled = gezeigt != null;
            notiz.Text = gezeigt?.Planungsnotiz ?? "";
            historie.Text = "";
            if (gezeigt is not { } g) return;
            int nr = ++historieNr;
            historie.Text = "…";
            try
            {
                var h = await Task.Run(() => db.PoolHistorie(g));
                if (nr == historieNr) PoolHistorieZeigen(historie, g, h.Tage, h.Verschoben);
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); if (nr == historieNr) historie.Text = "Historie nicht lesbar: " + fehler.Message; }
        }
        liste.SelectionChanged += (_, _) => Zeigen();
        notiz.LostKeyboardFocus += (_, _) => NotizSpeichern();
        fenster.Closing += (_, _) => NotizSpeichern();

        // ---- Werte in der Liste ändern (1.201) -------------------------------
        liste.RowEditEnding += (_, e) =>
        {
            if (e.EditAction != DataGridEditAction.Commit || e.Row.Item is not PoolAuftrag a) return;
            // Erst nach dem Übernehmen der Zelle speichern (die Bindung schreibt erst danach in den Auftrag)
            Dispatcher.BeginInvoke(() =>
            {
                try
                {
                    a.Ort = Leer(a.Ort); a.OrtZusatz = Leer(a.OrtZusatz); a.Taetigkeit = Leer(a.Taetigkeit);
                    a.SteuererKuerzel = Leer(a.SteuererKuerzel); a.Planungsnotiz = Leer(a.Planungsnotiz);
                    db.PoolSpeichern(a);
                    db.PoolNotizSpeichern(a.Id, a.Planungsnotiz);
                    zeile.Text = $"Gespeichert: {a.PlanNummer ?? a.OrtText}. (Der Ordnername bleibt, wie er ist.)";
                    if (a == gezeigt) { details.Text = PoolDetails(a); notiz.Text = a.Planungsnotiz ?? ""; }
                }
                catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); Hinweis("Die Änderung konnte nicht gespeichert werden:\n\n" + fehler.Message); }
            }, System.Windows.Threading.DispatcherPriority.Background);
        };
        static string? Leer(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

        // Doppelklick: auf änderbaren Spalten bearbeiten, sonst in die markierte Planzeile
        liste.MouseDoubleClick += (_, e) =>
        {
            var d = e.OriginalSource as DependencyObject;
            if (SucheEltern<DataGridRow>(d) == null || liste.SelectedItem is not PoolAuftrag a) return;
            if (SucheEltern<DataGridCell>(d) is { Column.IsReadOnly: false } && darfAendern) return;
            if (PoolUebernehmen(a)) { PoolGeaendert?.Invoke(); zeile.Text = "Übernommen."; }
        };
        uebernehmen.Click += (_, _) =>
        {
            if (liste.SelectedItem is PoolAuftrag a) { if (PoolUebernehmen(a)) { PoolGeaendert?.Invoke(); zeile.Text = "Übernommen."; } }
            else zeile.Text = "Bitte zuerst einen Auftrag in der Liste markieren.";
        };

        // ---- Auftrag mit der Maus in den Plan ziehen (1.201) -----------------
        liste.PreviewMouseLeftButtonDown += (_, e) =>
        {
            _poolZiehStart = null;
            var d = e.OriginalSource as DependencyObject;
            if (SucheEltern<DataGridCell>(d) is not { IsEditing: false } || SucheEltern<DataGridRow>(d)?.Item is not PoolAuftrag a) return;
            if (SucheEltern<ScrollBar>(d) != null) return;
            _poolZiehStart = e.GetPosition(liste);
            _poolZiehAuftrag = a;
        };
        liste.PreviewMouseLeftButtonUp += (_, _) => _poolZiehStart = null;
        liste.PreviewMouseMove += (_, e) =>
        {
            if (_poolZiehStart is not Point start || _poolZiehAuftrag is not { } a) return;
            if (e.LeftButton != MouseButtonState.Pressed) { _poolZiehStart = null; return; }
            var jetzt = e.GetPosition(liste);
            if (Math.Abs(jetzt.X - start.X) < SystemParameters.MinimumHorizontalDragDistance
                && Math.Abs(jetzt.Y - start.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            _poolZiehStart = null;
            zeile.Text = "In eine Zeile im Plan ziehen und loslassen …";
            DragDrop.DoDragDrop(liste, new DataObject(PoolFormat, a), DragDropEffects.Copy);
        };

        // ---- Rad-Klick-Rollen und seitlich kippen (1.201) --------------------
        ScrollViewer? Roller() => SucheKind<ScrollViewer>(liste);
        AutoRollenAn(fenster, e => Drueber(liste, e) && Roller() is { } r ? (liste, r) : (null, null));
        SeitlichRollenAn(fenster, () => fenster.IsMouseOver && liste.IsMouseOver ? Roller() : null);

        Action neuLaden = () => Laden();
        PoolGeaendert += neuLaden;
        fenster.Closed += (_, _) =>
        {
            PoolGeaendert -= neuLaden;
            if (!Application.Current.Windows.OfType<Window>().Any(w => w.Title == "Auftragspool" && w != fenster))
                _ausPoolEingeplant.Clear();
        };
        ordnerAuf.Click += (_, _) =>
        {
            if (liste.SelectedItem is not PoolAuftrag a) return;
            if (a.OrdnerPfad is { } p && Directory.Exists(p)) Process.Start(new ProcessStartInfo(p) { UseShellExecute = true });
            else if (a.SapLink is { } l && Auftragssuche.IstLink(l)) Process.Start(new ProcessStartInfo(l) { UseShellExecute = true });
            else zeile.Text = "Zu diesem Auftrag gibt es keinen Ordner (mehr).";
        };

        // ---- Ordner und Plugin-Quellen automatisch einlesen (1.202, Wunsch: keine Knöpfe mehr) ----
        // Nur Ordnernamen (es werden keine Dateien geöffnet) und was Plugins liefern. Fehler stehen nur in der Statuszeile.
        DateTime zuletzt = DateTime.MinValue;
        bool laeuft = false;
        async void Abgleichen()
        {
            if (laeuft || db.NurLesen) return;
            laeuft = true;
            using var messung = Leistungsprotokoll.Messen("Auftragspool abgleichen");   // 1.210
            zuletzt = DateTime.Now;
            var meldungen = new List<string>();
            try
            {
                var einst = db.LadeEinstellungswerte();
                var bereiche = PoolBereiche(einst);
                var da = bereiche.Where(b => Directory.Exists(b.Pfad)).ToList();
                var fehlen = bereiche.Except(da).Select(b => b.Pfad).ToList();
                var quellen = Erweiterungen.Auftraege.PoolQuellen.ToList();
                zeile.Text = "Lese Aufträge ein …";
                await Task.Run(() =>
                {
                    if (da.Count > 0)
                    {
                        var gefunden = da.SelectMany(b => Auftragspool.OrdnerEinlesen(b.Pfad, b.Name)).ToList();
                        var (n, g, w) = db.PoolOrdnerAbgleichen(gefunden, da.Select(b => b.Pfad).ToList());
                        if (n + g + w > 0) meldungen.Add($"Ordner: {n} neu, {g} geändert, {w} nicht mehr da.");
                    }
                    foreach (var q in quellen)   // 1.263: z. B. eine Excel-Liste aus einem Plugin
                    {
                        try { if (q.Einlesen() is { Length: > 0 } m) meldungen.Add(m); }
                        catch (Exception fehler)
                        {
                            Fehlerprotokoll.Schreiben("Pool-Quelle " + q.Anzeige, fehler);
                            meldungen.Add($"{q.Anzeige}: {Fehlerprotokoll.VerstaendlichKurz(fehler)}");
                        }
                    }
                });
                if (fehlen.Count > 0) meldungen.Add("Ordner nicht gefunden: " + string.Join(", ", fehlen) + " (Einstellung auftragspool_bereiche).");
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); meldungen.Add("Einlesen hat nicht geklappt: " + fehler.Message); }
            finally { laeuft = false; }
            Laden(meldungen.Count > 0 ? string.Join("  ", meldungen) : null);
        }
        fenster.Activated += (_, _) => { if ((DateTime.Now - zuletzt).TotalMinutes >= 5) Abgleichen(); };

        foreach (var (knopf, _, klick) in pluginKnoepfe)
            knopf.Click += (_, _) =>
            {
                int angelegt = 0;
                try { angelegt = klick(fenster); }
                catch (Exception fehler) { Fehlerprotokoll.Schreiben("Pool-Knopf (Plugin)", fehler); Hinweis("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler)); }
                Laden(angelegt > 0 ? $"{angelegt} neue Aufträge angelegt." : null);
            };

        // 1.207 (Wunsch): Esc schließt den Pool (nicht während Rad-Klick-Rollen oder beim Bearbeiten einer Zelle,
        // da nimmt Esc zuerst die Änderung zurück)
        fenster.KeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape || e.Handled || RolltGerade) return;
            if (Keyboard.FocusedElement is DependencyObject f && SucheEltern<DataGridCell>(f) is { IsEditing: true }) return;
            e.Handled = true;
            fenster.Close();
        };
        fenster.Loaded += (_, _) => { Laden(); suche.Focus(); };   // Abgleichen kommt mit dem ersten Activated
        fenster.Show();
    }

    /// <summary>Alles, was zum Auftrag bekannt ist, als Text (rechts im Pool-Fenster).</summary>
    private static string PoolDetails(PoolAuftrag a)
    {
        var sb = new System.Text.StringBuilder();
        void Z(string name, object? wert)
        {
            string t = wert switch { DateOnly d => d.ToString("dd.MM.yyyy"), null => "", _ => wert.ToString() ?? "" };
            if (t.Trim().Length > 0) sb.Append(name).Append(": ").AppendLine(t.Trim());
        }
        Z("Auftragsnummer", a.AuftragNr); Z("Bestellnummer", a.BestellNr); Z(PoolAuftrag.ListenNrName, a.ListenNr);
        Z("Ablage", string.Join(" \\ ", new[] { a.Bereich, a.Ablage }.Where(x => !string.IsNullOrEmpty(x))));
        Z("Status", a.Status); Z("Im Plan", a.ImPlanText);
        Z("Ort", a.OrtText); Z("PLZ", a.Plz); Z("Ort im Lageplan", a.PlanOrt); Z("Leitung / Mast", a.Leitung);
        Z("Masten (erkannt)", a.Masten); Z("Stationen (erkannt)", a.Stationen);
        Z("Tätigkeit", a.Taetigkeit);
        if (a.Beschreibung != a.Taetigkeit) Z("Auftragsbeschreibung", a.Beschreibung);
        Z("Leistungsart", a.Leistungsart); Z("Kunde", a.Kunde);
        Z("Anlagenbetreiber", a.Betreiber); Z("Tel. Betreiber", a.BetreiberTel);
        Z("Ansprechpartner", a.Ansprechpartner); Z("Tel. Ansprechpartner", a.AnsprechpartnerTel);
        Z("Ausführung", a.AusfuehrungText); Z("Priorität", a.Prioritaet); Z("Auftrag erstellt", a.AuftragDatum);
        Z("Firmen", a.Firmen); Z("Bemerkung Netzbetrieb", a.Bemerkung); Z("Weitere Hinweise", a.WeitereHinweise);
        Z("Verbunden mit Auftrag", a.VerbundenerAuftrag); Z("Arbeitsmethode", a.Arbeitsmethode);
        Z("Geforderte Unterlagen", a.Unterlagen); Z("Notizen im Lageplan", a.Notizen);
        if (a.Markiert) Z("Hinweis", "markiert: " + PoolAuftrag.MarkierungName);
        Z("Kürzel", a.SteuererKuerzel); Z("Datum im Ordnernamen", a.OrdnerDatum);
        Z("Ordner", a.OrdnerPfad); Z("Quelle", Erweiterungen.Auftraege.QuellenName(a.Quelle));
        if (a.EingelesenAm is { } e) Z("Eingelesen", e.ToString("dd.MM.yyyy HH:mm"));
        if (a.Volltext is { Length: > 0 } v) sb.AppendLine().AppendLine("———— Ganzer Text ————").Append(v);
        return sb.ToString();
    }

    /// <summary>
    /// 1.201: Wie oft und wo der Auftrag schon im Plan stand, mit Verschiebungen.
    /// 1.208 (Wunsch): Datum und Namen sind anklickbar und springen im Plan zum Eintrag.
    /// </summary>
    private void PoolHistorieZeigen(TextBlock ziel, PoolAuftrag a, List<PlanerDatenbank.PoolPlanTag> tage, List<PlanerDatenbank.PoolVerschiebung> verschoben)
    {
        ziel.Inlines.Clear();
        if (a.PlanNummer == null) { ziel.Text = "Ohne Nummer lässt sich nichts im Plan finden."; return; }
        if (tage.Count == 0 && verschoben.Count == 0) { ziel.Text = "Noch nie im Plan (Status „neu“)."; return; }
        var de = new System.Globalization.CultureInfo("de-DE");
        var nachTag = tage.GroupBy(t => t.Datum).ToList();
        string kopf = $"{nachTag.Count} Tag(e) im Plan, {tage.Count} Einträge";
        int neuPlanen = tage.Count(t => t.NeuPlanenGrund != null || (t.Status ?? "").Contains("neu planen", StringComparison.OrdinalIgnoreCase));
        if (neuPlanen > 0) kopf += $", {neuPlanen}× neu planen";
        if (verschoben.Count > 0) kopf += $", {verschoben.Count}× verschoben";
        ziel.Inlines.Add(new System.Windows.Documents.Run(kopf + ".\n"));

        System.Windows.Documents.Hyperlink Link(string text, PlanerDatenbank.PoolPlanTag t)
        {
            var l = new System.Windows.Documents.Hyperlink(new System.Windows.Documents.Run(text))
            {
                Foreground = ziel.Foreground, Cursor = Cursors.Hand, ToolTip = "Im Plan zu diesem Eintrag springen"
            };
            l.Click += (_, _) => EintragZeigen(t.EinsatzId, t.Datum);
            return l;
        }
        foreach (var g in nachTag)
        {
            ziel.Inlines.Add(new System.Windows.Documents.Run("• "));
            ziel.Inlines.Add(Link(g.Key.ToString("ddd dd.MM.yy", de), g.First()));
            ziel.Inlines.Add(new System.Windows.Documents.Run("  "));
            bool erster = true;
            foreach (var t in g.GroupBy(x => x.Wer).Select(x => x.First()))
            {
                if (!erster) ziel.Inlines.Add(new System.Windows.Documents.Run(", "));
                ziel.Inlines.Add(Link(t.Wer, t));
                erster = false;
            }
            var status = g.Select(t => t.Status).FirstOrDefault(x => x != null);
            var grund = g.Select(t => t.NeuPlanenGrund).FirstOrDefault(x => x != null);
            if (status != null) ziel.Inlines.Add(new System.Windows.Documents.Run($"  [{status}{(grund != null ? ", " + grund : "")}]"));
            ziel.Inlines.Add(new System.Windows.Documents.LineBreak());
        }
        foreach (var v in verschoben)
        {
            string am = v.Am is { } z ? z.ToString("dd.MM. HH:mm") + ": " : "";
            ziel.Inlines.Add(new System.Windows.Documents.Run($"↷ {am}{v.VonDatum:dd.MM.yy} {v.VonWem} → {v.NachDatum:dd.MM.yy} {v.NachWem}"));
            ziel.Inlines.Add(new System.Windows.Documents.LineBreak());
        }
    }

    /// <summary>1.208: Im Plan in die Woche wechseln und den Eintrag markieren (Spalte Auftrag), Planer nach vorn.</summary>
    private void EintragZeigen(int einsatzId, DateOnly datum)
    {
        if (Datumshilfe.Montag(datum) != _angezeigterMontag) ZeigeWoche(datum);
        var zeile = _zeilen.FirstOrDefault(z => z.EinsatzId == einsatzId);
        Activate();
        if (zeile == null)
        {
            Statuszeile.Text = $"{Datumshilfe.AnzeigeMitWochentag(datum)}: Der Eintrag ist gerade ausgeblendet (Gruppe abgehakt oder Me-Modus).";
            return;
        }
        if ((SpalteVon("Auftrag") ?? SpalteVon("Taetigkeit")) is { } spalte) ZelleAuswaehlen(zeile, spalte);
        Statuszeile.Text = $"{Datumshilfe.AnzeigeMitWochentag(datum)}, {zeile.Name}: Eintrag aus dem Auftragspool.";
        _poolAbgelegtUm = DateTime.Now;   // Esc im Planer schließt jetzt den Pool (wie nach dem Hineinziehen)
    }

    /// <summary>Den Auftrag in die markierte Planzeile schreiben (wie Nachschlagen einer Nummer).</summary>
    private bool PoolUebernehmen(PoolAuftrag a)
    {
        if (Plan.CurrentCell.Item is not PlanZeile zeile || zeile.Art is Zeilenart.Tageskopf or Zeilenart.NichtImPlan)
        {
            Hinweis("Bitte zuerst im Plan die Zeile anklicken, in die der Auftrag soll (oder den Auftrag mit der Maus hineinziehen).");
            return false;
        }
        return PoolUebernehmen(a, zeile);
    }

    /// <summary>
    /// 1.445: Die Werte, die ein Auftrag (Pool oder Ordner) in eine Zeile schreibt: Tätigkeit, Ort, Auftrag mit Link,
    /// dazu was Plugins ergänzen (Produkt, Org). Nur ausrechnen, nicht speichern (auch für das Terminfenster).
    /// </summary>
    private List<(string Spalte, object? Wert)> PoolWerteBauen(PoolAuftrag a, string? nummer, Zeilenart art)
    {
        var einst = _db!.LadeEinstellungswerte();
        string benutzer = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        var zuordnungen = OneDriveSuche.VorOrt(OneDrivePfad.Zuordnungen(einst, benutzer), benutzer);
        string? link = a.OrdnerPfad is { } p ? Auftragssuche.OrdnerLink(p, zuordnungen) : null;
        link ??= a.SapLink;

        var werte = new List<(string Spalte, object? Wert)>
        {
            ("taetigkeit", Leer(a.Taetigkeit)), ("ort", Leer(a.OrtText)), ("ort_link", a.OrtLink),
            ("auftrag_nr", Leer(nummer ?? a.PlanNummer)), ("auftrag_link", link),
        };
        // 1.263: Plugins können Werte dazugeben oder ändern (z. B. Produkt oder eine Org wie "AV")
        if (Erweiterungen.Auftraege.PoolWerte(a) is { } plugin)
        {
            foreach (var (spalte, wert) in plugin.Werte)
            {
                werte.RemoveAll(w => w.Spalte == spalte);
                werte.Add((spalte, wert));
            }
            if (plugin.Org is { } org && art == Zeilenart.Person
                && _orgs.FirstOrDefault(x => x.Text.Equals(org, StringComparison.OrdinalIgnoreCase))?.Id is int orgId)
                werte.Insert(0, ("org_id", orgId));
        }
        return werte;

        static string? Leer(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();
    }

    /// <summary>Den Auftrag in diese Planzeile schreiben (1.201: auch beim Hineinziehen).</summary>
    private bool PoolUebernehmen(PoolAuftrag a, PlanZeile zeile, string? nummer = null, bool fragen = true, string quelle = "aus dem Pool")
    {
        if (_db == null || Plan.IsReadOnly) { Hinweis("Hier darfst du nichts eintragen."); return false; }
        // Steht da schon ein anderer Auftrag oder eine Tätigkeit? Dann erst fragen.
        if (fragen && zeile.EinsatzId != null && (!string.IsNullOrWhiteSpace(zeile.Taetigkeit) || !string.IsNullOrWhiteSpace(zeile.Auftrag))
            && !string.Equals(zeile.Auftrag?.Trim(), a.PlanNummer, StringComparison.OrdinalIgnoreCase))
        {
            string da = string.Join(" · ", new[] { zeile.Taetigkeit, zeile.Auftrag }.Where(t => !string.IsNullOrWhiteSpace(t)));
            if (Meldung.Show(this, $"Bei {zeile.Name} am {Datumshilfe.Anzeige(zeile.Datum)} steht schon:\n\n{da}\n\n" +
                                   $"Mit Auftrag {a.PlanNummer} überschreiben?", "Auftrag eintragen",
                             MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Überschreiben", "Abbrechen" }) != MessageBoxResult.Yes) return false;
        }
        var werte = PoolWerteBauen(a, nummer, zeile.Art);
        if (_benutzer is { } ich && string.IsNullOrWhiteSpace(zeile.EingetragenVon))
        {
            werte.Add(("eingetragen_von_id", ich.Id));
            werte.Add(("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
        }
        string was = $"Auftrag {nummer ?? a.PlanNummer} {quelle} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
        if (Speichern(zeile, werte.ToArray(), was) is not int neueId) return false;
        if (_poolFenster != null || Application.Current.Windows.OfType<Window>().Any(w => w.Title == "Auftragspool"))
            _ausPoolEingeplant.Add(neueId);
        Statuszeile.Text = "Übernommen: " + was;
        return true;
    }

    /// <summary>
    /// 1.205: Sonne wie beim Helligkeitsregler: Kreis mit 8 Strahlen (gezeichnet, kein Schriftzeichen).
    /// Farbe = Schriftfarbe des Knopfs. kreis = die Mitte (an: ausgefüllt).
    /// </summary>
    private static FrameworkElement SonnenBild(out System.Windows.Shapes.Ellipse kreis)
    {
        var g = new System.Windows.Controls.Canvas { Width = 16, Height = 16 };
        System.Windows.Data.Binding Farbe() => new(nameof(Control.Foreground))
            { RelativeSource = new System.Windows.Data.RelativeSource(System.Windows.Data.RelativeSourceMode.FindAncestor, typeof(Button), 1) };
        kreis = new System.Windows.Shapes.Ellipse { Width = 7, Height = 7, StrokeThickness = 1.6 };
        System.Windows.Controls.Canvas.SetLeft(kreis, 4.5);
        System.Windows.Controls.Canvas.SetTop(kreis, 4.5);
        kreis.SetBinding(System.Windows.Shapes.Shape.StrokeProperty, Farbe());
        g.Children.Add(kreis);
        for (int i = 0; i < 8; i++)
        {
            double w = i * Math.PI / 4, c = Math.Cos(w), sn = Math.Sin(w);
            var strahl = new System.Windows.Shapes.Line
            {
                X1 = 8 + c * 5.6, Y1 = 8 + sn * 5.6, X2 = 8 + c * 7.6, Y2 = 8 + sn * 7.6,
                StrokeThickness = 1.6, StrokeStartLineCap = PenLineCap.Round, StrokeEndLineCap = PenLineCap.Round
            };
            strahl.SetBinding(System.Windows.Shapes.Shape.StrokeProperty, Farbe());
            g.Children.Add(strahl);
        }
        return g;
    }

    /// <summary>
    /// 1.201 (Wunsch): Liste in den Farben des Designs, Zeilen abwechselnd etwas heller/dunkler.
    /// Gemischt wird Feld-Hintergrund mit Schriftfarbe, das passt bei hellen und dunklen Designs.
    /// </summary>
    private static void PoolListeFaerben(DataGrid liste, bool hell)
    {
        Color Farbe(string schluessel, Color sonst) =>
            Application.Current.TryFindResource(schluessel) is SolidColorBrush b ? b.Color : sonst;
        Color feld = Farbe("FeldHintergrund", Colors.White), text = Farbe("LeisteSchrift", Colors.Black);
        Color leiste = Farbe("LeisteHintergrund", Colors.LightGray), rand = Farbe("LeisteRand", Colors.Gray);
        static Color Mischen(Color a, Color b, double anteil) => Farben.Mischen(a, b, anteil, runden: true);
        SolidColorBrush Pinsel(Color c) { var p = new SolidColorBrush(c); p.Freeze(); return p; }

        Color akzent = Farbe("MenueAkzent", Color.FromRgb(0x33, 0x99, 0xFF));
        Color kopfText = text;
        // 1.203 Sonne: nur die Zeilen der Liste fast weiß mit einem Hauch der Design-Farbe, dunkle Schrift.
        // Kopfzeile und rechte Seite bleiben im Design.
        Color grund, zeileA, zeileB, linie, markiert;
        if (hell)
        {
            // 1.205 (Wunsch): kein reines Weiß mehr, etwas milder. Die getönte Zeile (B) bleibt,
            // die andere ist ein warmes Hellgrau mit einem Hauch Akzent.
            var weiss = Color.FromRgb(0xFC, 0xFC, 0xFC);
            text = Color.FromRgb(0x22, 0x22, 0x22);
            grund = zeileA = Mischen(Color.FromRgb(0xEC, 0xEB, 0xE6), akzent, 0.05);
            zeileB = Mischen(weiss, leiste, 0.07);
            linie = Mischen(weiss, leiste, 0.18);
            markiert = Mischen(weiss, akzent, 0.28);
        }
        else
        {
            grund = feld;
            zeileA = Mischen(feld, text, 0.03);
            zeileB = Mischen(feld, text, 0.10);
            linie = Mischen(feld, text, 0.18);
            markiert = Mischen(feld, akzent, 0.45);
        }
        liste.Background = Pinsel(grund);
        liste.RowBackground = Pinsel(zeileA);
        liste.AlternatingRowBackground = Pinsel(zeileB);
        liste.Foreground = Pinsel(text);
        liste.BorderBrush = Pinsel(rand);
        liste.HorizontalGridLinesBrush = Pinsel(linie);

        var kopf = new Style(typeof(DataGridColumnHeader));
        kopf.Setters.Add(new Setter(Control.BackgroundProperty, Pinsel(leiste)));
        kopf.Setters.Add(new Setter(Control.ForegroundProperty, Pinsel(kopfText)));
        kopf.Setters.Add(new Setter(Control.BorderBrushProperty, Pinsel(rand)));
        kopf.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0, 0, 1, 1)));
        kopf.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(4, 3, 4, 3)));
        kopf.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.SemiBold));
        liste.ColumnHeaderStyle = kopf;

        // Markierte Zeile: Akzent des Designs statt Windows-Blau (auch wenn die Liste nicht den Fokus hat)
        var zelle = new Style(typeof(DataGridCell));
        zelle.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0)));
        var auswahl = new Trigger { Property = DataGridCell.IsSelectedProperty, Value = true };
        auswahl.Setters.Add(new Setter(Control.BackgroundProperty, Pinsel(markiert)));
        auswahl.Setters.Add(new Setter(Control.ForegroundProperty, Pinsel(text)));
        zelle.Triggers.Add(auswahl);
        liste.CellStyle = zelle;
    }
}
