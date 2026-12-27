// =====================================================================
//  HauptFenster.Auftragspool.cs – Fenster "Auftragspool" (1.199)
// =====================================================================
//  Zahnrad › Auftragspool …
//    * Liste aller Aufträge (Bereichsordner und was Plugins liefern)
//      mit Suche und Filtern; rechts alles, was zum Auftrag bekannt ist.
//    * Ordner und Plugin-Quellen werden automatisch eingelesen (beim Öffnen
//      und wieder, wenn das Fenster nach 5 Minuten aktiv wird; 1.202, Wunsch).
//    * 1.480: Der Pool wird im Hintergrund vorgeladen (HauptFenster.PoolVorrat.cs), beim Öffnen
//      steht die gemerkte Liste sofort da; Ladebalken unten links, solange eingelesen wird.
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
    /// <summary>1.488: Zoom der Liste in Prozent (Strg + Mausrad, zwei Finger).</summary>
    private static int _poolZoom = 100;
    /// <summary>1.625: gemerkte Spaltenreihenfolge (null = eingebaute).</summary>
    private static List<string>? _poolSpalten;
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
        _poolZoom = pool.Zoom is >= 50 and <= 300 ? pool.Zoom : 100;
        _poolSpalten = pool.Spalten;
        _poolVerborgen.Clear();
        if (pool.Verborgen != null) { _poolVerborgen.UnionWith(pool.Verborgen); return; }
    }

    private static void PoolAnsichtSchreiben()
    {
        if (_ansicht == null) return;
        _ansicht.Pool = new PoolAnsichtDaten { Verborgen = _poolVerborgen.Order().ToList(), Hell = _poolHell, Zoom = _poolZoom, Spalten = _poolSpalten };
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
    public static List<(string Name, string Pfad)> PoolBereiche(Dictionary<string, string?> einst)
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
        BlindfischListenfensterAnmelden(fenster);   // Blindfisch dieses Planerfensters gilt auch im Pool

        Button Knopf(string text, string tipp)
        {
            var k = new Button { Content = text, Style = knopfStil, Margin = new Thickness(0, 0, 6, 0), ToolTip = tipp };
            return Knoepfe.Normal(k);
        }
        TextBlock Leise(string text) => new() { Text = text, Foreground = leise, FontSize = 12, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 4, 0) };

        // ---- oben: Suche und Filter ------------------------------------
        var suche = new TextBox { Width = 260, FontSize = 13, Padding = new Thickness(3), ToolTip = "Sucht in allem: Ort, Nummern, Tätigkeit, Notizen, Text der PDFs …" };
        var status = new ComboBox { Width = 90, ItemsSource = new[] { "Offen", "Neu", "Fertig", "Weg", "Ausgeblendet", "Alle" }, SelectedIndex = 0,
                                    ToolTip = "Offen = alles noch nicht Fertige, Neu = offen und noch nie im Plan" };
        var nurFrei = new CheckBox { Content = "nur noch nicht eingeplant", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 0, 0) };
        var filter = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        filter.Children.Add(Leise("Suchen"));
        filter.Children.Add(suche);
        filter.Children.Add(Leise("Status"));
        filter.Children.Add(status);
        filter.Children.Add(nurFrei);
        // Bericht Bedienbarkeit Punkt 45 (Anwender 27.12.2026): ein Knopf setzt alle Filter zurück (oben, unten bei den
        // Ablagen und in den Spaltenköpfen). Zu sehen nur, wenn einer aktiv ist. VBA-Vergleich: ActiveSheet.ShowAllData
        var filterZurueck = Knopf("Filter zurücksetzen", "Alle Filter aus: Suche leer, Status „Offen“, alle Ablagen und alle Werte in den Spalten");
        filterZurueck.Margin = new Thickness(12, 0, 0, 0);
        filterZurueck.Visibility = Visibility.Collapsed;
        filter.Children.Add(filterZurueck);
        var kopfFilterZurueck = new List<Action>();   // je Spalte mit ▾: Filter weg und Kopf wieder normal

        // 1.263: Knöpfe der Plugins (z. B. heruntergeladene Aufträge anlegen)
        var pluginKnoepfe = Erweiterungen.Auftraege.PoolKnoepfe.Select(k => (Knopf: Knopf("…", ""), k.Beschriftung, k.Klick)).ToList();
        var uebernehmen = Knopf("In markierte Planzeile", "Den markierten Auftrag in die markierte Zeile des Plans eintragen.\n" +
                                "Auch: den Auftrag mit der Maus in den Plan ziehen. Doppelklick öffnet „Auftrag bearbeiten“.");
        var ordnerAuf = Knopf("Ordner öffnen", "Den Auftragsordner im Explorer öffnen");
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        foreach (var k in pluginKnoepfe) knoepfe.Children.Add(k.Knopf);
        var pluginAbstand = new Border { Width = 18 };
        if (pluginKnoepfe.Count > 0) knoepfe.Children.Add(pluginAbstand);
        knoepfe.Children.Add(uebernehmen);
        knoepfe.Children.Add(ordnerAuf);
        // 1.551 (Schnittstelle 10): Knöpfe der Plugins rechts neben „Ordner öffnen“ (Pool lädt danach nicht neu)
        foreach (var (text, tipp, klick) in Erweiterungen.Auftraege.PoolKnoepfeRechts)
        {
            var k = Knopf(text, tipp ?? "");
            k.Click += (_, _) =>
            {
                try { klick(fenster); }
                catch (Exception fehler) { Fehlerprotokoll.Schreiben("Pool-Knopf (Plugin)", fehler); Hinweis("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler)); }
            };
            knoepfe.Children.Add(k);
        }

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
        PoolZoomEinrichten(liste);
        // Tab verlässt die Liste (nicht Zelle für Zelle), außer beim Bearbeiten einer Zelle: dort geht Tab wie bisher
        // zur nächsten Zelle. In der Liste blättern die Pfeiltasten. VBA-Vergleich: TabStop der Liste statt jeder Zelle.
        bool poolBearbeitet = false;
        liste.BeginningEdit += (_, _) => poolBearbeitet = true;
        liste.CellEditEnding += (_, _) => poolBearbeitet = false;
        liste.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Tab || poolBearbeitet || Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            var richtung = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? FocusNavigationDirection.Previous : FocusNavigationDirection.Next;
            // vom Rand der Liste aus weiter, damit der Fokus nicht in der nächsten Zelle landet
            KeyboardNavigation.SetTabNavigation(liste, KeyboardNavigationMode.Once);
            (Keyboard.FocusedElement as UIElement ?? liste).MoveFocus(new TraversalRequest(richtung));
            KeyboardNavigation.SetTabNavigation(liste, KeyboardNavigationMode.Continue);
            e.Handled = true;
        };
        var spaltenName = new Dictionary<DataGridColumn, string>();   // 1.625: Name je Spalte für die gemerkte Reihenfolge
        void Spalte(string kopf, string feld, double breite, bool umbruch = false, bool aenderbar = false, string? sortieren = null)
        {
            var sp = new DataGridTextColumn
            {
                Header = aenderbar
                    ? new TextBlock { Text = kopf, FontStyle = FontStyles.Italic,
                                      ToolTip = "Änderbar: Zelle anklicken und tippen (oder F2). Enter speichert, Esc verwirft." }
                    : kopf,
                Width = breite, IsReadOnly = !aenderbar,
                SortMemberPath = sortieren ?? feld,   // 1.622: Datumsspalten nach dem Datum, nicht nach dem Text sortieren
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
            spaltenName[sp] = kopf;
        }
        Spalte("Ablage", nameof(PoolAuftrag.Bereich), 58, sortieren: nameof(PoolAuftrag.AblageSortierung));
        // 1.734 (Anwender 27.12.2026): Hinweis eines Plugins (z. B. Nummer schon im Archiv) = Ablage rot und fett, Text als Tooltip
        if (liste.Columns[^1] is DataGridTextColumn ablageSpalte && ablageSpalte.ElementStyle is { } ablageStil)
        {
            var rot = new DataTrigger { Binding = new System.Windows.Data.Binding(nameof(PoolAuftrag.AblageRot)), Value = true };
            rot.Setters.Add(new Setter(TextBlock.ForegroundProperty, new SolidColorBrush(Color.FromRgb(0xE5, 0x39, 0x35))));
            rot.Setters.Add(new Setter(TextBlock.FontWeightProperty, FontWeights.Bold));
            rot.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, new System.Windows.Data.Binding(nameof(PoolAuftrag.AblageHinweis))));
            ablageStil.Triggers.Add(rot);
        }
        Spalte("Status", nameof(PoolAuftrag.StatusText), 50);
        Spalte("Ordner", nameof(PoolAuftrag.OrdnerText), 68);   // 1.488: Klick öffnet den OneDrive-Ordner
        // 1.488 (Anwender): Auftragsnummer und Listen-Nummer in eigenen Spalten
        Spalte("Auftrag", nameof(PoolAuftrag.AuftragNr), 95);
        Spalte(PoolAuftrag.ListenNrKopf, nameof(PoolAuftrag.ListenNrText), 62);   // 1.589: mit ✓ für Markierte, wenn gleich benannt
        Spalte("Ort", nameof(PoolAuftrag.OrtText), 220, umbruch: true, aenderbar: true);   // 1.488: Ort, Zusatz in einer Spalte
        Spalte("Tätigkeit", nameof(PoolAuftrag.Taetigkeit), 260, umbruch: true, aenderbar: true);
        Spalte("Anlage", nameof(PoolAuftrag.AnlagenText), 110, umbruch: true);
        Spalte("Im Plan", nameof(PoolAuftrag.ImPlanText), 120);
        Spalte("Notiz", nameof(PoolAuftrag.Planungsnotiz), 160, umbruch: true, aenderbar: true);
        Spalte("Von", nameof(PoolAuftrag.SteuererKuerzel), 45, aenderbar: true);
        Spalte("Datum", nameof(PoolAuftrag.DatumText), 62, sortieren: nameof(PoolAuftrag.OrdnerDatum));
        // 1.263: nur sichtbar, wenn ein Auftrag so markiert ist; 1.589: gar nicht, wenn sie wie die Listen-Spalte heißt
        DataGridColumn? ausSpalte = null;
        if (!PoolAuftrag.MarkierungInListenSpalte)
        {
            Spalte(PoolAuftrag.MarkierungName, nameof(PoolAuftrag.MarkierungText), 52);
            ausSpalte = liste.Columns[^1];
        }
        Spalte("Ausführung", nameof(PoolAuftrag.AusfuehrungText), 115, sortieren: nameof(PoolAuftrag.AusfuehrungBis));   // 1.488 (Anwender): vor Bestellung
        Spalte("Bestellung", nameof(PoolAuftrag.BestellNr), 85, aenderbar: true);   // 1.208: ganz hinten; 1.488: änderbar = mit externer Liste verknüpfen
        // 1.488: Spalte der externen Liste (Plugin, z. B. Web-Portal): Phase, ● = dort ungelesen
        if (PoolAuftrag.ExternQuelle != null) Spalte(PoolAuftrag.ExternName, nameof(PoolAuftrag.ExternText), 110);
        // 1.589: Spalten von Plugins (Schnittstelle 13, z. B. Produkt); Wert wird beim Anzeigen gefragt
        var pluginSpalten = new Dictionary<DataGridColumn, Func<PoolAuftrag, string?>>();
        foreach (var (kopf, wert, breite) in Erweiterungen.Auftraege.PoolSpalten)
        {
            Spalte(kopf, ".", breite);
            ((DataGridTextColumn)liste.Columns[^1]).Binding = new System.Windows.Data.Binding
            {
                Mode = System.Windows.Data.BindingMode.OneWay, Converter = new PoolSpaltenWert(wert)
            };
            pluginSpalten[liste.Columns[^1]] = wert;
            // 1.628 (Schnittstelle 14): Tooltip je Zelle, z. B. „Buchloe, Lechrain“ über „D12“
            if (Erweiterungen.Auftraege.PoolSpaltenTipp(wert) is { } tipp && liste.Columns[^1] is DataGridTextColumn tippSpalte)
            {
                var tippStil = new Style(typeof(TextBlock), tippSpalte.ElementStyle);
                tippStil.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,
                    new System.Windows.Data.Binding { Mode = System.Windows.Data.BindingMode.OneWay, Converter = new PoolSpaltenWert(tipp, leerAlsNull: true) }));
                tippSpalte.ElementStyle = tippStil;
            }
        }
        // 1.623: Filter je Plugin-Spalte (Wert-Funktion -> erlaubte Werte); Überschriften mit ▾ siehe FilterKopf weiter unten
        var spaltenFilter = new Dictionary<Func<PoolAuftrag, string?>, HashSet<string>>();
        static string FilterWert(Func<PoolAuftrag, string?> wert, PoolAuftrag a)
        {
            try { return (wert(a) ?? "").Trim(); } catch { return ""; }
        }

        // 1.622 (Anwender 21.12.2026): auch Plugin-Spalten per Klick auf die Überschrift sortieren.
        // Die DataGrid kann das nicht selbst (der Wert kommt aus dem Plugin, nicht aus einem Feld), darum
        // eine eigene Sortierung: Datum als Datum, Zahl als Zahl, leere Zellen immer unten.
        // Sie bleibt beim Neu-Filtern erhalten (PluginSortierungAnwenden in Filtern).
        // VBA-Vergleich: Range.Sort mit eigener Hilfsspalte, weil die Zelle nur Text enthält.
        (DataGridColumn Spalte, Func<PoolAuftrag, string?> Wert, System.ComponentModel.ListSortDirection Richtung)? pluginSortierung = null;
        void PluginSortierungAnwenden()
        {
            if (pluginSortierung is not { } p) return;
            if (System.Windows.Data.CollectionViewSource.GetDefaultView(liste.ItemsSource) is System.Windows.Data.ListCollectionView sicht)
                sicht.CustomSort = new PoolSpaltenSortierung(p.Wert, p.Richtung);
            foreach (var sp in liste.Columns) sp.SortDirection = sp == p.Spalte ? p.Richtung : null;
        }
        liste.Sorting += (_, e) =>
        {
            if (!pluginSpalten.TryGetValue(e.Column, out var wert)) { pluginSortierung = null; return; }   // normale Spalte: DataGrid sortiert selbst
            e.Handled = true;
            var richtung = e.Column.SortDirection == System.ComponentModel.ListSortDirection.Ascending
                ? System.ComponentModel.ListSortDirection.Descending : System.ComponentModel.ListSortDirection.Ascending;
            pluginSortierung = (e.Column, wert, richtung);
            PluginSortierungAnwenden();
        };

        // ---- rechts: alles zum Auftrag --------------------------------------
        var details = new TextBox
        {
            IsReadOnly = true, TextWrapping = TextWrapping.Wrap, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            FontSize = 12.5, Padding = new Thickness(6), BorderThickness = new Thickness(1)
        };
        details.SetResourceReference(BackgroundProperty, "FeldHintergrund");
        details.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        // 1.201: Notiz zur Planung/Steuerung (alles andere steht im Auftrag selbst)
        // 1.623 (Anwender 21.12.2026): formatierbar wie ein Eintrag im Plan (Wort markieren, Rechtsklick = fett, Farbe …)
        var notiz = new RichEditor
        {
            AcceptsReturn = true, Height = 64, FontSize = 12.5, Padding = new Thickness(4),
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, IsEnabled = false, IsReadOnly = !darfAendern,
            ToolTip = "Nur für Planung und Steuerung (z. B. „erst nach Freischaltung“, „mit Kran“). Alles andere steht im Auftrag.\n" +
                      "Formatieren wie im Plan: Wort markieren, Rechtsklick (fett, kursiv, Farbe, Größe) oder Strg + Umschalt + F = fett."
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
        // 1.480 (Wunsch): Ladebalken, solange eingelesen/geladen wird
        var balken = new ProgressBar
        {
            IsIndeterminate = true, Width = 110, Height = 8, Margin = new Thickness(2, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center,
            Visibility = Visibility.Collapsed, Foreground = schrift, Background = Brushes.Transparent, BorderBrush = leise,
            ToolTip = "Der Pool wird eingelesen bzw. geladen. Die Liste ist schon bedienbar."
        };
        DockPanel.SetDock(balken, Dock.Left);
        unten.Children.Add(balken);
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
                    && (st == "alle" || (st == "ausgeblendet" ? a.Ausgeblendet
                        : !a.Ausgeblendet && (st == "neu" ? a.StatusText == "neu" : a.AnzeigeStatus == st)))
                    && (nurFrei.IsChecked != true || a.Eingeplant == 0)
                    && spaltenFilter.All(f => f.Value.Contains(FilterWert(f.Key, a)))   // 1.623: Filter in Plugin-Spalten
                    && woerter.All(w => Suchtext(a).Contains(w, StringComparison.OrdinalIgnoreCase)))
                .OrderByDescending(a => a.OrdnerDatum ?? a.AusfuehrungVon ?? DateOnly.MinValue)
                .ThenByDescending(a => a.Id).ToList();
            foreach (var t in treffer) t.AblageHinweis = Erweiterungen.Auftraege.AblageHinweis(t);   // 1.734
            var vorher = liste.SelectedItem as PoolAuftrag;
            liste.ItemsSource = treffer;
            PluginSortierungAnwenden();   // 1.622
            if (vorher != null) liste.SelectedItem = treffer.FirstOrDefault(t => t.Id == vorher.Id);
            // 1.488 (Anwender): "weg" (gelöschte Ordner, aufgelöste Doppel) nicht mitzählen
            int gesamt = st is "weg" or "alle" or "ausgeblendet" ? pool.Count : pool.Count(a => a.Status != "weg" && !a.Ausgeblendet);   // 1.489: ausgeblendete auch nicht
            zeile.Text = $"{treffer.Count} von {gesamt} Aufträgen.";
            bool ablageAus = pool.Any(a => a.Status != "weg" && !string.IsNullOrEmpty(a.Bereich) && _poolVerborgen.Contains(a.Bereich));
            filterZurueck.Visibility = s.Length > 0 || status.SelectedIndex != 0 || nurFrei.IsChecked == true || spaltenFilter.Count > 0 || ablageAus
                ? Visibility.Visible : Visibility.Collapsed;
        }
        static string Suchtext(PoolAuftrag a) =>
            string.Join(" ", a.OrdnerName, a.AuftragNr, a.BestellNr, a.ListenNr, a.Ort, a.OrtZusatz, a.PlanOrt, a.Taetigkeit, a.Beschreibung,
                        a.Betreiber, a.Ansprechpartner, a.Notizen, a.Bemerkung, a.Leitung, a.SteuererKuerzel,
                        a.Masten, a.Stationen, a.Planungsnotiz, a.Volltext, a.ExternText);

        // 1.480: Ladebalken an, solange mindestens ein Laden/Einlesen läuft
        int beschaeftigt = 0;
        void Beschaeftigt(bool an)
        {
            beschaeftigt = Math.Max(0, beschaeftigt + (an ? 1 : -1));
            balken.Visibility = beschaeftigt > 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        // Liste anzeigen; Auswahl und Rollposition bleiben, wenn im Hintergrund aufgefrischt wurde (1.480)
        void ListeZeigen(string? meldung)
        {
            double oben = SucheKind<ScrollViewer>(liste)?.VerticalOffset ?? 0;
            AblagenSchalter();
            if (ausSpalte != null) ausSpalte.Visibility = pool.Any(a => a.Markiert) ? Visibility.Visible : Visibility.Collapsed;
            Filtern();
            if (oben > 0) liste.Dispatcher.BeginInvoke(() => SucheKind<ScrollViewer>(liste)?.ScrollToVerticalOffset(oben), System.Windows.Threading.DispatcherPriority.Loaded);
            if (meldung != null) zeile.Text = meldung + "   " + zeile.Text;
        }

        async void Laden(string? meldung = null)
        {
            using var messung = Leistungsprotokoll.Messen("Auftragspool laden");   // 1.210
            Beschaeftigt(true);
            if (pool.Count == 0) zeile.Text = "Lade den Pool …";
            try
            {
                // 1.480: gemeinsam mit dem Vorladen (läuft das gerade, wird darauf gewartet statt doppelt geladen)
                await PoolEinlesen(db, abgleichen: false);
                pool = PoolVorratFuer(db) ?? await Task.Run(db.PoolLaden);
                ListeZeigen(meldung);
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); zeile.Text = "Der Pool konnte nicht geladen werden. " + Fehlertext.Grund(fehler); zeile.ToolTip = Fehlertext.Original(fehler); }
            finally { Beschaeftigt(false); }
            KnoepfeBeschriften();
        }

        void KnoepfeBeschriften()
        {
            foreach (var (knopf, beschriftung, _) in pluginKnoepfe)
            {
                try
                {
                    // 1.622: leere Beschriftung = Knopf ausblenden (z. B. Bestell-Zips nur mit Recht „planen“)
                    string text = beschriftung();
                    knopf.Content = text;
                    knopf.Visibility = string.IsNullOrEmpty(text) ? Visibility.Collapsed : Visibility.Visible;
                }
                catch (Exception fehler) { Fehlerprotokoll.Schreiben("Pool-Knopf (Plugin)", fehler); }
            }
            pluginAbstand.Visibility = pluginKnoepfe.Any(k => k.Knopf.Visibility == Visibility.Visible) ? Visibility.Visible : Visibility.Collapsed;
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

        // 1.623 (Anwender 21.12.2026): Plugin-Spalten filtern wie in Excel (z. B. Betriebsstelle nur „D12“).
        // In der Überschrift steht neben dem Namen ein kleines ▾. Ein Klick darauf zeigt alle Werte der Spalte
        // zum An- und Abhaken; „(leer)“ steht für Zeilen ohne Wert. Gefiltert = ▼ und fett. Gilt, bis das Fenster zu ist.
        // VBA-Vergleich: Range.AutoFilter Field:=…, Criteria1:=Array("D12"), Operator:=xlFilterValues
        void FilterKopf(DataGridColumn spalte, string kopf, Func<PoolAuftrag, string?> wert)
        {
            var name = new TextBlock { Text = kopf, VerticalAlignment = VerticalAlignment.Center };
            var pfeil = new Button
            {
                Content = "▾", Padding = new Thickness(3, 0, 3, 0), Margin = new Thickness(4, 0, 0, 0),
                Background = Brushes.Transparent, BorderThickness = new Thickness(0), Cursor = System.Windows.Input.Cursors.Hand,
                ToolTip = "Filtern: nur bestimmte Werte zeigen (wie der Filter in Excel)",
            };
            pfeil.SetResourceReference(ForegroundProperty, "LeisteSchrift");
            spalte.Header = new StackPanel { Orientation = Orientation.Horizontal, Children = { name, pfeil } };
            void Kennzeichnen()
            {
                bool aktiv = spaltenFilter.ContainsKey(wert);
                pfeil.Content = aktiv ? "▼" : "▾";
                name.FontWeight = aktiv ? FontWeights.Bold : FontWeights.Normal;
            }
            kopfFilterZurueck.Add(() => { spaltenFilter.Remove(wert); Kennzeichnen(); });
            pfeil.Click += (_, e) =>
            {
                e.Handled = true;   // sonst sortiert die Überschrift
                var werte = pool.Where(a => a.Status != "weg").Select(a => FilterWert(wert, a)).Distinct()
                                .OrderBy(v => v.Length == 0 ? 1 : 0)
                                .ThenBy(v => v, Comparer<string>.Create((x, y) => PoolSpaltenSortierung.Vergleichen(x, y, false))).ToList();
                var gewaehlt = spaltenFilter.TryGetValue(wert, out var g) ? new HashSet<string>(g) : new HashSet<string>(werte);
                var menue = new ContextMenu { PlacementTarget = pfeil, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom };
                var haken = new List<(MenuItem Punkt, string Wert)>();
                var alle = new MenuItem { Header = "(Alle)", IsCheckable = true, StaysOpenOnClick = true };
                void Anwenden()
                {
                    if (gewaehlt.Count == werte.Count) spaltenFilter.Remove(wert);
                    else spaltenFilter[wert] = new HashSet<string>(gewaehlt);
                    alle.IsChecked = gewaehlt.Count == werte.Count;
                    Kennzeichnen();
                    Filtern();
                }
                alle.IsChecked = gewaehlt.Count == werte.Count;
                alle.Click += (_, _) =>
                {
                    gewaehlt.Clear();
                    if (alle.IsChecked) gewaehlt.UnionWith(werte);
                    foreach (var (punkt, w) in haken) punkt.IsChecked = gewaehlt.Contains(w);
                    Anwenden();
                };
                menue.Items.Add(alle);
                menue.Items.Add(new Separator());
                foreach (var w in werte)
                {
                    var punkt = new MenuItem { Header = w.Length == 0 ? "(leer)" : w, IsCheckable = true, IsChecked = gewaehlt.Contains(w), StaysOpenOnClick = true };
                    // Rechtsklick auf einen Wert = nur diesen zeigen (schneller als alle abhaken)
                    punkt.PreviewMouseRightButtonUp += (_, ev) =>
                    {
                        ev.Handled = true;
                        gewaehlt.Clear(); gewaehlt.Add(w);
                        foreach (var (p2, w2) in haken) p2.IsChecked = w2 == w;
                        Anwenden();
                    };
                    punkt.Click += (_, _) =>
                    {
                        if (punkt.IsChecked) gewaehlt.Add(w); else gewaehlt.Remove(w);
                        Anwenden();
                    };
                    haken.Add((Punkt: punkt, Wert: w));
                    menue.Items.Add(punkt);
                }
                menue.IsOpen = true;
            };
        }

        foreach (var sp in liste.Columns)
            if (pluginSpalten.TryGetValue(sp, out var spWert) && sp.Header is string spKopf) FilterKopf(sp, spKopf, spWert);
        PoolSpaltenOrdnen(liste, spaltenName, pluginSpalten.Keys);
        suche.TextChanged += (_, _) => Filtern();
        filterZurueck.Click += (_, _) =>
        {
            foreach (var weg in kopfFilterZurueck) weg();
            spaltenFilter.Clear();
            bool ablagenGeaendert = _poolVerborgen.Count > 0;
            _poolVerborgen.Clear();
            if (ablagenGeaendert) { AblagenSchalter(); PoolAnsichtSchreiben(); }
            nurFrei.IsChecked = false;
            status.SelectedIndex = 0;
            suche.Clear();
            Filtern();
            suche.Focus();
        };
        status.SelectionChanged += (_, _) => Filtern();
        nurFrei.Click += (_, _) => Filtern();

        // ---- rechts: Details, Notiz, Historie --------------------------------
        PoolAuftrag? gezeigt = null;
        int historieNr = 0;
        void NotizSpeichern()
        {
            if (gezeigt is not { } a || !darfAendern) return;
            var abschnitte = RichText.Lesen(notiz);
            string text = string.Concat(abschnitte.Select(x => x.Text)).Trim();
            string? neu = text.Length == 0 ? null : text;
            string? html = neu == null ? null : Textformat.Schreiben(abschnitte);
            if (neu == a.Planungsnotiz && (neu == null || html == a.PlanungsnotizHtml)) return;
            try
            {
                db.PoolNotizMitFormatSpeichern(a.Id, neu, html);
                a.Planungsnotiz = neu; a.PlanungsnotizHtml = html;
                zeile.Text = "Notiz gespeichert.";
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); zeile.Text = "Die Notiz wurde nicht gespeichert. " + Fehlertext.Grund(fehler); zeile.ToolTip = Fehlertext.Original(fehler); }
        }
        async void Zeigen()
        {
            NotizSpeichern();
            gezeigt = liste.SelectedItem as PoolAuftrag;
            details.Text = gezeigt is { } a ? PoolDetails(a) : "";
            notiz.IsEnabled = gezeigt != null;
            RichText.Fuellen(notiz, gezeigt?.Planungsnotiz, gezeigt?.PlanungsnotizHtml);
            historie.Text = "";
            if (gezeigt is not { } g) return;
            int nr = ++historieNr;
            historie.Text = "…";
            try
            {
                var h = await Task.Run(() => db.PoolHistorie(g));
                if (nr == historieNr) PoolHistorieZeigen(historie, g, h.Tage, h.Verschoben);
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); if (nr == historieNr) historie.Text = "Die Historie ließ sich nicht lesen. " + Fehlertext.Grund(fehler); }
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
                    a.BestellNr = Leer(a.BestellNr);
                    db.PoolSpeichern(a);
                    db.PoolNotizSpeichern(a.Id, a.Planungsnotiz);
                    zeile.Text = $"Gespeichert: {a.PlanNummer ?? a.OrtText}. (Der Ordnername bleibt, wie er ist.)";
                    // 1.488: Bestellnummer eingetragen -> gleich mit der Bestellung der externen Liste verknüpfen
                    if (a.BestellNr != null && db.PoolMitExternVerknuepfen(a))
                    {
                        zeile.Text = $"Mit {PoolAuftrag.ExternName}-Bestellung {a.BestellNr} verknüpft.";
                        PoolGeaendert?.Invoke();
                    }
                    if (a == gezeigt) { details.Text = PoolDetails(a); RichText.Fuellen(notiz, a.Planungsnotiz, a.PlanungsnotizHtml); }
                }
                catch (Exception fehler) { Meldung.Fehler(fenster, "Die Änderung wurde nicht gespeichert. " + Fehlertext.Grund(fehler), fehler, "Auftragspool"); }
            }, System.Windows.Threading.DispatcherPriority.Background);
        };
        static string? Leer(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

        // Doppelklick: auf änderbaren Spalten bearbeiten, sonst in die markierte Planzeile
        liste.MouseDoubleClick += (_, e) =>
        {
            var d = e.OriginalSource as DependencyObject;
            if (SucheEltern<DataGridRow>(d) == null || liste.SelectedItem is not PoolAuftrag a) return;
            // 1.489 (Anwender): Doppelklick trägt nicht mehr ein, sondern öffnet "Auftrag bearbeiten"
            // (Eintragen weiter mit Ziehen oder dem Knopf)
            if (!darfAendern) return;
            e.Handled = true;
            liste.CancelEdit(DataGridEditingUnit.Row);   // falls der erste Klick schon das Bearbeiten der Zelle gestartet hat
            AuftragBearbeiten(a);
        };
        // Doppelklick, Rechtsklick „Auftrag bearbeiten …“ und Strg+Enter (Punkt 44) machen dasselbe
        void AuftragBearbeiten(PoolAuftrag a)
        {
            if (!darfAendern) return;
            if (PoolBearbeiten(fenster, db, a)) { PoolGeaendert?.Invoke(); zeile.Text = $"Gespeichert: {a.PlanNummer ?? a.OrtText}."; }
        }
        liste.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Enter || Keyboard.Modifiers != ModifierKeys.Control || poolBearbeitet || liste.SelectedItem is not PoolAuftrag a) return;
            e.Handled = true;
            AuftragBearbeiten(a);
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
        liste.PreviewMouseLeftButtonUp += (_, e) =>
        {
            bool klick = _poolZiehStart != null;   // nicht gezogen
            _poolZiehStart = null;
            // 1.488: Klick in die Spalte "Ordner" öffnet den Auftragsordner im Explorer
            var d = e.OriginalSource as DependencyObject;
            if (!klick || SucheEltern<DataGridCell>(d) is not { Column.Header: "Ordner" } || SucheEltern<DataGridRow>(d)?.Item is not PoolAuftrag a
                || string.IsNullOrWhiteSpace(a.OrdnerPfad)) return;
            if (Directory.Exists(a.OrdnerPfad)) Process.Start(new ProcessStartInfo(a.OrdnerPfad) { UseShellExecute = true });
            else
            {
                // 1.492 (Anwender): Symbol soll dann verschwinden -> gleich im Pool nachziehen
                zeile.Text = "Den Ordner gibt es nicht (mehr): " + a.OrdnerName;
                try { db.PoolOrdnerFehlt(a); liste.Items.Refresh(); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Auftragspool: fehlenden Ordner nachziehen", f); }
            }
        };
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
        // ---- 1.493 (Anwender: Ordner-Symbol früher weg): Ablagen beobachten, solange der Pool offen ist ----
        // Windows meldet gelöschte/umbenannte Ordner selbst (FileSystemWatcher), es wird nichts regelmäßig
        // durchsucht, darum kostet das keine Zeit. VBA-Vergleich: ein Ereignis statt einer Schleife mit Application.Wait.
        var waechter = new List<FileSystemWatcher>();
        var nachsehen = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(2) };
        nachsehen.Tick += (_, _) =>
        {
            nachsehen.Stop();
            try
            {
                var fehlen = pool.Where(a => !string.IsNullOrWhiteSpace(a.OrdnerPfad) && a.Status != "weg" && !Directory.Exists(a.OrdnerPfad)).ToList();
                if (fehlen.Count == 0) return;
                foreach (var a in fehlen) db.PoolOrdnerFehlt(a);
                ListeZeigen(fehlen.Count == 1 ? "Ordner nicht mehr da: " + fehlen[0].AuftragNr : $"{fehlen.Count} Ordner nicht mehr da.");
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Auftragspool: gelöschte Ordner nachziehen", f); }
        };
        try
        {
            foreach (var (_, pfad) in PoolBereiche(db.LadeEinstellungswerte()).Where(b => Directory.Exists(b.Pfad)))
            {
                var w = new FileSystemWatcher(pfad) { IncludeSubdirectories = true, NotifyFilter = NotifyFilters.DirectoryName };
                // Ereignisse kommen aus einem anderen Thread -> im Fenster-Thread kurz warten (mehrere auf einmal = einmal prüfen)
                void Melden() => fenster.Dispatcher.BeginInvoke(() => { nachsehen.Stop(); nachsehen.Start(); });
                w.Deleted += (_, _) => Melden();
                w.Renamed += (_, _) => Melden();
                w.EnableRaisingEvents = true;
                waechter.Add(w);
            }
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Auftragspool: Ablagen beobachten", f); }
        fenster.Closed += (_, _) => { nachsehen.Stop(); foreach (var w in waechter) w.Dispose(); };

        ordnerAuf.Click += (_, _) =>
        {
            if (liste.SelectedItem is not PoolAuftrag a) return;
            if (a.OrdnerPfad is { } p && Directory.Exists(p)) Process.Start(new ProcessStartInfo(p) { UseShellExecute = true });
            else if (a.SapLink is { } l && Auftragssuche.IstLink(l)) Process.Start(new ProcessStartInfo(l) { UseShellExecute = true });
            else zeile.Text = "Zu diesem Auftrag gibt es keinen Ordner (mehr).";
        };

        // 1.624 (Anwender 21.12.2026): Rechtsklick auf einen Auftrag (HauptFenster.PoolMenue.cs)
        PoolMenueEinrichten(liste, db, zeile, darfAendern ? AuftragBearbeiten : null);

        // ---- Ordner und Plugin-Quellen automatisch einlesen (1.202, Wunsch: keine Knöpfe mehr) ----
        // Nur Ordnernamen (es werden keine Dateien geöffnet) und was Plugins liefern. Fehler stehen nur in der Statuszeile.
        DateTime zuletzt = DateTime.MinValue;
        bool laeuft = false;
        async void Abgleichen()
        {
            if (laeuft || db.NurLesen) return;
            laeuft = true;
            zuletzt = DateTime.Now;
            Beschaeftigt(true);
            using var messung = Leistungsprotokoll.Messen("Auftragspool abgleichen");   // 1.210
            if (pool.Count == 0) zeile.Text = "Lese Aufträge ein …";
            try
            {
                // 1.480: dieselbe Arbeit wie das Vorladen im Hintergrund (HauptFenster.PoolVorrat.cs)
                string? meldung = await PoolEinlesen(db, abgleichen: true);
                pool = PoolVorratFuer(db) ?? pool;
                ListeZeigen(meldung);
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); zeile.Text = "Die Liste wurde nicht eingelesen. " + Fehlertext.Grund(fehler); zeile.ToolTip = Fehlertext.Original(fehler); }
            finally { laeuft = false; Beschaeftigt(false); }
            KnoepfeBeschriften();
        }
        bool gestartet = false;
        fenster.Activated += (_, _) => { if (gestartet && (DateTime.Now - zuletzt).TotalMinutes >= 5) Abgleichen(); };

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
        fenster.Loaded += (_, _) =>
        {
            suche.Focus();
            gestartet = true;
            // 1.480: Vorgeladene Liste sofort zeigen, dann im Hintergrund auffrischen (nur Änderungen kommen dazu)
            if (PoolVorratFuer(db) is { } vorrat)
            {
                pool = vorrat;
                ListeZeigen($"Stand {_poolVorratStand:HH:mm} Uhr, wird aufgefrischt …");
            }
            zuletzt = _poolAbgeglichenUm;
            if ((DateTime.Now - zuletzt).TotalMinutes >= 5 && !db.NurLesen)
            {
                if (pool.Count == 0) Laden();   // erst die Liste aus der Datenbank, dann Ordner/Quellen
                Abgleichen();
            }
            else Laden();
        };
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
        Z(PoolAuftrag.ExternName + "-Phase", a.ExternPhase); if (a.ExternUngelesen == true) Z("In " + PoolAuftrag.ExternName, "noch ungelesen");
        Z(PoolAuftrag.ExternName + "-Kürzel", a.ExternKuerzel);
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

    /// <summary>
    /// 1.208: Im Plan in die Woche wechseln und den Eintrag markieren (Spalte Auftrag), Planer nach vorn.
    /// ausPool = false: Aufruf aus einem Plugin (Schnittstelle 11), dann schließt Esc danach nicht den Pool.
    /// Rückgabe false = Eintrag gerade ausgeblendet.
    /// </summary>
    /// <summary>1.709: Link aus einer Mail (septimotus://eintrag/ID/Datum): zum Eintrag springen.</summary>
    internal void LinkOeffnen(string link)
    {
        if (!PlanerLink.Lesen(link, out int id, out var datum) || _db == null) return;
        if (!EintragZeigen(id, datum, ausPool: false))
            StatusMelden("Den Eintrag aus dem Link gibt es nicht mehr (gelöscht oder verschoben).");
    }

    /// <summary>
    /// 1.735: zum Eintrag springen, Zelle markieren und ausführen, was ein Doppelklick dort tun würde
    /// (z. B. „Erledigt“ = Aufmaß öffnen, wenn ein Plugin das kann). Auch für Plugins (Schnittstelle 26).
    /// </summary>
    internal bool EintragOeffnen(int einsatzId, DateOnly datum, string feld)
    {
        if (!EintragZeigen(einsatzId, datum, ausPool: false)) return false;
        if (SpalteVon(feld) is not { } spalte || _zeilen.FirstOrDefault(z => z.EinsatzId == einsatzId) is not { } zeile) return false;
        ZelleAuswaehlen(zeile, spalte);
        if (Erweiterungen.Auftraege.Doppelklick(feld, zeile) is not { } aktion) return false;
        Dispatcher.BeginInvoke(aktion);
        return true;
    }

    private bool EintragZeigen(int einsatzId, DateOnly datum, bool ausPool = true)
    {
        if (Datumshilfe.Montag(datum) != _angezeigterMontag) ZeigeWoche(datum);
        var zeile = _zeilen.FirstOrDefault(z => z.EinsatzId == einsatzId);
        Activate();
        if (zeile == null)
        {
            Statuszeile.Text = $"{Datumshilfe.AnzeigeMitWochentag(datum)}: Der Eintrag ist gerade ausgeblendet (Gruppe abgehakt oder Me-Modus).";
            return false;
        }
        if ((SpalteVon("Auftrag") ?? SpalteVon("Taetigkeit")) is { } spalte) ZelleAuswaehlen(zeile, spalte);
        Statuszeile.Text = $"{Datumshilfe.AnzeigeMitWochentag(datum)}, {zeile.Name}: " + (ausPool ? "Eintrag aus dem Auftragspool." : "Eintrag zum Auftrag.");
        if (ausPool) _poolAbgelegtUm = DateTime.Now;   // Esc im Planer schließt jetzt den Pool (wie nach dem Hineinziehen)
        return true;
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
    private List<(string Spalte, object? Wert)> PoolWerteBauen(PoolAuftrag a, string? nummer, Zeilenart art, string? orgJetzt = null)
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
            // 1.733: manche Org nur in eine Zeile ohne Org (z. B. die Org eines Teams, Wunsch Anwender 27.12.2026: „in einer leeren Zeile“)
            if (plugin.Org is { } org && art == Zeilenart.Person && (!plugin.OrgNurWennLeer || string.IsNullOrWhiteSpace(orgJetzt))
                && _orgs.FirstOrDefault(x => x.Text.Equals(org, StringComparison.OrdinalIgnoreCase))?.Id is int orgId)
                werte.Insert(0, ("org_id", orgId));
        }
        return werte;

        static string? Leer(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();
    }

    /// <summary>Den Auftrag in diese Planzeile schreiben (1.201: auch beim Hineinziehen).</summary>
    private bool PoolUebernehmen(PoolAuftrag a, PlanZeile zeile, string? nummer = null, bool fragen = true, string quelle = "aus dem Pool", string? zeit = null)
    {
        if (_db == null || Plan.IsReadOnly) { Hinweis("Hier darfst du nichts eintragen."); return false; }
        // 1.489: Plugins dürfen vorher prüfen (Firma: AuS-MS-Anfrage) und einen anderen Auftrag nehmen oder abbrechen
        if (Erweiterungen.Auftraege.VorEinplanen(a, zeile) is not { } geprueft) return false;
        a = geprueft;
        // Steht da schon ein anderer Auftrag oder eine Tätigkeit? Dann erst fragen.
        if (fragen && zeile.EinsatzId != null && (!string.IsNullOrWhiteSpace(zeile.Taetigkeit) || !string.IsNullOrWhiteSpace(zeile.Auftrag))
            && !string.Equals(zeile.Auftrag?.Trim(), a.PlanNummer, StringComparison.OrdinalIgnoreCase))
        {
            string da = string.Join(" · ", new[] { zeile.Taetigkeit, zeile.Auftrag }.Where(t => !string.IsNullOrWhiteSpace(t)));
            if (Meldung.Show(this, $"Bei {zeile.Name} am {Datumshilfe.Anzeige(zeile.Datum)} steht schon:\n\n{da}\n\n" +
                                   $"Mit Auftrag {a.PlanNummer} überschreiben?", "Auftrag eintragen",
                             MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Überschreiben", "Abbrechen" }) != MessageBoxResult.Yes) return false;
        }
        var werte = PoolWerteBauen(a, nummer, zeile.Art, zeile.Org);
        if (zeit != null) werte.Add(("zeit", zeit));   // 1.488: im My-Planer auf eine Uhrzeit gezogen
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
        // 1.489: danach die Plugins (Firma: Auftragsordner anlegen, Bestelldokumente holen)
        var eingeplant = a;
        Dispatcher.BeginInvoke(new Action(() => Erweiterungen.Auftraege.NachEinplanen(eingeplant, neueId)),
                               System.Windows.Threading.DispatcherPriority.Background);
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

    // =================================================================
    //  1.488 (Wunsch Anwender): Liste zoomen
    //  Strg + Mausrad = größer/kleiner, Strg + Mausrad drücken = 100 %,
    //  zwei Finger auseinander/zusammen wie im Plan. Gemerkt in planer.ansicht.json.
    //  Vergrößert wird nur die Liste (über LayoutTransform, wie eine Lupe,
    //  Spaltenbreiten wachsen mit), nicht die Infos rechts.
    // =================================================================
    private void PoolZoomEinrichten(DataGrid liste) =>
        ListeZoomEinrichten(liste, _poolZoom, (prozent, merken) =>
        {
            if (prozent == _poolZoom && !merken) return;
            _poolZoom = prozent;
            if (merken) PoolAnsichtSchreiben();
        });

    /// <summary>
    /// Die Lupe des Pools für eine beliebige Liste (Plugin-Schnittstelle 11, ListeBedienen).
    /// geaendert bekommt (Prozent, merken): merken = true nach Strg + Mausrad, Rad-Klick und
    /// nach dem Loslassen der Finger, false während die Finger noch zoomen.
    /// VBA-Vergleich: wie ActiveWindow.Zoom, nur für ein einzelnes Steuerelement.
    /// </summary>
    private static void ListeZoomEinrichten(FrameworkElement liste, int start, Action<int, bool> geaendert)
    {
        int aktuell = Math.Clamp(start, 50, 300);
        var lupe = new ScaleTransform(aktuell / 100.0, aktuell / 100.0);
        liste.LayoutTransform = lupe;
        _lupen.AddOrUpdate(liste, true);   // 1.696: hier zoomt die Liste, nicht das ganze Fenster (HauptFenster.Modus.cs)
        void Setzen(int prozent, bool merken)
        {
            prozent = Math.Clamp(prozent, 50, 300);
            lupe.ScaleX = lupe.ScaleY = prozent / 100.0;
            aktuell = prozent;
            geaendert(prozent, merken);
        }

        // Strg + Mausrad: je Raste 10 %
        liste.PreviewMouseWheel += (_, e) =>
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) == 0) return;
            e.Handled = true;
            Setzen((int)Math.Round((aktuell + Math.Sign(e.Delta) * 10) / 10.0) * 10, merken: true);
        };
        // Strg + Mausrad drücken: zurück auf 100 %
        liste.PreviewMouseDown += (_, e) =>
        {
            if (e.ChangedButton != MouseButton.Middle || (Keyboard.Modifiers & ModifierKeys.Control) == 0) return;
            e.Handled = true;
            Setzen(100, merken: true);
        };

        // Zwei Finger: Abstand jetzt / Abstand beim Aufsetzen = Faktor (wie HauptFenster.Touch.cs).
        // Gemessen im Fenster, nicht in der Liste (die wächst beim Zoomen mit).
        IInputElement Bezug() => (IInputElement?)Window.GetWindow(liste) ?? liste;
        var finger = new Dictionary<int, Point>();
        double startAbstand = 0;
        int startZoom = 100;
        double Abstand() { var p = finger.Values.Take(2).ToArray(); return (p[0] - p[1]).Length; }
        liste.PreviewTouchDown += (_, e) =>
        {
            finger[e.TouchDevice.Id] = e.GetTouchPoint(Bezug()).Position;
            if (finger.Count == 2) { startAbstand = Math.Max(Abstand(), 1); startZoom = aktuell; e.Handled = true; }
        };
        liste.PreviewTouchMove += (_, e) =>
        {
            if (!finger.ContainsKey(e.TouchDevice.Id)) return;
            finger[e.TouchDevice.Id] = e.GetTouchPoint(Bezug()).Position;
            if (finger.Count < 2) return;
            e.Handled = true;   // kein Bildlauf/Markieren, solange gezoomt wird
            int neu = (int)Math.Round(startZoom * Abstand() / startAbstand / 5.0) * 5;
            if (neu != aktuell) Setzen(neu, merken: false);
        };
        void FingerWeg(int id, RoutedEventArgs? e)
        {
            bool warZoom = finger.Count >= 2;
            if (!finger.Remove(id)) return;
            if (warZoom)
            {
                if (e != null) e.Handled = true;
                if (finger.Count < 2) geaendert(aktuell, true);   // erst beim Loslassen merken
            }
        }
        liste.PreviewTouchUp += (_, e) => FingerWeg(e.TouchDevice.Id, e);
        liste.LostTouchCapture += (_, e) => FingerWeg(e.TouchDevice.Id, null);
    }
}
