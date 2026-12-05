// =====================================================================
//  HauptFenster.Statusliste.cs – alle Meldungen und alle Anwesenden (1.247)
// =====================================================================
//  Wunsch 02.12.2026: "Mit einem Doppelklick auf die Statusleiste alle
//  Meldungen in einer Liste und daneben alle anwesenden Personen; Klick auf
//  eine Person springt zu der Stelle, an der sie arbeitet. In der
//  Statusleiste vor der Version, wie viele anwesend sind."
//  * Jede Meldung der Statuszeile wird mit Uhrzeit gemerkt (die letzten 500,
//    nur in diesem Fenster, weg beim Schließen).
//  * Anwesend = jedes Planer-Fenster, das sich in den letzten 20 Sekunden
//    gemeldet hat (Tabelle sitzung, kommt mit dem Mehrnutzer-Takt ohnehin).
//    Gezählt werden Personen, nicht Fenster.
//  VBA-Vergleich: wie ein verstecktes Blatt "Protokoll", in das jede
//  Application.StatusBar-Meldung mit Uhrzeit geschrieben wird.
// =====================================================================

using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private readonly List<(DateTime Zeit, string Text)> _meldungen = new();
    private int _meldungenNr;   // zählt jede neue Meldung (die Liste selbst bleibt bei 500 stehen)
    private List<FremdeSitzung> _anwesende = new();
    private Window? _statusFenster;

    /// <summary>Ab jetzt jede neue Meldung der Statuszeile (und jeden Verbindungshinweis) merken.</summary>
    private void MeldungenMitschreiben()
    {
        var text = DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock));
        text.AddValueChanged(Statuszeile, (_, _) => MeldungMerken(Statuszeile.Text));
        text.AddValueChanged(VerbindungsHinweis, (_, _) => MeldungMerken(VerbindungsHinweis.Text));
    }

    private void MeldungMerken(string? text)
    {
        if (string.IsNullOrWhiteSpace(text) || text is "Bereit" or "Lade …") return;
        if (_meldungen.Count > 0 && _meldungen[^1].Text == text) return;   // gleiche Meldung nicht doppelt
        _meldungen.Add((DateTime.Now, text));
        _meldungenNr++;
        if (_meldungen.Count > 500) _meldungen.RemoveAt(0);
    }

    /// <summary>Nach jedem Mehrnutzer-Takt: Anzahl in der Statusleiste setzen.</summary>
    private void AnwesendeSetzen(List<FremdeSitzung> alle)
    {
        _anwesende = alle;
        var namen = alle.Select(a => a.Name).Append(_benutzer?.Name ?? Environment.UserName)
                        .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList();
        AnwesendAnzeige.Text = namen.Count == 1 ? "👤 nur du" : $"👥 {namen.Count} anwesend";
        AnwesendAnzeige.ToolTip = string.Join("\n", namen) + "\n\nKlick = Liste, zur Person springen";
        AnwesendAnzeige.Visibility = Visibility.Visible;
    }

    private void AnwesendAnzeige_Klick(object sender, MouseButtonEventArgs e)
    {
        e.Handled = true;
        StatusFensterOeffnen();
    }

    private void Statusleiste_Doppelklick(object sender, MouseButtonEventArgs e)
    {
        if (e.ChangedButton != MouseButton.Left) return;
        if (e.OriginalSource is DependencyObject d && IstIn(d, ZoomAnzeige)) return;   // Zoom hat sein eigenes Menü
        StatusFensterOeffnen();
    }

    private static bool IstIn(DependencyObject? d, DependencyObject ziel)
    {
        for (; d != null; d = d is Visual or System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            if (d == ziel) return true;
        return false;
    }

    // -----------------------------------------------------------------
    //  Das Fenster: links Meldungen (neueste oben), rechts Anwesende
    // -----------------------------------------------------------------
    private void StatusFensterOeffnen()
    {
        if (_statusFenster != null) { _statusFenster.Activate(); return; }

        var meldungen = new ListBox { BorderThickness = new Thickness(0), Background = Brushes.Transparent };
        meldungen.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        ScrollViewer.SetHorizontalScrollBarVisibility(meldungen, ScrollBarVisibility.Disabled);
        var personen = new ListBox { BorderThickness = new Thickness(0), Cursor = Cursors.Hand, Background = Brushes.Transparent };
        personen.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        ScrollViewer.SetHorizontalScrollBarVisibility(personen, ScrollBarVisibility.Disabled);
        var personenKopf = new TextBlock { FontWeight = FontWeights.Bold, Margin = new Thickness(0, 0, 0, 6) };

        static Grid Spalte(UIElement kopf, UIElement liste, string hinweis)
        {
            var g = new Grid { Margin = new Thickness(8) };
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.RowDefinitions.Add(new RowDefinition());
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.Children.Add(kopf);
            Grid.SetRow(liste, 1); g.Children.Add(liste);
            var h = new TextBlock { Text = hinweis, FontSize = 11, Margin = new Thickness(0, 6, 0, 0), TextWrapping = TextWrapping.Wrap };
            h.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
            Grid.SetRow(h, 2); g.Children.Add(h);
            return g;
        }

        var raster = new Grid();
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2, GridUnitType.Star) });
        var links = Spalte(new TextBlock { Text = "Meldungen (neueste oben)", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 0, 0, 6) },
                           meldungen, "Strg + C kopiert die markierte Meldung.");
        var rechts = Spalte(personenKopf, personen, "Klick auf eine Person: zur Zelle springen, in der sie gerade steht.");
        Grid.SetColumn(links, 0); Grid.SetColumn(rechts, 2);
        var trenner = new GridSplitter { Width = 4, HorizontalAlignment = HorizontalAlignment.Center };
        trenner.SetResourceReference(BackgroundProperty, "LeisteRand");
        Grid.SetColumn(trenner, 1);
        raster.Children.Add(links); raster.Children.Add(trenner); raster.Children.Add(rechts);

        var fenster = new Window
        {
            Title = "Meldungen und Anwesende",
            Owner = this,
            Width = 950, Height = 520,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = raster,
            ShowInTaskbar = false,
        };
        fenster.SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        fenster.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        _statusFenster = fenster;

        int gezeigteMeldungen = -1;
        string gezeigtePersonen = "";
        void Fuellen()
        {
            // Meldungen: nur neu aufbauen, wenn neue dazugekommen sind (Markierung bleibt sonst)
            if (_meldungenNr != gezeigteMeldungen)
            {
                gezeigteMeldungen = _meldungenNr;
                meldungen.Items.Clear();
                foreach (var (zeit, text) in Enumerable.Reverse(_meldungen))
                {
                    var zeile = $"{zeit:HH:mm:ss}  {text}";
                    meldungen.Items.Add(new ListBoxItem
                    {
                        Tag = zeile,
                        Content = new TextBlock { Text = zeile, TextWrapping = TextWrapping.Wrap },
                        Padding = new Thickness(2, 3, 2, 3),
                    });
                }
            }

            // Anwesende: eigene Fenster zuerst, dann nach Name
            string eigenerAnfang = EigenerAnfang;
            string eigenerName = _benutzer?.Name ?? Environment.UserName;
            var liste = _anwesende
                .OrderBy(a => PlanerDatenbank.IstEigeneSitzung(a, eigenerAnfang, eigenerName) ? 0 : 1)
                .ThenBy(a => a.Name, StringComparer.OrdinalIgnoreCase).ThenBy(a => a.Schluessel, StringComparer.Ordinal).ToList();
            string stand = string.Join("\n", liste.Select(a => $"{a.Schluessel}|{a.Datum}|{a.EinsatzId}|{a.Feld}|{a.Bearbeitet}"));
            int anzahl = liste.Select(a => a.Name).Append(eigenerName).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            personenKopf.Text = $"Anwesend: {anzahl} {(anzahl == 1 ? "Person" : "Personen")}, {liste.Count} Fenster";
            if (stand == gezeigtePersonen) return;
            gezeigtePersonen = stand;
            var farben = AndereFarben(liste);
            personen.Items.Clear();
            foreach (var a in liste)
            {
                bool eigenes = a.Schluessel == _sitzung;
                bool eigene = PlanerDatenbank.IstEigeneSitzung(a, eigenerAnfang, eigenerName);
                var punkt = new Ellipse { Width = 12, Height = 12, Fill = farben[a.Schluessel], Margin = new Thickness(0, 3, 8, 0), VerticalAlignment = VerticalAlignment.Top };
                var name = new TextBlock { FontWeight = FontWeights.SemiBold, Text = a.Name + (eigenes ? "  (du, dieses Fenster)" : eigene ? "  (du, anderes Fenster)" : "") };
                var wo = new TextBlock { Text = WoText(a), TextWrapping = TextWrapping.Wrap };
                wo.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
                var text = new StackPanel(); text.Children.Add(name); text.Children.Add(wo);
                var reihe = new DockPanel(); DockPanel.SetDock(punkt, Dock.Left); reihe.Children.Add(punkt); reihe.Children.Add(text);
                var eintrag = new ListBoxItem { Content = reihe, Tag = a, Padding = new Thickness(2, 4, 2, 4) };
                eintrag.PreviewMouseLeftButtonUp += (_, _) => ZuSitzungSpringen(a);
                eintrag.KeyDown += (_, k) => { if (k.Key == Key.Enter) ZuSitzungSpringen(a); };
                personen.Items.Add(eintrag);
            }
        }

        meldungen.KeyDown += (_, k) =>
        {
            if (k.Key == Key.C && Keyboard.Modifiers.HasFlag(ModifierKeys.Control) && meldungen.SelectedItem is ListBoxItem { Tag: string t })
            {
                try { Clipboard.SetText(t); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
                k.Handled = true;
            }
        };

        // Alle 2 Sekunden auffrischen (Anwesende kommen mit dem Mehrnutzer-Takt)
        var takt = new DispatcherTimer { Interval = TimeSpan.FromSeconds(2) };
        takt.Tick += (_, _) => Fuellen();
        fenster.Closed += (_, _) => { takt.Stop(); _statusFenster = null; };
        Fuellen();
        takt.Start();
        fenster.Show();
    }

    /// <summary>"KW 49 · Mi, 03.12.2026 · Tätigkeit · tippt gerade" (oder: in keiner Zelle).</summary>
    private string WoText(FremdeSitzung a)
    {
        if (a.Datum is not DateOnly tag) return "gerade in keiner Zelle";
        var (kw, _) = Datumshilfe.Kalenderwoche(tag);
        string spalte = a.Feld != null ? SpalteVon(a.Feld)?.Header?.ToString() ?? a.Feld : "";
        return $"KW {kw} · {Datumshilfe.AnzeigeMitWochentag(tag)}" + (spalte != "" ? $" · {spalte}" : "") + (a.Bearbeitet ? " · tippt gerade" : "");
    }

    /// <summary>In die Woche wechseln und die Zelle markieren, in der die Person gerade steht.</summary>
    private void ZuSitzungSpringen(FremdeSitzung a)
    {
        if (a.Datum is not DateOnly tag || a.Feld == null)
        {
            Statuszeile.Text = $"{a.Name} steht gerade in keiner Zelle.";
            return;
        }
        if (Datumshilfe.Montag(tag) != _angezeigterMontag) ZeigeWoche(tag, zumTag: true);
        var zeile = ZeileVonSitzung(a);
        var spalte = SpalteVon(a.Feld);
        if (zeile == null || spalte == null)
        {
            Statuszeile.Text = $"{a.Name} steht am {Datumshilfe.AnzeigeMitWochentag(tag)} in einer Zeile, die hier ausgeblendet ist " +
                               "(Gruppe abgehakt, Me-Modus oder Spalte aus).";
            return;
        }
        var info = new DataGridCellInfo(zeile, spalte);
        Plan.CurrentCell = info;
        Plan.SelectedCells.Clear();
        Plan.SelectedCells.Add(info);
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => Plan.ScrollIntoView(zeile, spalte));
        Statuszeile.Text = $"Bei {a.Name}: {Datumshilfe.AnzeigeMitWochentag(tag)}, {spalte.Header}" + (a.Bearbeitet ? " (tippt gerade)" : "");
    }

    /// <summary>Die angezeigte Zeile, in der eine Sitzung steht (null = nicht zu sehen).</summary>
    private PlanZeile? ZeileVonSitzung(FremdeSitzung a)
    {
        if (_zeilen == null) return null;
        return a.EinsatzId is int id
            ? _zeilen.FirstOrDefault(z => z.EinsatzId == id)
            : _zeilen.FirstOrDefault(z => z.EinsatzId == null && z.Datum == a.Datum && !z.IstOutlook
                                          && (a.ZeileStandortId != null
                                              ? z.Art == Zeilenart.Info && z.StandortId == a.ZeileStandortId
                                              : z.Art != Zeilenart.Info && z.MitarbeiterId == a.ZeileMitarbeiterId));
    }
}
