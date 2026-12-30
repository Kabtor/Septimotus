// =====================================================================
//  HauptFenster.Hilfe.cs – F1: die Hilfe öffnen
//
//  Seit 1.775 öffnet F1 die Hilfe wie ein Handbuch (HilfeFenster.cs):
//  Inhaltsbaum, Suche, anklickbare Querverweise. F1 in einer Zelle
//  springt zum Kapitel, das zur Spalte passt, und zeigt oben, was in
//  dieser Spalte geht. Startet der eingebaute Browser nicht, kommt die
//  einfache Liste von früher (HilfeListeZeigen): oben die markierte
//  Spalte, darunter alle Tasten, mit Suchfeld.
//
//  VBA-Vergleich: Application.OnKey "{F1}" ruft Application.Help mit der
//  Themennummer der aktiven Spalte auf.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private Window? _hilfeFenster;
    private HilfeFenster? _hilfe;

    /// <summary>F1 oder Zahnrad › „Hilfe (F1)“: die Hilfe an der Stelle öffnen, die zur markierten Spalte passt.</summary>
    private void HilfeZeigen() => HilfeZeigen(null);

    /// <summary>
    /// 1.778: F1 in einem anderen Fenster (Report, Plugin-Fenster …): Hilfe am Ort dieses Fensters öffnen
    /// (HilfeFenster.OrtSetzen, sonst „fenster:“ + Titel). Aufgerufen aus App.xaml.cs für alle Fenster.
    /// </summary>
    internal void HilfeAusFenster(Window fenster) => HilfeZeigen(HilfeFenster.OrtVon(fenster) ?? "fenster:" + fenster.Title);

    private void HilfeZeigen(string? ortVorgabe)
    {
        // Wo steht der Benutzer? My-Planer, eine Spalte im Plan oder nichts markiert
        string? feld = _sicht == "MyPlaner" ? null : (Plan.CurrentCell.Column as PlanSpalte)?.Feld;
        // 1.786: im My-Planer mit der Ansicht („MyPlaner:Tag“, „…:Woche“, „…:DreiWochen“, „…:Monat“, „…:Planung“);
        // kennt das Handbuch die Ansicht nicht, springt die Hilfe wie bisher zu „MyPlaner“
        string ort = ortVorgabe ?? (_sicht == "MyPlaner" ? "MyPlaner" + (_myPlaner?.AnsichtName is { } a ? ":" + a : "")
                                                         : feld != null ? "spalte:" + feld : "plan");

        if (_hilfe is { IsLoaded: true })
        {
            _hilfe.ZeigeOrt(ort);
            _hilfe.Activate();
            return;
        }
        if (_hilfeFenster is { IsLoaded: true })   // die einfache Liste ist schon offen (Browser ging nicht)
        {
            _hilfeFenster.Activate();
            return;
        }
        try
        {
            string SpaltenName(string f) => Plan.Columns.OfType<PlanSpalte>().FirstOrDefault(s => s.Feld == f)?.Header as string ?? f;
            var spalten = Plan.Columns.OfType<PlanSpalte>().OrderBy(s => s.DisplayIndex).Select(s => s.Feld).ToList();
            string? buch = null;
            if (Hilfe.Buch is { } b)
            {
                try { buch = b.Html(); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Hilfe: Handbuch-Text laden", f); }
            }
            string seite = Hilfe.SeiteBauen(HilfeVorlage(), buch, Hilfe.ProgrammHtml(spalten, SpaltenName), HilfeFenster.Farben(),
                                            mitPdf: Hilfe.Handbuch != null, titelVorgabe: Hilfe.Buch?.Titel ?? Title + " – Hilfe");
            var fenster = new HilfeFenster(this, seite, ort, BlindFaktor);
            fenster.Fehlgeschlagen += _ => { _hilfe = null; Dispatcher.BeginInvoke(new Action(HilfeListeZeigen)); };
            fenster.Closed += (_, _) => { if (_hilfe == fenster) _hilfe = null; Activate(); };
            _hilfe = fenster;
            fenster.Show();
        }
        catch (Exception fehler)
        {
            // z. B. Hilfe-Ordner nicht beschreibbar: dann wenigstens die einfache Liste
            Fehlerprotokoll.Schreiben("Hilfe öffnen", fehler);
            _hilfe = null;
            HilfeListeZeigen();
        }
    }

    /// <summary>Vorlage der Hilfe-Seite (steckt in der Wochenplaner.dll).</summary>
    private static string HilfeVorlage()
    {
        using var strom = typeof(HauptFenster).Assembly.GetManifestResourceStream("HilfeVorlage.html")
                          ?? throw new System.IO.FileNotFoundException("Die Vorlage der Hilfe fehlt im Programm.");
        using var leser = new System.IO.StreamReader(strom);
        return leser.ReadToEnd();
    }

    /// <summary>Die einfache Hilfe von früher (bis 1.774): Spalte oben, alle Tasten darunter, Suchfeld. Nur noch, wenn der Browser nicht startet.</summary>
    private void HilfeListeZeigen()
    {
        // Schon offen? Dann nach vorn holen statt ein zweites Fenster.
        if (_hilfeFenster is { IsLoaded: true })
        {
            _hilfeFenster.Activate();
            return;
        }

        // Welche Spalte ist markiert? (im My-Planer gibt es keine Spalte, dann gelten die My-Planer-Zeilen)
        string? feld = _sicht == "MyPlaner" ? null : (Plan.CurrentCell.Column as PlanSpalte)?.Feld;
        string SpaltenName(string f) => Plan.Columns.OfType<PlanSpalte>().FirstOrDefault(s => s.Feld == f)?.Header as string ?? f;
        var oben = _sicht == "MyPlaner"
            ? Hilfe.AlleTasten(SpaltenName).Where(z => z.Wo is "My-Planer" or "Terminfenster").ToList()
            : Hilfe.ZurSpalte(feld).ToList();
        string obenTitel = _sicht == "MyPlaner" ? "Im My-Planer"
                         : feld != null ? $"In der Spalte „{SpaltenName(feld)}“" : "In jeder Zelle";
        var alle = Hilfe.AlleTasten(SpaltenName);

        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var fenster = new Window
        {
            Title = "Hilfe", Width = 760, Height = 620, MinWidth = 420, MinHeight = 300, Owner = this,
            WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund"),
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        var raster = new Grid { Margin = new Thickness(12) };
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });                    // Suche
        raster.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) }); // Listen
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });                    // Knöpfe

        var suchZeile = new DockPanel { Margin = new Thickness(0, 0, 0, 8) };
        var suchText = new TextBlock { Text = "Suchen:", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0) };
        DockPanel.SetDock(suchText, Dock.Left);
        var suche = new TextBox { FontSize = 14, MinHeight = 28, VerticalContentAlignment = VerticalAlignment.Center, ToolTip = "Ein oder mehrere Wörter, z. B. „Woche“ oder „Link“" };
        ToolTipService.SetPlacement(suche, System.Windows.Controls.Primitives.PlacementMode.Top);   // nicht über die Überschrift darunter
        System.Windows.Automation.AutomationProperties.SetName(suche, "Hilfe durchsuchen");
        suchZeile.Children.Add(suchText);
        suchZeile.Children.Add(suche);
        raster.Children.Add(suchZeile);

        // Beide Listen untereinander in einem Rollbereich: Überschrift, dann je Zeile „Bedienung | Wirkung“
        var inhalt = new StackPanel();
        var rollen = new ScrollViewer { Content = inhalt, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false };
        Grid.SetRow(rollen, 1);
        raster.Children.Add(rollen);

        void Abschnitt(string titel, IEnumerable<HilfeZeile> zeilen, bool mitBereich)
        {
            var liste = zeilen.Where(z => Hilfe.Passt(z, suche.Text)).ToList();
            inhalt.Children.Add(new TextBlock
            {
                Text = titel, FontWeight = FontWeights.Bold, FontSize = 15, Foreground = schrift,
                Margin = new Thickness(0, inhalt.Children.Count == 0 ? 0 : 14, 0, 4),
            });
            if (liste.Count == 0)
            {
                inhalt.Children.Add(new TextBlock { Text = "Nichts gefunden.", Foreground = leise });
                return;
            }
            var tabelle = new Grid();
            tabelle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(mitBereich ? 1.1 : 0, GridUnitType.Star) });
            tabelle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.4, GridUnitType.Star) });
            tabelle.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2.5, GridUnitType.Star) });
            string? letzterBereich = null;
            for (int i = 0; i < liste.Count; i++)
            {
                var z = liste[i];
                tabelle.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                TextBlock Zelle(string text, int spalte, bool fett = false)
                {
                    var t = new TextBlock
                    {
                        Text = text, TextWrapping = TextWrapping.Wrap, Foreground = spalte == 0 ? leise : schrift,
                        FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal, Margin = new Thickness(0, 2, 10, 2),
                    };
                    Grid.SetRow(t, i);
                    Grid.SetColumn(t, spalte);
                    tabelle.Children.Add(t);
                    return t;
                }
                // Den Bereich nur beim ersten Mal schreiben, darunter bleibt er leer (liest sich wie eine Gliederung)
                if (mitBereich && z.Wo != letzterBereich) Zelle(z.Wo, 0);
                letzterBereich = z.Wo;
                Zelle(z.Bedienung, 1, fett: true);
                Zelle(z.Wirkung + (z.Plugin != null && !mitBereich ? $"  ({z.Plugin})" : ""), 2);
            }
            inhalt.Children.Add(tabelle);
        }

        void Fuellen()
        {
            inhalt.Children.Clear();
            Abschnitt(obenTitel, oben, mitBereich: false);
            Abschnitt("Alle Tasten", alle, mitBereich: true);
        }
        Fuellen();
        suche.TextChanged += (_, _) => Fuellen();

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 8, 0, 0) };
        Grid.SetRow(knoepfe, 2);
        if (Hilfe.Handbuch is { } handbuch)
        {
            var hb = new Button { Content = handbuch.Text, Style = knopfStil, MinWidth = 120, MinHeight = 36 };
            Knoepfe.Haupt(hb);
            hb.Click += (_, _) =>
            {
                try { handbuch.Oeffnen(); }
                catch (Exception f) { Meldung.Fehler(fenster, "Das Handbuch ließ sich nicht öffnen. " + Fehlertext.Grund(f), f, "Hilfe"); }
            };
            knoepfe.Children.Add(hb);
        }
        var zu = new Button { Content = "Schließen", Style = knopfStil, MinWidth = 90, MinHeight = 36, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(zu);
        zu.Click += (_, _) => fenster.Close();
        knoepfe.Children.Add(zu);
        raster.Children.Add(knoepfe);

        fenster.PreviewKeyDown += (_, ev) =>
        {
            if (ev.Key == Key.Escape)
            {
                // Erst die Suche leeren, beim zweiten Esc schließen
                if (suche.Text.Length > 0) suche.Clear(); else fenster.Close();
                ev.Handled = true;
            }
            else if (ev.Key is Key.PageDown or Key.PageUp)
            {
                if (ev.Key == Key.PageDown) rollen.PageDown(); else rollen.PageUp();
                ev.Handled = true;
            }
        };
        fenster.Content = new Border { Child = raster };
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        // Nur die Listen rollen, Suchfeld und Knöpfe bleiben stehen
        if (fenster.Content is ScrollViewer rahmen) rahmen.VerticalScrollBarVisibility = ScrollBarVisibility.Disabled;
        fenster.Loaded += (_, _) => suche.Focus();
        fenster.Closed += (_, _) => _hilfeFenster = null;
        _hilfeFenster = fenster;
        fenster.Show();
    }
    /// <summary>
    /// 1.723 (Bericht Bedienbarkeit, Punkt 33): Tooltips der Knöpfe in einer Leiste oben erscheinen rechts neben
    /// dem Knopf, auf Höhe der Leiste, statt darunter. So verdecken sie die Spaltenköpfe nicht (Live-Test 27.12.2026:
    /// unter der Leiste lagen sie genau auf den Spaltenköpfen). Ist rechts kein Platz, setzt Windows sie links daneben.
    /// </summary>
    private static void TooltipsUnterLeiste(FrameworkElement leiste)
    {
        // Schon beim Laden fest einstellen (gilt dann auch für Tooltips per Tastatur); das Ereignis unten fängt
        // Knöpfe ab, die später dazukommen. Live-Test 1.725: nur über das Ereignis lagen „Heute“ und „Serie“
        // weiter auf den Spaltenköpfen.
        void Fest()
        {
            var offen = new Stack<DependencyObject>();
            offen.Push(leiste);
            while (offen.Count > 0)
            {
                var d = offen.Pop();
                if (d is FrameworkElement fe && fe.ToolTip != null)
                {
                    ToolTipService.SetPlacement(fe, System.Windows.Controls.Primitives.PlacementMode.Right);
                    ToolTipService.SetHorizontalOffset(fe, 4);
                    ToolTipService.SetVerticalOffset(fe, 0);
                    if (fe.ToolTip is ToolTip tt) { tt.Placement = System.Windows.Controls.Primitives.PlacementMode.Right; tt.HorizontalOffset = 4; }
                }
                foreach (var k in LogicalTreeHelper.GetChildren(d)) if (k is DependencyObject kd) offen.Push(kd);
            }
        }
        if (leiste.IsLoaded) Fest(); else leiste.Loaded += (_, _) => Fest();
        leiste.AddHandler(ToolTipOpeningEvent, new ToolTipEventHandler((_, e) =>
        {
            if (e.Source is not FrameworkElement el || !leiste.IsVisible || !el.IsDescendantOf(leiste)) return;
            try
            {
                ToolTipService.SetPlacement(el, System.Windows.Controls.Primitives.PlacementMode.Right);
                ToolTipService.SetHorizontalOffset(el, 4);
                ToolTipService.SetVerticalOffset(el, 0);
            }
            catch (InvalidOperationException) { /* nicht im selben Fenster: wie bisher */ }
        }), handledEventsToo: true);
    }
    /// <summary>
    /// 1.723 (Bericht Bedienbarkeit, Punkt 11): Fehler in der Statuszeile: verständlicher Satz, der Originaltext als
    /// Tooltip (verschwindet mit der nächsten Meldung) und im Fehlerprotokoll.
    /// </summary>
    private void StatusFehler(string satz, Exception fehler, string wo = "Statuszeile", bool protokoll = true)
    {
        if (protokoll) Fehlerprotokoll.Schreiben(wo, fehler);
        Statuszeile.Text = satz;
        Statuszeile.ToolTip = "Einzelheiten: " + Fehlertext.Original(fehler);
        _statusFehlerSatz = satz;
        if (!_statusTippWeg)
        {
            _statusTippWeg = true;
            System.ComponentModel.DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock))?.AddValueChanged(Statuszeile, (_, _) =>
            {
                if (Statuszeile.Text != _statusFehlerSatz) Statuszeile.ClearValue(ToolTipProperty);
            });
        }
    }
    private string? _statusFehlerSatz;
    private bool _statusTippWeg;
}
