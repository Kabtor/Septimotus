// =====================================================================
//  KiDesignFenster.cs – "Eigenes Design mit KI erstellen"
// =====================================================================
//  Links steht, wie ein Design in den Planer kommt (Teil 1 der Anleitung
//  DESIGNS_SELBST_ERSTELLEN.md, für den Menschen). Rechts schreibt man
//  seinen Wunsch. "Auftrag für KI kopieren" legt den Teil für die KI
//  (ab Teil 2) mit dem eingetragenen Wunsch in die Zwischenablage.
//
//  Ganz in Code gebaut (ohne XAML), wie LinkTextFenster.cs.
//  VBA-Vergleich: ein UserForm mit Beschriftung, Textfeld und Knopf,
//  der einen zusammengesetzten Text per DataObject.PutInClipboard ablegt.
// =====================================================================

using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class KiDesignFenster : Window
{
    private readonly string _anleitung;
    private readonly TextBox _wunsch;
    private readonly TextBlock _hinweis;

    public KiDesignFenster()
    {
        Wischen.Einschalten(this);   // Bildlauf mit dem Finger
        Title = "Eigenes Design mit KI erstellen";
        Width = 980; Height = 640; MinWidth = 640; MinHeight = 420;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        _anleitung = Laden();
        // Teil 6 (Firmendesign) gibt es nur in der internen Fassung, im öffentlichen Stand ist er entfernt
        bool mitFirmendesign = _anleitung.Contains("## Teil 6");

        var raster = new Grid { Margin = new Thickness(18, 14, 18, 14) };
        raster.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.1, GridUnitType.Star) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(24) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

        // ---- Links: so kommt das Design in den Planer (Teil 1) ----
        var anleitung = new StackPanel { Margin = new Thickness(0, 0, 14, 0) };   // rechts Platz für die Bildlaufleiste
        anleitung.Children.Add(Ueberschrift("So kommt dein Design in den Planer", schrift));
        foreach (var block in Bloecke(Teil1(_anleitung), schrift)) anleitung.Children.Add(block);
        var links = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = anleitung };
        raster.Children.Add(links);

        // ---- Rechts: Tipps und der Wunsch ----
        var rechts = new DockPanel();
        var ueber = Ueberschrift("Dein Wunsch an die KI", schrift);
        DockPanel.SetDock(ueber, Dock.Top);
        rechts.Children.Add(ueber);

        var tippListe = new StackPanel();
        string[] tipps =
        {
            "Einen Namen für das Design nennen",
            "Stimmung und zwei, drei Farben beschreiben, hell oder dunkel",
            "Tagesrahmen rund, eckig oder schräg, mit oder ohne Leuchten",
            "Wochenende gedämpft oder auffällig",
        };
        foreach (string t in tipps) tippListe.Children.Add(Punkt("•", t, schrift));
        if (mitFirmendesign)
            tippListe.Children.Add(Absatz("Nur wenn du möchtest: Für ein Design im Firmenlook „im Corporate Design von Firma“ " +
                                          "dazuschreiben. Ohne diesen Satz ist das Design ganz frei.", schrift, 2));
        if (mitFirmendesign) ((TextBlock)tippListe.Children[^1]).Margin = new Thickness(0, 4, 0, 2);
        var tippKarte = new Border
        {
            CornerRadius = new CornerRadius(6), Padding = new Thickness(12, 8, 12, 6), Margin = new Thickness(0, 0, 0, 10),
            BorderThickness = new Thickness(1), Child = tippListe
        };
        tippKarte.SetResourceReference(Border.BackgroundProperty, "FlaecheHintergrund");
        tippKarte.SetResourceReference(Border.BorderBrushProperty, "KnopfRand");
        tippListe.SetResourceReference(TextElement.ForegroundProperty, "LeisteSchrift");
        DockPanel.SetDock(tippKarte, Dock.Top);
        rechts.Children.Add(tippKarte);

        _wunsch = new TextBox
        {
            AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, FontSize = 13, Padding = new Thickness(8, 6, 8, 6),
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Text = "Name: \n\n"
        };
        rechts.Children.Add(_wunsch);
        Grid.SetColumn(rechts, 2);
        raster.Children.Add(rechts);

        // ---- Unten: Knöpfe ----
        var unten = new DockPanel { Margin = new Thickness(0, 14, 0, 0) };
        var schliessen = new Button { Content = "Schließen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(schliessen);
        schliessen.Click += (_, _) => Close();
        var kopieren = new Button { Content = "Auftrag für KI kopieren", Style = knopfStil };
        Knoepfe.Haupt(kopieren);
        kopieren.Click += (_, _) => Kopieren();
        DockPanel.SetDock(schliessen, Dock.Right);
        DockPanel.SetDock(kopieren, Dock.Right);
        unten.Children.Add(schliessen);
        unten.Children.Add(kopieren);
        _hinweis = new TextBlock { Foreground = schrift, VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap };
        unten.Children.Add(_hinweis);
        Grid.SetRow(unten, 1); Grid.SetColumnSpan(unten, 3);
        raster.Children.Add(unten);

        Content = raster;
        Loaded += (_, _) => { _wunsch.Focus(); _wunsch.CaretIndex = "Name: ".Length; };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    /// <summary>Die Anleitung steckt in der Wochenplaner.dll (EmbeddedResource), ist also immer da.</summary>
    private static string Laden()
    {
        using var strom = typeof(KiDesignFenster).Assembly.GetManifestResourceStream("DESIGNS_SELBST_ERSTELLEN.md")
                          ?? throw new FileNotFoundException("Die Anleitung fehlt im Programm.");
        using var leser = new StreamReader(strom);
        return leser.ReadToEnd().Replace("\r", "");
    }

    /// <summary>Text von "## Teil 1" bis vor "## Teil 2" (ohne Überschrift).</summary>
    private static string Teil1(string md)
    {
        int von = md.IndexOf("## Teil 1", StringComparison.Ordinal);
        int bis = md.IndexOf("## Teil 2", StringComparison.Ordinal);
        if (von < 0 || bis <= von) return "";
        von = md.IndexOf('\n', von) + 1;
        return md[von..bis];
    }

    private static TextBlock Ueberschrift(string text, Brush schrift) => new()
    {
        Text = text, Foreground = schrift, FontSize = 15, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 10)
    };

    /// <summary>Eine Zeile mit Zeichen davor (Nummer oder Punkt) und hängendem Einzug.</summary>
    private static Grid Punkt(string zeichen, string text, Brush? schrift)
    {
        var zeile = new Grid { Margin = new Thickness(0, 0, 0, 6) };
        zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(22) });
        zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        var vorn = new TextBlock { Text = zeichen, FontWeight = FontWeights.SemiBold };
        var inhalt = Absatz(text, schrift, 0);
        if (schrift != null) vorn.Foreground = schrift;
        Grid.SetColumn(inhalt, 1);
        zeile.Children.Add(vorn);
        zeile.Children.Add(inhalt);
        return zeile;
    }

    /// <summary>Text mit **fett** als TextBlock, Zeilenumbrüche aus der Datei werden zu Leerzeichen.</summary>
    private static TextBlock Absatz(string text, Brush? schrift, double abstand = 10)
    {
        var t = new TextBlock { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, abstand), LineHeight = 19 };
        if (schrift != null) t.Foreground = schrift;
        string[] teile = text.Split("**");
        for (int i = 0; i < teile.Length; i++)
            if (teile[i].Length > 0)
                t.Inlines.Add(new Run(teile[i]) { FontWeight = i % 2 == 1 ? FontWeights.SemiBold : FontWeights.Normal });
        return t;
    }

    /// <summary>
    /// Teil 1 aus der Markdown-Datei als Absätze und nummerierte Schritte. In der Datei sind lange
    /// Sätze von Hand umbrochen; hier werden sie wieder zusammengesetzt, damit das Fenster selbst umbricht.
    /// </summary>
    private static IEnumerable<UIElement> Bloecke(string md, Brush schrift)
    {
        string t = Regex.Replace(md, "<!--.*?-->", "").Replace("`", "");
        foreach (string block in Regex.Split(t, @"\n\s*\n"))
        {
            string b = block.Trim();
            if (b.Length == 0 || b == "---") continue;
            // nummerierte Schritte: jede Zeile "1. …" beginnt einen neuen Punkt
            var schritte = Regex.Split(b, @"\n(?=\d+\.\s)");
            if (Regex.IsMatch(b, @"^\d+\.\s"))
            {
                foreach (string s in schritte)
                {
                    var m = Regex.Match(s, @"^(\d+\.)\s+(.*)$", RegexOptions.Singleline);
                    if (m.Success) yield return Punkt(m.Groups[1].Value, Zusammen(m.Groups[2].Value), schrift);
                }
                yield return new Border { Height = 6 };
            }
            else yield return Absatz(Zusammen(b), schrift);
        }
    }

    private static string Zusammen(string text) => Regex.Replace(text.Trim(), @"\s*\n\s*", " ");

    /// <summary>
    /// Auftrag für die KI: alles ab Teil 2, das Beispiel "Mein Wunsch" wird durch den eigenen
    /// Wunsch ersetzt. Teil 1 (für den Menschen) braucht die KI nicht.
    /// </summary>
    private void Kopieren()
    {
        string wunsch = _wunsch.Text.Trim();
        if (wunsch.Length == 0 || wunsch == "Name:")
        {
            _hinweis.Text = "Bitte erst rechts deinen Wunsch eintragen.";
            _wunsch.Focus();
            return;
        }
        try
        {
            int von = _anleitung.IndexOf("## Teil 2", StringComparison.Ordinal);
            string auftrag = von >= 0 ? _anleitung[von..] : _anleitung;
            auftrag = Regex.Replace(auftrag, "<!-- INTERN-(START|ENDE) -->\n?", "");
            string eigener = "> Mein Wunsch:\n> " + wunsch.Replace("\r", "").Replace("\n", "\n> ");
            var beispiel = new Regex(@"> Mein Wunsch: \*\(Beispiel\)\*.*?(?=\n\n)", RegexOptions.Singleline);
            auftrag = beispiel.IsMatch(auftrag)
                ? beispiel.Replace(auftrag, eigener.Replace("$", "$$"), 1)
                : eigener + "\n\n" + auftrag;
            Clipboard.SetText(auftrag);
            _hinweis.Text = "Kopiert. Jetzt bei der KI einfügen (Strg+V) und abschicken.";
        }
        catch (Exception f)
        {
            _hinweis.Text = "Kopieren ging nicht: " + Fehlerprotokoll.VerstaendlichKurz(f);
        }
    }
}
