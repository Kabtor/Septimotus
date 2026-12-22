// =====================================================================
//  RichText.cs – formatierter Text in der Anzeige und beim Bearbeiten
// =====================================================================
//  Zwei Teile:
//    1. RichAnzeige: zeigt in einer Zelle (TextBlock) einzelne Wörter fett,
//       farbig usw. an. Die Zelle bekommt den reinen Text UND das HTML;
//       passt das HTML zum Text, wird es formatiert gezeigt, sonst der Text.
//    2. RichEditor: das Eingabefeld beim Bearbeiten (eine RichTextBox,
//       wie ein kleines Word). Markiertes Wort + Strg + Umschalt + F = fett,
//       Rechtsklick = Leiste mit F, K, U, Farben und Größe.
//       Markierter Teil + Strg + K (oder Rechtsklick › Link einfügen) =
//       Link, z. B. eine Telefonnummer (tel:) oder Webseite.
//  Umgewandelt wird über die Abschnitte aus Daten/Textformat.cs.
//  VBA-Vergleich: ActiveCell.Characters(Start, Länge).Font ...
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

/// <summary>
/// "Angehängte Eigenschaften" für einen TextBlock: Text und Html.
/// Ändert sich eins davon (z. B. beim Scrollen, wenn WPF die Zelle für eine andere
/// Zeile wiederverwendet), wird der Inhalt neu aufgebaut.
/// </summary>
public static class RichAnzeige
{
    public static readonly DependencyProperty TextProperty = DependencyProperty.RegisterAttached(
        "Text", typeof(string), typeof(RichAnzeige), new PropertyMetadata(null, Neu));
    public static readonly DependencyProperty HtmlProperty = DependencyProperty.RegisterAttached(
        "Html", typeof(string), typeof(RichAnzeige), new PropertyMetadata(null, Neu));

    public static void SetText(DependencyObject o, string? wert) => o.SetValue(TextProperty, wert);
    public static string? GetText(DependencyObject o) => (string?)o.GetValue(TextProperty);
    public static void SetHtml(DependencyObject o, string? wert) => o.SetValue(HtmlProperty, wert);
    public static string? GetHtml(DependencyObject o) => (string?)o.GetValue(HtmlProperty);

    private static void Neu(DependencyObject o, DependencyPropertyChangedEventArgs e)
    {
        if (o is TextBlock block) Setzen(block, GetText(block) ?? "", GetHtml(block));
    }

    /// <summary>
    /// Zeigt den Text im TextBlock; passt das HTML noch zum Text, mit formatierten Wörtern.
    /// Ohne HTML der schnelle Weg über TextBlock.Text (keine einzelnen Stücke nötig).
    /// </summary>
    public static void Setzen(TextBlock block, string text, string? html)
    {
        // HTML nur, wenn es noch zum Text passt (sonst wurde der Text inzwischen anders geändert)
        if (html != null && Gleich(Textformat.ZuText(html), text))
        {
            block.Inlines.Clear();
            foreach (var a in Textformat.Lesen(html))
                block.Inlines.Add(a.Text == "\n" ? new LineBreak() : RichText.AlsInline(a));
        }
        else
        {
            block.Text = text;
        }
    }

    /// <summary>Gleicher Text? (Zeilenumbrüche können \r\n oder \n sein.)</summary>
    public static bool Gleich(string a, string b) =>
        a.Replace("\r\n", "\n").TrimEnd() == b.Replace("\r\n", "\n").TrimEnd();
}

public static class RichText
{
    /// <summary>Normale Schriftgröße im Plan (wie FontSize="12" im Hauptfenster).</summary>
    public const double Grundgroesse = 12;

    /// <summary>Farbe der Links (wie die Links bei Ort und Auftrag)</summary>
    public static readonly Brush LinkFarbe = Farbumwandler.Pinsel("#0563C1")!;

    /// <summary>
    /// Ein Abschnitt als Stück Text; mit Link als Hyperlink (blau, unterstrichen,
    /// Adresse im Tooltip). Geöffnet wird er vom Hauptfenster (Plan_MausGedrueckt).
    /// </summary>
    public static Inline AlsInline(Abschnitt a)
    {
        var run = AlsRun(a);
        if (a.Link == null) return run;
        return new Hyperlink(run)
        {
            NavigateUri = Uri.TryCreate(a.Link, UriKind.Absolute, out var uri) ? uri : null,
            Tag = a.Link,                       // die Adresse genau so, wie sie gespeichert ist
            Foreground = a.Farbe == null ? LinkFarbe : run.Foreground,
            ToolTip = LinkTipp.Bauen("Klicken öffnet:\n" + a.Link, a.Link),
            Cursor = Cursors.Hand
        };
    }

    /// <summary>Ein Abschnitt als Run (Stück Text) mit seinem Aussehen.</summary>
    public static Run AlsRun(Abschnitt a)
    {
        var run = new Run(a.Text);
        if (a.Fett) run.FontWeight = FontWeights.Bold;
        if (a.Kursiv) run.FontStyle = FontStyles.Italic;
        if (a.Unterstrichen) run.TextDecorations = TextDecorations.Underline;
        if (Farbumwandler.Pinsel(a.Farbe) is { } farbe) run.Foreground = farbe;
        if (a.Groesse is int g) run.FontSize = g;
        return run;
    }

    // =================================================================
    //  RichTextBox <-> Abschnitte
    // =================================================================

    /// <summary>Füllt das Eingabefeld: formatiert, wenn das HTML zum Text passt, sonst nur Text.</summary>
    public static void Fuellen(RichTextBox feld, string? text, string? html)
    {
        var absatz = new Paragraph { Margin = new Thickness(0) };
        if (html != null && RichAnzeige.Gleich(Textformat.ZuText(html), text ?? ""))
        {
            foreach (var a in Textformat.Lesen(html))
                absatz.Inlines.Add(a.Text == "\n" ? new LineBreak() : AlsInline(a));
        }
        else
        {
            var zeilen = (text ?? "").Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < zeilen.Length; i++)
            {
                if (i > 0) absatz.Inlines.Add(new LineBreak());
                if (zeilen[i].Length > 0) absatz.Inlines.Add(new Run(zeilen[i]));
            }
        }
        feld.Document.Blocks.Clear();
        feld.Document.Blocks.Add(absatz);
    }

    /// <summary>Liest das Eingabefeld als Abschnitte (Absätze und Zeilenumbrüche werden "\n").</summary>
    public static List<Abschnitt> Lesen(RichTextBox feld)
    {
        var liste = new List<Abschnitt>();
        bool ersterAbsatz = true;
        foreach (var block in feld.Document.Blocks)
        {
            if (block is not Paragraph absatz) continue;
            if (!ersterAbsatz) liste.Add(new Abschnitt("\n"));
            ersterAbsatz = false;
            foreach (var inline in absatz.Inlines) Sammeln(inline, liste, unterstrichen: false, link: null);
        }
        // Leerzeilen am Ende weg (wie TrimEnd beim reinen Text)
        while (liste.Count > 0 && string.IsNullOrWhiteSpace(liste[^1].Text)) liste.RemoveAt(liste.Count - 1);
        return liste;
    }

    /// <summary>Geht durch die Stücke eines Absatzes (Spans können verschachtelt sein).</summary>
    private static void Sammeln(Inline inline, List<Abschnitt> liste, bool unterstrichen, string? link)
    {
        // Link: Seine Kinder bekommen die Adresse. Das Blau und der Unterstrich gehören
        // zum Link selbst und zählen nicht als eigene Formatierung.
        if (inline is Hyperlink h)
        {
            string? adresse = h.Tag as string ?? h.NavigateUri?.OriginalString;
            foreach (var kind in h.Inlines) Sammeln(kind, liste, unterstrichen, Textformat.LinkErlaubt(adresse) ? adresse : null);
            return;
        }

        // Unterstrichen wird in WPF nicht vererbt; deshalb merken, ob ein äußeres Stück es hat
        bool unter = unterstrichen || (inline.TextDecorations?.Any(d => d.Location == TextDecorationLocation.Underline) ?? false);
        switch (inline)
        {
            case LineBreak:
                liste.Add(new Abschnitt("\n"));
                break;
            case Run run when run.Text.Length > 0:
                liste.Add(new Abschnitt(
                    Text: run.Text,
                    Fett: run.FontWeight.ToOpenTypeWeight() >= FontWeights.SemiBold.ToOpenTypeWeight(),
                    Kursiv: run.FontStyle == FontStyles.Italic,
                    Unterstrichen: unter,
                    // Im Link zählt nur eine selbst gesetzte Farbe (das Link-Blau ist geerbt)
                    Farbe: (link == null ? run.Foreground : run.ReadLocalValue(TextElement.ForegroundProperty)) is SolidColorBrush b
                           && b.Color != Colors.Black
                        ? $"#{b.Color.R:X2}{b.Color.G:X2}{b.Color.B:X2}" : null,
                    Groesse: Math.Abs(run.FontSize - Grundgroesse) > 0.4 ? (int)Math.Round(run.FontSize) : null,
                    Link: link));
                break;
            case Span span:
                foreach (var kind in span.Inlines) Sammeln(kind, liste, unter, link);
                break;
        }
    }
}

/// <summary>
/// Das Eingabefeld für Textzellen: eine RichTextBox, die sich wie eine Excel-Zelle
/// verhält (Enter speichert, Alt + Enter = neue Zeile) und einzelne Wörter formatieren kann.
/// </summary>
public class RichEditor : RichTextBox
{
    private static readonly (string Farbe, string Name)[] Farben =
    {
        ("#000000", "Automatisch (schwarz)"), ("#FF0000", "Rot"), ("#C00000", "Dunkelrot"), ("#ED7D31", "Orange"),
        ("#00B050", "Grün"), ("#0070C0", "Blau"), ("#7030A0", "Lila"),
    };

    public RichEditor()
    {
        Padding = new Thickness(0);
        BorderThickness = new Thickness(0);
        AcceptsReturn = false;   // Enter = fertig (wie Excel)
        AcceptsTab = false;
        Foreground = Brushes.Black;
        FontSize = RichText.Grundgroesse;
        IsInactiveSelectionHighlightEnabled = true;   // Markierung bleibt sichtbar, wenn das Menü offen ist
        Document.PagePadding = new Thickness(0);
        VerticalContentAlignment = VerticalAlignment.Center;

        PreviewKeyDown += Tasten;
        // Einfügen nur als reiner Text (sonst kämen Schriftarten aus Word/Outlook mit)
        DataObject.AddPastingHandler(this, (_, e) =>
        {
            if (e.DataObject.GetData(DataFormats.UnicodeText) is string text)
                e.DataObject = new DataObject(DataFormats.UnicodeText, text);
            else
                e.CancelCommand();
        });
        ContextMenu = Menue();
    }

    /// <summary>Tasten wie im deutschen Excel.</summary>
    private void Tasten(object sender, KeyEventArgs e)
    {
        bool strg = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        bool umschalt = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);

        if (e.Key == Key.System && e.SystemKey == Key.Enter)   // Alt + Enter: neue Zeile in der Zelle
        {
            CaretPosition = CaretPosition.InsertLineBreak();
            e.Handled = true;
        }
        else if (strg && !umschalt && e.Key == Key.K) { LinkBearbeiten(); e.Handled = true; }   // wie in Word/Excel
        else if (strg && umschalt && e.Key == Key.F) { Fett(); e.Handled = true; }
        else if (strg && umschalt && e.Key == Key.K) { Kursiv(); e.Handled = true; }
        else if (strg && umschalt && e.Key == Key.U) { Unterstrichen(); e.Handled = true; }
        else if (strg && umschalt && (e.Key is Key.OemPeriod or Key.OemPlus)) { Groesse(+2); e.Handled = true; }
        else if (strg && umschalt && (e.Key is Key.OemComma or Key.OemMinus)) { Groesse(-2); e.Handled = true; }
    }

    // ---- Befehle für das markierte Stück --------------------------------

    public void Fett() => EditingCommands.ToggleBold.Execute(null, this);
    public void Kursiv() => EditingCommands.ToggleItalic.Execute(null, this);
    public void Unterstrichen() => EditingCommands.ToggleUnderline.Execute(null, this);

    public void Farbe(string farbe) =>
        Selection.ApplyPropertyValue(TextElement.ForegroundProperty, Farbumwandler.Pinsel(farbe) ?? Brushes.Black);

    /// <summary>Schrift größer (+) oder kleiner (−), zwischen 8 und 28.</summary>
    public void Groesse(int schritt)
    {
        double jetzt = Selection.GetPropertyValue(TextElement.FontSizeProperty) is double d ? d : RichText.Grundgroesse;
        Selection.ApplyPropertyValue(TextElement.FontSizeProperty, Math.Clamp(jetzt + schritt, 8, 28));
    }

    /// <summary>Formatierung des markierten Stücks entfernen (wie "Formate löschen").</summary>
    public void Normal()
    {
        Selection.ApplyPropertyValue(TextElement.FontWeightProperty, FontWeights.Normal);
        Selection.ApplyPropertyValue(TextElement.FontStyleProperty, FontStyles.Normal);
        Selection.ApplyPropertyValue(Inline.TextDecorationsProperty, new TextDecorationCollection());
        Selection.ApplyPropertyValue(TextElement.ForegroundProperty, Brushes.Black);
        Selection.ApplyPropertyValue(TextElement.FontSizeProperty, RichText.Grundgroesse);
    }

    // ---- Links im Text -----------------------------------------------------

    /// <summary>Der Link, in dem diese Stelle liegt (oder null).</summary>
    private static Hyperlink? LinkAnPosition(TextPointer? stelle)
    {
        DependencyObject? element = stelle?.Parent;
        while (element is TextElement te)
        {
            if (te is Hyperlink h) return h;
            element = te.Parent;
        }
        return null;
    }

    /// <summary>
    /// Strg + K / Rechtsklick: markierten Teil zum Link machen, oder den Link
    /// an der Cursorstelle ändern bzw. (Adresse leer) entfernen.
    /// </summary>
    public void LinkBearbeiten()
    {
        var vorhanden = LinkAnPosition(Selection.Start) ?? LinkAnPosition(Selection.End);
        if (vorhanden == null && Selection.IsEmpty)
        {
            Meldung.Show(Window.GetWindow(this), "Bitte zuerst den Teil des Textes markieren, der ein Link werden soll " +
                         "(z. B. eine Telefonnummer).", "Link einfügen", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string alt = vorhanden?.Tag as string ?? vorhanden?.NavigateUri?.OriginalString
                     ?? Textformat.LinkVorschlag(Selection.Text);
        string anzeige = vorhanden != null ? new TextRange(vorhanden.ContentStart, vorhanden.ContentEnd).Text : Selection.Text;

        var fenster = new LinkTextFenster(anzeige, alt, vorhanden != null) { Owner = Window.GetWindow(this) };
        bool ok = fenster.ShowDialog() == true;
        Focus();   // zurück ins Eingabefeld (die Zelle bleibt im Bearbeiten)
        if (!ok) return;

        if (fenster.Adresse == null)
        {
            if (vorhanden != null) Auspacken(vorhanden);
            return;
        }
        if (vorhanden != null)
        {
            vorhanden.Tag = fenster.Adresse;
            vorhanden.NavigateUri = new Uri(fenster.Adresse);
            vorhanden.ToolTip = LinkTipp.Bauen("Klicken öffnet:\n" + fenster.Adresse, fenster.Adresse);
            TextErsetzen(vorhanden, fenster.NeuerText);
            return;
        }
        try
        {
            // Hyperlink um den markierten Teil legen (wie "Link einfügen" in Word)
            var neu = new Hyperlink(Selection.Start, Selection.End)
            {
                NavigateUri = new Uri(fenster.Adresse), Tag = fenster.Adresse, Foreground = RichText.LinkFarbe,
                ToolTip = LinkTipp.Bauen("Klicken öffnet:\n" + fenster.Adresse, fenster.Adresse)
            };
            TextErsetzen(neu, fenster.NeuerText);
            Selection.Select(neu.ContentEnd, neu.ContentEnd);
        }
        catch (Exception)
        {
            Meldung.Show(Window.GetWindow(this), "Hier geht kein Link. Bitte nur ein Stück Text innerhalb einer Zeile " +
                         "markieren, das noch keinen Link enthält.", "Link einfügen", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    /// <summary>
    /// Neuer Text für einen Link (im Fenster geändert). Das Aussehen des ersten
    /// Stücks (fett, Farbe ...) bleibt, der Rest des alten Textes fällt weg.
    /// </summary>
    private static void TextErsetzen(Hyperlink link, string? neuerText)
    {
        if (string.IsNullOrEmpty(neuerText)) return;
        var erstes = link.Inlines.OfType<Run>().FirstOrDefault();
        if (erstes == null)
        {
            link.Inlines.Clear();
            link.Inlines.Add(new Run(neuerText));
            return;
        }
        foreach (var anderes in link.Inlines.Where(i => i != erstes).ToList()) link.Inlines.Remove(anderes);
        erstes.Text = neuerText;
    }

    /// <summary>Rechtsklick › Link entfernen: der Text bleibt, nur der Link geht weg.</summary>
    public void LinkEntfernen()
    {
        if ((LinkAnPosition(Selection.Start) ?? LinkAnPosition(Selection.End)) is { } link) Auspacken(link);
    }

    /// <summary>Nimmt den Text aus dem Link heraus und entfernt den (leeren) Link.</summary>
    private static void Auspacken(Hyperlink link)
    {
        InlineCollection? aussen = link.Parent switch
        {
            Paragraph p => p.Inlines,
            Span s => s.Inlines,
            _ => null
        };
        if (aussen == null) return;
        foreach (var kind in link.Inlines.ToList())
        {
            link.Inlines.Remove(kind);
            // Das Link-Blau war nur geerbt; eigene Farben des Stücks bleiben
            aussen.InsertBefore(link, kind);
        }
        aussen.Remove(link);
    }

    // ---- Rechtsklick-Menü: Leiste wie die Mini-Symbolleiste in Excel ------

    private ContextMenu Menue()
    {
        var leiste = new StackPanel { Orientation = Orientation.Horizontal };
        Button Knopf(object inhalt, string tipp, Action tun, Action<Button>? stil = null)
        {
            var knopf = new Button { Content = inhalt, ToolTip = tipp, Width = 26, Height = 24, Margin = new Thickness(1, 0, 1, 0),
                                     Padding = new Thickness(0), FontSize = 13, Focusable = false };
            stil?.Invoke(knopf);
            knopf.Click += (_, _) => tun();
            leiste.Children.Add(knopf);
            return knopf;
        }
        Knopf("F", "Fett (Strg + Umschalt + F)", Fett, k => k.FontWeight = FontWeights.Bold);
        Knopf("K", "Kursiv (Strg + Umschalt + K)", Kursiv, k => k.FontStyle = FontStyles.Italic);
        Knopf(new TextBlock { Text = "U", TextDecorations = TextDecorations.Underline }, "Unterstrichen (Strg + Umschalt + U)", Unterstrichen);
        leiste.Children.Add(new Border { Width = 8 });
        Knopf("A+", "Schrift größer (Strg + Umschalt + .)", () => Groesse(+2), k => k.FontSize = 12);
        Knopf("A−", "Schrift kleiner (Strg + Umschalt + ,)", () => Groesse(-2), k => k.FontSize = 11);
        leiste.Children.Add(new Border { Width = 8 });
        foreach (var (farbe, name) in Farben)
            Knopf(new System.Windows.Shapes.Rectangle { Width = 14, Height = 14, Stroke = Brushes.Gray, Fill = Farbumwandler.Pinsel(farbe) },
                  name, () => Farbe(farbe));
        leiste.Children.Add(new Border { Width = 8 });
        Knopf("✕", "Formatierung des markierten Texts entfernen", Normal);

        var menue = new ContextMenu();
        menue.Items.Add(new MenuItem { Header = leiste, StaysOpenOnClick = true, Focusable = false });
        menue.Items.Add(new Separator());
        var linkPunkt = new MenuItem { Header = "Link einfügen …", InputGestureText = "Strg+K" };
        linkPunkt.Click += (_, _) => LinkBearbeiten();
        var linkWeg = new MenuItem { Header = "Link entfernen" };
        linkWeg.Click += (_, _) => LinkEntfernen();
        menue.Items.Add(linkPunkt);
        menue.Items.Add(linkWeg);
        // Beim Öffnen: Steht der Cursor in einem Link? Dann "bearbeiten" statt "einfügen"
        menue.Opened += (_, _) =>
        {
            bool imLink = LinkAnPosition(Selection.Start) != null || LinkAnPosition(Selection.End) != null;
            linkPunkt.Header = imLink ? "Link bearbeiten …" : "Link einfügen …";
            linkWeg.Visibility = imLink ? Visibility.Visible : Visibility.Collapsed;
            linkPunkt.IsEnabled = imLink || !Selection.IsEmpty;
        };
        menue.Items.Add(new Separator());
        menue.Items.Add(new MenuItem { Header = "Ausschneiden", Command = ApplicationCommands.Cut, CommandTarget = this });
        menue.Items.Add(new MenuItem { Header = "Kopieren", Command = ApplicationCommands.Copy, CommandTarget = this });
        menue.Items.Add(new MenuItem { Header = "Einfügen", Command = ApplicationCommands.Paste, CommandTarget = this });
        return menue;
    }
}
