// =====================================================================
//  Meldung.cs – Meldungen und Fragen im dunklen Stil des Planers
// =====================================================================
//  Die eingebaute MessageBox von Windows ist immer hellgrau und passt
//  nicht zum dunklen Fenster. Meldung.Show kann dasselbe (gleiche
//  Aufrufe, gleiche Knöpfe, gleiches Ergebnis), sieht aber aus wie die
//  Leisten des Planers: dunkler Hintergrund, helle Schrift, farbiges Zeichen
//  (blau = Info, orange = Warnung, rot = Fehler, ? = Frage).
//
//  Im Code steht deshalb überall Meldung.Show(...) statt MessageBox.Show(...).
//  VBA-Vergleich: ein eigenes kleines UserForm statt MsgBox.
// =====================================================================

using System.Media;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class Meldung
{
    public static MessageBoxResult Show(string text) =>
        Show(null, text, "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.None);

    public static MessageBoxResult Show(string text, string titel) =>
        Show(null, text, titel, MessageBoxButton.OK, MessageBoxImage.None);

    public static MessageBoxResult Show(string text, string titel, MessageBoxButton knoepfe) =>
        Show(null, text, titel, knoepfe, MessageBoxImage.None);

    public static MessageBoxResult Show(string text, string titel, MessageBoxButton knoepfe, MessageBoxImage bild) =>
        Show(null, text, titel, knoepfe, bild);

    /// <summary>Zeigt die Meldung und wartet auf einen Knopf (wie MessageBox.Show).</summary>
    public static MessageBoxResult Show(Window? besitzer, string text, string titel,
                                        MessageBoxButton knoepfe, MessageBoxImage bild) =>
        Show(besitzer, text, titel, knoepfe, bild, null);

    /// <summary>
    /// Wie oben, aber mit eigenen Texten auf den Knöpfen, z. B. bei YesNoCancel
    /// { "Nur dieses Fenster schließen", "Programm beenden", "Abbrechen" }.
    /// Das Ergebnis bleibt Yes / No / Cancel (erster / zweiter / dritter Knopf).
    /// </summary>
    public static MessageBoxResult Show(Window? besitzer, string text, string titel,
                                        MessageBoxButton knoepfe, MessageBoxImage bild, string[]? beschriftungen)
    {
        Startbild.Schliessen();   // 1.346: eine Frage beim Start nicht hinter dem Startbild verstecken
        try
        {
            return Zeigen(besitzer, text, titel, knoepfe, bild, beschriftungen, null);
        }
        catch
        {
            // Falls das eigene Fenster nicht geht (z. B. beim Beenden): die normale MessageBox
            return MessageBox.Show(text, titel, knoepfe, bild);
        }
    }

    /// <summary>
    /// 1.723 (Bericht Bedienbarkeit, Punkt 11): Fehlermeldung mit verständlichem Satz. Der Originaltext (oft Englisch,
    /// von Windows oder der Datenbank) steht darunter hinter „Einzelheiten“ zum Aufklappen und Kopieren und kommt ins
    /// Fehlerprotokoll. VBA-Vergleich: MsgBox "Speichern ging nicht." statt MsgBox Err.Description.
    /// </summary>
    public static void Fehler(Window? besitzer, string satz, Exception fehler, string titel = "Wochenplaner")
    {
        Fehlerprotokoll.Schreiben(titel, fehler);
        Startbild.Schliessen();
        string einzelheiten = Fehlertext.Original(fehler);
        try { Zeigen(besitzer, satz, titel, MessageBoxButton.OK, MessageBoxImage.Warning, null, einzelheiten); }
        catch { MessageBox.Show(satz + "\n\n" + einzelheiten, titel, MessageBoxButton.OK, MessageBoxImage.Warning); }
    }

    private static MessageBoxResult Zeigen(Window? besitzer, string text, string titel,
                                           MessageBoxButton knoepfe, MessageBoxImage bild, string[]? beschriftungen, string? einzelheiten)
    {
        var app = Application.Current;
        besitzer ??= app?.Windows.OfType<Window>().FirstOrDefault(w => w.IsActive) ?? app?.MainWindow;
        if (besitzer is { IsLoaded: false }) besitzer = null;   // Besitzer muss schon angezeigt sein

        Brush Farbe(string schluessel, string ersatz) =>
            app?.TryFindResource(schluessel) as Brush ?? Farbumwandler.Pinsel(ersatz)!;

        // Welche Knöpfe? (Text, Ergebnis)
        var liste = knoepfe switch
        {
            MessageBoxButton.YesNo => new[] { ("Ja", MessageBoxResult.Yes), ("Nein", MessageBoxResult.No) },
            MessageBoxButton.YesNoCancel => new[] { ("Ja", MessageBoxResult.Yes), ("Nein", MessageBoxResult.No),
                                                    ("Abbrechen", MessageBoxResult.Cancel) },
            MessageBoxButton.OKCancel => new[] { ("OK", MessageBoxResult.OK), ("Abbrechen", MessageBoxResult.Cancel) },
            _ => new[] { ("OK", MessageBoxResult.OK) }
        };
        // Eigene Knopftexte statt "Ja", "Nein" ...
        if (beschriftungen != null)
            for (int i = 0; i < liste.Length && i < beschriftungen.Length; i++)
                liste[i] = (beschriftungen[i], liste[i].Item2);
        // 1.475: ein vierter Text bei YesNoCancel = zusätzlicher Knopf mit Ergebnis OK (z. B. "Beispieldatenbank ausprobieren")
        if (knoepfe == MessageBoxButton.YesNoCancel && beschriftungen is { Length: 4 })
            liste = liste.Append((beschriftungen[3], MessageBoxResult.OK)).ToArray();

        // Fenster mit X oder Esc geschlossen: wie bei Windows "Abbrechen", sonst "Nein" bzw. "OK"
        MessageBoxResult ergebnis = knoepfe switch
        {
            MessageBoxButton.YesNo => MessageBoxResult.No,
            MessageBoxButton.YesNoCancel or MessageBoxButton.OKCancel => MessageBoxResult.Cancel,
            _ => MessageBoxResult.OK
        };

        var fenster = new Window
        {
            Title = titel, SizeToContent = SizeToContent.WidthAndHeight, MinWidth = 320, MaxWidth = 640,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = besitzer == null, Topmost = besitzer == null,
            WindowStartupLocation = besitzer != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen,
            Background = Farbe("LeisteHintergrund", "#2B2B2B"),
            Owner = besitzer
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        // Zeichen links: farbiger Kreis mit i, !, ✕ oder ?
        var (zeichen, farbe) = bild switch
        {
            MessageBoxImage.Warning => ("!", "#E0A030"),        // auch Exclamation (gleicher Wert)
            MessageBoxImage.Error => ("✕", "#E05050"),          // auch Stop/Hand
            MessageBoxImage.Question => ("?", "#4A9FE0"),
            MessageBoxImage.Information => ("i", "#4A9FE0"),    // auch Asterisk
            _ => ("", "")
        };

        var zeile = new DockPanel();
        // Bringt ein Designpaket Bilder "Meldung_Achtung.png", "Meldung_Frage.png", "Meldung_Info.png" mit,
        // stehen sie bei Rahmenstilen mit Symbolen statt des farbigen Kreises da.
        var piktogramm = Symbole.An ? bild switch
        {
            MessageBoxImage.Warning => DesignPakete.Bild("Meldung_Achtung.png"),
            MessageBoxImage.Question => DesignPakete.Bild("Meldung_Frage.png"),
            MessageBoxImage.Information => DesignPakete.Bild("Meldung_Info.png"),
            _ => null
        } : null;
        if (piktogramm != null)
        {
            // Auf einem weißen Kreis, damit das Bild auf jeder Leistenfarbe zu sehen ist
            var b = new Border
            {
                Width = 52, Height = 52, CornerRadius = new CornerRadius(26), Background = Brushes.White, Padding = new Thickness(6),
                Margin = new Thickness(0, 0, 14, 0), VerticalAlignment = VerticalAlignment.Top,
                Child = new System.Windows.Controls.Image { Source = piktogramm }
            };
            DockPanel.SetDock(b, Dock.Left);
            zeile.Children.Add(b);
        }
        else if (zeichen.Length > 0)
        {
            var kreis = new Border
            {
                Width = 30, Height = 30, CornerRadius = new CornerRadius(15), Margin = new Thickness(0, 0, 14, 0),
                VerticalAlignment = VerticalAlignment.Top, Background = Farbumwandler.Pinsel(farbe),
                Child = new TextBlock
                {
                    Text = zeichen, FontSize = 17, FontWeight = FontWeights.Bold, Foreground = Brushes.White,
                    HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center
                }
            };
            DockPanel.SetDock(kreis, Dock.Left);
            zeile.Children.Add(kreis);
        }
        zeile.Children.Add(new TextBlock
        {
            Text = text, TextWrapping = TextWrapping.Wrap, FontSize = 13, VerticalAlignment = VerticalAlignment.Center,
            Foreground = Farbe("LeisteSchrift", "#F0F0F0")
        });

        var leiste = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                      Margin = new Thickness(0, 18, 0, 0) };
        var knopfStil = app?.TryFindResource("DunklerKnopf") as Style;
        Button? erster = null;
        for (int i = 0; i < liste.Length; i++)
        {
            var (beschriftung, wert) = liste[i];
            var knopf = new Button
            {
                Content = beschriftung, MinWidth = 80,
                Margin = new Thickness(8, 0, 0, 0), IsDefault = i == 0,
                IsCancel = wert is MessageBoxResult.Cancel || (liste.Length == 1)
                           || (knoepfe == MessageBoxButton.YesNo && wert == MessageBoxResult.No)
            };
            if (knopfStil != null) knopf.Style = knopfStil;
            // Sprechende Knöpfe: der erste tut etwas und ist der Hauptknopf, bei Löschen rot
            if (beschriftungen != null && i == 0 && liste.Length > 1)
            {
                if (beschriftung.Contains("löschen", StringComparison.OrdinalIgnoreCase)) Knoepfe.Gefahr(knopf);
                else Knoepfe.Haupt(knopf);
            }
            else Knoepfe.Normal(knopf);
            knopf.Click += (_, _) => { ergebnis = wert; fenster.Close(); };
            leiste.Children.Add(knopf);
            erster ??= knopf;
        }

        var inhalt = new StackPanel { Margin = new Thickness(18, 16, 18, 14) };
        inhalt.Children.Add(zeile);
        if (einzelheiten != null)
        {
            // Aufklappen mit dem Originaltext; markieren und kopieren geht im Feld (oder Strg + C fürs Ganze)
            var feld = new TextBox
            {
                Text = einzelheiten, IsReadOnly = true, TextWrapping = TextWrapping.Wrap, MaxHeight = 160, FontSize = 12,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Margin = new Thickness(0, 4, 0, 0),
            };
            inhalt.Children.Add(new Expander
            {
                Header = "Einzelheiten", Content = feld, Margin = new Thickness(44, 10, 0, 0),
                Foreground = Farbe("LeisteSchrift", "#F0F0F0"),
            });
        }
        inhalt.Children.Add(leiste);
        fenster.Content = inhalt;

        // Strg + C kopiert den Text (wie bei der Windows-Meldung)
        fenster.KeyDown += (_, e) =>
        {
            if (e.Key == Key.C && Keyboard.Modifiers == ModifierKeys.Control)
                try { Clipboard.SetText(titel + "\n\n" + text + (einzelheiten != null ? "\n\nEinzelheiten: " + einzelheiten : "")); } catch { /* Zwischenablage belegt */ }
        };
        fenster.Loaded += (_, _) => erster?.Focus();

        // Ton wie bei Windows
        if (bild == MessageBoxImage.Warning) SystemSounds.Exclamation.Play();
        else if (bild == MessageBoxImage.Error) SystemSounds.Hand.Play();
        else if (bild == MessageBoxImage.Question) SystemSounds.Question.Play();
        else if (bild == MessageBoxImage.Information) SystemSounds.Asterisk.Play();

        // Sanduhr während der Meldung weg, danach wie vorher
        var cursor = Mouse.OverrideCursor;
        Mouse.OverrideCursor = null;
        fenster.ShowDialog();
        Mouse.OverrideCursor = cursor;
        return ergebnis;
    }
}
