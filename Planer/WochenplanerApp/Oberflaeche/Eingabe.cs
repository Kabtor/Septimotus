// =====================================================================
//  Eingabe.cs – kleine Frage mit Textfeld im dunklen Stil
// =====================================================================
//  Eingabe.Frage(...) zeigt ein Fenster mit Text, Eingabefeld, OK und
//  Abbrechen. Ergebnis: der eingegebene Text, oder null bei Abbrechen.
//  Gebraucht z. B. für den Namen einer eigenen Gruppe beim Serientermin.
//
//  VBA-Vergleich: genau wie InputBox("Name der Gruppe:", "Gruppe", "").
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public static class Eingabe
{
    /// <summary>Wie InputBox: liefert den Text oder null (Abbrechen).</summary>
    public static string? Frage(Window? besitzer, string text, string titel, string vorgabe = "", int maxLaenge = 0) =>
        Frage(besitzer, text, titel, vorgabe, maxLaenge, "OK");

    /// <summary>1.723 (Bericht Bedienbarkeit, Punkt 11): wie oben, der Knopf sagt, was passiert (z. B. „Umbenennen“).</summary>
    public static string? Frage(Window? besitzer, string text, string titel, string vorgabe, int maxLaenge, string knopf)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var fenster = new Window
        {
            Title = titel, Width = 380, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
            ShowInTaskbar = false, Owner = besitzer,
            WindowStartupLocation = besitzer != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        var feld = new TextBox { Text = vorgabe, FontSize = 13, Padding = new Thickness(3) };
        if (maxLaenge > 0) feld.MaxLength = maxLaenge;

        var ok = new Button { Content = knopf, IsDefault = true, Style = knopfStil };
        Knoepfe.Haupt(ok);
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        ok.Click += (_, _) => fenster.DialogResult = true;

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 14, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);

        var alles = new StackPanel { Margin = new Thickness(14) };
        alles.Children.Add(new TextBlock { Text = text, Foreground = schrift, TextWrapping = TextWrapping.Wrap,
                                           Margin = new Thickness(0, 0, 0, 6) });
        alles.Children.Add(feld);
        alles.Children.Add(knoepfe);
        fenster.Content = alles;
        fenster.Loaded += (_, _) => { feld.Focus(); feld.SelectAll(); };

        return fenster.ShowDialog() == true ? feld.Text.Trim() : null;
    }
}
