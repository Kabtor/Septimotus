// =====================================================================
//  SchluesselKennwortFenster.cs – Kennwort für die Sicherung des
//  Signierschlüssels (Sicherheit P2)
// =====================================================================
//  Fragt ein Kennwort ab, beim Sichern zweimal (Tippfehler abfangen).
//  Das Kennwort wird nirgends gespeichert.
//  VBA-Vergleich: ein kleines UserForm mit PasswordChar = "*".
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public class SchluesselKennwortFenster : Window
{
    private readonly PasswordBox _eins = new() { FontSize = 13, Padding = new Thickness(3), Width = 260, HorizontalAlignment = HorizontalAlignment.Left };
    private readonly PasswordBox _zwei = new() { FontSize = 13, Padding = new Thickness(3), Width = 260, HorizontalAlignment = HorizontalAlignment.Left };
    private readonly TextBlock _fehler;
    private readonly bool _zweimal;

    /// <summary>Das eingegebene Kennwort (nur gesetzt, wenn mit OK geschlossen).</summary>
    public string Kennwort { get; private set; } = "";

    private SchluesselKennwortFenster(string titel, string text, bool zweimal)
    {
        _zweimal = zweimal;
        Title = titel;
        SizeToContent = SizeToContent.WidthAndHeight;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var alles = new StackPanel { Margin = new Thickness(18), MaxWidth = 420 };
        alles.Children.Add(new TextBlock { Text = text, Foreground = schrift, FontSize = 13, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 10) });
        alles.Children.Add(_eins);
        if (zweimal)
        {
            alles.Children.Add(new TextBlock { Text = "Noch einmal:", Foreground = schrift, FontSize = 12, Margin = new Thickness(0, 8, 0, 2) });
            alles.Children.Add(_zwei);
        }
        _fehler = new TextBlock { Foreground = Brushes.OrangeRed, FontSize = 12, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 8, 0, 0), Visibility = Visibility.Collapsed };
        alles.Children.Add(_fehler);

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        var ok = Knoepfe.Haupt(new Button { Content = "OK", Style = knopfStil, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) });
        ok.Click += (_, _) => Fertig();
        var abbrechen = Knoepfe.Normal(new Button { Content = "Abbrechen", Style = knopfStil, IsCancel = true });
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);
        alles.Children.Add(knoepfe);
        Content = alles;
        Loaded += (_, _) => _eins.Focus();
    }

    private void Fertig()
    {
        string k = _eins.Password;
        string? fehler = k.Length < 10 && _zweimal ? "Bitte mindestens 10 Zeichen nehmen."
                       : k.Length == 0 ? "Bitte das Kennwort eintragen."
                       : _zweimal && k != _zwei.Password ? "Die beiden Eingaben sind nicht gleich."
                       : null;
        if (fehler != null) { _fehler.Text = fehler; _fehler.Visibility = Visibility.Visible; return; }
        Kennwort = k;
        DialogResult = true;
    }

    /// <summary>Kennwort abfragen. null = abgebrochen.</summary>
    public static string? Fragen(Window? besitzer, string titel, string text, bool zweimal)
    {
        var f = new SchluesselKennwortFenster(titel, text, zweimal) { Owner = besitzer };
        return f.ShowDialog() == true ? f.Kennwort : null;
    }
}
