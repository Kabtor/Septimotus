// =====================================================================
//  LinkTextFenster.cs – kleines Fenster "Link einfügen" für einen
//  markierten Teil in Hinweis, Tätigkeit usw.
// =====================================================================
//  Der angezeigte Text lässt sich hier auch noch ändern.
//  Öffnet sich beim Bearbeiten einer Zelle mit Strg + K oder über den
//  Rechtsklick › "Link einfügen …". Die Adresse ist schon vorgeschlagen:
//    Telefonnummer -> tel:+49…   E-Mail -> mailto:…   www.… -> https://…
//  Erlaubt sind nur https, http, tel und mailto (siehe Daten/Textformat.cs).
//  Tippt man statt einer Adresse eine Telefonnummer oder E-Mail ein,
//  wird sie automatisch umgewandelt.
//
//  Ganz in Code gebaut (ohne XAML), wie LinkFenster.cs.
//  VBA-Vergleich: ein kleines UserForm mit Textfeld, OK und Abbrechen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class LinkTextFenster : Window
{
    private readonly TextBox _adresse;
    private readonly TextBox _text;
    private readonly string _alterText;

    /// <summary>Der (evtl. geänderte) Text des Links; null = unverändert lassen.</summary>
    public string? NeuerText { get; private set; }

    /// <summary>Die Adresse; null = Link entfernen. Gilt nur, wenn ShowDialog() true liefert.</summary>
    public string? Adresse { get; private set; }

    public LinkTextFenster(string markierterText, string vorschlag, bool linkVorhanden)
    {
        Title = linkVorhanden ? "Link bearbeiten" : "Link einfügen";
        Width = 480;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var alles = new StackPanel { Margin = new Thickness(14) };
        // Angezeigter Text: kann hier noch geändert werden (wie in Word "Anzuzeigender Text")
        _alterText = markierterText.Trim();
        alles.Children.Add(new TextBlock { Text = "Angezeigter Text:", Foreground = schrift, Margin = new Thickness(0, 0, 0, 4) });
        _text = new TextBox { Text = _alterText, FontSize = 13, Padding = new Thickness(3), Margin = new Thickness(0, 0, 0, 10) };
        alles.Children.Add(_text);
        alles.Children.Add(new TextBlock
        {
            Text = "Adresse (https://…, tel:+49…, mailto:…). Leer = Link entfernen:",
            Foreground = schrift, Margin = new Thickness(0, 0, 0, 4), TextWrapping = TextWrapping.Wrap
        });
        _adresse = new TextBox { Text = vorschlag, FontSize = 13, Padding = new Thickness(3) };
        alles.Children.Add(_adresse);

        var ok = new Button { Content = linkVorhanden ? "Link speichern" : "Link einfügen", IsDefault = true, Style = knopfStil };   // 1.723 (Punkt 11)
        Knoepfe.Haupt(ok);
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        ok.Click += (_, _) => Uebernehmen();
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 14, 0, 0) };
        if (linkVorhanden)
        {
            var weg = new Button { Content = "Link entfernen", Style = knopfStil,
                                   Margin = new Thickness(0, 0, 8, 0) };
            Knoepfe.Normal(weg);
            weg.Click += (_, _) => { Adresse = null; DialogResult = true; };
            knoepfe.Children.Add(weg);
        }
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);
        alles.Children.Add(knoepfe);
        Content = alles;

        Loaded += (_, _) => { _adresse.Focus(); _adresse.SelectAll(); };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    private void Uebernehmen()
    {
        string eingabe = _adresse.Text.Trim();
        if (eingabe.Length == 0) { Adresse = null; DialogResult = true; return; }

        // Telefonnummer, E-Mail oder www.… eingetippt? In eine Adresse umwandeln
        if (!Textformat.LinkErlaubt(eingabe) && Textformat.LinkVorschlag(eingabe) is { Length: > 0 } umgewandelt)
            eingabe = umgewandelt;

        if (!Textformat.LinkErlaubt(eingabe))
        {
            Meldung.Show(this, "Bitte eine Adresse eintragen, die mit https://, http://, tel: oder mailto: beginnt " +
                         "(oder das Feld leeren, um den Link zu entfernen).",
                         "Link", MessageBoxButton.OK, MessageBoxImage.Information);
            _adresse.Focus();
            return;
        }
        Adresse = eingabe;
        string text = _text.Text.Replace("\r", "").Replace("\n", " ").Trim();
        NeuerText = text.Length > 0 && text != _alterText ? text : null;
        DialogResult = true;
    }
}
