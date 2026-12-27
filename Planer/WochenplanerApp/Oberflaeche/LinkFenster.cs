// =====================================================================
//  LinkFenster.cs – kleines Fenster zum Ändern eines Links
// =====================================================================
//  Für die Spalten Ort (Google Maps) und Auftrag (SharePoint-Ordner).
//  Öffnet mit Strg + K (wie "Link einfügen" in Excel) oder Rechtsklick.
//
//  Felder (wie in Excel "Link einfügen"):
//    * Angezeigter Text  – was in der Zelle steht
//    * Koordinaten       – nur bei Ort: z. B. "48.10000, 11.50000" einfügen,
//                          daraus wird sofort ein Google-Maps-Link. Falsch
//                          herum (10.3, 47.7)? Wird automatisch umgedreht
//                          (siehe Daten/Koordinaten.cs).
//    * Adresse           – der Link selbst (https://...). Leer = Link entfernen.
//
//  Ganz in Code gebaut (ohne XAML), weil es nur wenige Teile hat.
//  VBA-Vergleich: ein kleines UserForm mit Textfeldern, OK und Abbrechen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class LinkFenster : Window
{
    private readonly TextBox _text;
    private readonly TextBox _adresse;
    private readonly TextBox? _koordinaten;
    private readonly TextBlock? _koordinatenInfo;

    /// <summary>Die neue Adresse; null = Link entfernen. Gilt nur, wenn ShowDialog() true liefert.</summary>
    public string? Link { get; private set; }

    /// <summary>Der neue Text in der Zelle; null = leer. Gilt nur, wenn ShowDialog() true liefert.</summary>
    public string? Text { get; private set; }

    public LinkFenster(string ueberschrift, string? textInZelle, string? alterLink, bool mitKoordinaten)
    {
        Title = "Link bearbeiten – " + ueberschrift;
        Width = 560;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var alles = new StackPanel { Margin = new Thickness(14) };

        TextBlock Beschriftung(string t) => new()
        {
            Text = t, Foreground = schrift, Margin = new Thickness(0, 10, 0, 4), TextWrapping = TextWrapping.Wrap
        };
        TextBox Feld(string? inhalt) => new() { Text = inhalt ?? "", FontSize = 13, Padding = new Thickness(3) };

        // Angezeigter Text
        var b1 = Beschriftung("Angezeigter Text (steht in der Zelle):");
        b1.Margin = new Thickness(0, 0, 0, 4);
        alles.Children.Add(b1);
        _text = Feld(textInZelle?.Replace("\r", "").Replace("\n", " "));
        alles.Children.Add(_text);

        // Koordinaten (nur Ort)
        if (mitKoordinaten)
        {
            alles.Children.Add(Beschriftung("Koordinaten (wird zum Google-Maps-Link), z. B. 48.10000, 11.50000:"));
            _koordinaten = Feld("");
            _koordinatenInfo = new TextBlock { Foreground = leise, Margin = new Thickness(0, 3, 0, 0), TextWrapping = TextWrapping.Wrap };
            _koordinaten.TextChanged += (_, _) => KoordinatenGeaendert();
            alles.Children.Add(_koordinaten);
            alles.Children.Add(_koordinatenInfo);
        }

        // Adresse
        alles.Children.Add(Beschriftung("Adresse (beginnt mit https://). Leer = Link entfernen:"));
        _adresse = Feld(alterLink);
        alles.Children.Add(_adresse);

        // Auftrag: Link eingefügt und noch kein Text (oder der Text kam selbst aus einem Link)?
        // Dann die Nummer aus dem Link als angezeigten Text vorschlagen.
        if (!mitKoordinaten)
        {
            string? vorgeschlagen = null;
            _adresse.TextChanged += (_, _) =>
            {
                if (!Auftragssuche.IstLink(_adresse.Text)) return;
                string jetzt = _text.Text.Trim();
                if (jetzt.Length > 0 && jetzt != vorgeschlagen) return;   // eigener Text bleibt
                vorgeschlagen = Auftragssuche.NummerAusLink(_adresse.Text);
                _text.Text = vorgeschlagen;
            };
        }

        var ok = new Button { Content = "Link speichern", IsDefault = true, Style = knopfStil };   // 1.723 (Punkt 11): Knopf sagt, was passiert
        Knoepfe.Haupt(ok);
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        ok.Click += (_, _) => Uebernehmen();
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 14, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);
        alles.Children.Add(knoepfe);
        Content = alles;

        // Cursor dorthin, wo man am ehesten etwas eingibt: bei Ort in die Koordinaten, sonst in die Adresse
        Loaded += (_, _) =>
        {
            var start = _koordinaten ?? _adresse;
            start.Focus();
            start.SelectAll();
        };
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    /// <summary>Beim Tippen/Einfügen der Koordinaten sofort den Link bauen (und anzeigen, was erkannt wurde).</summary>
    private void KoordinatenGeaendert()
    {
        if (_koordinaten == null || _koordinatenInfo == null) return;
        string eingabe = _koordinaten.Text.Trim();
        if (eingabe.Length == 0) { _koordinatenInfo.Text = ""; return; }

        if (Koordinaten.Lesen(eingabe) is not { } k)
        {
            _koordinatenInfo.Text = "Keine Koordinaten erkannt (zwei Zahlen, z. B. 48.10000, 11.50000).";
            return;
        }
        _adresse.Text = k.GoogleLink;
        if (_text.Text.Trim().Length == 0) _text.Text = k.Text;   // leere Zelle: Koordinaten als Text
        _koordinatenInfo.Text = $"Erkannt: {k.Text}";   // vertauschte Zahlen sind hier schon richtig herum
    }

    private void Uebernehmen()
    {
        string adresse = _adresse.Text.Trim();

        // Koordinaten direkt ins Adressfeld getippt? Auch dann den Google-Link bauen.
        if (adresse.Length > 0 && Koordinaten.Lesen(adresse) is { } k)
        {
            adresse = k.GoogleLink;
            if (_text.Text.Trim().Length == 0) _text.Text = k.Text;
        }

        if (adresse.Length > 0 && !(Uri.TryCreate(adresse, UriKind.Absolute, out var uri)
                                    && (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp)))
        {
            Meldung.Show(this, "Bitte eine Web-Adresse eintragen, die mit https:// beginnt (oder das Feld leeren).",
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            _adresse.Focus();
            return;
        }

        string text = _text.Text.Trim();
        if (text.Length == 0 && adresse.Length > 0)
        {
            Meldung.Show(this, "Bitte einen Text eingeben, der in der Zelle angezeigt wird.",
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            _text.Focus();
            return;
        }

        Link = adresse.Length == 0 ? null : adresse;
        Text = text.Length == 0 ? null : text;
        DialogResult = true;
    }
}
