// =====================================================================
//  LinkTipp.cs – Tooltip für Links: Text + QR-Code fürs Handy (1.636)
// =====================================================================
//  Web-, Telefon- und Mail-Links bekommen unter dem Text einen QR-Code,
//  den man mit der Handykamera abfotografiert (Daten/QrCode.cs).
//  Ordner-Links auf dem PC bekommen keinen, das Handy kann sie nicht öffnen.
//  Der Code wird erst gebaut, wenn der Tooltip wirklich aufgeht (Opened),
//  damit das Zeichnen vieler Zellen nicht langsamer wird.
//  VBA-Vergleich: wie ein Kommentarfeld an einer Zelle, in das man
//  zusätzlich ein Bild einfügt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class LinkTipp
{
    /// <summary>
    /// Tooltip für einen Link. inhalt = was oben steht (Text oder fertiges Element).
    /// Ohne passenden Link bleibt es beim Inhalt allein.
    /// </summary>
    public static object Bauen(object inhalt, string? link)
    {
        // Lange Links (z. B. SharePoint mit %20 …) machten den Tooltip bildschirmbreit: höchstens 460 breit,
        // mehrzeilig umbrechen und %20 & Co. lesbar zeigen. Geöffnet wird weiter der echte Link.
        if (inhalt is string text) inhalt = new TextBlock { Text = Lesbar(text), TextWrapping = TextWrapping.Wrap, MaxWidth = 460 };
        else if (inhalt is TextBlock tb) {
            tb.TextWrapping = TextWrapping.Wrap; tb.MaxWidth = 460;
            // Erst eine Kopie der Liste ziehen: Text ändern während des Durchlaufens brach ab
            // („Sammlung wurde geändert“, 1.656). VBA-Vergleich: beim Löschen in einer Schleife rückwärts laufen.
            foreach (var r in tb.Inlines.OfType<System.Windows.Documents.Run>().ToList())
            {
                string neu = Lesbar(r.Text);
                if (neu != r.Text) r.Text = neu;
            }
        }
        if (!QrCode.FuersHandy(link)) return inhalt;
        var tipp = new ToolTip { Content = inhalt, MaxWidth = 480 };
        tipp.Opened += (_, _) =>
        {
            if (tipp.Tag != null) return;                 // schon gebaut
            tipp.Tag = true;
            var bild = QrBild(link!);
            if (bild == null) return;
            var stapel = new StackPanel();
            if (inhalt is UIElement element) { tipp.Content = null; stapel.Children.Add(element); }
            else stapel.Children.Add(new TextBlock { Text = inhalt?.ToString() });
            stapel.Children.Add(bild);
            stapel.Children.Add(new TextBlock { Text = "Mit der Handykamera scannen", FontSize = 10, Opacity = 0.7,
                                                HorizontalAlignment = HorizontalAlignment.Center });
            tipp.Content = stapel;
        };
        return tipp;
    }

    /// <summary>Prozent-Zeichen im Link für die Anzeige auflösen („%20“ -> Leerzeichen). Bei Fehlern unverändert.</summary>
    private static string Lesbar(string text)
    {
        try { return Uri.UnescapeDataString(text); } catch (Exception) { return text; }
    }

    /// <summary>Der QR-Code als Bild, schwarz auf weiß mit Ruhezone (4 Module Rand). null = zu lang.</summary>
    public static FrameworkElement? QrBild(string text, double groesse = 150)
    {
        var feld = QrCode.Erzeugen(text);
        if (feld == null) return null;
        int n = feld.GetLength(0), rand = 4;
        var dunkel = new GeometryGroup { FillRule = FillRule.Nonzero };
        for (int y = 0; y < n; y++)
            for (int x = 0; x < n; x++)
                if (feld[y, x]) dunkel.Children.Add(new RectangleGeometry(new Rect(x + rand, y + rand, 1, 1)));
        var zeichnung = new DrawingGroup();
        zeichnung.Children.Add(new GeometryDrawing(Brushes.White, null, new RectangleGeometry(new Rect(0, 0, n + 2 * rand, n + 2 * rand))));
        zeichnung.Children.Add(new GeometryDrawing(Brushes.Black, null, dunkel));
        zeichnung.Freeze();
        var bild = new Image
        {
            Source = new DrawingImage(zeichnung),
            Width = groesse, Height = groesse,
            Margin = new Thickness(0, 6, 0, 2),
            HorizontalAlignment = HorizontalAlignment.Center,
            SnapsToDevicePixels = true
        };
        RenderOptions.SetEdgeMode(bild, EdgeMode.Aliased);   // scharfe Kanten, kein Verschwimmen
        return bild;
    }
}
