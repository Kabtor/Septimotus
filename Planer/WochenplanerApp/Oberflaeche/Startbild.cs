// =====================================================================
//  Startbild.cs – Bild beim Programmstart, mit dem, was gerade passiert
// =====================================================================
//  Wunsch Anwender (05.12.2026): Der Start dauert manchmal lang. Darum
//  gleich ein Startbild: groß der Programmname, darunter, was gerade läuft
//  ("Datenbank verbinden …", "erste Woche zeigen …").
//    - Mit Firmen-Plugin (Logo vom Plugin): Hintergrund im Stil des
//      Programmsymbols (Tagesbalken, farbige Org-Kästchen) und das Logo.
//    - Ohne Plugin: Septimotus-Logo und Name "Septimotus".
//  Beim Start sind die Plugins noch nicht geladen. Darum merkt sich das
//  Programm am Ende jedes Starts das Logo in einer kleinen Datei
//  (%LOCALAPPDATA%\Wochenplaner\startbild.txt). Der allererste Start
//  zeigt deshalb noch das neutrale Bild.
//
//  Das Bild läuft in einem EIGENEN Thread mit eigener Nachrichtenschleife.
//  Sonst stünde es still, solange das Hauptfenster aufgebaut wird (das
//  passiert im Fenster-Thread und blockiert ihn).
//  VBA-Vergleich: wie ein UserForm mit "vbModeless", das per
//  Application.StatusBar-ähnlichem Text weitergeschaltet wird – nur dass
//  es hier wirklich parallel weiterzeichnet.
// =====================================================================

using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class Startbild
{
    private static Dispatcher? _faden;      // Nachrichtenschleife des Startbilds
    private static Window? _fenster;
    private static TextBlock? _hinweis;

    private static string Datei => Path.Combine(
        Fehlerprotokoll.Ordner, "startbild.txt");

    /// <summary>1.769: Logo vom letzten Start (null = keins gemerkt).</summary>
    public static string? GemerkteMarke()
    {
        try { return File.Exists(Datei) && File.ReadAllText(Datei).Trim() is { Length: > 0 } t ? t : null; }
        catch { return null; }
    }

    /// <summary>Startbild zeigen (kehrt sofort zurück, das Bild läuft nebenher).</summary>
    public static void Zeigen()
    {
        if (_faden != null) return;
        string? logo = null;
        try { if (File.Exists(Datei)) logo = File.ReadAllText(Datei).Trim(); } catch { /* dann neutral */ }
        if (string.IsNullOrWhiteSpace(logo)) logo = null;
        // 1.768: Logo vom letzten Start gleich als Fenster- und Taskleistensymbol (sonst stand bis zum Laden der Plugins
        // kurz das Programmsymbol in der Taskleiste)
        Taskleiste.MarkeSetzen(logo);
        string version = "";
        try { version = Programmversion.Text; } catch { }

        using var bereit = new ManualResetEventSlim(false);
        var t = new Thread(() =>
        {
            try
            {
                _fenster = Bauen(logo, version);
                _fenster.Show();
                _faden = Dispatcher.CurrentDispatcher;
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben(f); _faden = null; bereit.Set(); return; }
            bereit.Set();
            Dispatcher.Run();
        });
        t.SetApartmentState(ApartmentState.STA);   // WPF braucht STA (wie jedes Fenster)
        t.IsBackground = true;                      // hängt es, hält es das Programm nicht am Leben
        t.Start();
        bereit.Wait(2000);
    }

    /// <summary>Text unter dem Namen ändern (aus jedem Thread erlaubt).</summary>
    public static void Melden(string text)
    {
        var d = _faden;
        d?.BeginInvoke(() => { if (_hinweis != null) _hinweis.Text = text; });
    }

    /// <summary>Startbild schließen (Hauptfenster ist da).</summary>
    public static void Schliessen()
    {
        var d = _faden;
        _faden = null;
        d?.BeginInvoke(() => { _fenster?.Close(); _fenster = null; _hinweis = null; Dispatcher.CurrentDispatcher.InvokeShutdown(); });
    }

    /// <summary>Am Ende des Starts: Logo vom Plugin für das nächste Startbild merken (null = neutral).</summary>
    public static void MarkeMerken(string? logoVonPlugin)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Datei)!);
            string neu = logoVonPlugin ?? "";
            if (!File.Exists(Datei) || File.ReadAllText(Datei).Trim() != neu.Trim()) File.WriteAllText(Datei, neu);
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
    }

    // ---- Aufbau ------------------------------------------------------------------

    private static SolidColorBrush Farbe(string hex) => (SolidColorBrush)new BrushConverter().ConvertFromString(hex)!;

    private static Window Bauen(string? logo, string version)
    {
        bool firma = logo != null;
        const double B = 640, H = 360;
        var flaeche = new Grid { Width = B, Height = H, ClipToBounds = true };
        flaeche.Children.Add(firma ? HintergrundPlan(B, H) : HintergrundNeutral(B, H));

        // Name groß, darunter der wechselnde Hinweis, unten die Version
        var text = new StackPanel { VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(36, 0, 36, 34) };
        var schatten = new DropShadowEffect { BlurRadius = 12, ShadowDepth = 0, Opacity = 0.7, Color = Colors.Black };
        text.Children.Add(new TextBlock
        {
            Text = firma ? "Wochenplaner" : "Septimotus", FontSize = 46, FontWeight = FontWeights.Bold,
            Foreground = Brushes.White, Effect = schatten
        });
        _hinweis = new TextBlock { Text = "Startet …", FontSize = 17, Foreground = Brushes.White, Opacity = 0.92, Margin = new Thickness(2, 6, 0, 0), Effect = schatten };
        text.Children.Add(_hinweis);
        text.Children.Add(new TextBlock { Text = version, FontSize = 11, Foreground = Brushes.White, Opacity = 0.6, Margin = new Thickness(2, 14, 0, 0) });
        flaeche.Children.Add(text);

        // Logo oben rechts: vom Plugin (weiß auf dem dunklen Band), sonst das Septimotus-Zeichen
        FrameworkElement? zeichen = null;
        if (firma)
        {
            try
            {
                var form = Geometry.Parse(logo);
                form.Freeze();
                zeichen = new System.Windows.Shapes.Path { Data = form, Fill = Brushes.White, Stretch = Stretch.Uniform, Height = 54, Effect = schatten };
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
        }
        else zeichen = SeptimotusZeichen(96);
        if (zeichen != null)
        {
            zeichen.HorizontalAlignment = HorizontalAlignment.Right;
            zeichen.VerticalAlignment = VerticalAlignment.Top;
            zeichen.Margin = new Thickness(0, 30, 34, 0);
            flaeche.Children.Add(zeichen);
        }

        var w = new Window
        {
            Title = "Wochenplaner",   // so erkennt das Startskript (vbs), dass das Programm da ist, und schließt sein Bild
            WindowStyle = WindowStyle.None, ResizeMode = ResizeMode.NoResize, AllowsTransparency = true,
            Background = Brushes.Transparent, SizeToContent = SizeToContent.WidthAndHeight,
            WindowStartupLocation = WindowStartupLocation.CenterScreen, ShowInTaskbar = true, Topmost = false,
            Content = new Border { CornerRadius = new CornerRadius(14), Child = flaeche, Margin = new Thickness(16),
                                   Effect = new DropShadowEffect { BlurRadius = 18, ShadowDepth = 3, Opacity = 0.45 } }
        };
        flaeche.Clip = new RectangleGeometry(new Rect(0, 0, B, H), 14, 14);
        try { w.Icon = Taskleiste.MarkenSymbol ?? System.Windows.Media.Imaging.BitmapFrame.Create(new Uri("pack://application:,,,/Bilder/wochenplaner.ico", UriKind.Absolute)); } catch { }
        // Hängt der Start ganz, verschwindet das Bild spätestens nach einer Minute von selbst
        var notaus = new DispatcherTimer { Interval = TimeSpan.FromSeconds(60) };
        notaus.Tick += (_, _) => { notaus.Stop(); Schliessen(); };
        notaus.Start();
        return w;
    }

    /// <summary>Hintergrund wie das Programmsymbol: zwei Tagesbalken, darunter Zeilen mit farbigen Org-Kästchen.</summary>
    private static UIElement HintergrundPlan(double b, double h)
    {
        var c = new Canvas { Width = b, Height = h, Background = Farbe("#E9ECEF") };
        void Rechteck(double x, double y, double w, double hh, string farbe, double rund = 6)
        {
            var r = new System.Windows.Shapes.Rectangle { Width = w, Height = hh, Fill = Farbe(farbe), RadiusX = rund, RadiusY = rund };
            Canvas.SetLeft(r, x); Canvas.SetTop(r, y); c.Children.Add(r);
        }
        Rechteck(-10, 0, b + 20, 54, "#6A2FB3", 0);    // erster Tagesbalken (lila)
        Rechteck(-10, 58, b + 20, 46, "#E8731C", 0);   // zweiter (orange)
        string[] org = { "#7AC143", "#6E6E6E", "#F2C200", "#1E8A3C", "#7AC143", "#6E6E6E" };
        for (int i = 0; i < org.Length; i++)
        {
            double y = 112 + i * 44;
            Rechteck(8, y, 46, 38, "#BFD7EA", 3);
            Rechteck(60, y, 120, 38, org[i], 4);
            Rechteck(190, y + 13, b - 220, 12, "#C9CED4", 6);
        }
        // dunkler Verlauf von unten links, damit die weiße Schrift gut lesbar ist
        var schleier = new System.Windows.Shapes.Rectangle
        {
            Width = b, Height = h,
            Fill = new LinearGradientBrush(Color.FromArgb(0x20, 0x0A, 0x14, 0x28), Color.FromArgb(0xE6, 0x0A, 0x14, 0x28), new Point(0.6, 0), new Point(0.2, 1))
        };
        c.Children.Add(schleier);
        return c;
    }

    /// <summary>Neutraler Hintergrund (Septimotus): dunkel, mit dezenten Balken wie im Zeichen.</summary>
    private static UIElement HintergrundNeutral(double b, double h)
    {
        var c = new Canvas { Width = b, Height = h, Background = Farbe("#14202B") };
        double[] laengen = { 0.62, 0.47, 0.56, 0.40, 0.53, 0.31, 0.25 };
        for (int i = 0; i < laengen.Length; i++)
        {
            var r = new System.Windows.Shapes.Rectangle
            {
                Width = b * laengen[i], Height = 16, RadiusX = 8, RadiusY = 8, Opacity = 0.10,
                Fill = Farbe(i < 5 ? "#2EC4B6" : "#F4B942")
            };
            Canvas.SetLeft(r, -20); Canvas.SetTop(r, 24 + i * 26); c.Children.Add(r);
        }
        return c;
    }

    /// <summary>Das Septimotus-Zeichen (wie logo.svg der Website): sieben Balken auf dunklem Quadrat.</summary>
    private static FrameworkElement SeptimotusZeichen(double groesse)
    {
        var c = new Canvas { Width = 64, Height = 64 };
        var grund = new System.Windows.Shapes.Rectangle { Width = 64, Height = 64, RadiusX = 14, RadiusY = 14, Fill = Farbe("#14202B"), Stroke = Farbe("#2EC4B6"), StrokeThickness = 0.8 };
        c.Children.Add(grund);
        double[] breite = { 40, 30, 36, 26, 34, 20, 16 };
        for (int i = 0; i < breite.Length; i++)
        {
            var r = new System.Windows.Shapes.Rectangle { Width = breite[i], Height = 4.2, RadiusX = 2.1, RadiusY = 2.1, Fill = Farbe(i < 5 ? "#2EC4B6" : "#F4B942") };
            Canvas.SetLeft(r, 12); Canvas.SetTop(r, 10 + i * 6.6); c.Children.Add(r);
        }
        return new Viewbox { Child = c, Width = groesse, Height = groesse };
    }
}
