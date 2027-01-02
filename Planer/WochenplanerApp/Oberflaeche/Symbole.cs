// =====================================================================
//  Symbole.cs – Symbole auf Knöpfen und in Menüs
// =====================================================================
//  Rahmenstile mit "Icons" zeigen auf Knöpfen und in Menüs Symbole.
//  Eingebaut sind einfache Linien-Symbole (Oberflaeche/Piktogramme.xaml).
//  Ein Designpaket kann eigene Formen mitbringen (Abschnitt "Formen",
//  gleicher Name wie "search", "bin" ...); die gelten dann statt der
//  eingebauten. Eine Form hat keine eigene Farbe: sie nimmt die
//  Schriftfarbe des Knopfs bzw. Menüpunkts, passt also zu jedem Stil.
//
//  So geht's, ohne jeden Knopf einzeln anzufassen:
//    * Jeder Knopf meldet sich beim Laden (Loaded). Steht darauf ein
//      bekannter Text ("Speichern", "Löschen", "◀  Woche zurück" ...)
//      oder hat er einen bekannten Namen (KnopfSuchen ...), bekommt er
//      sein Icon. Der ursprüngliche Text wird gemerkt.
//    * Jedes Menü bekommt beim Öffnen die Icons (Löschen, Link, Skill Tree ...).
//    * Wechselt man den Rahmenstil, werden alle offenen Knöpfe neu gesetzt;
//      ohne Icons steht wieder genau der alte Text da.
//  VBA-Vergleich: wie ein Klassenmodul, das alle CommandButtons eines
//  Formulars beim Initialize durchgeht und ihnen ein Bild gibt.
// =====================================================================

using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Shapes;

namespace Wochenplaner.Oberflaeche;

public static class Symbole
{
    /// <summary>Gerade Icons zeigen? (hängt am Rahmenstil)</summary>
    public static bool An => Rahmenfarben.Aktuell.Icons;

    private static ResourceDictionary? _piktos;   // 1.120 eigene Piktogramme
    private static bool _angemeldet;

    /// <summary>Was vorher auf dem Knopf stand (der Knopf vergisst es von selbst, wenn er weg ist).</summary>
    private static readonly ConditionalWeakTable<ContentControl, object> Vorher = new();

    /// <summary>Knöpfe, denen wir eine eigene Farbe gegeben haben (Rahmenstil mit KnopfFarben, 1.97).</summary>
    private static readonly ConditionalWeakTable<Button, object> Gefaerbt = new();
    /// <summary>Knöpfe, die gerade auf etwas aufmerksam machen (z. B. Urlaub mit offenen Anträgen).</summary>
    private static readonly ConditionalWeakTable<Button, object> Signale = new();

    /// <summary>Knopf in der Signalfarbe des Designs zeigen (an) oder wieder normal (aus).</summary>
    public static void Signal(Button k, bool an)
    {
        if (an) Signale.AddOrUpdate(k, true); else Signale.Remove(k);
        Pruefen(k);
    }

    /// <summary>Signalfarbe des Designs: der Akzent, außer er ist vom Knopf kaum zu unterscheiden, dann Orange.</summary>
    public static string SignalFarbe(Rahmenstil stil)
    {
        string akzent = stil.MenueAkzent ?? stil.Akzent;
        var a = Farben.Aus(akzent, Colors.Orange);
        double Abstand(string hex)
        {
            var b = Farben.Aus(hex, Colors.Gray);
            return Math.Sqrt(Math.Pow(a.R - b.R, 2) + Math.Pow(a.G - b.G, 2) + Math.Pow(a.B - b.B, 2));
        }
        if (Abstand(stil.Knopf) >= 110 && Abstand(stil.Leiste) >= 110) return akzent;
        return stil.Dunkel ? "#FF9F1C" : "#E8590C";
    }

    /// <summary>Knöpfe der Leiste: Name → Icon. Nur Symbol ohne Text, wenn vorher nur ein Zeichen dastand.</summary>
    private static readonly Dictionary<string, string> NachName = new()
    {
        ["KnopfKalender"] = "calender",
        ["KnopfSuchen"] = "search",
        ["KnopfEinstellungen"] = "Zahnrad",
        ["KnopfNeuesFenster"] = "open_tab",
        // 1.120: eigene Piktogramme (Text bleibt daneben stehen)
        ["KnopfSerie"] = "Pikto_Serie",
        ["KnopfUrlaub"] = "Pikto_Urlaub",
    };

    /// <summary>Knöpfe überall: Text (ohne Zeichen davor/danach) → Icon.</summary>
    private static readonly Dictionary<string, string> NachText = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Speichern"] = "check", ["Übernehmen"] = "check", ["OK"] = "check", ["Termine eintragen"] = "check",
        ["Abbrechen"] = "close", ["Schließen"] = "close", ["✕"] = "close",
        ["Löschen"] = "bin", ["Entfernen"] = "bin", ["Link entfernen"] = "bin",
        ["Suchen"] = "search", ["Bearbeiten"] = "Stift",
        ["Anmelden"] = "send", ["Senden"] = "send",
        ["Sperre eintragen"] = "lock",
        ["Abwesenheitsplaner"] = "calender",
        ["Text kopieren"] = "download",
    };

    /// <summary>Menüpunkte: Anfang des Textes → Icon.</summary>
    private static readonly (string Anfang, string Icon)[] NachMenue =
    {
        ("Eintrag löschen", "bin"), ("Löschen", "bin"), ("Entfernen", "bin"), ("Link entfernen", "bin"), ("Serie entfernen", "bin"),
        ("Link einfügen", "open_tab"), ("Link bearbeiten", "Stift"), ("Serie ändern", "Stift"), ("Anhänger und Geräte pflegen", "Stift"),
        // 1.120: eigene Piktogramme für Planer-Begriffe
        ("Serientermin eintragen", "Pikto_Serie"), ("Bereitschaft eintragen", "Pikto_Bereitschaft"), ("Dienst eintragen", "Pikto_Bereitschaft"),
        ("Skill Tree", "Pikto_Monteur"), ("Fahrzeug", "Pikto_Fahrzeug"), ("Anhänger", "Pikto_Anhaenger"),
        ("Kalenderwoche", "Pikto_Kalenderwoche"), ("KW-Übersicht", "Pikto_Kalenderwoche"), ("Groß anzeigen", "search"), ("Ganzes Bild zeigen", "visible"),
        ("Blindfischmodus", "invisible"), ("Eigene Einstellungen", "Stift"), ("Designs", "Zahnrad"),
        ("Rahmen und Menüs", "menu"), ("Komplett-Designs", "Zahnrad"), ("Fehler", "error"),
        ("Grunddaten", "Zahnrad"), ("Urlaub", "Pikto_Urlaub"), ("Abwesenheit", "Pikto_Urlaub"), ("Suchen", "search"), ("Sperr", "lock"),
    };

    /// <summary>
    /// Symbole im Zahnrad-Menü (Anwender 27.12.2026, Vorschlag B mit Zahnrad bei Grunddaten): erscheinen in
    /// JEDEM Design, nicht nur bei Rahmen mit Icons. Mit Firma-Designpaket kommen vorhandene Formen aus dem Paket
    /// (Zahnrad, calender, lock, Diagramm, Rueckmeldung, search), sonst die eigenen Linien-Piktogramme.
    /// </summary>
    private static readonly (string Anfang, string Icon)[] ZahnradMenue =
    {
        ("Grunddaten", "Zahnrad"), ("Designs", "Palette"), ("Abwesenheitsplaner", "calender"), ("Urlaubssperren", "lock"),
        ("Report", "Diagramm"), ("Auftragspool", "Ordner"), ("Aufmaß", "Rueckmeldung"), ("Material", "Paket"),
        ("Zoom", "search"), ("Größe und Kontrast", "Schrift"), ("Hilfe", "Hilfe"),
    };

    /// <summary>Einmal beim Start: Knöpfe und Menüs melden sich, sobald sie erscheinen.</summary>
    public static void Anmelden()
    {
        if (_angemeldet) return;
        _angemeldet = true;
        EventManager.RegisterClassHandler(typeof(Button), FrameworkElement.LoadedEvent,
                                          new RoutedEventHandler((s, _) => Pruefen((Button)s)));
        EventManager.RegisterClassHandler(typeof(ContextMenu), ContextMenu.OpenedEvent,
                                          new RoutedEventHandler((s, _) => MenueSetzen(((ContextMenu)s).Items,
                                              zahnrad: ((ContextMenu)s).PlacementTarget is FrameworkElement { Name: "KnopfEinstellungen" })));
    }

    /// <summary>
    /// Form eines Icons (z. B. "search"), null wenn unbekannt. Linie = true: Linien-Symbol
    /// (Kontur zeichnen), false: Fläche aus einem Designpaket (füllen).
    /// </summary>
    public static (Geometry? Form, bool Linie) Form(string name)
    {
        if (!name.StartsWith("Pikto_") && DesignPakete.Form(name) is { } ausPaket) return (ausPaket, false);
        try
        {
            _piktos ??= new ResourceDictionary { Source = new Uri("pack://application:,,,/Oberflaeche/Piktogramme.xaml") };
            return (_piktos[name.StartsWith("Pikto_") ? name : "Pikto_" + name] as Geometry, true);
        }
        catch { return (null, true); }
    }

    /// <summary>Ein Icon als Bild, in der Schriftfarbe des Knopfs/Menüpunkts darum herum.</summary>
    public static FrameworkElement? Bild(string name, double groesse = 15, double strich = 1)
        => BildMitStrich(name, groesse, strich);

    /// <summary>
    /// Alte Form mit zwei Werten, unverändert für fertige Plugins (sonst MissingMethodException, Lehre aus 1.618).
    /// </summary>
    public static FrameworkElement? Bild(string name, double groesse) => BildMitStrich(name, groesse, 1);

    private static FrameworkElement? BildMitStrich(string name, double groesse, double strich)
    {
        if (name == "Farbig_Win311") return Win311Bild(groesse);
        if (name == "Farbig_Palme311") return Pixelbild(Palme311, groesse);   // 1.229
        if (name == "Farbig_Serie311") return Pixelbild(Serie311, groesse);
        var (form, linie) = Form(name);
        if (form == null) return null;
        var p = new Path { Data = form, Stretch = Stretch.Uniform, Width = groesse, Height = groesse,
                           VerticalAlignment = VerticalAlignment.Center, SnapsToDevicePixels = true };
        var farbe = new Binding("Foreground")
        {
            RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(Control), 1)
        };
        if (linie)
        {
            // Linien-Piktogramm: Kontur statt Füllung, 2 px auf 24 px gerechnet, runde Enden
            p.SetBinding(Shape.StrokeProperty, farbe);
            p.StrokeThickness = Math.Max(1.2, 2.0 * groesse / 24) * strich;
            p.StrokeLineJoin = PenLineJoin.Round;
            p.StrokeStartLineCap = PenLineCap.Round;
            p.StrokeEndLineCap = PenLineCap.Round;
        }
        else p.SetBinding(Shape.FillProperty, farbe);
        return p;
    }

    /// <summary>
    /// 1.127: Systemsteuerung im Stil der frühen 90er (selbst gezeichnet, 16 x 16 Kästchen):
    /// graues Fenster mit dunkelblauem Titel, darin ein kleiner Bildschirm und zwei Schieberegler.
    /// </summary>
    private static FrameworkElement Win311Bild(double groesse)
    {
        var g = new DrawingGroup();
        void K(double x, double y, double b, double h, string farbe) =>
            g.Children.Add(new GeometryDrawing(Farbumwandler.Pinsel(farbe), null, new RectangleGeometry(new Rect(x, y, b, h))));
        K(0, 1, 16, 14, "#000000");          // Umriss
        K(1, 2, 14, 12, "#C0C0C0");          // Fenster grau
        K(1, 2, 14, 3, "#000080");           // Titelleiste
        K(2, 3, 2, 1, "#C0C0C0");            // Systemmenü-Strich
        K(2, 6, 7, 5, "#000000");            // Bildschirm
        K(3, 7, 5, 3, "#008080");            // Bildfläche türkis
        K(4, 11, 3, 1, "#808080");           // Fuß
        K(3, 12, 5, 1, "#404040");
        K(11, 6, 1, 7, "#000000");           // Regler 1
        K(10, 8, 3, 2, "#FF0000");
        K(13, 6, 1, 7, "#000000");           // Regler 2
        K(12.5, 10, 2, 2, "#FFFF00");
        return new Image { Source = new DrawingImage(g), Width = groesse, Height = groesse, Stretch = Stretch.Uniform,
                           VerticalAlignment = VerticalAlignment.Center, SnapsToDevicePixels = true };
    }

    // 1.229 (Wunsch): Win 3.11 bekommt eigene Pixel-Symbole für Urlaub und Serie (16 x 16, Farben der
    // 16-Farben-Palette), nicht die Linien-Piktogramme. Ein Zeichen = ein Kästchen, "." = leer.
    private static readonly string[] Palme311 =
    {
        "................",
        "...GG.....GG....",
        "..GGGG...GGGG...",
        ".GG..GG.GG..GG..",
        "G.....GGG.....G.",
        ".....GGGGG......",
        "....G..B..G.....",
        ".......B........",
        ".......B........",
        "......BB........",
        "......B.........",
        "......B.........",
        ".....BB.........",
        "..YYYYYYYYYYY...",
        ".YYYYYYYYYYYYY..",
        "................",
    };
    private static readonly string[] Serie311 =
    {
        "................",
        ".....NNNNNN.....",
        "...NN......NNN..",
        "..N.........NN..",
        "..N........NNN..",
        ".N..............",
        ".N..............",
        ".N..............",
        "..............N.",
        "..............N.",
        "..............N.",
        "..NNN........N..",
        "..NN.........N..",
        "..NNN......NN...",
        ".....NNNNNN.....",
        "................",
    };

    /// <summary>
    /// Pixel-Symbole fürs Zahnrad-Menü der Retro-Designs (Anwender 28.12.2026): 16 x 16 Kästchen,
    /// Buchstabe = Farbe der alten 16-Farben-Palette (K schwarz, N dunkelblau, S hellgrau, D grau, W weiß,
    /// Y gelb, O oliv, R rot, M dunkelrot, G grün, L hellgrün, B blau, C türkis, F pink), "." = leer.
    /// Win 3.11 zeigt sie farbig, DOS und Matrix nur die dunklen Umrisse in der Schriftfarbe,
    /// TeleText in groben 2 x 2-Blöcken wie die Videotext-Grafik.
    /// </summary>
    private static readonly Dictionary<string, string[]> PixelSymbole = new()
    {
        ["Zahnrad"] = new[]
        {
            "......KK........", "...KK.KSK.KK....", "..KSSKSSSKSSK...", "..KSSSSSSSSSK...",
            "...KSSDDDSSK....", ".KKSSDKKKDSSKK..", "KSSSSDK..KDSSSK.", "KSSSDK....KDSSK.",
            "KSSSDK....KDSSK.", ".KKSSDK..KDSKK..", "...KSSDKKDSSK...", "...KSSDDDDSSK...",
            "..KSSSSSSSSSSK..", "..KSSK.KSK.KSK..", "...KK..KSK..K...", "........K.......",
        },
        ["Palette"] = new[]
        {
            "................", "....KKKKKK......", "..KKWWWWWWKK....", ".KWWRRWWLLWWK...",
            ".KWWRRWWLLWWWK..", "KWWWWWWWWWWWWK..", "KWBBWWWWWWYYWK..", "KWBBWWKKWWYYWK..",
            "KWWWWK..KWWWWK..", "KWWWWK..KWWWK...", ".KWWWWKKWWWK....", ".KWFFWWWWWK.....",
            "..KFFWWWWK......", "...KKWWKK.......", ".....KK.........", "................",
        },
        ["calender"] = new[]
        {
            "..K..K..K..K....", "KKKKKKKKKKKKKK..", "KRRRRRRRRRRRRK..", "KRRRRRRRRRRRRK..",
            "KKKKKKKKKKKKKK..", "KWWWWWWWWWWWWK..", "KWDWWDWWDWWDWK..", "KWWWWWWWWWWWWK..",
            "KWDWWDWWNNNDWK..", "KWWWWWWWNNNWWK..", "KWDWWDWWNNNDWK..", "KWWWWWWWWWWWWK..",
            "KWDWWDWWDWWDWK..", "KWWWWWWWWWWWWK..", "KKKKKKKKKKKKKK..", "................",
        },
        ["lock"] = new[]
        {
            "................", ".....KKKKK......", "....KDSSSDK.....", "...KD.....DK....",
            "...KS.....SK....", "...KS.....SK....", "..KKKKKKKKKKK...", "..KYYYYYYYYYK...",
            "..KYWYYYYYYOK...", "..KYYYYKYYYOK...", "..KYYYKKKYYOK...", "..KYYYYKYYYOK...",
            "..KYYYYKYYYOK...", "..KYOOOOOOOOK...", "..KKKKKKKKKKK...", "................",
        },
        ["Diagramm"] = new[]
        {
            "................", "K...............", "K...........KK..", "K...........KRK.",
            "K.......KK..KRK.", "K.......KBK.KRK.", "K.......KBK.KRK.", "K...KK..KBK.KRK.",
            "K...KLK.KBK.KRK.", "K...KLK.KBK.KRK.", "K...KLK.KBK.KRK.", "KKK.KLK.KBK.KRK.",
            "KYK.KLK.KBK.KRK.", "KYK.KLK.KBK.KRK.", "KKKKKKKKKKKKKKKK", "................",
        },
        ["Ordner"] = new[]
        {
            "................", "................", ".KKKKK..........", "KYYYYYK.........",
            "KYWWWWYKKKKKKK..", "KYWYYYYYYYYYYOK.", "KYYYYYYYYYYYYOK.", "KYYYYYYYYYYYYOK.",
            "KYYYYYYYYYYYYOK.", "KYYYYYYYYYYYYOK.", "KYYYYYYYYYYYYOK.", "KYYYYYYYYYYYYOK.",
            "KOOOOOOOOOOOOOK.", ".KKKKKKKKKKKKK..", "................", "................",
        },
        ["Rueckmeldung"] = new[]
        {
            "......KKKK......", "..KKKKDSSDKKKK..", "..KOOKKKKKKOOK..", "..KOWWWWWWWWOK..",
            "..KOWWWWWWWGOK..", "..KOWWWWWWGGOK..", "..KOWWWWWGGWOK..", "..KOWGWWGGWWOK..",
            "..KOWGGGGWWWOK..", "..KOWWGGWWWWOK..", "..KOWWWWWWWWOK..", "..KOWDDDDDDWOK..",
            "..KOWWWWWWWWOK..", "..KOWDDDDWWWOK..", "..KOOOOOOOOOOK..", "..KKKKKKKKKKKK..",
        },
        ["Paket"] = new[]
        {
            "................", "......KKKK......", "....KKOYYOKK....", "..KKOYYYYYYOKK..",
            ".KOYYYYOOYYYYOK.", ".KKKOYYYYYYOKKK.", ".KOOKKKOOKKKMMK.", ".KOOOOOKKMMMMMK.",
            ".KOOOOOKKMMMMMK.", ".KOWOOOKKMMMMMK.", ".KOWOOOKKMMMMMK.", ".KOOOOOKKMMMMMK.",
            "..KKOOOKKMMMKK..", "....KKOKKMKK....", "......KKKK......", "................",
        },
        ["search"] = new[]
        {
            "................", "....KKKKK.......", "...KCCCCCK......", "..KCWWCCCCK.....",
            ".KCWWCCCCCCK....", ".KCWCCCCCCCK....", ".KCCCCCCCCCK....", ".KCCCCCCCCCK....",
            ".KCCCCCCCCCK....", "..KCCCCCCCK.....", "...KCCCCCKK.....", "....KKKKKKMK....",
            "..........KMMK..", "...........KMMK.", "............KMK.", ".............K..",
        },
        ["Schrift"] = new[]
        {
            "................", "....KK..........", "...KNNK.........", "...KNNK.........",
            "..KNKKNK........", "..KNKKNK........", ".KNNKKNNK.......", ".KNNNNNNK.......",
            ".KNNKKNNK.......", "KNNK..KNNK..KK..", "KNNK..KNNK.KRRK.", "KKKK..KKKK.KRRK.",
            "...........KRKRK", "...........KRKRK", "..........KRRRRK", "..........KKKKKK",
        },
        ["Hilfe"] = new[]
        {
            "................", "....KKKKKKK.....", "...KNNNNNNNK....", "..KNNWWWWWNNK...",
            "..KNWWKKKWWNK...", "..KNNKK.KWWNK...", "...KK..KWWNK....", ".....KKWWNK.....",
            "....KNWWNK......", "....KNWWNK......", ".....KKKK.......", "................",
            "....KKKKK.......", "....KNWWK.......", "....KNNNK.......", ".....KKK........",
        },
    };


    private static readonly Dictionary<char, string> Palette16 = new()
    {
        ['K'] = "#000000", ['N'] = "#000080", ['B'] = "#0000FF", ['T'] = "#008080", ['C'] = "#00FFFF", ['G'] = "#008000",
        ['L'] = "#00FF00", ['R'] = "#FF0000", ['M'] = "#800000", ['Y'] = "#FFFF00", ['O'] = "#808000", ['W'] = "#FFFFFF",
        ['S'] = "#C0C0C0", ['D'] = "#808080", ['P'] = "#800080", ['F'] = "#FF00FF"
    };
    /// <summary>Diese Kästchen bilden die Umrisse (einfarbig, TeleText).</summary>
    private const string UmrissPixel = "KNDG";
    /// <summary>Videotext-Farben, je Menüpunkt die nächste.</summary>
    private static readonly string[] TeletextFarben = { "#FFFF00", "#00FFFF", "#00FF00", "#FF00FF", "#FFFFFF", "#FF0000" };

    /// <summary>
    /// Ein Pixel-Symbol in der Art des Designs ("farbig", "einfarbig", "teletext"); null, wenn es keins gibt.
    /// nr = Nummer des Menüpunkts (TeleText wechselt damit die Farbe).
    /// VBA-Vergleich: wie ein Bild aus lauter kleinen Zellen mit Füllfarbe.
    /// </summary>
    public static FrameworkElement? PixelSymbol(string name, string art, double groesse, int nr = 0)
    {
        if (!PixelSymbole.TryGetValue(name, out var bild)) return null;
        if (art == "farbig")
        {
            var g = new DrawingGroup();
            g.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(new Rect(0, 0, 16, 16))));
            for (int y = 0; y < 16; y++)
                for (int x = 0; x < 16; x++)
                    if (Palette16.TryGetValue(bild[y][x], out var f))
                        g.Children.Add(new GeometryDrawing(Farbumwandler.Pinsel(f), null, new RectangleGeometry(new Rect(x, y, 1, 1))));
            var img = new Image { Source = new DrawingImage(g), Width = groesse, Height = groesse, Stretch = Stretch.Uniform,
                                  VerticalAlignment = VerticalAlignment.Center, SnapsToDevicePixels = true };
            RenderOptions.SetEdgeMode(img, EdgeMode.Aliased);
            return img;
        }
        bool tele = art == "teletext";
        int schritt = tele ? 2 : 1;
        var form = new GeometryGroup();
        for (int y = 0; y < 16; y += schritt)
            for (int x = 0; x < 16; x += schritt)
            {
                // TeleText: ein Block, wenn mindestens 2 seiner 4 Kästchen Umriss sind (sonst wird alles zu dick)
                int zahl = 0;
                for (int dy = 0; dy < schritt; dy++)
                    for (int dx = 0; dx < schritt; dx++)
                        if (UmrissPixel.Contains(bild[y + dy][x + dx])) zahl++;
                if (zahl >= (tele ? 2 : 1)) form.Children.Add(new RectangleGeometry(new Rect(x, y, schritt, schritt)));
            }
        var p = new Path { Data = form, Width = 16, Height = 16, Stretch = Stretch.None, SnapsToDevicePixels = true };
        RenderOptions.SetEdgeMode(p, EdgeMode.Aliased);
        if (tele) p.Fill = Farbumwandler.Pinsel(TeletextFarben[nr % TeletextFarben.Length]);
        else p.SetBinding(Shape.FillProperty, new Binding("Foreground")
             { RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(Control), 1) });
        return new Viewbox { Child = p, Width = groesse, Height = groesse, Stretch = Stretch.Uniform, VerticalAlignment = VerticalAlignment.Center };
    }

    private static FrameworkElement Pixelbild(string[] bild, double groesse)
    {
        var farben = new Dictionary<char, string>
        {
            ['G'] = "#008000", ['B'] = "#804000", ['Y'] = "#FFFF00", ['N'] = "#000080", ['K'] = "#000000"
        };
        var g = new DrawingGroup();
        // unsichtbarer Rahmen, damit das Bild immer 16 x 16 groß ist
        g.Children.Add(new GeometryDrawing(Brushes.Transparent, null, new RectangleGeometry(new Rect(0, 0, 16, 16))));
        for (int y = 0; y < bild.Length; y++)
            for (int x = 0; x < bild[y].Length; x++)
                if (farben.TryGetValue(bild[y][x], out var f))
                    g.Children.Add(new GeometryDrawing(Farbumwandler.Pinsel(f), null, new RectangleGeometry(new Rect(x, y, 1, 1))));
        return new Image { Source = new DrawingImage(g), Width = groesse, Height = groesse, Stretch = Stretch.Uniform,
                           VerticalAlignment = VerticalAlignment.Center, SnapsToDevicePixels = true };
    }

    /// <summary>Win 3.11: statt Linien-Piktogramm das eigene Pixel-Symbol.</summary>
    private static string? Win311Ersatz(string? icon) => icon switch
    {
        "Pikto_Urlaub" => "Farbig_Palme311", "Pikto_Serie" => "Farbig_Serie311", _ => icon
    };

    /// <summary>Der eigentliche Text eines Knopfs (auch wenn gerade ein Icon daraufsteht).</summary>
    public static string? Text(ContentControl k) =>
        k.Content is FrameworkElement { Tag: "Symbol" } && Vorher.TryGetValue(k, out var alt) ? alt as string : k.Content as string;

    /// <summary>Alle offenen Fenster neu (nach einem Wechsel des Rahmenstils).</summary>
    public static void AlleNeu()
    {
        if (Application.Current == null) return;
        foreach (Window w in Application.Current.Windows) Baum(w);
    }

    /// <summary>1.106: nur die Knöpfe eines Fensters neu (nach dessen Rahmenwechsel).</summary>
    public static void FensterNeu(Window w) => Baum(w);

    private static void Baum(DependencyObject d)
    {
        if (d is Button b) Pruefen(b);
        int n = VisualTreeHelper.GetChildrenCount(d);
        for (int i = 0; i < n; i++) Baum(VisualTreeHelper.GetChild(d, i));
    }

    /// <summary>Icon auf einen Knopf setzen oder wieder wegnehmen.</summary>
    public static void Pruefen(Button k)
    {
        PruefenOhneSignal(k);
        AusrufezeichenHervorheben(k);
    }

    /// <summary>Knopf mit Signal (z. B. "Urlaub !"): das Ausrufezeichen fett und rot in einem weißen Kreis mit rotem Rand,
    /// damit es auf jeder Signalfarbe des Designs sichtbar bleibt (auch wenn der Knopf selbst rot oder hell ist). Der Knopftext selbst bleibt "… !" (Symbole.Text).</summary>
    private static void AusrufezeichenHervorheben(Button k)
    {
        if (!Signale.TryGetValue(k, out _)) return;
        TextBlock? t = k.Content switch
        {
            string s when s.EndsWith('!') => new TextBlock { Text = s, Tag = "Symbol", VerticalAlignment = VerticalAlignment.Center },
            TextBlock { Tag: "Symbol" } tb => tb,
            StackPanel { Tag: "Symbol" } sp => sp.Children.OfType<TextBlock>().LastOrDefault(),
            _ => null
        };
        if (t == null || !t.Text.EndsWith('!')) return;
        string vorne = t.Text[..^1].TrimEnd();
        var zeichen = new TextBlock
        {
            Text = "!", FontWeight = FontWeights.Bold, Foreground = new SolidColorBrush(Color.FromRgb(0xD0, 0x00, 0x00)),
            FontFamily = new FontFamily("Segoe UI"), FontSize = Math.Max(12, k.FontSize),
            HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(0, -2, 0, -1)
        };
        var kreis = new Border
        {
            Child = zeichen, Background = Brushes.White, BorderBrush = zeichen.Foreground, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(8),
            MinWidth = 16, Padding = new Thickness(4, 0, 4, 0), VerticalAlignment = VerticalAlignment.Center
        };
        t.Inlines.Clear();
        if (vorne.Length > 0) t.Inlines.Add(new System.Windows.Documents.Run(vorne + " "));
        t.Inlines.Add(new System.Windows.Documents.InlineUIContainer(kreis) { BaselineAlignment = BaselineAlignment.Center });
        if (k.Content is string) k.Content = t;
    }

    private static void PruefenOhneSignal(Button k)
    {
        // Knopf mit eigenem Inhalt (z. B. Symbol + rote Zahl): nur den Platzhalter darin füllen.
        // Tag "Symbolplatz:<Icon>|<Ersatztext>": Icon aus Designpaket/Piktogrammen, wenn der Stil Icons zeigt, sonst der Ersatztext.
        // Anwender 28.12.2026: das Symbol, das wir selbst eingesetzt haben (Tag "Symbol"), ist auch ein Panel.
        // Das darf hier nicht hängen bleiben, sonst behält der Knopf nach einem Designwechsel das alte Symbol
        // (z. B. das Win-3.11-Zahnrad). Es wird unten wie Text behandelt und neu gesetzt.
        if (k.Content is Panel { Tag: not "Symbol" } feld)
        {
            foreach (var platz in feld.Children.OfType<ContentControl>())
                if (platz.Tag is string t && t.StartsWith("Symbolplatz:"))
                {
                    var teile = t["Symbolplatz:".Length..].Split('|', 2);
                    string ersatz = teile.Length > 1 ? teile[1] : "";
                    platz.Content = (Rahmenfarben.Von(k).Icons ? Bild(teile[0], 16) : null) ?? (object)ersatz;
                }
            return;
        }
        // Was soll dastehen? Neuer Text vom Programm = neues Original
        string? text;
        if (k.Content is FrameworkElement { Tag: "Symbol" })
        {
            text = Vorher.TryGetValue(k, out var alt) ? alt as string : null;
        }
        else
        {
            text = k.Content as string;
            if (text == null) return;           // Bild, Farbfeld ...: nicht anfassen
            Vorher.AddOrUpdate(k, text);
        }
        if (text == null) return;

        var (icon, rest, hinten) = Zuordnen(k.Name, text);
        var stil = Rahmenfarben.Von(k);   // 1.106: Stil des Fensters, in dem der Knopf steht
        // 1.126 (Wunsch): Palme/Drehpfeil nur bei Stilen mit Piktogrammen; manche Stile haben eigene Wörter
        string anzeige = text;
        if (stil.KnopfWorte != null && stil.KnopfWorte.TryGetValue(k.Name, out var wort))
        {
            anzeige = wort + (text.EndsWith(" !") && !wort.EndsWith('!') ? " !" : "");
            icon = null;
        }
        bool pikto = icon != null && icon.StartsWith("Pikto_");
        if (pikto && !((stil.Icons && !stil.OhnePiktos) || stil.Piktos)) { icon = null; pikto = false; }
        if (pikto && stil.Piktos && !stil.Icons) icon = Win311Ersatz(icon);   // 1.229
        // 1.127: eigenes Einstellungs-Symbol je Design
        bool eigenesZahnrad = k.Name == "KnopfEinstellungen" && stil.Zahnrad != null && anzeige == text;
        if (eigenesZahnrad) icon = stil.Zahnrad;
        Faerben(k, text, stil);
        EckenSetzen(k, text, stil);
        // Stile mit schmaler Schrift: die Leistenknöpfe mit nur einem Zeichen (Lupe, Kalender ...) bekommen ihr Icon,
        // weil die Schrift die Zeichen nicht hat (1.100)
        // 1.123: auch bei eigener Knopfschrift (Win 3.11, Klötzchenwelt ...), sonst fehlen Lupe und Zahnrad
        // 1.226 (Wunsch): Symbole (Zahnrad, Lupe, Kalender ...) nur bei Stilen mit "Icons"
        // (stil.Icons). Alle anderen behalten ihr eigenes Zahnrad oder die Windows-Zeichen.
        // 1.227: Win 3.11 (Piktos) behält Palme und Serienpfeile, das sind eigene Planer-Piktogramme
        bool iconHier = !stil.OhneSymbole && (stil.Icons || eigenesZahnrad || (pikto && stil.Piktos));
        // 1.104: Knöpfe nur mit Icon (Zahnrad, Lupe, Kalender) mittig, auch wenn der Text sonst rechts unten steht
        bool nurIcon = iconHier && icon != null && rest.Length == 0 && stil.KnopfTextH != HorizontalAlignment.Center;
        if (nurIcon)
        {
            k.Resources["KnopfTextH"] = HorizontalAlignment.Center;
            k.Resources["KnopfTextV"] = VerticalAlignment.Center;
            k.Resources["KnopfPolster"] = new Thickness(8, 3, 8, 3);
        }
        else
        {
            k.Resources.Remove("KnopfTextH");
            k.Resources.Remove("KnopfTextV");
            k.Resources.Remove("KnopfPolster");
            PolsterSpiegeln(k, stil);
        }
        if (!iconHier || icon == null)
        {
            // 1.97: GROSSBUCHSTABEN oder eigene Knopfschrift
            if (stil.Gross || stil.KnopfSchriftart != null)
            {
                var t = new TextBlock { Text = stil.Gross ? anzeige.ToUpperInvariant() : anzeige, Tag = "Symbol" };
                // 1.126: Zeichen aus der Windows-Symbolschrift (Lupe, Zahnrad) behalten ihre Schrift
                bool zeichen = anzeige.Length == 1 && anzeige[0] >= '\uE000' && anzeige[0] <= '\uF8FF';
                if (zeichen) t.FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets");
                else if (stil.KnopfSchriftart != null) t.FontFamily = new FontFamily(stil.KnopfSchriftart + ", Segoe UI");
                if (anzeige != text) t.FontSize = 12;
                // 1.127: feste Zeilenhöhe, sonst machen Zeichen aus einer Ersatzschrift (◀ ▶) die Zeile höher
                // und der Text sitzt je nach Stil mal unten, mal in der Mitte
                // Zeichen aus der Symbolschrift (Zahnrad, Lupe) ohne feste Zeilenhöhe, sonst sitzen sie
                // je nach Schrift zu tief (Anwender 28.12.2026, DOS)
                if (zeichen) { t.VerticalAlignment = VerticalAlignment.Center; t.HorizontalAlignment = HorizontalAlignment.Center; }
                else
                {
                    t.LineStackingStrategy = LineStackingStrategy.BlockLineHeight;
                    t.LineHeight = (anzeige != text ? 12 : k.FontSize) * 1.2;
                }
                k.Content = t;
            }
            else if (k.Content is FrameworkElement { Tag: "Symbol" }) k.Content = text;
            return;
        }
        var bild = Bild(icon);
        if (bild == null) return;
        var reihe = new StackPanel { Orientation = Orientation.Horizontal, Tag = "Symbol" };
        var schrift = new TextBlock { Text = rest, VerticalAlignment = VerticalAlignment.Center };
        if (rest.Length > 0) schrift.FontFamily = new FontFamily("Segoe UI");   // nicht die Symbolschrift des Knopfs
        if (hinten)
        {
            if (rest.Length > 0) { reihe.Children.Add(schrift); bild.Margin = new Thickness(6, 0, 0, 0); }
            reihe.Children.Add(bild);
        }
        else
        {
            reihe.Children.Add(bild);
            if (rest.Length > 0) { bild.Margin = new Thickness(0, 0, 6, 0); reihe.Children.Add(schrift); }
        }
        k.Content = reihe;
    }

    /// <summary>KnopfFarben: jeder Knopf eine eigene Pastellfarbe (immer dieselbe für denselben Text).
    /// Knöpfe mit einer Farbe vom Programm (z. B. KW-Knöpfe) bleiben, wie sie sind.</summary>
    private static void Faerben(Button k, string text, Rahmenstil stil)
    {
        var bunt = stil.Bunt;
        bool vonUns = Gefaerbt.TryGetValue(k, out _);
        if (Signale.TryGetValue(k, out _))
        {
            string farbe = SignalFarbe(stil);
            k.Background = Farbumwandler.Pinsel(farbe);
            k.Foreground = Farbumwandler.Pinsel(Farbumwandler.IstDunkel(farbe) ? "#FFFFFF" : "#000000");
            Gefaerbt.AddOrUpdate(k, "Signal");
            return;
        }
        if (Gefaerbt.TryGetValue(k, out var war) && war is "Signal") k.ClearValue(Control.ForegroundProperty);
        if (bunt is { Length: > 0 } && k.Style == Application.Current?.TryFindResource("DunklerKnopf")
            && (vonUns || k.ReadLocalValue(Control.BackgroundProperty) == DependencyProperty.UnsetValue))
        {
            int summe = 0;
            foreach (char c in text) summe += c;
            k.Background = Farbumwandler.Pinsel(bunt[summe % bunt.Length]);
            Gefaerbt.AddOrUpdate(k, true);
        }
        else if (vonUns)
        {
            k.ClearValue(Control.BackgroundProperty);
            Gefaerbt.Remove(k);
        }
    }

    /// <summary>
    /// Wunsch 29.11.2026: Knöpfe, die zusammen eine Reihe bilden, wie im Original geformt:
    /// links Anfang rund, Mitte eckig, rechts Ende rund. Steht in den Ressourcen des Knopfs selbst
    /// (geht vor der allgemeinen Rundung des Rahmenstils). Andere Rahmenstile: nichts Eigenes.
    /// </summary>
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Button, object> ReiheAngemeldet = new();

    private static void EckenSetzen(Button k, string text, Rahmenstil stil)
    {
        if (stil.Ecken is not { } e)
        {
            k.Resources.Remove("KnopfRundung");
            return;
        }
        // L = wie der Rahmenstil (links rund), R = gedreht (rechts rund), 0 = eckig
        string? form = k.Name switch
        {
            "KnopfWiederholen" or "KnopfVor" or "KnopfKalender" or "KnopfSuchen" => "R",
            "KnopfHeute" or "KnopfSerie" or "KnopfUrlaub" or "KnopfModus" => "0",
            _ => null
        };
        // KW-Leiste unten: erste wie sie ist, dazwischen eckig, die letzte gedreht
        if (form == null && LogicalTreeHelper.GetParent(k) is Panel { Name: "KwLeiste" } reihe)
        {
            var sichtbar = reihe.Children.OfType<UIElement>().Where(c => c.Visibility == Visibility.Visible).ToList();
            int i = sichtbar.IndexOf(k);
            form = i <= 0 ? null : i == sichtbar.Count - 1 ? "R" : "0";
        }
        // Designs-Fenster: "Speichern unter …" eckig, "Löschen" gedreht
        if (form == null && Window.GetWindow(k) is EigenesDesignFenster)
            form = text switch { "Speichern unter …" => "0", "Löschen" => "R", _ => null };

        // 1.108: alle anderen Knopfreihen außerhalb des Planers (Grunddaten, Dialoge ...):
        // erster wie er ist, die mittleren eckig, der letzte rechts rund
        if (form == null && Window.GetWindow(k) is not HauptFenster
            && LogicalTreeHelper.GetParent(k) is Panel p
            && p is WrapPanel or StackPanel { Orientation: Orientation.Horizontal })
        {
            // Wird ein Knopf der Reihe ein- oder ausgeblendet (z. B. "Endgültig löschen"),
            // die ganze Reihe neu formen (nur einmal je Knopf anmelden)
            foreach (var b in p.Children.OfType<Button>())
                if (ReiheAngemeldet.TryAdd(b, true))
                    b.IsVisibleChanged += (_, _) =>
                    {
                        if (LogicalTreeHelper.GetParent(b) is Panel q)
                            foreach (var x in q.Children.OfType<Button>()) EckenSetzen(x, "", Rahmenfarben.Von(x));
                    };
            var knoepfe = p.Children.OfType<Button>()
                         .Where(b => b.Visibility != Visibility.Collapsed && b.Style == k.Style).ToList();
            int i = knoepfe.IndexOf(k);
            if (knoepfe.Count >= 2 && i >= 0) form = i == 0 ? null : i == knoepfe.Count - 1 ? "R" : "0";
        }

        if (form == null) k.Resources.Remove("KnopfRundung");
        else k.Resources["KnopfRundung"] = form == "R" ? new CornerRadius(0, e.TopLeft, e.BottomLeft, 0) : new CornerRadius(0);
        if (!k.Resources.Contains("KnopfTextH")) PolsterSpiegeln(k, stil);
    }

    /// <summary>
    /// 1.127: Knöpfe, die rechts rund sind ("Woche vor"), bekommen das Polster gespiegelt,
    /// damit Text und Pfeil nicht in die Rundung laufen.
    /// </summary>
    private static void PolsterSpiegeln(Button k, Rahmenstil stil)
    {
        if (stil.KnopfPolster is { } p && k.Resources["KnopfRundung"] is CornerRadius c && c.TopLeft == 0 && c.TopRight > 0)
            k.Resources["KnopfPolster"] = new Thickness(p.Right, p.Top, p.Left, p.Bottom);
        else if (!k.Resources.Contains("KnopfTextH")) k.Resources.Remove("KnopfPolster");
    }

    /// <summary>Icon, übriger Text und ob das Icon hinter den Text gehört.</summary>
    private static (string? Icon, string Uebrig, bool Hinten) Zuordnen(string name, string text)
    {
        string t = text.Trim();
        // Pfeile der Leiste
        if (t.StartsWith('◀')) return ("chevron_left", t.TrimStart('◀').Trim(), false);
        if (t.EndsWith('▶')) return ("chevron_right", t.TrimEnd('▶').Trim(), true);
        if (t.EndsWith('▾')) return ("chevron_down", t.TrimEnd('▾').Trim(), true);
        if (NachName.TryGetValue(name, out var n))
        {
            // Ein einzelnes Zeichen (📅, Lupe, Zahnrad, ＋) wird ganz durch das Icon ersetzt
            string rest = t.TrimStart('＋', '+').Trim();
            if (rest.Length <= 2 && !rest.Any(char.IsLetter)) rest = "";
            return (n, rest, false);
        }
        string ohne = t.TrimEnd('…', '.', ' ');
        return NachText.TryGetValue(ohne, out var i) ? (i, t, false) : (null, t, false);
    }

    /// <summary>Menüpunkte (auch Untermenüs) mit Icons versehen oder sie wegnehmen.</summary>
    private static void MenueSetzen(ItemCollection punkte, bool zahnrad = false)
    {
        var stil = Rahmenfarben.Aktuell;
        double groesse = (stil.MenueSymbolGroesse ?? 16) - 2;
        double strich = stil.SymbolStrich ?? 1;
        int nr = 0;
        foreach (var o in punkte)
        {
            if (o is not MenuItem m) continue;
            nr++;
            // Zahnrad-Menü: feste Symbole in jedem Design (nur die oberste Ebene, Untermenüs wie sonst)
            if (zahnrad && m.Header is string z && ZahnradMenue.FirstOrDefault(p => z.StartsWith(p.Anfang, StringComparison.OrdinalIgnoreCase)).Icon is { } zIcon
                && ((stil.MenueSymbole != null ? PixelSymbol(zIcon, stil.MenueSymbole, groesse + 2, nr - 1) : null)
                    ?? Bild(zIcon, groesse, strich)) is { } zBild)
            {
                m.Icon = zBild;
                if (m.Items.Count > 0) MenueSetzen(m.Items);
                continue;
            }
            if (m.Header is string h)
            {
                string? icon = null;
                bool nurPiktos = !An && Rahmenfarben.Aktuell.Piktos;   // 1.126: Win 3.11 nur die Planer-Piktogramme
                if (An || nurPiktos)
                    foreach (var (anfang, ic) in NachMenue)
                        if (h.StartsWith(anfang, StringComparison.OrdinalIgnoreCase)) { icon = ic; break; }
                if (nurPiktos && icon != null && !icon.StartsWith("Pikto_")) icon = null;
                if (nurPiktos) icon = Win311Ersatz(icon);   // 1.229
                if (icon != null && icon.StartsWith("Pikto_") && Rahmenfarben.Aktuell.OhnePiktos) icon = null;   // 1.227 Robert
                if (icon != null) m.Icon = Bild(icon, groesse, strich);
                else if (m.Icon is Path) m.Icon = null;
            }
            if (m.Items.Count > 0) MenueSetzen(m.Items);
        }
    }
}
