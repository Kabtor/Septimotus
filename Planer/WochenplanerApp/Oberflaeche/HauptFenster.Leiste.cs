// =====================================================================
//  HauptFenster.Leiste.cs – obere Leiste rückt bei schmalem Fenster zusammen
// =====================================================================
//  Wird das Fenster so schmal, dass die Knöpfe oben nicht mehr
//  nebeneinander passen, wird die Leiste Stufe für Stufe kleiner:
//    Stufe 0: alles da
//    Stufe 0a (1.712, Wunsch 26.12.2026): zuallererst verliert der Knopf „Fehlende Rückmeldung“
//              seinen Text, nur die rote Zahl bleibt
//    Stufe 1: der Zeitraum neben "KW 48/2026" (01.12. – 07.12.) verschwindet
//    --- seit 1.84 (Wunsch 29.11.2026) drei Stufen für Logo und Abteilung: ---
//    Stufe 1a: das Logo verschwindet
//    Stufe 5a: nach "＋ Fenster" → "＋": aus der Abteilung "Netz-Nord-T3" wird nur "T3"
//              (letzter Teil nach "-"), das bleibt stehen und schrumpft mit der KW-Schrift bis
//    Stufe 14a: ganz am Ende (nach der kleinsten KW-Schrift): die Abteilung verschwindet
//    (Wunsch 29.11.2026, 1.86/1.88: "T3" bleibt bis zuletzt, schrumpft mit der KW-Schrift
//     und verschwindet erst ganz am Ende. Im Code zählt ein Zähler 0 bis 17, siehe LeistenStufeSetzen.)
//    Stufe 2: auch "Datum:" und das Eingabefeld verschwinden
//             (der Kalenderknopf 📅 bleibt, der Kalender hängt dann daran)
//    Stufe 3: "Woche zurück/vor" heißt nur noch "KW zurück/KW vor"
//    Stufe 4: nur noch die Pfeile ◀ und ▶
//    Stufe 5: "＋ Fenster" heißt nur noch "＋"
//    Stufe 6: "KW 48 / 2026" wird "48 / 2026"
//    Stufe 7: ohne Leerzeichen: "48/2026"
//    Stufe 8: Jahr zweistellig: "48/26"
//    Stufe 9:  die Abstände zwischen den Knöpfen werden kleiner
//    Stufe 10: auch der Innenrand der Knöpfe (Platz um den Text) wird schmaler
//    Stufe 11: Abstände und Ränder auf das Mindeste, so bleibt z. B. der
//              Suchknopf auch auf einem hochkant gestellten Bildschirm erreichbar
//    Stufe 12 bis 14: erst jetzt die Schrift der KW in drei Schritten bis auf die
//              halbe Größe (Wunsch 28.11.2026: erst Knöpfe zusammen, dann Schrift)
//    (Stufen 5 bis 14: Wunsch 28.11.2026)
//  Wird das Fenster wieder breiter, kommt alles zurück.
//
//  So geht's: Bei jeder Größenänderung wird erst alles eingeblendet und
//  dann so lange eine Stufe weitergeschaltet, bis die linke Knopfreihe
//  in den freien Platz passt. "Measure" fragt dabei WPF, wie breit die
//  Knopfreihe gern wäre, ohne dass etwas gezeichnet wird.
//
//  VBA-Vergleich: wie eine UserForm_Resize-Routine, die je nach
//  Me.Width Steuerelemente auf .Visible = False setzt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private const int LetzteLeistenStufe = 17;   // 1.88: T3 schrumpft mit der KW, verschwindet ganz am Ende   // 14 bisherige + 3 für Logo/Abteilung (1.84)
    private int _leistenStufe;
    private int _kwNummer, _kwJahr;   // angezeigte KW (ZeigeWoche setzt sie)

    /// <summary>Schriftgröße der KW-Anzeige je Stufe (18 = normal, 9 = halb).</summary>
    private static readonly double[] KwSchrift = { 18, 15, 12, 9 };

    private void LeisteOben_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        // Nur die Breite ist interessant
        if (e.WidthChanged) LeisteAnpassen();
    }

    /// <summary>Sucht die kleinste Stufe, bei der die linke Knopfreihe noch passt.</summary>
    private void LeisteAnpassen()
    {
        if (!IsLoaded) return;
        LeisteBildSetzen();
        ZweitLogo.Visibility = Visibility.Collapsed;   // 1.129: zählt beim Messen nicht mit
        BannerFeld.Visibility = Visibility.Collapsed;
        // Banner im freien Platz: es bleibt stehen, bis "＋ Fenster" seinen Text verloren hat
        // (Stufe 6). Erst wenn es auch dann nicht mehr passt, wird ohne Banner weiter zusammengerückt.
        bool mitBanner = !MeinStil.BannerLeiste && Eckbild.Laden(MeinStil.Banner) is { Width: > 0 };
        const double BannerMindestens = 110 + 24;   // schmaler werden darf es, erst darunter verschwindet es
        if (mitBanner)
        {
            // Erst schrumpft das Bild bis auf die halbe Breite, dann rückt die Leiste zusammen
            // (bis Stufe 6), und erst danach wird das Bild weiter schmaler bis zur Mindestbreite.
            double platz = 0;
            for (int stufe = 0; stufe <= 6; stufe++)
            for (int mitText = stufe == 0 ? 1 : 0; mitText >= 0; mitText--)
            {
                platz = FreiBeiStufe(stufe, mitText == 1);
                double halb = Math.Max(110, BannerVolleBreite() / 2) + 24;
                if (platz >= halb)
                {
                    BannerSetzen(platz);
                    return;
                }
            }
            if (platz >= BannerMindestens)
            {
                BannerSetzen(platz);
                return;
            }
        }
        for (int stufe = 0; stufe <= LetzteLeistenStufe; stufe++)
        for (int mitText = stufe == 0 ? 1 : 0; mitText >= 0; mitText--)
        {
            double platz = FreiBeiStufe(stufe, mitText == 1);
            if (platz >= 0)
            {
                // 1.129: zweites Logo nur, solange alles andere ganz da ist (verschwindet als Erstes)
                if (stufe == 0 && mitText == 1 && !mitBanner) ZweitLogoSetzen(platz);
                return;
            }
        }
        // Passt selbst die kleinste Stufe nicht, bleibt es bei ihr
        // (der Rest wird dann rechts abgeschnitten, wie bisher).
    }

    /// <summary>
    /// Stellt die Leiste auf diese Stufe und liefert den Platz, der dann noch frei ist
    /// (negativ = passt nicht).
    /// </summary>
    private double FreiBeiStufe(int stufe, bool offeneMitText = false)
    {
        LeistenStufeSetzen(stufe);
        // 1.712: „Fehlende Rückmeldung“ ohne Text = nur die rote Zahl (Tooltip sagt, worum es geht)
        OffeneText.Visibility = offeneMitText ? Visibility.Visible : Visibility.Collapsed;
        ((FrameworkElement)OffeneZahl.Parent).Margin = new Thickness(offeneMitText ? 6 : 0, 0, 0, 0);
        // Measure mit unendlicher Breite = "wie breit wärst du am liebsten?"
        // Der rechte Teil ("＋ Fenster", Name) wird ab Stufe 5 auch schmaler, darum beide messen.
        // Wichtig: ALLES darin als "neu messen" markieren, bis in jeden Knopf hinein. Ändert sich
        // nur ein Text oder eine Schriftgröße, liefert WPF sonst die alte, gemerkte Breite
        // (z. B. noch "◀  Woche zurück", obwohl schon nur "◀" dasteht). Dann rückte die Leiste
        // zu früh zusammen, weil der frei gewordene Platz nicht zählte.
        NeuMessen(LeisteLinks);
        NeuMessen(LeisteRechts);
        LeisteLinks.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        LeisteRechts.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        // Freier Platz = Rahmenbreite minus Innenrand des Rahmens. Den Innenrand der gerade
        // probierten Stufe nehmen (ab Stufe 11 ist er schmaler), nicht die alte Breite der
        // Leiste. Sonst würde die Leiste zwischen Stufe 10 und 11 hin und her springen.
        var r = LeisteObenRahmen;
        double frei = r.ActualWidth - r.Padding.Left - r.Padding.Right
                      - r.BorderThickness.Left - r.BorderThickness.Right;
        return frei - LeisteLinks.DesiredSize.Width - LeisteRechts.DesiredSize.Width - 8;
    }

    /// <summary>Schaltet die Leiste auf eine Stufe (0 = alles da, 4 = nur Pfeile).</summary>
    private void LeistenStufeSetzen(int zaehler)
    {
        // 1.84: Zähler 2 bis 4 sind Logo/Abteilung, danach die bisherigen Stufen 2 bis 14
        // Zähler → bisherige Stufe (siehe oben). Eingeschoben: 2 Logo weg, 7 Abteilung kurz, 11 Abteilung weg
        int stufe = zaehler switch
        {
            <= 1 => zaehler,
            2 => 1,                 // Logo weg
            <= 6 => zaehler - 1,    // 3..6 → Stufe 2..5 ("＋ Fenster" wird bei 6 zu "＋")
            7 => 5,                 // jetzt erst "Netz-Nord-T3" → "T3"
            <= 16 => zaehler - 2,   // 8..16 → Stufe 6..14, "T3" bleibt und schrumpft mit der KW-Schrift
            _ => 14                 // 17: am Ende verschwindet "T3" (1.88, Wunsch)
        };
        _leistenStufe = stufe;
        // Im Zusatzfenster heißt der Knopf ohnehin nur "＋" (HauptFenster.Fenster.cs)
        if (IstHauptfenster) KnopfNeuesFenster.Content = stufe >= 5 ? "＋" : "＋ Fenster";
        KwAnzeigeSetzen();
        AbstaendeSetzen(stufe);
        LogoUndAbteilungSetzen(zaehler);   // nach den Abständen, die setzen sonst den alten Rand zurück
        AnzeigeZeitraum.Visibility = stufe >= 1 ? Visibility.Collapsed : Visibility.Visible;

        var datumSichtbar = stufe >= 2 ? Visibility.Collapsed : Visibility.Visible;
        BeschriftungDatum.Visibility = datumSichtbar;
        EingabeDatum.Visibility = datumSichtbar;

        (KnopfZurueck.Content, KnopfVor.Content) = stufe switch
        {
            <= 2 => ("◀  Woche zurück", "Woche vor  ▶"),
            3    => ("◀  KW zurück", "KW vor  ▶"),
            _    => ("◀", "▶")
        };
        // 1.84: bei Stilen mit Symbolen Pfeile und "Fenster" als Symbole (Symbole.cs)
        Symbole.Pruefen(KnopfZurueck);
        Symbole.Pruefen(KnopfVor);
        if (IstHauptfenster) Symbole.Pruefen(KnopfNeuesFenster);
    }

    // Ursprüngliche Abstände (Margin) und Innenränder (Padding) der Knöpfe, beim ersten Mal gemerkt.
    // Gemerkt wird der "lokale" Wert: steht im XAML nichts, ist das DependencyProperty.UnsetValue,
    // und dann gilt wieder der Wert aus der Vorlage (Style), sobald wir ihn zurücksetzen.
    private List<(FrameworkElement Element, object Rand, object Innen)>? _leistenAbstaende;
    private object? _rahmenInnen;

    /// <summary>Stufe 9 bis 11 (und darüber): rückt die Knöpfe näher zusammen. Darunter: alles wie im XAML.</summary>
    private void AbstaendeSetzen(int stufe)
    {
        if (_leistenAbstaende == null)
        {
            _leistenAbstaende = new();
            foreach (var reihe in new[] { LeisteLinks, LeisteRechts })
                foreach (var kind in reihe.Children.OfType<FrameworkElement>())
                    _leistenAbstaende.Add((kind, kind.ReadLocalValue(MarginProperty),
                        kind is Control ? kind.ReadLocalValue(Control.PaddingProperty) : DependencyProperty.UnsetValue));
            _rahmenInnen = LeisteObenRahmen.ReadLocalValue(Border.PaddingProperty);
        }

        foreach (var (element, rand, innen) in _leistenAbstaende)
        {
            // Erst immer den Originalzustand herstellen (wie Stufe 0) ...
            Zuruecksetzen(element, MarginProperty, rand);
            if (element is Control) Zuruecksetzen(element, Control.PaddingProperty, innen);
            if (stufe < 9) continue;

            // ... dann verkleinern. Abstände: Stufe 9 auf ein Drittel, ab Stufe 11 höchstens 1 Pixel.
            var m = element.Margin;
            element.Margin = stufe >= 11
                ? new Thickness(Math.Min(m.Left, 1), m.Top, Math.Min(m.Right, 1), m.Bottom)
                : new Thickness(Math.Round(m.Left / 3), m.Top, Math.Round(m.Right / 3), m.Bottom);

            // Innenrand der Knöpfe: ab Stufe 10 links/rechts etwa halbiert, ab 11 höchstens 3 Pixel
            if (stufe >= 10 && element is Control knopf)
            {
                var p = knopf.Padding;
                double neu(double w) => stufe >= 11 ? Math.Min(w, 3) : Math.Ceiling(w / 2);
                knopf.Padding = new Thickness(neu(p.Left), p.Top, neu(p.Right), p.Bottom);
            }
        }

        Zuruecksetzen(LeisteObenRahmen, Border.PaddingProperty, _rahmenInnen!);
        if (stufe >= 11)
        {
            var r = LeisteObenRahmen.Padding;
            LeisteObenRahmen.Padding = new Thickness(Math.Min(r.Left, 4), r.Top, Math.Min(r.Right, 4), r.Bottom);
        }
    }

    /// <summary>Stellt einen gemerkten Wert wieder her (UnsetValue = Wert aus dem Style).</summary>
    private static void Zuruecksetzen(DependencyObject element, DependencyProperty eigenschaft, object wert)
    {
        if (wert == DependencyProperty.UnsetValue) element.ClearValue(eigenschaft);
        else element.SetValue(eigenschaft, wert);
    }

    /// <summary>Markiert ein Element und alles darin als "neu messen" (siehe LeisteAnpassen).</summary>
    internal static void NeuMessen(DependencyObject element)
    {
        if (element is UIElement ui) ui.InvalidateMeasure();
        int anzahl = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
        for (int i = 0; i < anzahl; i++) NeuMessen(System.Windows.Media.VisualTreeHelper.GetChild(element, i));
    }

    /// <summary>"KW 48 / 2026", je nach Stufe kürzer und kleiner.</summary>
    // ---- 1.129: zweites Logo mittig im freien Platz ----------------
    private string? _zweitLogoDatei;

    /// <summary>
    /// Zeigt das zweite Logo des Rahmenstils genau in der Mitte zwischen
    /// KW-Anzeige und Abteilung, wenn dort Platz ist. Die Datei liegt im Bilderordner
    /// (wie logo.png); fehlt sie, bleibt der Platz einfach leer.
    /// </summary>
    private void ZweitLogoSetzen(double frei)
    {
        ZweitLogo.Visibility = Visibility.Collapsed;
        string? name = MeinStil.ZweitLogo;
        if (_db == null || string.IsNullOrEmpty(name)) return;
        try
        {
            // 1.130: "eingebaut:X.png" = fest im Programm (Oberflaeche/Bilder), sonst Datei im Bilderordner
            bool eingebaut = name.StartsWith("eingebaut:");
            string datei = eingebaut ? name
                         : System.IO.Path.IsPathRooted(name) ? name : System.IO.Path.Combine(_db.BilderOrdner(), name);
            if (datei != _zweitLogoDatei)
            {
                _zweitLogoDatei = datei;
                ZweitLogo.Source = null;
                if (eingebaut)
                    ZweitLogo.Source = Eckbild.Laden(name);   // erst Design-Pakete, dann Programm
                else if (System.IO.File.Exists(datei))
                {
                    var bild = new System.Windows.Media.Imaging.BitmapImage();
                    bild.BeginInit();
                    bild.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;   // Datei nicht sperren
                    bild.UriSource = new Uri(datei);
                    bild.EndInit();
                    ZweitLogo.Source = bild;
                }
            }
            if (ZweitLogo.Source is not { } quelle || quelle.Height <= 0) return;
            double breite = ZweitLogo.Height * quelle.Width / quelle.Height;
            if (frei < breite + 48) return;   // zu eng: lieber weglassen
            ZweitLogo.Margin = new Thickness((frei - breite) / 2, 0, 0, 0);
            ZweitLogo.Visibility = Visibility.Visible;
        }
        catch { ZweitLogo.Visibility = Visibility.Collapsed; }
    }

    /// <summary>Breite, die das Banner bei voller Höhe ohne Beschnitt hätte.</summary>
    private double BannerVolleBreite()
    {
        var stil = MeinStil;
        if (Eckbild.Laden(stil.Banner) is not { } bild || bild.Width <= 0 || bild.Height <= 0) return 0;
        var rand = stil.BannerHoehe is < 36 ? new Thickness(0) : LeisteObenRahmen.Padding;
        double hoehe = stil.BannerHoehe is < 36 and var klein ? Math.Min(klein, LeisteHoeheOhneBanner())
                                                               : LeisteHoeheOhneBanner() + rand.Top + rand.Bottom;
        double breite = hoehe * bild.Width / bild.Height;
        return stil.BannerStreckung is > 0 and var streckung ? breite * streckung : breite;
    }

    /// <summary>
    /// Bannerbild des Rahmenstils im freien Platz zwischen Zeitraum und Abteilung (statt des
    /// zweiten Logos). Zu eng: weglassen. true = Banner wird gezeigt.
    /// </summary>
    private bool BannerSetzen(double frei)
    {
        BannerFeld.Visibility = Visibility.Collapsed;
        var stil = MeinStil;
        if (stil.BannerLeiste) return false;   // Bild liegt schon hinter der ganzen Leiste (LeisteBildSetzen)
        if (Eckbild.Laden(stil.Banner) is not { } bild || bild.Width <= 0 || bild.Height <= 0) return false;
        double breite = frei - 24;
        if (breite < 110) return true;   // Banner hat Vorrang vor dem zweiten Logo, auch wenn es nicht passt
        var pinsel = new System.Windows.Media.ImageBrush(bild)
        {
            Stretch = System.Windows.Media.Stretch.UniformToFill,
            AlignmentY = stil.BannerStelle < 0.34 ? System.Windows.Media.AlignmentY.Top
                       : stil.BannerStelle > 0.66 ? System.Windows.Media.AlignmentY.Bottom : System.Windows.Media.AlignmentY.Center
        };
        pinsel.Freeze();
        BannerFeld.Background = pinsel;
        // Volle Höhe der Leiste: auch der Innenrand oben und unten gehört dem Bild
        // (außer bei bewusst kleinen Bannern wie dem Septimotus-Zeichen, BannerHoehe unter 36)
        var rand = stil.BannerHoehe is < 36 ? new Thickness(0) : LeisteObenRahmen.Padding;
        double hoehe = stil.BannerHoehe is < 36 and var klein ? Math.Min(klein, LeisteHoeheOhneBanner())
                                                               : LeisteHoeheOhneBanner() + rand.Top + rand.Bottom;
        double links = 24;
        BannerFeld.OpacityMask = null;
        if (stil.BannerStreckung is > 0 and var streckung)
        {
            // Bei breitem Platz würde das Bild oben und unten stark beschnitten: dann lieber kürzer,
            // mittig, und an den Rändern weich in die Leiste übergehen lassen
            double hoechstens = hoehe * bild.Width / bild.Height * streckung;
            if (breite > hoechstens)
            {
                links += (breite - hoechstens) / 2;
                breite = hoechstens;
            }
            // Streckung 1 = Bild bringt eigene Ränder mit (z. B. links durchsichtig): nicht zusätzlich ausblenden
            if (streckung > 1)
            {
            var maske = new System.Windows.Media.LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
            maske.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Transparent, 0));
            maske.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Black, 0.08));
            maske.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Black, 0.92));
            maske.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Transparent, 1));
            maske.Freeze();
            BannerFeld.OpacityMask = maske;
            }
        }
        BannerFeld.Width = breite;
        BannerFeld.Height = hoehe;
        BannerFeld.Margin = new Thickness(links, -rand.Top, 0, -rand.Bottom);
        BannerFeld.Visibility = Visibility.Visible;
        return true;
    }

    /// <summary>Banner über die obere Leiste (Rahmenstil.BannerLeiste), sonst die normale Leistenfarbe.</summary>
    private void LeisteBildSetzen()
    {
        if (!_leisteBildVerbunden)
        {
            _leisteBildVerbunden = true;
            LeisteRechts.SizeChanged += (_, _) => { if (MeinStil.BannerLeiste) LeisteBildPlanen(); };
            LeisteObenRahmen.SizeChanged += (_, _) => { if (MeinStil.BannerLeiste) LeisteBildPlanen(); };
        }
        LeisteRechts.ClearValue(System.Windows.Controls.Panel.BackgroundProperty);
        LeisteRechts.ClearValue(MarginProperty);
        KnopfNeuesFenster.ClearValue(MarginProperty);
        if (MeinStil.BannerLeiste) LeisteBildPlanen();
        else LeisteObenRahmen.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "LeisteHintergrund");
    }

    private bool _leisteBildVerbunden, _leisteBildGeplant;

    private void LeisteBildPlanen()
    {
        if (_leisteBildGeplant) return;
        _leisteBildGeplant = true;
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => { _leisteBildGeplant = false; LeisteBildZeichnen(); });
    }

    /// <summary>
    /// Das Banner reicht nur bis vor Abteilung, Logo und "＋ Fenster" (rechts davon Leistenfarbe)
    /// und läuft dort weich aus. Das Bild steht rechtsbündig in diesem Bereich, links wird abgeschnitten.
    /// </summary>
    private void LeisteBildZeichnen()
    {
        var stil = MeinStil;
        double w = LeisteObenRahmen.ActualWidth, h = LeisteObenRahmen.ActualHeight;
        if (!stil.BannerLeiste || w <= 0 || h <= 0 || Eckbild.Laden(stil.Banner) is not { } bild || bild.Width <= 0)
        {
            LeisteObenRahmen.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "LeisteHintergrund");
            return;
        }
        var grund = Farbumwandler.Pinsel(stil.Leiste) ?? System.Windows.Media.Brushes.Black;
        double ende = LeisteRechts.IsVisible ? LeisteRechts.TranslatePoint(new Point(0, 0), LeisteObenRahmen).X - 6 : w;
        ende = Math.Clamp(ende, 0, w);

        double faktor = Math.Max(ende / bild.Width, h / bild.Height);
        double bw = bild.Width * faktor, bh = bild.Height * faktor;
        double y = stil.BannerStelle < 0.34 ? 0 : stil.BannerStelle > 0.66 ? h - bh : (h - bh) / 2;

        var auslauf = new System.Windows.Media.LinearGradientBrush
        {
            MappingMode = System.Windows.Media.BrushMappingMode.Absolute,
            StartPoint = new Point(Math.Max(0, ende - 50), 0), EndPoint = new Point(ende, 0)
        };
        auslauf.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Black, 0));
        auslauf.GradientStops.Add(new System.Windows.Media.GradientStop(System.Windows.Media.Colors.Transparent, 1));
        var bildTeil = new System.Windows.Media.DrawingGroup
        {
            ClipGeometry = new System.Windows.Media.RectangleGeometry(new Rect(0, 0, ende, h)),
            OpacityMask = auslauf
        };
        bildTeil.Children.Add(new System.Windows.Media.ImageDrawing(bild, new Rect(ende - bw, y, bw, bh)));

        var alles = new System.Windows.Media.DrawingGroup();
        alles.Children.Add(new System.Windows.Media.GeometryDrawing(grund, null, new System.Windows.Media.RectangleGeometry(new Rect(0, 0, w, h))));
        alles.Children.Add(bildTeil);
        var pinsel = new System.Windows.Media.DrawingBrush(alles)
        {
            Stretch = System.Windows.Media.Stretch.Fill,
            ViewboxUnits = System.Windows.Media.BrushMappingMode.Absolute, Viewbox = new Rect(0, 0, w, h)
        };
        pinsel.Freeze();
        LeisteObenRahmen.Background = pinsel;
    }

    /// <summary>Höhe der Leiste ohne das Banner (höchstes anderes Element), damit das Banner sie nicht aufbläht.</summary>
    private double LeisteHoeheOhneBanner()
    {
        if (System.Windows.Media.VisualTreeHelper.GetParent(BannerFeld) is not System.Windows.Controls.Panel leiste) return 28;
        double hoehe = 0;
        foreach (UIElement kind in leiste.Children)
        {
            if (kind == BannerFeld || kind.Visibility != Visibility.Visible || kind is not FrameworkElement fe) continue;
            hoehe = Math.Max(hoehe, fe.ActualHeight + fe.Margin.Top + fe.Margin.Bottom);
        }
        return hoehe > 8 ? hoehe : 28;
    }

    // ---- Logo und Abteilung (1.84) ----------------------------------------

    private string _abteilung = "";
    private bool _logoAus;   // Einstellung logo_datei leer = gar kein Logo

    /// <summary>Beim Start: Logo-Datei und Abteilung aus den Einstellungen holen.</summary>
    private void LogoUndAbteilungLaden()
    {
        if (_db == null) return;
        // 1.268: kein Logo mehr im Programm; ein Designpaket kann eines mitbringen (Form "Logo"),
        // seit 1.275 auch ein Plugin (DesignPakete.LogoVonPlugin, seit 1.276 mit Vorrang)
        DesignPakete.Laden(_db);
        LeisteLogoForm.Data = DesignPakete.Logo();
        try
        {
            var w = _db.LadeEinstellungswerte();
            _abteilung = (w.GetValueOrDefault("abteilung_bezeichnung") ?? "").Trim();
            // 1.285: mehrere Abteilungen: Name der gezeigten Abteilung, klickbar zum Umschalten
            if (MehrereAbteilungen) _abteilung = AktuelleAbteilung;
            AnzeigeAbteilung.Cursor = AbteilungKlickbar ? System.Windows.Input.Cursors.Hand : null;
            string datei = (w.GetValueOrDefault("logo_datei") ?? "").Trim();
            _logoAus = w.ContainsKey("logo_datei") && datei.Length == 0;
            LeisteLogo.Source = null;
            // 1.276: Logo vom Plugin ist fest (Firmen-Branding): eigenes Bild und "kein Logo" gelten dann nicht
            if (DesignPakete.LogoFest) { _logoAus = false; datei = ""; }
            if (datei.Length > 0)
            {
                if (!System.IO.Path.IsPathRooted(datei)) datei = System.IO.Path.Combine(_db.BilderOrdner(), datei);
                if (System.IO.File.Exists(datei))
                {
                    var bild = new System.Windows.Media.Imaging.BitmapImage();
                    bild.BeginInit();
                    bild.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;   // Datei nicht sperren
                    bild.UriSource = new Uri(datei);
                    bild.EndInit();
                    LeisteLogo.Source = bild;
                }
            }
        }
        catch { /* kein Logo, keine Abteilung: Leiste wie bisher */ }
        LogoUndAbteilungSetzen(0);
        LeisteAnpassen();
    }

    /// <summary>Zähler 0-1: alles da, ab 2 ohne Logo, 7-16 Abteilung kurz ("T3"), ab 17 ohne Abteilung.</summary>
    private void LogoUndAbteilungSetzen(int zaehler)
    {
        AnordnungAnwenden();
        // Eigene Datei vor dem Logo aus einem Designpaket; ab Zähler 2 gar kein Logo
        bool logo = !_logoAus && zaehler < 2 && (LeisteLogo.Source != null || LeisteLogoForm.Data != null);
        LogoFeld.Visibility = logo ? Visibility.Visible : Visibility.Collapsed;
        LeisteLogo.Visibility = LeisteLogo.Source != null ? Visibility.Visible : Visibility.Collapsed;
        LeisteLogoForm.Visibility = LeisteLogo.Source == null ? Visibility.Visible : Visibility.Collapsed;
        string kurz = _abteilung.Contains('-') ? _abteilung[(_abteilung.LastIndexOf('-') + 1)..] : _abteilung;
        AnzeigeAbteilung.Text = zaehler >= 17 ? "" : zaehler >= 7 ? kurz : _abteilung;
        // Schrift schrumpft in denselben Stufen wie die KW-Schrift (Stufe 12 bis 14 = Zähler 14 bis 16)
        AnzeigeAbteilung.FontSize = 15 * KwSchrift[Math.Clamp(zaehler - 13, 0, 3)] / KwSchrift[0];
        AnzeigeAbteilung.Visibility = AnzeigeAbteilung.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        AnzeigeAbteilung.ToolTip = _abteilung.Length == 0 ? null
            : MehrereAbteilungen && _darfUmschalten ? _abteilung + "\nKlicken: in eine andere Abteilung umschalten" + (_abteilungAdmin ? " oder eine neue anlegen" : "")
            : _abteilungAdmin ? _abteilung + "\nKlicken: neue Abteilung anlegen" : _abteilung;
        // Abstände: [Abteilung][Logo] ＋ Fenster
        LogoFeld.Margin = new Thickness(0, 0, 18, 0);
        AnzeigeAbteilung.Margin = new Thickness(0, 0, logo ? 10 : 18, 0);
    }

    // Anordnung (Wahl 29.11.2026): rechts in der Leiste Abteilung, Logo, dann "＋ Fenster" ganz rechts.
    private bool _anordnungGesetzt;

    /// <summary>Logo und Abteilung einmal rechts in die Leiste vor "＋ Fenster" stellen.</summary>
    private void AnordnungAnwenden()
    {
        if (_anordnungGesetzt) return;
        _anordnungGesetzt = true;
        foreach (var el in new UIElement[] { LogoFeld, AnzeigeAbteilung })
            if (System.Windows.Media.VisualTreeHelper.GetParent(el) is Panel p) p.Children.Remove(el);
        LeisteRechts.Children.Insert(0, LogoFeld);
        LeisteRechts.Children.Insert(0, AnzeigeAbteilung);
    }

    private void KwAnzeigeSetzen()
    {
        if (_kwNummer == 0) return;   // noch keine Woche geladen
        int s = _leistenStufe;
        string jahr = s >= 8 ? (_kwJahr % 100).ToString("00") : _kwJahr.ToString();
        string strich = s >= 7 ? "/" : " / ";
        AnzeigeKw.Text = (s >= 6 ? "" : "KW ") + _kwNummer + strich + jahr;
        AnzeigeKw.FontSize = KwSchrift[Math.Clamp(s - 11, 0, 3)];
        AnzeigeKw.ToolTip = s >= 6 ? $"Kalenderwoche {_kwNummer} / {_kwJahr}" : null;
    }
}
