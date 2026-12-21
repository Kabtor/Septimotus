// =====================================================================
//  ZeitBalken.cs – Uhrzeit mit der Maus einstellen (1.448)
// =====================================================================
//  Wunsch 06.12.2026: Doppelklick in die Spalte "Zeit" öffnet einen
//  senkrechten Balken von 6 bis 17 Uhr. Oben oder unten ziehen = Beginn
//  bzw. Ende, in der Mitte ziehen = ganzen Termin verschieben, Klick in
//  eine freie Stelle = Balken dorthin. Raster 15 Minuten.
//  Enter oder "Übernehmen" schreibt "7:00 - 12:00" in den Zeit-Text
//  (übriger Text bleibt, Plan/Zeittext.cs), "Ohne Uhrzeit" nimmt die
//  Uhrzeit heraus, Esc bricht ab, Klick daneben übernimmt (nicht modal).
//  Was die Person an dem Tag schon mit Uhrzeit verplant hat, steht als
//  farbiger Block dahinter; ein neuer Balken startet in der größten freien
//  Lücke (Wunsch 06.12.2026). Schieben darf man trotzdem überallhin.
//
//  VBA-Vergleich: eine kleine UserForm mit einem Shape, dessen Top und
//  Height man mit der Maus zieht; beim Schließen wird die Zelle gesetzt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class ZeitBalken : Window
{
    private const int ErsteStunde = 6, LetzteStunde = 17;   // Skala 6:00 bis 17:00
    private const double StundeHoehe = 34, Raster = 15;     // Punkte je Stunde, Minuten je Schritt
    private const double Breite = 110;                      // Breite der Skala samt Balken
    private const double Griff = 7;                         // so nah am Rand zählt als "oben/unten ziehen"

    /// <summary>Neuer Text für "Zeit" (null = abgebrochen).</summary>
    public string? Ergebnis { get; private set; }

    private readonly string? _textVorher;
    private TimeSpan _von, _bis;
    private readonly Canvas _flaeche;
    private readonly Border _balken;
    private readonly TextBlock _anzeige;
    private enum Zug { Keiner, Oben, Unten, Ganz }
    private Zug _zug;
    private double _zugStartY;
    private TimeSpan _zugVon, _zugBis;

    /// <param name="belegt">Schon verplante Zeiten der Person an dem Tag (Beginn, Ende, Text für den Tooltip).</param>
    public ZeitBalken(string? zeitText, string titel, IReadOnlyList<(TimeSpan Von, TimeSpan Bis, string Text)>? belegt = null)
    {
        _textVorher = zeitText;
        belegt ??= Array.Empty<(TimeSpan, TimeSpan, string)>();
        var erkannt = Zeittext.Erkennen(zeitText);
        var frei = erkannt == null ? GroessteLuecke(belegt) : null;
        _von = erkannt?.Von ?? frei?.Von ?? TimeSpan.FromHours(7);
        _bis = erkannt?.Bis ?? frei?.Bis ?? TimeSpan.FromHours(16);
        if (_bis <= _von) _bis = _von + TimeSpan.FromHours(1);

        Title = titel;
        WindowStyle = WindowStyle.ToolWindow;
        ResizeMode = ResizeMode.NoResize;
        SizeToContent = SizeToContent.WidthAndHeight;
        ShowInTaskbar = false;
        SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        SetResourceReference(ForegroundProperty, "LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        _anzeige = new TextBlock { FontSize = 13, FontWeight = FontWeights.SemiBold, HorizontalAlignment = HorizontalAlignment.Center,
                                   TextAlignment = TextAlignment.Center };

        // ---- Skala mit Stundenlinien ----------------------------------------
        double hoehe = (LetzteStunde - ErsteStunde) * StundeHoehe;
        _flaeche = new Canvas { Width = Breite, Height = hoehe, Background = Brushes.Transparent, ClipToBounds = false,
                                Margin = new Thickness(0, 6, 0, 6), Cursor = Cursors.Hand };
        var linienPinsel = Rahmenfarben.Pinsel("LeisteSchrift") ?? Brushes.Gray;
        for (int h = ErsteStunde; h <= LetzteStunde; h++)
        {
            double y = (h - ErsteStunde) * StundeHoehe;
            var linie = new System.Windows.Shapes.Line { X1 = 36, X2 = Breite, Y1 = y, Y2 = y, Stroke = linienPinsel, StrokeThickness = 1, Opacity = 0.25 };
            var zahl = new TextBlock { Text = $"{h}:00", FontSize = 11, Opacity = 0.75, Width = 31, TextAlignment = TextAlignment.Right };
            Canvas.SetLeft(zahl, 0); Canvas.SetTop(zahl, y - 8);
            _flaeche.Children.Add(linie);
            _flaeche.Children.Add(zahl);
            if (h < LetzteStunde)   // halbe Stunde schwächer
            {
                double y2 = y + StundeHoehe / 2;
                _flaeche.Children.Add(new System.Windows.Shapes.Line { X1 = 40, X2 = Breite, Y1 = y2, Y2 = y2, Stroke = linienPinsel,
                                                                       StrokeThickness = 1, Opacity = 0.1 });
            }
        }

        // ---- schon verplant (farbig dahinter, Tooltip = was) -------------------
        var belegtPinsel = new SolidColorBrush(Color.FromRgb(0xE8, 0x8A, 0x1A));
        foreach (var (bv, bb, text) in belegt)
        {
            double oben = Math.Max(0, Y(bv)), unten = Math.Min(hoehe, Y(bb));
            if (unten <= oben) continue;
            bool ganz = text.StartsWith(HauptFenster.GanztaegigVorsatz, StringComparison.Ordinal);
            var block = new Border { Width = Breite - 38, Height = unten - oben, Background = ganz ? Gestreift() : belegtPinsel, Opacity = ganz ? 0.6 : 0.45,
                                     CornerRadius = new CornerRadius(3),
                                     ToolTip = ganz ? "Ganztägig (ohne Uhrzeit): " + text[HauptFenster.GanztaegigVorsatz.Length..]
                                                    : $"{Zeittext.Format(bv)} – {Zeittext.Format(bb)}  {text}".Trim() };
            Canvas.SetLeft(block, 38); Canvas.SetTop(block, oben);
            _flaeche.Children.Add(block);
        }

        // ---- der Balken ------------------------------------------------------
        var akzent = Rahmenfarben.Pinsel("Akzent") ?? Brushes.DodgerBlue;
        _balken = new Border { Width = Breite - 52, CornerRadius = new CornerRadius(4), Background = akzent, Opacity = 0.9,
                               BorderThickness = new Thickness(0, 3, 0, 3), BorderBrush = Brushes.White, IsHitTestVisible = false };
        Canvas.SetLeft(_balken, 46);
        _flaeche.Children.Add(_balken);

        _flaeche.MouseLeftButtonDown += Druecken;
        _flaeche.MouseMove += Bewegen;
        _flaeche.MouseLeftButtonUp += (_, _) => { _zug = Zug.Keiner; _flaeche.ReleaseMouseCapture(); };

        // ---- Knöpfe ------------------------------------------------------------
        // Wunsch 06.12.2026: kein "Abbrechen" (Esc genügt), dafür schmal
        var ok = new Button { Content = "Übernehmen", Style = knopfStil, IsDefault = true, Margin = new Thickness(0, 8, 0, 0) };
        var ohne = new Button { Content = "Ohne Uhrzeit", Style = knopfStil, Margin = new Thickness(0, 6, 0, 0),
                                ToolTip = "Uhrzeit aus „Zeit“ herausnehmen (der übrige Text bleibt)" };
        Knoepfe.Haupt(ok); Knoepfe.Normal(ohne);
        ok.Click += (_, _) => Uebernehmen();
        ohne.Click += (_, _) => { Ergebnis = Zeittext.Entfernen(_textVorher); Schliessen(); };

        _flaeche.ToolTip = "Oben/unten ziehen = Beginn/Ende, Mitte ziehen = verschieben.\n" +
                           "Pfeil hoch/runter = Ende, mit Umschalt = Beginn. Esc = abbrechen.\n" +
                           "Doppelklick auf den Balken = übernehmen. Orange = an diesem Tag schon verplant.";

        var inhalt = new StackPanel { Margin = new Thickness(8, 8, 8, 10), Width = Breite + 4 };
        // Zeit in zwei Zeilen; bei breiten Schriften des Designs wird sie verkleinert statt abgeschnitten
        inhalt.Children.Add(new Viewbox { Child = _anzeige, StretchDirection = StretchDirection.DownOnly, MaxWidth = Breite + 4,
                                          Margin = new Thickness(0, 0, 0, 8) });
        inhalt.Children.Add(_flaeche);
        inhalt.Children.Add(ok);
        inhalt.Children.Add(ohne);
        Content = inhalt;

        // Tastatur: Pfeile verschieben das Ende (mit Umschalt den Beginn) um 15 Minuten
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { Ergebnis = null; Schliessen(); e.Handled = true; return; }
            if (e.Key is not (Key.Up or Key.Down)) return;
            var schritt = TimeSpan.FromMinutes(e.Key == Key.Up ? -Raster : Raster);
            if (Keyboard.Modifiers == ModifierKeys.Shift) Setzen(_von + schritt, _bis);
            else Setzen(_von, _bis + schritt);
            e.Handled = true;
        };
        Loaded += (_, _) => ok.Focus();
        // Wunsch 06.12.2026: Mauszeiger gleich auf den Balken setzen (Mitte), dann kann man sofort ziehen
        ContentRendered += (_, _) => Dispatcher.BeginInvoke(() =>
        {
            _offenSeit = Environment.TickCount64;
            // Schon wieder zu (z. B. sofort woanders hingeklickt)? Dann gibt es keinen Bildschirmpunkt mehr.
            if (!IsVisible || PresentationSource.FromVisual(_balken) == null) return;
            try
            {
                var mitte = _balken.PointToScreen(new Point(_balken.ActualWidth / 2, _balken.ActualHeight / 2));
                SetCursorPos((int)mitte.X, (int)mitte.Y);
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }, System.Windows.Threading.DispatcherPriority.ContextIdle);
        Zeichnen();
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool SetCursorPos(int x, int y);

    /// <summary>
    /// Rechts neben "ziel" stellen (Zelle im Plan, Feld im Terminfenster); passt es dort nicht auf den
    /// Bildschirm von "ziel", links daneben. Bleibt immer ganz auf diesem Bildschirm.
    /// </summary>
    public void NebenSetzen(FrameworkElement ziel)
    {
        try
        {
            var mittePixel = ziel.PointToScreen(new Point(ziel.ActualWidth / 2, ziel.ActualHeight / 2));
            Rect bereich = HauptFenster.ArbeitsbereichAn(mittePixel);
            var nachDip = PresentationSource.FromVisual(ziel)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
            bereich = new Rect(nachDip.Transform(bereich.TopLeft), nachDip.Transform(bereich.BottomRight));
            var zielLinks = nachDip.Transform(ziel.PointToScreen(new Point(0, 0)));
            var zielRechts = nachDip.Transform(ziel.PointToScreen(new Point(ziel.ActualWidth, ziel.ActualHeight)));
            WindowStartupLocation = WindowStartupLocation.Manual;
            Left = zielRechts.X + 6;
            Top = zielLinks.Y - 120;
            Loaded += (_, _) =>
            {
                double b = ActualWidth, h = ActualHeight;
                double links = zielRechts.X + 6;
                if (links + b > bereich.Right) links = zielLinks.X - b - 6;   // rechts kein Platz: links daneben
                Left = Math.Max(bereich.Left, Math.Min(links, bereich.Right - b));
                Top = Math.Max(bereich.Top, Math.Min(zielLinks.Y - 120, bereich.Bottom - h));
            };
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); WindowStartupLocation = WindowStartupLocation.CenterOwner; }
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    /// <summary>
    /// Größte freie Lücke zwischen den belegten Zeiten, zuerst in der Arbeitszeit 7–16 Uhr, sonst 6–17 Uhr.
    /// null = keine Lücke von mindestens 30 Minuten (dann Standard 7–16 Uhr).
    /// </summary>
    /// <summary>Orange Streifen für ganztägige Einträge (ohne Uhrzeit).</summary>
    internal static Brush Gestreift()
    {
        var orange = Color.FromRgb(0xE8, 0x8A, 0x1A);
        return new LinearGradientBrush
        {
            MappingMode = BrushMappingMode.Absolute, StartPoint = new Point(0, 0), EndPoint = new Point(8, 8), SpreadMethod = GradientSpreadMethod.Repeat,
            GradientStops = { new GradientStop(orange, 0), new GradientStop(orange, 0.5), new GradientStop(Colors.Transparent, 0.5), new GradientStop(Colors.Transparent, 1) },
        };
    }

    private static (TimeSpan Von, TimeSpan Bis)? GroessteLuecke(IReadOnlyList<(TimeSpan Von, TimeSpan Bis, string Text)> belegt)
    {
        // Ganztägige (ohne Uhrzeit) zählen hier nicht, sonst gäbe es nie eine Lücke
        belegt = belegt.Where(b => !b.Text.StartsWith(HauptFenster.GanztaegigVorsatz, StringComparison.Ordinal)).ToList();
        if (belegt.Count == 0) return null;
        foreach (var (anfang, ende) in new[] { (7, 16), (ErsteStunde, LetzteStunde) })
        {
            var start = TimeSpan.FromHours(anfang);
            (TimeSpan, TimeSpan)? beste = null;
            foreach (var (bv, bb, _) in belegt.OrderBy(b => b.Von).Append((TimeSpan.FromHours(ende), TimeSpan.FromHours(ende), "")))
            {
                var bis = bv < TimeSpan.FromHours(ende) ? bv : TimeSpan.FromHours(ende);
                if (bis - start >= TimeSpan.FromMinutes(30) && (beste == null || bis - start > beste.Value.Item2 - beste.Value.Item1))
                    beste = (start, bis);
                if (bb > start) start = bb;
            }
            if (beste != null) return beste;
        }
        return null;
    }

    // ---- Umrechnen Uhrzeit <-> Punkte ---------------------------------------
    private static double Y(TimeSpan t) => (t.TotalHours - ErsteStunde) * StundeHoehe;
    private static TimeSpan Zeit(double y)
    {
        double minuten = ErsteStunde * 60 + y / StundeHoehe * 60;
        return TimeSpan.FromMinutes(Math.Round(minuten / Raster) * Raster);
    }

    private void Setzen(TimeSpan von, TimeSpan bis)
    {
        var min = TimeSpan.FromHours(ErsteStunde); var max = TimeSpan.FromHours(LetzteStunde);
        var mindest = TimeSpan.FromMinutes(Raster);
        if (von < min) von = min;
        if (bis > max) bis = max;
        if (bis - von < mindest) { if (_zug == Zug.Oben) von = bis - mindest; else bis = von + mindest; }
        if (von < min) { von = min; bis = von + mindest; }
        if (bis > max) { bis = max; von = bis - mindest; }
        _von = von; _bis = bis;
        Zeichnen();
    }

    private void Zeichnen()
    {
        // Liegt eine getippte Zeit außerhalb 6–17 Uhr, wird nur der sichtbare Teil gezeichnet
        double oben = Math.Max(0, Y(_von)), unten = Math.Min(_flaeche.Height, Y(_bis));
        Canvas.SetTop(_balken, oben);
        _balken.Height = Math.Max(4, unten - oben);
        var dauer = _bis - _von;
        _anzeige.Text = $"{Zeittext.Format(_von)} – {Zeittext.Format(_bis)}\n{(int)dauer.TotalHours}:{dauer.Minutes:00} h";
    }

    private void Uebernehmen()
    {
        _flaeche.ReleaseMouseCapture();
        Ergebnis = Zeittext.Ersetzen(_textVorher, _von, _bis);
        Schliessen();
    }

    // Wunsch 06.12.2026: Klick irgendwo anders hin (Fenster verliert den Fokus) = übernehmen und schließen.
    // Darum ist der Balken nicht modal; das Ergebnis holt der Aufrufer bei Closed ab.
    private bool _fertig;
    private long _offenSeit = Environment.TickCount64;
    private void Schliessen()
    {
        if (_fertig) return;
        _fertig = true;
        Dispatcher.BeginInvoke(Close);   // nicht mitten im Ereignis schließen
    }

    protected override void OnDeactivated(EventArgs e)
    {
        base.OnDeactivated(e);
        if (_fertig || !IsLoaded) return;
        // Der Doppelklick, der den Balken geöffnet hat, holt manchmal das Planfenster kurz wieder nach vorn.
        // In der ersten halben Sekunde darum nicht übernehmen, sondern den Balken wieder nach vorn holen.
        if (Environment.TickCount64 - _offenSeit < 500) { Dispatcher.BeginInvoke(() => Activate()); return; }
        Uebernehmen();
    }

    // ---- Maus ---------------------------------------------------------------
    private void Druecken(object sender, MouseButtonEventArgs e)
    {
        double y = e.GetPosition(_flaeche).Y;
        double oben = Y(_von), unten = Y(_bis);
        // Wunsch 06.12.2026: Doppelklick auf den Balken = Übernehmen
        if (e.ClickCount == 2 && y >= oben - Griff && y <= unten + Griff) { e.Handled = true; Uebernehmen(); return; }
        if (Math.Abs(y - oben) <= Griff) _zug = Zug.Oben;
        else if (Math.Abs(y - unten) <= Griff) _zug = Zug.Unten;
        else if (y > oben && y < unten) _zug = Zug.Ganz;
        else
        {
            // Klick daneben: Balken mit gleicher Dauer dorthin (Beginn an der Klickstelle)
            var dauer = _bis - _von;
            var von = Zeit(y);
            _zug = Zug.Ganz;
            Setzen(von, von + dauer);
        }
        _zugStartY = y; _zugVon = _von; _zugBis = _bis;
        _flaeche.CaptureMouse();
        e.Handled = true;
    }

    private void Bewegen(object sender, MouseEventArgs e)
    {
        double y = e.GetPosition(_flaeche).Y;
        if (_zug == Zug.Keiner)
        {
            double oben = Y(_von), unten = Y(_bis);
            _flaeche.Cursor = Math.Abs(y - oben) <= Griff || Math.Abs(y - unten) <= Griff ? Cursors.SizeNS
                            : y > oben && y < unten ? Cursors.SizeAll : Cursors.Hand;
            return;
        }
        switch (_zug)
        {
            case Zug.Oben:  Setzen(Zeit(y), _bis); break;
            case Zug.Unten: Setzen(_von, Zeit(y)); break;
            case Zug.Ganz:
                var verschub = Zeit(Y(_zugVon) + (y - _zugStartY)) - _zugVon;
                var dauer = _zugBis - _zugVon;
                var von = _zugVon + verschub;
                if (von < TimeSpan.FromHours(ErsteStunde)) von = TimeSpan.FromHours(ErsteStunde);
                if (von + dauer > TimeSpan.FromHours(LetzteStunde)) von = TimeSpan.FromHours(LetzteStunde) - dauer;
                Setzen(von, von + dauer);
                break;
        }
    }
}
