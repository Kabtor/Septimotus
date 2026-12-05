// =====================================================================
//  HauptFenster.AutoRollen.cs – Mausrad-Klick: in alle Richtungen rollen
// =====================================================================
//  Wunsch (01.12.2026): Kollegen vermissen aus Excel und dem Browser
//  den Klick mit dem Mausrad. Danach erscheint ein Steuerkreuz, und der
//  Plan rollt in die Richtung, in die man die Maus vom Kreuz wegbewegt.
//  Je weiter weg, desto schneller.
//
//  Zwei Arten wie im Browser:
//    - Rad kurz klicken und loslassen: Rollen bleibt an, bis man irgendwo
//      klickt (auch nochmal mit dem Rad) oder Esc drückt.
//    - Rad gedrückt halten und ziehen: rollt, solange das Rad gedrückt ist.
//
//  Strg + Rad-Klick bleibt wie bisher "Zoom 100 %" (HauptFenster.Touch.cs),
//  das Fenster fängt ihn vorher ab.
//  1.197 (Wunsch): auch in den Sichten (beta), dort rollt die Sicht.
//  1.201: auch im Auftragspool (AutoRollenAn), dazu seitlich kippen (SeitlichRollenAn).
//
//  VBA-Vergleich: wie ActiveWindow.SmallScroll in einer Schleife mit
//  Application.OnTime, gesteuert von der Mausposition.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private DispatcherTimer? _rollTakt;
    private Point _rollStart;                 // wo das Steuerkreuz steht (im Plan)
    private DateTime _rollBeginn;
    private bool _rollBewegt;                 // seit dem Drücken weiter als die Ruhezone bewegt?
    private Popup? _rollKreuz;
    private FrameworkElement _rollFlaeche = null!;   // Plan oder Sicht-Ebene (1.197)
    private ScrollViewer? _rollScroller;             // deren Bildlauf

    private const double RollRuhezone = 14;   // so weit um das Kreuz passiert nichts (Pixel)
    private const double RollTempo = 0.22;    // Pixel je Takt und Pixel Abstand
    private const double RollHoechstens = 90; // schneller nicht (Pixel je Takt)

    private ScrollViewer? _rollZielRoller;
    private double _rollZielX, _rollZielY;
    private DateTime _rollNotiz;

    private bool RolltGerade => _rollTakt?.IsEnabled == true;

    /// <summary>Beim Start einmal aufrufen (HauptFenster.xaml.cs).</summary>
    private void AutoRollenEinrichten()
    {
        // 1.197: am Fenster statt am Plan, damit es auch über der Sicht-Ebene geht
        AutoRollenAn(this, e =>
        {
            // Über welcher Fläche steht die Maus? Die Sicht liegt über dem Plan, also zuerst sie.
            if (_sichtEbene is { IsVisible: true } ebene && Drueber(ebene, e))
                return (ebene, _sichtRoller ?? SucheKind<ScrollViewer>(ebene));
            if (_sichtEbene is not { IsVisible: true } && Drueber(Plan, e))
                return (Plan, _planScroller ??= SucheKind<ScrollViewer>(Plan));
            return (null, null);
        });
    }

    /// <summary>Ist die Maus über dieser Fläche?</summary>
    private static bool Drueber(FrameworkElement f, MouseEventArgs e)
    {
        var p = e.GetPosition(f);
        return p.X >= 0 && p.Y >= 0 && p.X <= f.ActualWidth && p.Y <= f.ActualHeight;
    }

    /// <summary>
    /// Rad-Klick-Rollen für ein Fenster einrichten. wo = welche Fläche (und deren Bildlauf) unter der Maus
    /// liegt, (null, null) = hier nicht. 1.201: auch für das Pool-Fenster.
    /// </summary>
    private void AutoRollenAn(Window fenster, Func<MouseButtonEventArgs, (FrameworkElement? Flaeche, ScrollViewer? Roller)> wo)
    {
        fenster.PreviewMouseDown += (_, e) =>
        {
            if (RolltGerade)
            {
                // Jeder Klick beendet das Rollen und tut sonst nichts (wie im Browser)
                RollenBeenden();
                e.Handled = true;
                return;
            }
            if (e.ChangedButton != MouseButton.Middle || Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            var (flaeche, roller) = wo(e);
            if (flaeche == null || roller == null) return;
            RollenStarten(flaeche, roller, e.GetPosition(flaeche));
            e.Handled = true;
        };
        fenster.PreviewMouseUp += (_, e) =>
        {
            if (e.ChangedButton != MouseButton.Middle || !RolltGerade) return;
            // Gedrückt gehalten und gezogen: beim Loslassen aufhören. Nur kurz geklickt: weiterrollen.
            if (_rollBewegt || (DateTime.Now - _rollBeginn).TotalMilliseconds > 400) RollenBeenden();
            e.Handled = true;
        };
        fenster.PreviewKeyDown += (_, e) =>
        {
            if (RolltGerade && e.Key == Key.Escape) { RollenBeenden(); e.Handled = true; }
        };
        fenster.LostMouseCapture += (_, _) => { if (RolltGerade && _rollFlaeche?.IsMouseCaptured != true) RollenBeenden(); };
        fenster.Deactivated += (_, _) => { if (RolltGerade) RollenBeenden(); };
    }

    /// <summary>
    /// 1.201: Mausrad seitlich kippen auch in anderen Fenstern (WPF kennt die Nachricht nicht,
    /// darum direkt beim Windows-Fenster abhören, wie im Hauptfenster). roller() = was rollen soll.
    /// </summary>
    private static void SeitlichRollenAn(Window fenster, Func<ScrollViewer?> roller)
    {
        fenster.SourceInitialized += (_, _) =>
        {
            if (PresentationSource.FromVisual(fenster) is not System.Windows.Interop.HwndSource quelle) return;
            quelle.AddHook((IntPtr hwnd, int nachricht, IntPtr wParam, IntPtr lParam, ref bool erledigt) =>
            {
                if (nachricht != 0x020E || roller() is not { } sv) return IntPtr.Zero;   // 0x020E = WM_MOUSEHWHEEL
                int weite = (short)((wParam.ToInt64() >> 16) & 0xFFFF);   // 120 = eine Raste, positiv = nach rechts
                sv.ScrollToHorizontalOffset(sv.HorizontalOffset + weite / 2.0);
                erledigt = true;
                return (IntPtr)1;
            });
        };
    }

    private void RollenStarten(FrameworkElement flaeche, ScrollViewer roller, Point stelle)
    {
        _rollFlaeche = flaeche;
        _rollScroller = roller;
        _rollStart = stelle;
        _rollBeginn = DateTime.Now;
        _rollBewegt = false;
        _rollZielRoller = null;

        _rollKreuz ??= new Popup
        {
            AllowsTransparency = true, Placement = PlacementMode.Relative,
            IsHitTestVisible = false, Child = Steuerkreuz()
        };
        _rollKreuz.PlacementTarget = flaeche;
        _rollKreuz.HorizontalOffset = stelle.X - 16;
        _rollKreuz.VerticalOffset = stelle.Y - 16;
        _rollKreuz.IsOpen = true;

        flaeche.CaptureMouse();   // Bewegungen auch außerhalb mitbekommen
        flaeche.Cursor = Cursors.ScrollAll;
        _rollTakt ??= new DispatcherTimer(DispatcherPriority.Render) { Interval = TimeSpan.FromMilliseconds(15) };
        _rollTakt.Tick -= RollTakt;
        _rollTakt.Tick += RollTakt;
        _rollTakt.Start();
    }

    private void RollenBeenden()
    {
        _rollTakt?.Stop();
        if (_rollKreuz != null) _rollKreuz.IsOpen = false;
        if (_rollFlaeche == null) return;
        _rollFlaeche.ClearValue(CursorProperty);
        if (_rollFlaeche.IsMouseCaptured) _rollFlaeche.ReleaseMouseCapture();
    }

    /// <summary>Alle 15 ms: je nach Abstand der Maus zum Kreuz rollen.</summary>
    private void RollTakt(object? sender, EventArgs e)
    {
        if (!_rollFlaeche.IsVisible) { RollenBeenden(); return; }
        // 1.339 (Anwender 05.12.2026): Im My-Planer den Bildlauf bei jedem Takt neu holen. Vorher wurde
        // beim Start der erste ScrollViewer der Sicht genommen - in der Planungsansicht ist das die
        // Kopfzeile (Tage/Stunden): seitlich ging es, abwärts nie, und nach dem Nachladen einer Woche
        // (Kopfzeile neu gebaut) hörte es auf. Baut die Sicht gerade neu (kein Bildlauf), Takt auslassen.
        var sv = _sicht == "MyPlaner" && _rollFlaeche == _sichtEbene ? _myPlaner?.Roller : _rollScroller;
        if (sv == null) { if (_sicht == "MyPlaner") return; RollenBeenden(); return; }
        var jetzt = Mouse.GetPosition(_rollFlaeche);
        double dx = jetzt.X - _rollStart.X, dy = jetzt.Y - _rollStart.Y;
        static double Schritt(double d)
        {
            double weg = Math.Abs(d) - RollRuhezone;
            return weg <= 0 ? 0 : Math.Sign(d) * Math.Min(RollHoechstens, weg * RollTempo);
        }
        double sx = Schritt(dx), sy = Schritt(dy);
        if (sx != 0 || sy != 0) _rollBewegt = true;
        // 1.339: Wunschstelle selbst mit Kommastellen mitzählen. Langsam sind es nur Bruchteile eines
        // Pixels je Takt, die der Bildlauf beim Runden verschluckt. Nur neu übernehmen, wenn der Bildlauf
        // gewechselt hat oder die Ansicht von außen woanders hinsprang (neu gebaut, Woche nachgeladen).
        // VBA-Vergleich: eine Double-Variable mitführen statt jedes Mal ActiveWindow.ScrollRow zu lesen.
        if (sv != _rollZielRoller || Math.Abs(sv.HorizontalOffset - _rollZielX) > 2 + 3 * Math.Abs(sx)) _rollZielX = sv.HorizontalOffset;
        if (sv != _rollZielRoller || Math.Abs(sv.VerticalOffset - _rollZielY) > 2 + 3 * Math.Abs(sy)) _rollZielY = sv.VerticalOffset;
        _rollZielRoller = sv;
        if (sy != 0)
        {
            _rollZielY = Math.Clamp(_rollZielY + sy, 0, Math.Max(0, sv.ScrollableHeight));
            sv.ScrollToVerticalOffset(_rollZielY);
        }
        if (sx != 0)
        {
            _rollZielX = Math.Clamp(_rollZielX + sx, 0, Math.Max(0, sv.ScrollableWidth));
            sv.ScrollToHorizontalOffset(_rollZielX);
        }
        if (DateTime.Now - _rollNotiz > TimeSpan.FromSeconds(1))
        {
            _rollNotiz = DateTime.Now;   // nur mit eingeschaltetem Messprotokoll, zur Fehlersuche
            Leistungsprotokoll.Notiz($"Mausrad-Rollen {_sicht ?? "Plan"}: Schritt {sx:0.0}/{sy:0.0}, waagrecht {sv.HorizontalOffset:0}/{sv.ScrollableWidth:0}, senkrecht {sv.VerticalOffset:0}/{sv.ScrollableHeight:0}");
        }

        // Mauszeiger zeigt die Richtung (wie im Browser)
        _rollFlaeche.Cursor = (sx, sy) switch
        {
            (0, 0) => Cursors.ScrollAll,
            (0, < 0) => Cursors.ScrollN, (0, > 0) => Cursors.ScrollS,
            (< 0, 0) => Cursors.ScrollW, (> 0, 0) => Cursors.ScrollE,
            (< 0, < 0) => Cursors.ScrollNW, (> 0, < 0) => Cursors.ScrollNE,
            (< 0, > 0) => Cursors.ScrollSW, _ => Cursors.ScrollSE
        };
    }

    /// <summary>Das Steuerkreuz: runder Knopf mit vier Pfeilen und einem Punkt in der Mitte.</summary>
    private static FrameworkElement Steuerkreuz()
    {
        var grau = new SolidColorBrush(Color.FromRgb(0x40, 0x40, 0x40));
        var g = new Grid { Width = 32, Height = 32 };
        g.Children.Add(new Ellipse { Fill = new SolidColorBrush(Color.FromArgb(0xE6, 0xFF, 0xFF, 0xFF)), Stroke = grau, StrokeThickness = 1 });
        g.Children.Add(new Ellipse { Width = 4, Height = 4, Fill = grau });
        TextBlock Pfeil(string zeichen, HorizontalAlignment h, VerticalAlignment v) =>
            new() { Text = zeichen, FontSize = 8, Foreground = grau, HorizontalAlignment = h, VerticalAlignment = v, Margin = new Thickness(3, 1, 3, 1) };
        g.Children.Add(Pfeil("▲", HorizontalAlignment.Center, VerticalAlignment.Top));
        g.Children.Add(Pfeil("▼", HorizontalAlignment.Center, VerticalAlignment.Bottom));
        g.Children.Add(Pfeil("◀", HorizontalAlignment.Left, VerticalAlignment.Center));
        g.Children.Add(Pfeil("▶", HorizontalAlignment.Right, VerticalAlignment.Center));
        return g;
    }
}
