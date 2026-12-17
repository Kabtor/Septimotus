// =====================================================================
//  HauptFenster.Wachhund.cs – merkt, wenn ein Fenster sich nicht mehr neu aufbaut (1.522)
// =====================================================================
//  Meldung Anwender 13.12.2026: Nach langem Offenlassen und Schmal-/Breit-
//  ziehen reagierte ein Fenster nicht mehr (My-Planer, KW, Listenmodus),
//  das Bild war nur gestreckt. Das Programm arbeitete im Hintergrund weiter,
//  nur der Fensteraufbau (Layout) stand. Im Protokoll stand nichts.
//
//  Der Wachhund vergleicht alle 3 Sekunden die Größe, die Windows dem Fenster
//  gibt, mit der Größe, die WPF zuletzt aufgebaut hat. Passen sie zweimal
//  hintereinander nicht zusammen (Maus nicht gedrückt, also nicht mitten im
//  Ziehen), hängt der Aufbau:
//    1. alles Wichtige in fehler.log schreiben (Größen, Ansicht, Merker des
//       My-Planers, letzte Meldungen),
//    2. neu messen lassen,
//    3. hilft das nicht, den Inhalt einmal neu einhängen,
//    4. hilft auch das nicht, anbieten, ein neues Fenster zu öffnen.
//  Außerdem kommt jede Größenänderung (nach dem Ziehen) ins Messprotokoll.
//  VBA-Vergleich: ein Application.OnTime, das alle 3 Sekunden prüft, ob
//  ScreenUpdating hängen geblieben ist, und es notfalls wieder einschaltet.
// =====================================================================

using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private DispatcherTimer? _wachhund;
    private DispatcherTimer? _groesseMerken;
    private int _wachhundTreffer;          // wie oft hintereinander die Größen nicht passten
    private int _wachhundStufe;            // 0 = alles gut, 1 = neu gemessen, 2 = Inhalt neu eingehängt, 3 = gefragt
    private DateTime _letzterAufbau = DateTime.Now;

    /// <summary>Beim Öffnen des Fensters einschalten (HauptFenster.xaml.cs, Loaded).</summary>
    private void WachhundEinrichten()
    {
        if (_wachhund != null) return;
        LayoutUpdated += (_, _) => _letzterAufbau = DateTime.Now;   // nur eine Uhrzeit merken, kostet nichts

        // Priorität Normal: läuft auch dann, wenn Arbeiten mit niedrigerer Priorität (Hintergrund) feststecken
        _wachhund = new DispatcherTimer(DispatcherPriority.Normal) { Interval = TimeSpan.FromSeconds(3) };
        _wachhund.Tick += (_, _) => WachhundPruefen();
        _wachhund.Start();
        Closed += (_, _) => { _wachhund?.Stop(); _groesseMerken?.Stop(); };

        // Größenänderung ins Messprotokoll, erst wenn 0,8 s nichts mehr passiert (nicht bei jedem Pixel)
        _groesseMerken = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(800) };
        _groesseMerken.Tick += (_, _) =>
        {
            _groesseMerken!.Stop();
            Leistungsprotokoll.Notiz($"Fenster {Nummer}: Größe {ActualWidth:0} x {ActualHeight:0}, {WindowState}, Ansicht {_sicht ?? "Liste"}");
        };
        SizeChanged += (_, _) => { _groesseMerken.Stop(); _groesseMerken.Start(); };
        StateChanged += (_, _) => { _groesseMerken.Stop(); _groesseMerken.Start(); };
    }

    /// <summary>Größe laut Windows (in WPF-Einheiten) gegen die zuletzt aufgebaute Größe.</summary>
    private void WachhundPruefen()
    {
        try
        {
            if (!IsLoaded || !IsVisible || WindowState == WindowState.Minimized) { _wachhundTreffer = 0; return; }
            if (Mouse.LeftButton == MouseButtonState.Pressed) return;   // mitten im Ziehen: nicht urteilen
            var (breite, hoehe) = WindowsGroesse();
            if (breite <= 0 || hoehe <= 0) return;
            bool passt = Math.Abs(breite - ActualWidth) < 16 && Math.Abs(hoehe - ActualHeight) < 16;
            if (passt)
            {
                if (_wachhundStufe > 0)
                    Leistungsprotokoll.Notiz($"Wachhund: Fenster {Nummer} baut sich wieder richtig auf (nach Stufe {_wachhundStufe})");
                _wachhundTreffer = 0;
                _wachhundStufe = 0;
                return;
            }
            if (++_wachhundTreffer < 2) return;   // einmal kann beim Maximieren vorkommen
            if (_wachhundStufe >= 3) return;      // schon gefragt: nicht alle 6 Sekunden wieder ins Protokoll

            _wachhundTreffer = 0;
            _wachhundStufe++;
            Fehlerprotokoll.Schreiben($"Wachhund Stufe {_wachhundStufe}",
                new InvalidOperationException(WachhundBericht(breite, hoehe)));
            if (_wachhundStufe == 1)
            {
                NeuMessen((DependencyObject)Content);   // HauptFenster.Leiste.cs
                InvalidateMeasure();
                UpdateLayout();
            }
            else if (_wachhundStufe == 2)
            {
                // Inhalt aus- und wieder einhängen: WPF baut dann alles von vorne auf
                var inhalt = Content;
                Content = null;
                Content = inhalt;
                UpdateLayout();
            }
            else if (_wachhundStufe == 3)
            {
                var antwort = Meldung.Show(
                    "Dieses Fenster baut sich nicht mehr richtig auf (Knöpfe und Ansichten reagieren nicht).\n\n" +
                    "Ein neues Fenster an derselben Stelle öffnen? Dieses kannst du danach schließen.\n\n" +
                    "Die Einzelheiten stehen in " + Fehlerprotokoll.Datei + ". Bitte schick die Datei an den Entwickler.",
                    "Wochenplaner", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (antwort == MessageBoxResult.Yes) NeuesFensterOeffnen(gleicheStelle: true);
            }
        }
        catch (Exception fehler)
        {
            // Genau dieser Fehler ist die gesuchte Ursache, wenn das Neu-Messen scheitert
            Fehlerprotokoll.Schreiben($"Wachhund Stufe {_wachhundStufe}: Neuaufbau gescheitert", fehler);
        }
    }

    /// <summary>Äußere Fenstergröße laut Windows, umgerechnet in WPF-Einheiten (Bildschirm-Skalierung).</summary>
    private (double Breite, double Hoehe) WindowsGroesse()
    {
        var hwnd = new WindowInteropHelper(this).Handle;
        if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out var r)) return (0, 0);   // HauptFenster.Bildschirm.cs
        var dpi = VisualTreeHelper.GetDpi(this);
        return ((r.Rechts - r.Links) / dpi.DpiScaleX, (r.Unten - r.Oben) / dpi.DpiScaleY);
    }

    /// <summary>Alles, was beim Finden der Ursache hilft, als Text für fehler.log.</summary>
    private string WachhundBericht(double breite, double hoehe)
    {
        var letzte = _meldungen.Skip(Math.Max(0, _meldungen.Count - 5)).Select(m => $"{m.Zeit:HH:mm:ss} {m.Text}");
        return $"Fenster {Nummer} baut sich nicht neu auf. Windows: {breite:0} x {hoehe:0}, WPF: {ActualWidth:0} x {ActualHeight:0}, " +
               $"{WindowState}, Ansicht {_sicht ?? "Liste"}, letzter Aufbau vor {(DateTime.Now - _letzterAufbau).TotalSeconds:0} s." +
               (_sicht == "MyPlaner" && _myPlaner != null ? $"\nMy-Planer: {_myPlaner.Zustand()}" : "") +
               "\nLetzte Meldungen:\n  " + string.Join("\n  ", letzte);
    }
}
