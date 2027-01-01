// =====================================================================
//  App.xaml.cs – Code zur App.xaml
// =====================================================================
//  Fängt Fehler ab, die sonst niemand abfängt, und zeigt sie an, statt
//  dass das Programm kommentarlos verschwindet.
//  VBA-Vergleich: wie "On Error GoTo Fehler" ganz oben, mit MsgBox
//  Err.Description im Fehlerteil.
// =====================================================================

using System.Windows;
using System.Windows.Threading;
using Wochenplaner.Oberflaeche;
using Wochenplaner.Daten;

namespace Wochenplaner;

// "partial" heißt: Ein Teil dieser Klasse steht in App.xaml, der andere hier.
public partial class App : Application
{
    /// <summary>Das Programmsymbol (Bilder/wochenplaner.ico), für alle Fenster.</summary>
    /// (Erst beim ersten Fenster geladen: "pack://"-Adressen gehen erst, wenn die App läuft.)
    private static readonly Lazy<System.Windows.Media.ImageSource?> Symbol = new(LadeSymbol);

    /// <summary>
    /// Eigene Kennung für die Taskleiste. Ohne sie zählt Windows den Planer manchmal zu
    /// "dotnet.exe" und zeigt dann dessen leeres Symbol. Die Verknüpfung aus dem Setup
    /// trägt dieselbe Kennung (Installer/Septimotus.iss, AppUserModelID).
    /// </summary>
    public const string TaskleistenKennung = "Septimotus.Planer";

    [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern int SetCurrentProcessExplicitAppUserModelID(string kennung);

    public App()
    {
        VerbindungenNachAufwachenVerwerfen();   // 1.471
        // 1.619: Fehler in einem Hintergrund-Faden (Timer, Thread) beendet .NET ohne jede Meldung,
        // DispatcherUnhandledException sieht ihn nicht. Aufhalten kann man das nicht mehr, aber
        // wenigstens steht dann in fehler.log, woran es lag (statt „beendet sich einfach“).
        // VBA-Vergleich: ein Fehler in einer Application.OnTime-Prozedur ohne eigenes On Error.
        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
            Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Absturz im Hintergrund (Programm wurde beendet)",
                e.ExceptionObject as Exception ?? new Exception(e.ExceptionObject?.ToString()), vonHand: true);
        // Muss vor dem ersten Fenster passieren, sonst merkt sich die Taskleiste die alte Gruppe.
        // VBA-Vergleich: wie ein "Declare Function ... Lib "shell32"" – wir rufen Windows direkt auf.
        // 1.769: Hatte der letzte Start ein Logo aus einem Plugin, gleich die eigene Kennung dafür (Oberflaeche/Taskleiste.cs)
        try { SetCurrentProcessExplicitAppUserModelID(Startbild.GemerkteMarke() != null ? Taskleiste.MarkenKennung : TaskleistenKennung); }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Kennung", f); }

        // 1.723 (Bericht Bedienbarkeit, Punkt 20): Namen für Bildschirmleser zentral (Oberflaeche/Vorlesen.cs)
        Wochenplaner.Oberflaeche.Vorlesen.Einrichten();
        // 1.764: Kopieren aus Tabellen nur als Text (Excel verweigerte sonst das Einfügen, Oberflaeche/TabellenKopieren.cs)
        Wochenplaner.Oberflaeche.TabellenKopieren.Einrichten();

        // 1.778 (Anwender 29.12.2026: „im Störung erfassen öffnet F1 keine Hilfe“): F1 in JEDEM Fenster öffnet die Hilfe
        // (das Hauptfenster hat sein eigenes F1, die Hilfe selbst braucht keins).
        EventManager.RegisterClassHandler(typeof(Window), UIElement.PreviewKeyDownEvent,
            new System.Windows.Input.KeyEventHandler((fenster, e) =>
            {
                if (e.Key != System.Windows.Input.Key.F1 || System.Windows.Input.Keyboard.Modifiers != System.Windows.Input.ModifierKeys.None) return;
                if (fenster is not Window w || w is HauptFenster || w is HilfeFenster) return;
                if (Current?.Windows.OfType<HauptFenster>().FirstOrDefault() is not { } haupt) return;
                e.Handled = true;
                try { haupt.HilfeAusFenster(w); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Hilfe (F1) aus einem Fenster", f); }
            }));

        // Jedes Fenster (Hauptfenster, Serie, Link, Meldungen ...) bekommt beim Öffnen unser
        // Symbol. Sonst zeigt Windows das .NET-Logo, weil das Programm über "dotnet" läuft.
        // RegisterClassHandler = "bei JEDEM Fenster, das geladen wird, das hier ausführen".
        EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent,
            new RoutedEventHandler((fenster, _) =>
            {
                if (fenster is not Window w) return;
                if (w.Icon == null && Symbol.Value is { } symbol) w.Icon = symbol;
                // 1.403: Symbol, Name und Kennung auch fest am Fenster für die Taskleisten-Gruppe
                // (Oberflaeche/Taskleiste.cs). Die Kennung allein reichte nicht: dann zeigte Windows
                // ein leeres Fenster-Symbol, weil es keine passende Verknüpfung fand.
                Taskleiste.Festlegen(w, TaskleistenKennung);
            }));
    }

    /// <summary>
    /// 1.471 (Anwender 07.12.2026): Nach dem Aufwachen aus dem Ruhezustand brauchte der Planer mit Azure
    /// etwa 1,5 Minuten, bis er wieder speichern konnte. Grund: Die Verbindungen, die er sich für später
    /// aufgehoben hatte (Verbindungs-Pool), sind nach dem Schlafen tot. Jede wurde erst nach einer
    /// Wartezeit von Windows als kaputt erkannt (~20 s), erst dann baute er eine neue auf.
    /// Jetzt wirft er beim Aufwachen und wenn sich das Netz ändert (WLAN, VPN, Kabel) alle aufgehobenen
    /// Verbindungen weg; die nächste Abfrage baut gleich eine frische auf.
    /// Was bleibt: Windows braucht nach dem Aufwachen selbst ein paar Sekunden, bis das Netz wieder da ist.
    /// VBA-Vergleich: nach dem Aufwachen "Set cn = Nothing" und neu öffnen, statt die alte Verbindung zu benutzen.
    /// </summary>
    private static void VerbindungenNachAufwachenVerwerfen()
    {
        static void Verwerfen(string grund)
        {
            try
            {
                Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
                Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();   // auch Dateien auf dem Netzlaufwerk
                Leistungsprotokoll.Notiz("Verbindungen verworfen: " + grund);
            }
            catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Verbindungen verwerfen", f); }
        }
        Microsoft.Win32.SystemEvents.PowerModeChanged += (_, e) =>
        {
            if (e.Mode == Microsoft.Win32.PowerModes.Resume)
            {
                Verwerfen("aufgewacht");
                Wochenplaner.Oberflaeche.OutlookOrdnerMerker.AufgewachtMerken();   // 1.801: Outlook erst 3 Minuten später selbst starten
            }
        };
        System.Net.NetworkInformation.NetworkChange.NetworkAddressChanged += (_, _) => Verwerfen("Netz geändert");
    }

    /// <summary>Programmstart: Hauptfenster zeigen, dann die gemerkten Zusatzfenster.</summary>
    private void Start(object sender, StartupEventArgs e)
    {
        // Läuft der Planer schon? Dann holt EinmalStarten.cs ihn nach vorne, und wir hören auf.
        // 1.709: Start über einen Link „septimotus://eintrag/…“ (Daten/PlanerLink.cs)
        string? link = e.Args.FirstOrDefault(a => PlanerLink.Lesen(a, out _, out _));
        if (!EinmalStarten.IstErster(link))
        {
            Shutdown();
            return;
        }

        // 1.265: Noch keine Datenbank eingerichtet? Dann erst das Startfenster (Oberflaeche/StartFenster.cs).
        // Solange es offen ist, darf das Schließen nicht das Programm beenden (es wäre sonst das "Hauptfenster").
        ShutdownMode = ShutdownMode.OnExplicitShutdown;
        Daten.Testmodus.BeimStartPruefen();   // 1.671: Strg + X › Testmodus hat den Neustart vorgemerkt
        if (!Daten.Testmodus.Aktiv && !StartFenster.BeiBedarfZeigen())
        {
            Shutdown();
            return;
        }

        // 1.346: Startbild gleich zeigen, es läuft nebenher und zeigt die Startschritte (Oberflaeche/Startbild.cs)
        Startbild.Zeigen();
        var haupt = new HauptFenster();
        haupt.ContentRendered += (_, _) => Startbild.Schliessen();
        MainWindow = haupt;
        FensterGemeinsam.Anmelden(haupt);   // 1.634: Hauptfenster ablegen nimmt alle Planer-Fenster mit
        ShutdownMode = ShutdownMode.OnMainWindowClose;
        haupt.Show();
        haupt.PluginsStarten();   // Plugins laden und starten (Oberflaeche/HauptFenster.Erweiterungen.cs)
        Taskleiste.MarkeSetzen(DesignPakete.LogoVonPlugin);   // 1.768: Symbol aus dem Plugin-Logo (auch für offene Fenster)
        Startbild.MarkeMerken(DesignPakete.LogoVonPlugin);   // Logo fürs nächste Startbild (ohne Plugin: Septimotus)
        haupt.GemerkteFensterOeffnen();   // Oberflaeche/HauptFenster.Fenster.cs
        haupt.UpdatePruefen();   // neue Version? automatisch oder mit Rückfrage (Oberflaeche/HauptFenster.Aktualisierung.cs)
        // 1.620: fertig geladenes Update beim Beenden einspielen, aber nicht, wenn Windows gerade herunterfährt
        SessionEnding += (_, _) => Wochenplaner.Daten.Aktualisierung.WindowsEndet = true;
        Exit += (_, _) => Wochenplaner.Daten.Aktualisierung.BeimBeendenEinspielen();
        PlanerLink.Registrieren();   // 1.709: Links in Mails öffnen diesen Planer
        EinmalStarten.LinkAngekommen = l => haupt.LinkOeffnen(l);
        if (link != null) haupt.Dispatcher.BeginInvoke(() => haupt.LinkOeffnen(link), System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        EinmalStarten.AufKlingelHoeren(this);   // ab jetzt: zweiter Start holt dieses Fenster nach vorne
    }

    private static System.Windows.Media.ImageSource? LadeSymbol()
    {
        try
        {
            return System.Windows.Media.Imaging.BitmapFrame.Create(
                new Uri("pack://application:,,,/Bilder/wochenplaner.ico", UriKind.Absolute));
        }
        catch { return null; }   // ohne Symbol geht es auch
    }

    private void UnerwarteterFehler(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        Startbild.Schliessen();   // sonst läge es über der Fehlermeldung
        // 1.184: mit Stapel (Stack Trace) ins Fehlerprotokoll, damit man die Stelle findet
        Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Unerwarteter Fehler", e.Exception);
        Meldung.Show(
            "Es ist ein unerwarteter Fehler aufgetreten:\n\n" + e.Exception.Message +
            "\n\nDetails für die Fehlersuche:\n" + e.Exception.GetType().Name +
            "\nGenaueres steht in " + Wochenplaner.Daten.Fehlerprotokoll.Datei,
            "Wochenplaner – Fehler", MessageBoxButton.OK, MessageBoxImage.Error);

        // true = Fehler gilt als behandelt, das Programm läuft weiter
        e.Handled = true;
    }
}
