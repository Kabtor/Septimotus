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
        // Muss vor dem ersten Fenster passieren, sonst merkt sich die Taskleiste die alte Gruppe.
        // VBA-Vergleich: wie ein "Declare Function ... Lib "shell32"" – wir rufen Windows direkt auf.
        try { SetCurrentProcessExplicitAppUserModelID(TaskleistenKennung); }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Kennung", f); }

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

    /// <summary>Programmstart: Hauptfenster zeigen, dann die gemerkten Zusatzfenster.</summary>
    private void Start(object sender, StartupEventArgs e)
    {
        // Läuft der Planer schon? Dann holt EinmalStarten.cs ihn nach vorne, und wir hören auf.
        if (!EinmalStarten.IstErster())
        {
            Shutdown();
            return;
        }

        // 1.265: Noch keine Datenbank eingerichtet? Dann erst das Startfenster (Oberflaeche/StartFenster.cs).
        // Solange es offen ist, darf das Schließen nicht das Programm beenden (es wäre sonst das "Hauptfenster").
        ShutdownMode = ShutdownMode.OnExplicitShutdown;
        if (!StartFenster.BeiBedarfZeigen())
        {
            Shutdown();
            return;
        }

        // 1.346: Startbild gleich zeigen, es läuft nebenher und zeigt die Startschritte (Oberflaeche/Startbild.cs)
        Startbild.Zeigen();
        var haupt = new HauptFenster();
        haupt.ContentRendered += (_, _) => Startbild.Schliessen();
        MainWindow = haupt;
        ShutdownMode = ShutdownMode.OnMainWindowClose;
        haupt.Show();
        haupt.PluginsStarten();   // Plugins laden und starten (Oberflaeche/HauptFenster.Erweiterungen.cs)
        Startbild.MarkeMerken(DesignPakete.LogoVonPlugin);   // Logo fürs nächste Startbild (ohne Plugin: Septimotus)
        haupt.GemerkteFensterOeffnen();   // Oberflaeche/HauptFenster.Fenster.cs
        haupt.UpdatePruefen();   // neue Version? nur mit Rückfrage (Oberflaeche/HauptFenster.Aktualisierung.cs)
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
