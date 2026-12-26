// =====================================================================
//  EinmalStarten.cs – der Planer läuft nur einmal
// =====================================================================
//  Startet man den Planer (z. B. über die Verknüpfung), obwohl er schon
//  offen ist, startet KEIN zweiter Planer. Stattdessen kommt der offene
//  nach vorne (auch wenn er minimiert war), und der neue Start beendet
//  sich sofort wieder.
//
//  Warum: Zwei Planer nebeneinander wissen nichts voneinander. Jeder
//  schreibt seine Ansicht (Haken, Spaltenbreiten ...) in dieselbe Datei
//  planer.ansicht.json, der letzte gewinnt. Für eine zweite Ansicht gibt
//  es im Planer "+ Fenster" (Strg + N), diese Fenster gehören zusammen.
//
//  Technik:
//    * Mutex = ein Name, den Windows nur EINEM Programm gleichzeitig
//      gibt. Wer ihn bekommt, ist der erste Planer.
//    * EventWaitHandle = eine "Klingel" mit Namen. Der zweite Start
//      drückt sie, der erste hört sie und holt sein Fenster nach vorne.
//    * Der Name enthält den Programmordner. Zwei getrennte Installationen
//      (z. B. Test und echt) dürfen also gleichzeitig laufen.
//    * "Local\" = nur für diesen Windows-Benutzer; andere Benutzer am
//      selben Rechner (Terminalserver) stören sich nicht.
//
//  VBA-Vergleich: wie in Excel die Prüfung "Ist die Mappe schon offen?
//  Dann Workbooks("...").Activate statt noch mal öffnen".
// =====================================================================

using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Windows;

namespace Wochenplaner;

public static class EinmalStarten
{
    private static Mutex? _mutex;            // muss bis zum Programmende leben
    private static EventWaitHandle? _klingel;

    /// <summary>
    /// Beim Start aufrufen. true = wir sind der erste Planer, weitermachen.
    /// false = es läuft schon einer; der wurde nach vorne geholt, dieser Start soll sich beenden.
    /// </summary>
    public static bool IstErster(string? link = null)
    {
        string name = "Wochenplaner_" + OrdnerKennung();
        try
        {
            _mutex = new Mutex(true, @"Local\" + name + "_laeuft", out bool erster);
            if (erster)
            {
                _klingel = new EventWaitHandle(false, EventResetMode.AutoReset, @"Local\" + name + "_vorne");
                return true;
            }

            // Es läuft schon einer: ihm erlauben, sich nach vorne zu holen, dann klingeln.
            // (Windows lässt sonst nur das Programm nach vorne, mit dem der Benutzer gerade arbeitet.)
            AllowSetForegroundWindow(ASFW_ANY);
            // 1.709: Start über einen Planer-Link: den Link für den laufenden Planer hinlegen (Daten/PlanerLink.cs)
            if (link != null) Wochenplaner.Daten.PlanerLink.Hinterlegen(OrdnerKennung(), link);
            if (EventWaitHandle.TryOpenExisting(@"Local\" + name + "_vorne", out var klingel))
                using (klingel) klingel.Set();
            return false;
        }
        catch
        {
            return true;   // Prüfung klappt nicht (sollte nie passieren): lieber normal starten
        }
    }

    /// <summary>Im ersten Planer: auf die Klingel hören und dann das Hauptfenster nach vorne holen.</summary>
    /// <summary>1.709: Wird nach dem Klingeln aufgerufen, wenn der zweite Start einen Link mitgebracht hat.</summary>
    public static Action<string>? LinkAngekommen { get; set; }

    public static void AufKlingelHoeren(Application app)
    {
        if (_klingel == null) return;
        var faden = new Thread(() =>
        {
            // Läuft im Hintergrund und wartet, bis ein zweiter Start klingelt
            while (_klingel.WaitOne())
                app.Dispatcher.BeginInvoke(() =>
                {
                    NachVorne(app.MainWindow);
                    if (Wochenplaner.Daten.PlanerLink.Abholen(OrdnerKennung()) is { } link) LinkAngekommen?.Invoke(link);
                });
        })
        { IsBackground = true, Name = "Wochenplaner-Klingel" };   // IsBackground: stirbt mit dem Programm
        faden.Start();
    }

    private static void NachVorne(Window? fenster)
    {
        if (fenster == null) return;
        if (fenster.WindowState == WindowState.Minimized) fenster.WindowState = WindowState.Normal;
        fenster.Show();
        fenster.Activate();
        // Kleiner Trick: kurz "immer im Vordergrund", dann wieder normal. So kommt das
        // Fenster auch über andere Programme, wenn Windows Activate allein verweigert.
        fenster.Topmost = true;
        fenster.Topmost = false;
        fenster.Focus();
    }

    /// <summary>Kurze Kennung des Programmordners (gleicher Ordner = gleicher Planer).</summary>
    private static string OrdnerKennung()
    {
        var ordner = AppContext.BaseDirectory.TrimEnd('\\', '/').ToLowerInvariant();
        var hash = SHA256.HashData(Encoding.UTF8.GetBytes(ordner));
        return Convert.ToHexString(hash, 0, 8);
    }

    private const int ASFW_ANY = -1;
    [DllImport("user32.dll")]
    private static extern bool AllowSetForegroundWindow(int prozessId);
}
