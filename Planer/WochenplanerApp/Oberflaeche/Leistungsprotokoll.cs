// =====================================================================
//  Leistungsprotokoll.cs – messen, warum der Rechner hängt (1.210)
// =====================================================================
//  Wunsch 01.12.2026: "Kann es sein, dass wenn ich viele Fenster öffne,
//  der Rechner immer wieder hängen bleibt, auch in anderen Anwendungen?"
//  Einschalten im Strg + X-Fenster ("Messprotokoll schreiben"), steht in
//  planer.einstellungen.json als "Leistungsprotokoll": true.
//
//  Datei: %LOCALAPPDATA%\Wochenplaner\leistung.log (ab 5 MB wird die alte
//  zu leistung_alt.log). Darin stehen:
//    * STAND   alle 30 Sekunden: offene Fenster (davon vorne/minimiert),
//              Arbeitsspeicher, Prozessorlast des Planers, Abfragen an die
//              Datenbank in den letzten 30 Sekunden
//    * HÄNGT   wenn die Oberfläche länger als 250 ms nicht reagiert hat
//              (dann ist der Planer gerade "eingefroren")
//    * ZEIT    wie lange Woche laden, Nachladen, Mehrnutzer-Abfrage usw.
//              gedauert haben (nur ab 50 ms, damit die Datei klein bleibt)
//    * DB      je geladener Woche die Zeit jeder Abfrage (1.246)
//    * LANGSAM jede Arbeit der Oberfläche ab 40 ms mit Namen (1.249), z. B.
//              "Layout (WPF)", "Zeichnen (WPF)" oder eine Methode des Planers.
//              So sieht man, was beim "Zeichnen" in der Statuszeile so lange dauert.
//  VBA-Vergleich: Debug.Print Timer vor und nach einer Routine, nur in eine Datei.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class Leistungsprotokoll
{
    /// <summary>Wird gerade gemessen?</summary>
    public static bool An { get; private set; }

    public static string Datei => Path.Combine(Fehlerprotokoll.Ordner, "leistung.log");

    private static DispatcherTimer? _stand, _puls;
    private static DateTime _pulsErwartet;
    private static TimeSpan _cpuVorher;
    private static DateTime _cpuZeitpunkt;
    private static readonly object _sperre = new();

    /// <summary>Ein- oder ausschalten (beim Start und aus dem Strg + X-Fenster).</summary>
    public static void Schalten(bool an)
    {
        if (an == An) return;
        An = an;
        // 1.246: auch die Datenbank schreibt hinein (jede geladene Woche mit Zeiten je Abfrage)
        PlanerDatenbank.Messprotokoll = an ? text => Schreiben("DB", text) : null;
        // 1.250: Abfragen im Fenster-Thread mit Aufrufer sammeln (stehen dann bei LANGSAM/HÄNGT)
        PlanerDatenbank.FensterThreadId = Environment.CurrentManagedThreadId;
        PlanerDatenbank.FensterDbAbholen();
        if (an)
        {
            Schreiben("START", $"Messprotokoll an, Planer {typeof(Leistungsprotokoll).Assembly.GetName().Version}, " +
                               $"{Environment.ProcessorCount} Prozessorkerne, Windows {Environment.OSVersion.Version}");
            using (var p = Process.GetCurrentProcess()) { _cpuVorher = p.TotalProcessorTime; _cpuZeitpunkt = DateTime.Now; }
            PlanerDatenbank.AbfragenSeitLetztem();   // Zähler auf 0
            _stand = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromSeconds(30) };
            _stand.Tick += (_, _) => StandSchreiben();
            _stand.Start();
            // Puls: alle 100 ms. Kommt er viel zu spät, hat die Oberfläche gehangen.
            _puls = new DispatcherTimer(DispatcherPriority.Normal) { Interval = TimeSpan.FromMilliseconds(100) };
            _pulsErwartet = DateTime.Now.AddMilliseconds(100);
            _puls.Tick += (_, _) =>
            {
                var jetzt = DateTime.Now;
                double spaet = (jetzt - _pulsErwartet).TotalMilliseconds;
                if (spaet > 250) Schreiben("HÄNGT", $"Oberfläche {spaet:0} ms nicht bedienbar" + Fenstertext() + DbText());
                _pulsErwartet = jetzt.AddMilliseconds(100);
            };
            _puls.Start();
            // 1.249: jede Arbeit der Oberfläche messen (Dispatcher = Warteschlange des Fenster-Threads)
            var hooks = Application.Current.Dispatcher.Hooks;
            hooks.OperationStarted += ArbeitBeginnt;
            hooks.OperationCompleted += ArbeitFertig;
            hooks.OperationAborted += ArbeitAbgebrochen;
            StandSchreiben();
        }
        else
        {
            _stand?.Stop(); _puls?.Stop();
            _stand = _puls = null;
            var hooks = Application.Current.Dispatcher.Hooks;
            hooks.OperationStarted -= ArbeitBeginnt;
            hooks.OperationCompleted -= ArbeitFertig;
            hooks.OperationAborted -= ArbeitAbgebrochen;
            _arbeitStart.Clear();
            Schreiben("ENDE", "Messprotokoll aus");
        }
    }

    /// <summary>Zeit messen: using (Leistungsprotokoll.Messen("Woche laden")) { ... }. Schreibt nur ab 50 ms.</summary>
    public static IDisposable? Messen(string was)
    {
        // 1.346: Die Startschritte des Hauptfensters stehen auch im Startbild (Oberflaeche/Startbild.cs)
        if (was.StartsWith("Fenster öffnen: ")) Startbild.Melden(was["Fenster öffnen: ".Length..] + " …");
        return An ? new Messung(was) : null;
    }

    /// <summary>Eine freie Zeile ins Messprotokoll schreiben (nur wenn es an ist).</summary>
    public static void Notiz(string text) { if (An) Schreiben("NOTIZ", text); }

    private sealed class Messung(string was) : IDisposable
    {
        private readonly Stopwatch _uhr = Stopwatch.StartNew();
        public void Dispose()
        {
            if (_uhr.ElapsedMilliseconds >= 50) Schreiben("ZEIT", $"{was}: {_uhr.ElapsedMilliseconds} ms");
        }
    }

    private static string Fenstertext()
    {
        try
        {
            var alle = Application.Current?.Windows.OfType<HauptFenster>().ToList();
            return alle == null ? "" : $" ({alle.Count} Planer-Fenster offen)";
        }
        catch (Exception) { return ""; }
    }

    private static void StandSchreiben()
    {
        try
        {
            var planer = Application.Current.Windows.OfType<HauptFenster>().ToList();
            int vorne = planer.Count(f => f.IsActive), mini = planer.Count(f => f.WindowState == WindowState.Minimized);
            int andere = Application.Current.Windows.Count - planer.Count;
            using var p = Process.GetCurrentProcess();
            var jetzt = DateTime.Now;
            double cpu = (p.TotalProcessorTime - _cpuVorher).TotalMilliseconds
                         / Math.Max(1, (jetzt - _cpuZeitpunkt).TotalMilliseconds * Environment.ProcessorCount) * 100;
            _cpuVorher = p.TotalProcessorTime; _cpuZeitpunkt = jetzt;
            Schreiben("STAND", $"Fenster: {planer.Count} Planer (vorne {vorne}, minimiert {mini}), {andere} andere; " +
                               $"Speicher {p.WorkingSet64 / 1048576} MB (privat {p.PrivateMemorySize64 / 1048576} MB, .NET {GC.GetTotalMemory(false) / 1048576} MB); " +
                               $"Prozessor {cpu:0.0} % (aller Kerne); Threads {p.Threads.Count}, Handles {p.HandleCount}; " +
                               $"Datenbank-Abfragen in 30 s: {PlanerDatenbank.AbfragenSeitLetztem()}");
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    // -----------------------------------------------------------------
    //  1.249: langsame Arbeiten der Oberfläche mit Namen
    // -----------------------------------------------------------------
    private static readonly Dictionary<DispatcherOperation, long> _arbeitStart = new();
    // Welche Methode steckt in einer Arbeit? Steht nur in einem internen Feld (nur zum Messen gelesen).
    private static readonly System.Reflection.FieldInfo? MethodeFeld =
        typeof(DispatcherOperation).GetField("_method", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);

    private static void ArbeitBeginnt(object? sender, DispatcherHookEventArgs e) => _arbeitStart[e.Operation] = Stopwatch.GetTimestamp();
    private static void ArbeitAbgebrochen(object? sender, DispatcherHookEventArgs e) => _arbeitStart.Remove(e.Operation);

    private static void ArbeitFertig(object? sender, DispatcherHookEventArgs e)
    {
        if (!_arbeitStart.Remove(e.Operation, out long start)) return;
        double ms = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
        if (ms < 40) { PlanerDatenbank.FensterDbAbholen(); return; }   // kurze Arbeit: Liste leeren, nichts schreiben
        Schreiben("LANGSAM", $"{ArbeitName(e.Operation)} [{e.Operation.Priority}]: {ms:0} ms" + Fenstertext() + DbText());
    }

    /// <summary>1.250: "; davon Datenbank: Aufrufer › Methode 2× 340 ms, ..." (Abfragen im Fenster-Thread).</summary>
    private static string DbText() => PlanerDatenbank.FensterDbAbholen() is { } t ? "; davon Datenbank: " + t : "";

    private static string ArbeitName(DispatcherOperation arbeit)
    {
        try
        {
            if (MethodeFeld?.GetValue(arbeit) is not Delegate d) return "?";
            var m = d.Method;
            string typ = m.DeclaringType?.Name ?? "?";
            string name = m.Name;
            // Lambda: "<ZeigeWoche>b__45_2" -> "ZeigeWoche (Teil)"
            if (name.StartsWith('<') && name.IndexOf('>') is int z and > 1) name = name[1..z] + " (Teil)";
            if (typ.StartsWith('<') && m.DeclaringType?.DeclaringType is { } aussen) typ = aussen.Name;
            string text = $"{typ}.{name}";
            if (text.Contains("LayoutManager")) return "Layout (WPF) " + text;
            if (text.Contains("MediaContext") || text.Contains("Render")) return "Zeichnen (WPF) " + text;
            return text;
        }
        catch (Exception) { return "?"; }
    }

    private static void Schreiben(string art, string text)
    {
        try
        {
            lock (_sperre)
            {
                Directory.CreateDirectory(Fehlerprotokoll.Ordner);
                var info = new FileInfo(Datei);
                if (info.Exists && info.Length > 5 * 1024 * 1024)
                    File.Move(Datei, Path.Combine(Fehlerprotokoll.Ordner, "leistung_alt.log"), overwrite: true);
                File.AppendAllText(Datei, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}  {art,-5}  {text}{Environment.NewLine}");
            }
        }
        catch (Exception) { /* Protokoll ist nur Hilfe: wenn es nicht geht, einfach nicht schreiben */ }
    }
}
