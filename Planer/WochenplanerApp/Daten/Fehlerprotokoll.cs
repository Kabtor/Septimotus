// =====================================================================
//  Fehlerprotokoll.cs – schreibt Fehler in eine Textdatei, statt sie
//  stillschweigend zu verschlucken.
// =====================================================================
//  Datei: %LOCALAPPDATA%\Wochenplaner\fehler.log
//  (also nur auf diesem Rechner, nicht im SharePoint-Ordner).
//  Pro Fehler: Uhrzeit, Programmversion, Stelle, Fehlermeldung, Stapel
//  (Stack Trace = welche Methode hat welche aufgerufen).
//  Wird die Datei größer als 1 MB, wird sie zu fehler.alt.log und neu begonnen.
//
//  VBA-Vergleich: wie ein "On Error GoTo Fehler" mit
//      Print #1, Now & " " & Err.Description
//  in eine Logdatei, statt "On Error Resume Next".
// =====================================================================

using System.IO;
using System.Runtime.CompilerServices;

namespace Wochenplaner.Daten;

public static class Fehlerprotokoll
{
    /// <summary>
    /// 1.281: Fehlertext für eine Meldung. "SQLite Error 5" (Datenbank gesperrt) versteht niemand;
    /// dann ein verständlicher Satz, und der Fehler kommt mit Aufrufer ins Protokoll.
    /// VBA-Vergleich: Select Case Err.Number ... Case 5: MsgBox "Datei ist gerade gesperrt".
    /// </summary>
    public static string Verstaendlich(Exception fehler, [CallerMemberName] string methode = "", [CallerFilePath] string datei = "",
                                       [CallerLineNumber] int zeile = 0)
    {
        if (fehler is Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 5 or 6 })
        {
            Schreiben(fehler, methode, datei, zeile);
            return "Die Datenbank ist gerade gesperrt: Ein anderer Rechner (oder ein anderes Planer-Fenster) " +
                   "schreibt gerade oder hängt. Bitte in ein paar Sekunden noch einmal versuchen.\n\n" +
                   "Bleibt es dabei: auf allen Rechnern den Planer schließen (auch Stresstest), im Task-Manager " +
                   "nachsehen, ob noch einer läuft, dann neu starten.\n\n(" + fehler.Message + ")";
        }
        return fehler.Message;
    }

    private static readonly object _sperre = new();
    /// <summary>Schon geschriebene Fehler (Stelle + Meldung): jeder nur einmal pro Programmstart,
    /// sonst füllt ein Fehler, der alle 3 Sekunden kommt, die Datei.</summary>
    private static readonly HashSet<string> _schonGeschrieben = new();

    /// <summary>Ordner der Protokolldatei.</summary>
    public static string Ordner =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wochenplaner");

    /// <summary>Vollständiger Pfad der Protokolldatei.</summary>
    public static string Datei => Path.Combine(Ordner, "fehler.log");

    /// <summary>
    /// Schreibt einen Fehler ins Protokoll. Darf selbst nie einen Fehler werfen
    /// (sonst würde das Protokollieren das Programm stören).
    /// </summary>
    /// <param name="stelle">Wo es passiert ist, z. B. "PlanRechteLaden".</param>
    public static void Schreiben(string stelle, Exception fehler)
    {
        try
        {
            lock (_sperre)
            {
                if (!_schonGeschrieben.Add(stelle + "|" + fehler.GetType().Name + "|" + fehler.Message)) return;
                Directory.CreateDirectory(Ordner);
                var info = new FileInfo(Datei);
                if (info.Exists && info.Length > 1_000_000)
                    File.Move(Datei, Path.Combine(Ordner, "fehler.alt.log"), overwrite: true);
                File.AppendAllText(Datei,
                    $"===== {DateTime.Now:dd.MM.yyyy HH:mm:ss}  Version {Programmversion.Nummer}  {stelle}{Environment.NewLine}" +
                    $"{fehler}{Environment.NewLine}{Environment.NewLine}");
            }
        }
        catch { /* Protokoll nicht schreibbar: nichts zu machen */ }
    }

    /// <summary>
    /// Kurzform für die Stellen, an denen ein Fehler bewusst übergangen wird ("ohne geht es auch"):
    /// Datei und Methode trägt .NET selbst ein (CallerFilePath/CallerMemberName).
    /// Beispiel: catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    /// </summary>
    public static void Schreiben(Exception fehler, [CallerMemberName] string methode = "", [CallerFilePath] string datei = "",
                                 [CallerLineNumber] int zeile = 0) =>
        Schreiben($"{Path.GetFileName(datei.Replace('\\', '/'))}:{zeile} {methode}", fehler);
}
