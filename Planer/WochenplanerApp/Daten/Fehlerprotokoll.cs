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
    /// Fehlertext für eine Meldung. Technische Texte wie "SQLite Error 5" oder englische
    /// .NET-Meldungen versteht niemand. Darum steht in der Meldung ein verständlicher Satz,
    /// der genaue Fehler kommt mit Aufrufer ins Protokoll (fehler.log).
    /// Eigene Meldungen des Planers (deutscher Text, meist InvalidOperationException)
    /// gehen unverändert durch, sie sind schon für Menschen geschrieben.
    /// VBA-Vergleich: Select Case Err.Number ... Case 5: MsgBox "Datei ist gerade gesperrt".
    /// </summary>
    public static string Verstaendlich(Exception fehler, [CallerMemberName] string methode = "", [CallerFilePath] string datei = "",
                                       [CallerLineNumber] int zeile = 0)
    {
        // Eigene Meldung: so lassen (steht nicht im Protokoll, ist ja kein Programmfehler)
        if (fehler is InvalidOperationException or InvalidDataException or ArgumentException && IstDeutsch(fehler.Message))
            return fehler.Message;

        Schreiben(fehler, methode, datei, zeile);
        // 1.592: Netz weg sah bisher aus wie "Die Datenbank hat den Schritt abgelehnt"
        if (IstVerbindungsfehler(fehler))
            return "Keine Verbindung zur Datenbank (Netz oder VPN kurz weg?). Es wurde nichts gespeichert.\n\n" +
                   "Einzelheiten stehen im Fehlerprotokoll (fehler.log).";
        string satz = fehler switch
        {
            Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 5 or 6 } =>
                "Die Datenbank ist gerade gesperrt: Ein anderer Rechner (oder ein anderes Planer-Fenster) " +
                "schreibt gerade oder hängt. Bitte in ein paar Sekunden noch einmal versuchen.\n\n" +
                "Bleibt es dabei: auf allen Rechnern den Planer schließen, im Task-Manager " +
                "nachsehen, ob noch einer läuft, dann neu starten.",
            Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 14 } =>
                "Die Datenbankdatei lässt sich nicht öffnen. Ist das Netzlaufwerk verbunden und gibt es die Datei noch?",
            Microsoft.Data.Sqlite.SqliteException =>
                "Die Datenbank hat den Schritt abgelehnt. Es wurde nichts gespeichert.",
            Microsoft.Data.SqlClient.SqlException { Number: -2 } or TimeoutException =>
                "Die Datenbank hat nicht rechtzeitig geantwortet. Bitte gleich noch einmal versuchen.",
            Microsoft.Data.SqlClient.SqlException { Number: 18456 or 4060 } =>
                "Die Anmeldung an der Datenbank hat nicht geklappt (Benutzer, Kennwort oder Rechte).",
            Microsoft.Data.SqlClient.SqlException { Number: 1205 } =>
                "Die Datenbank war gerade mit einem anderen Rechner beschäftigt. Bitte noch einmal versuchen.",
            Microsoft.Data.SqlClient.SqlException { Number: 53 or 40 or 10060 or 10061 or 11001 } =>
                "Der Datenbank-Server ist gerade nicht erreichbar. Netz oder VPN prüfen.",
            Microsoft.Data.SqlClient.SqlException =>
                "Die Datenbank hat den Schritt abgelehnt. Es wurde nichts gespeichert.",
            UnauthorizedAccessException =>
                "Für diese Datei oder diesen Ordner fehlen die Rechte.",
            FileNotFoundException or DirectoryNotFoundException =>
                "Die Datei oder der Ordner wurde nicht gefunden.",
            IOException =>
                "Die Datei ist gerade gesperrt oder nicht erreichbar (offen in einem anderen Programm, Netzlaufwerk weg?).",
            System.Net.Http.HttpRequestException =>
                "Keine Verbindung ins Internet bzw. zum Server.",
            _ when IstDeutsch(fehler.Message) => fehler.Message,
            _ => "Dabei ist ein unerwarteter Fehler passiert."
        };
        return satz + "\n\nEinzelheiten stehen im Fehlerprotokoll (fehler.log).";
    }

    /// <summary>
    /// Wie Verstaendlich, aber eine Zeile ohne den Hinweis aufs Protokoll:
    /// für Statuszeile, Menüeinträge, Hinweise und Listen, wo kein Platz für Absätze ist.
    /// </summary>
    public static string VerstaendlichKurz(Exception fehler, [CallerMemberName] string methode = "", [CallerFilePath] string datei = "",
                                           [CallerLineNumber] int zeile = 0)
    {
        string text = Verstaendlich(fehler, methode, datei, zeile);
        int ende = text.IndexOf("\n\nEinzelheiten stehen im Fehlerprotokoll", StringComparison.Ordinal);
        if (ende >= 0) text = text[..ende];
        return text.Replace("\n\n", " ").Replace("\n", " ");
    }

    /// <summary>
    /// 1.547: Ist das nur ein kurzer Netzausfall (Netz gewechselt, VPN noch nicht da, Rechner
    /// gerade aufgewacht)? Dann soll kein Meldungsfenster kommen, sondern ein Hinweis in der
    /// Statuszeile, und der Planer versucht es später von selbst noch einmal.
    /// VBA-Vergleich: wie "On Error" nur für Err.Number = Netzwerkfehler abfangen.
    /// </summary>
    public static bool IstVerbindungsfehler(Exception? fehler)
    {
        for (var f = fehler; f != null; f = f.InnerException)
        {
            switch (f)
            {
                // -2 Zeitüberschreitung, 53/40 Server nicht gefunden, 258 Warten abgebrochen,
                // 10053/10054 Verbindung getrennt, 10060/10061 keine Antwort, 11001 Name unbekannt,
                // 47073 Azure: Zugriff aus "öffentlichem" Netz (VPN noch nicht verbunden),
                // 40613/40197/40501 Azure: Datenbank kurz nicht verfügbar
                case Microsoft.Data.SqlClient.SqlException { Number: -2 or 0 or 40 or 53 or 121 or 258 or 10053 or 10054
                                                             or 10060 or 10061 or 11001 or 47073 or 40613 or 40197 or 40501 }:
                case TimeoutException:
                case System.Net.Sockets.SocketException:
                    return true;
                // 1.592: "Timeout … Verbindung aus dem Pool" (alle Verbindungen hängen am toten Netz)
                case InvalidOperationException io when (io.Source ?? "").Contains("SqlClient", StringComparison.OrdinalIgnoreCase)
                                                      && io.Message.Contains("ool", StringComparison.Ordinal):
                    return true;
            }
        }
        return false;
    }

    /// <summary>Grobe Prüfung, ob ein Text deutsch ist (dann hat ihn der Planer selbst geschrieben).</summary>
    private static bool IstDeutsch(string text) =>
        text.IndexOfAny(new[] { 'ä', 'ö', 'ü', 'Ä', 'Ö', 'Ü', 'ß', '„' }) >= 0
        || System.Text.RegularExpressions.Regex.IsMatch(text, @"\b(nicht|keine?|der|die|das|ist|bitte|gibt|schon)\b");

    private static readonly object _sperre = new();
    /// <summary>Schon geschriebene Fehler (Stelle + Meldung): jeder nur einmal pro Programmstart,
    /// sonst füllt ein Fehler, der alle 3 Sekunden kommt, die Datei.</summary>
    private static readonly HashSet<string> _schonGeschrieben = new();

    /// <summary>
    /// 1.550: Liegt das Programm in einem Ordner "Wochenplaner_Test" (Test-Installation neben der echten
    /// auf demselben PC), bekommt es einen eigenen Ordner unter %LOCALAPPDATA%. Sonst teilen sich
    /// beide Plugins, Designpakete, Update und Offline-Kopie, und Test-Sachen landen im echten Planer.
    /// VBA-Vergleich: wie InStr(ThisWorkbook.Path, "\Wochenplaner_Test\") > 0.
    /// </summary>
    public static bool IstTestInstallation { get; } =
        (AppContext.BaseDirectory ?? "").Replace('/', '\\').Contains("\\Wochenplaner_Test\\", StringComparison.OrdinalIgnoreCase);

    /// <summary>Name des Ordners unter %LOCALAPPDATA%: "Wochenplaner" bzw. "Wochenplaner_Test".</summary>
    public static string LokalName => IstTestInstallation ? "Wochenplaner_Test" : "Wochenplaner";

    /// <summary>Ordner der Protokolldatei = Ordner für alles, was nur auf diesem Rechner liegt.</summary>
    public static string Ordner =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), LokalName);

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
