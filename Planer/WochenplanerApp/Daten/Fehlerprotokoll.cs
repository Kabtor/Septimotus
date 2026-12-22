// =====================================================================
//  Fehlerprotokoll.cs – schreibt Fehler in eine Textdatei, statt sie
//  stillschweigend zu verschlucken.
// =====================================================================
//  Datei: %LOCALAPPDATA%\Wochenplaner\fehler.log
//  (auf diesem Rechner; seit 1.594 zusätzlich als Kopie fehler_KENNUNG.log
//  im "FehlerSammelordner" aus planer.vorgaben.json, wenn dort einer steht).
//  Pro Fehler: Uhrzeit, Programmversion, Stelle, Fehlermeldung, Stapel
//  (Stack Trace = welche Methode hat welche aufgerufen).
//  Wird die Datei größer als 1 MB, wird sie zu fehler.alt.log und neu begonnen.
//  1.658: Beim Start fallen Einträge älter als 30 Tage (bzw. vor dem Rücksetzdatum) weg.
//  1.607: Netz-/VPN-Aussetzer -> netz.log, Hinweise -> hinweise.log (beide nur lokal, nicht im Sammelordner).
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
                   "Einzelheiten stehen im Protokoll netz.log bzw. fehler.log.";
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
            Microsoft.Data.SqlClient.SqlException { Number: 40607 } =>
                "Azure SQL kennt keine Windows-Anmeldung: bitte SQL-Benutzer und Kennwort eintragen.",   // 1.618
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
    /// Schreibt einen Fehler ins Protokoll (Hintergrund, nicht vom Benutzer ausgelöst).
    /// 1.619: Diese Fassung mit genau zwei Werten MUSS bleiben. Plugins (z. B. das Firma-Plugin aus der
    /// Datenbank) sind gegen sie gebaut. In 1.618 gab es nur noch die Fassung mit drittem Wert
    /// "vonHand = false"; ein fertig gebautes Plugin findet die alte dann nicht mehr
    /// (MissingMethodException beim Plugin-Start). Ein Wert mit Vorgabe hilft nur beim Übersetzen,
    /// nicht einer schon gebauten dll.
    /// VBA-Vergleich: ein Add-In ruft eine Sub mit zwei Argumenten auf. Bekommt die Sub ein drittes
    /// Argument, findet ein schon ausgeliefertes Add-In sie nicht mehr.
    /// </summary>
    public static void Schreiben(string stelle, Exception fehler) => Schreiben(stelle, fehler, false);

    /// <summary>
    /// Schreibt einen Fehler ins Protokoll. Darf selbst nie einen Fehler werfen
    /// (sonst würde das Protokollieren das Programm stören).
    /// </summary>
    /// <param name="stelle">Wo es passiert ist, z. B. "PlanRechteLaden".</param>
    /// <param name="vonHand">1.618: Der Benutzer hat den Schritt selbst per Knopf ausgelöst (z. B. Übertragen
    /// auf SQL Server). Dann JEDES Mal ins fehler.log, auch bei gleicher Meldung und auch bei Netzfehlern,
    /// denn die Meldung auf dem Bildschirm verweist auf genau diese Datei. Die "nur einmal je Start"-Sperre
    /// ist für Hintergrund-Takte gedacht, die alle paar Sekunden denselben Fehler bringen.</param>
    public static void Schreiben(string stelle, Exception fehler, bool vonHand)
    {
        try
        {
            lock (_sperre)
            {
                if (!_schonGeschrieben.Add(stelle + "|" + fehler.GetType().Name + "|" + fehler.Message) && !vonHand) return;
                // 1.607: Netz-/VPN-Aussetzer sind keine Programmfehler. Sie landen in netz.log
                // (nur auf diesem Rechner), damit im Sammelordner "Fehler" nur echte Probleme stehen.
                bool netz = !vonHand && IstVerbindungsfehler(fehler);
                InDateiAnhaengen(netz ? NetzDatei : Datei,
                    $"===== {DateTime.Now:dd.MM.yyyy HH:mm:ss}  Version {Programmversion.Nummer}  {stelle}{Environment.NewLine}" +
                    $"{fehler}{Environment.NewLine}{Environment.NewLine}");
                if (netz) return;
            }
            SammelnAnstossen();
        }
        catch { /* Protokoll nicht schreibbar: nichts zu machen */ }
    }

    /// <summary>1.607: Datei für Netz-/VPN-Aussetzer (bleibt auf dem Rechner, wird nicht gesammelt).</summary>
    public static string NetzDatei => Path.Combine(Ordner, "netz.log");

    /// <summary>1.607: Datei für Hinweise, die kein Fehler sind (bleibt auf dem Rechner, wird nicht gesammelt).</summary>
    public static string HinweisDatei => Path.Combine(Ordner, "hinweise.log");

    /// <summary>
    /// 1.607: Hinweis, kein Fehler (z. B. "Datenbank-Vorgabe übernommen"). Geht nach hinweise.log
    /// statt fehler.log, damit der Sammelordner "Fehler" nur echte Probleme zeigt.
    /// VBA-Vergleich: Debug.Print statt MsgBox vbCritical.
    /// </summary>
    public static void Hinweis(string stelle, string text)
    {
        try
        {
            lock (_sperre)
            {
                if (!_schonGeschrieben.Add("Hinweis|" + stelle + "|" + text)) return;
                InDateiAnhaengen(HinweisDatei,
                    $"===== {DateTime.Now:dd.MM.yyyy HH:mm:ss}  Version {Programmversion.Nummer}  {stelle}{Environment.NewLine}" +
                    $"{text}{Environment.NewLine}{Environment.NewLine}");
            }
        }
        catch { /* nicht schreibbar: egal */ }
    }

    /// <summary>Hängt Text an; über 1 MB wird die Datei vorher zu *.alt.log (nur eine Generation).</summary>
    private static void InDateiAnhaengen(string datei, string text)
    {
        Directory.CreateDirectory(Ordner);
        var info = new FileInfo(datei);
        if (info.Exists && info.Length > 1_000_000)
            File.Move(datei, Path.ChangeExtension(datei, ".alt.log"), overwrite: true);
        File.AppendAllText(datei, text);
    }

    // ---- 1.658: Alte Einträge entfernen (Anwender 22.12.2026) ------------------------------
    // Beim Start bleiben nur Einträge der letzten 30 Tage (Anwender: Kollegen leiden manchmal lange still). Zusätzlich kann ein Administrator im
    // Strg + X-Fenster ein Rücksetzdatum setzen (Einstellung "fehlerprotokoll_ab", gilt für alle PCs):
    // Einträge davor fallen weg. Betrifft fehler.log, fehler.alt.log, netz.log, hinweise.log;
    // die Kopie im Sammelordner wird danach mit der gekürzten Datei überschrieben.
    // VBA-Vergleich: Zeilen einer Liste rückwärts durchgehen und alles vor einem Datum löschen.

    /// <summary>So viele Tage bleiben im Protokoll stehen.</summary>
    public const int BehaltenTage = 30;

    /// <summary>Name der Einstellung (Tabelle einstellung) für das Rücksetzdatum, Wert JJJJ-MM-TT.</summary>
    public const string RuecksetzSchluessel = "fehlerprotokoll_ab";

    /// <summary>Ab wann Einträge bleiben: das spätere von "heute minus 30 Tage" und dem Rücksetzdatum.</summary>
    public static DateTime Grenze(DateTime heute, DateTime? ruecksetzDatum)
    {
        var g = heute.Date.AddDays(-BehaltenTage);
        return ruecksetzDatum is { } r && r.Date > g ? r.Date : g;
    }

    /// <summary>Rücksetzdatum aus dem Einstellungswert lesen (JJJJ-MM-TT oder TT.MM.JJJJ); sonst null.</summary>
    public static DateTime? RuecksetzDatumLesen(string? wert)
    {
        if (string.IsNullOrWhiteSpace(wert)) return null;
        foreach (var format in new[] { "yyyy-MM-dd", "dd.MM.yyyy" })
            if (DateTime.TryParseExact(wert.Trim(), format, System.Globalization.CultureInfo.InvariantCulture,
                                       System.Globalization.DateTimeStyles.None, out var d)) return d;
        return null;
    }

    /// <summary>
    /// Entfernt aus dem Protokolltext alle Einträge vor der Grenze. Ein Eintrag beginnt mit
    /// "===== TT.MM.JJJJ HH:mm:ss". Text ohne lesbares Datum (z. B. vor dem ersten Eintrag) bleibt.
    /// </summary>
    public static string AlteEintraegeEntfernen(string text, DateTime grenze)
    {
        var eintraege = System.Text.RegularExpressions.Regex.Split(text, @"(?m)^(?====== )");
        var sb = new System.Text.StringBuilder();
        foreach (var e in eintraege)
        {
            if (e.Length == 0) continue;
            var m = System.Text.RegularExpressions.Regex.Match(e, @"^===== (\d{2}\.\d{2}\.\d{4})");
            if (m.Success && DateTime.TryParseExact(m.Groups[1].Value, "dd.MM.yyyy", System.Globalization.CultureInfo.InvariantCulture,
                                                    System.Globalization.DateTimeStyles.None, out var datum) && datum < grenze)
                continue;
            sb.Append(e);
        }
        return sb.ToString();
    }

    /// <summary>
    /// Alle Protokolldateien dieses Rechners kürzen. Darf nie einen Fehler werfen.
    /// Wurde fehler.log gekürzt, wird die Sammelkopie gleich neu geschrieben.
    /// </summary>
    public static void Aufraeumen(DateTime? ruecksetzDatum)
    {
        var grenze = Grenze(DateTime.Today, ruecksetzDatum);
        bool fehlerGekuerzt = false;
        foreach (var datei in new[] { Datei, Path.ChangeExtension(Datei, ".alt.log"), NetzDatei, HinweisDatei })
        {
            try
            {
                lock (_sperre)
                {
                    if (!File.Exists(datei)) continue;
                    string alt = File.ReadAllText(datei);
                    string neu = AlteEintraegeEntfernen(alt, grenze);
                    if (neu.Length == alt.Length) continue;
                    if (neu.Length == 0 && datei != Datei) File.Delete(datei);
                    else File.WriteAllText(datei, neu);
                    if (datei == Datei) fehlerGekuerzt = true;
                }
            }
            catch { /* Datei gerade belegt: nächstes Mal */ }
        }
        if (fehlerGekuerzt) SammelnAnstossen();
    }

    // ---- 1.594: Kopie in einen gemeinsamen Sammelordner ----------------------------------

    private static string? _sammelordner;
    private static System.Threading.Timer? _sammelTakt;

    /// <summary>
    /// Sammelordner setzen (aus planer.vorgaben.json, "%USERPROFILE%" usw. wird aufgelöst).
    /// Leer = aus. Beim ersten Setzen wird ein schon vorhandenes Protokoll gleich einmal kopiert.
    /// </summary>
    public static void SammelordnerSetzen(string? ordner)
    {
        string? neu = string.IsNullOrWhiteSpace(ordner) ? null : Environment.ExpandEnvironmentVariables(ordner.Trim());
        bool erstesMal = neu != null && _sammelordner == null;
        _sammelordner = neu;
        if (erstesMal) SammelnAnstossen();
    }

    /// <summary>Name der Kopie: fehler_KENNUNG.log (Test-Installation: fehler_KENNUNG_TEST.log).</summary>
    public static string SammelDateiname =>
        "fehler_" + Environment.UserName.ToLowerInvariant() + (IstTestInstallation ? "_TEST" : "") + ".log";

    /// <summary>
    /// Kopiert nicht sofort, sondern 20 Sekunden nach dem letzten Fehler (kommen fünf Fehler
    /// hintereinander, wird nur einmal kopiert; der Sammelordner liegt oft in OneDrive/SharePoint).
    /// VBA-Vergleich: Application.OnTime Now + TimeValue("00:00:20"), vorher altes OnTime löschen.
    /// </summary>
    private static void SammelnAnstossen()
    {
        if (_sammelordner == null) return;
        try
        {
            _sammelTakt ??= new System.Threading.Timer(_ => SammelKopieSchreiben());
            _sammelTakt.Change(TimeSpan.FromSeconds(20), System.Threading.Timeout.InfiniteTimeSpan);
        }
        catch { /* ohne Sammelkopie geht es auch */ }
    }

    /// <summary>
    /// Die eigentliche Kopie. Fehler hier werden NICHT protokolliert (sonst stößt das Protokoll
    /// sich selbst immer wieder an). Der Ordner "Fehler" wird nur angelegt, wenn der Ordner
    /// darüber schon da ist, also z. B. der SharePoint-Ordner auf diesem Rechner synchronisiert ist.
    /// </summary>
    private static void SammelKopieSchreiben()
    {
        try
        {
            string? ziel = _sammelordner;
            if (ziel == null || !File.Exists(Datei)) return;
            string? oben = Path.GetDirectoryName(ziel.TrimEnd('\\', '/'));
            if (!Directory.Exists(ziel))
            {
                if (oben == null || !Directory.Exists(oben)) return;
                Directory.CreateDirectory(ziel);
            }
            string zielDatei = Path.Combine(ziel, SammelDateiname);
            if (File.Exists(zielDatei) && File.GetLastWriteTimeUtc(zielDatei) >= File.GetLastWriteTimeUtc(Datei)) return;
            lock (_sperre) File.Copy(Datei, zielDatei, overwrite: true);
        }
        catch { /* Sammelordner nicht erreichbar oder schreibgeschützt: lokal bleibt alles */ }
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
