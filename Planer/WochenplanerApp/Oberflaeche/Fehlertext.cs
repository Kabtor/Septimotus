// =====================================================================
//  Fehlertext.cs – verständliche Gründe für Fehlermeldungen
//
//  Bericht Bedienbarkeit (Punkt 11, 27.12.2026): Hinter dem Doppelpunkt
//  stand oft der Originaltext von Windows oder der Datenbank, häufig auf
//  Englisch. Jetzt steht dort ein kurzer deutscher Grund; der Original-
//  text bleibt erreichbar (Einzelheiten im Fenster, Tooltip in der
//  Statuszeile, Fehlerprotokoll).
//
//  VBA-Vergleich: Select Case Err.Number mit eigenen Texten statt
//  Err.Description.
// =====================================================================

using System.IO;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class Fehlertext
{
    /// <summary>Kurzer Grund in einem Satz, z. B. „Die Datenbank ist gerade gesperrt, bitte gleich noch einmal versuchen.“</summary>
    public static string Grund(Exception fehler)
    {
        var f = fehler is System.Reflection.TargetInvocationException { InnerException: { } innen } ? innen : fehler;
        if (Fehlerprotokoll.IstVerbindungsfehler(f)) return "Keine Verbindung zur Datenbank.";
        return f switch
        {
            Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 5 or 6 } or Microsoft.Data.SqlClient.SqlException { Number: 1205 } =>
                "Die Datenbank ist gerade gesperrt, bitte gleich noch einmal versuchen.",
            Microsoft.Data.SqlClient.SqlException { Number: -2 } or TimeoutException =>
                "Die Datenbank hat nicht rechtzeitig geantwortet, bitte gleich noch einmal versuchen.",
            DirectoryNotFoundException or DriveNotFoundException => "Der Ordner ist gerade nicht erreichbar.",
            FileNotFoundException => "Die Datei wurde nicht gefunden.",
            UnauthorizedAccessException => "Keine Berechtigung für diesen Ordner oder diese Datei.",
            IOException => "Die Datei oder der Ordner ist gerade nicht erreichbar (vielleicht in einem anderen Programm offen).",
            System.Runtime.InteropServices.COMException => "Das andere Programm (z. B. Outlook) antwortet gerade nicht.",
            // Eigene deutsche Meldungen des Planers bleiben, wie sie sind
            InvalidOperationException or InvalidDataException or ArgumentException when IstDeutsch(f.Message) => f.Message,
            _ => "Unerwarteter Fehler. Einzelheiten stehen im Fehlerprotokoll.",
        };
    }

    /// <summary>Der Originaltext (mit inneren Fehlern), für „Einzelheiten“ und Tooltips.</summary>
    public static string Original(Exception fehler)
    {
        var teile = new List<string>();
        for (var f = fehler; f != null && teile.Count < 4; f = f.InnerException)
            if (!teile.Contains(f.Message)) teile.Add(f.Message);
        return string.Join("\n", teile) + $"\n({fehler.GetType().Name})";
    }

    private static bool IstDeutsch(string text) =>
        text.Any(c => "äöüßÄÖÜ„“".Contains(c)) || text.Contains(" nicht ") || text.Contains(" bitte ", StringComparison.OrdinalIgnoreCase);
}
