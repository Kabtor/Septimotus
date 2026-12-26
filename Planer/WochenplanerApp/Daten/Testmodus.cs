// =====================================================================
//  Testmodus.cs – mit einer Kopie der echten Datenbank und einem
//  gespielten Datum ausprobieren (1.671)
// =====================================================================
//  Wunsch 24.12.2026: Neue Abläufe, die vom Datum abhängen (z. B. „Rückmeldung
//  fehlt“ ab dem nächsten Tag, schneller blinken am zweiten und dritten Tag),
//  sollen sich ausprobieren lassen, ohne den echten Plan anzufassen.
//  Strg + X › „Testmodus starten“:
//    1. Der Planer kopiert die Datenbank in eine eigene Datei
//       (%LOCALAPPDATA%\Wochenplaner\Test\wochenplaner_test.db).
//    2. Er merkt sich die Datei und das gespielte Datum in teststart.txt
//       und startet neu. Beim Start wird die Merkdatei gelesen und gleich
//       gelöscht: Der Testmodus gilt nur für diesen einen Programmlauf.
//    3. Oben steht ein deutlicher Balken, es gehen keine Mails raus, nichts
//       nach Outlook, keine Offline-Kopie. Plugins fragen Testmodus.Aktiv
//       und sperren alles, was nach außen wirkt (Bestellportal, SAP …).
//  Das gespielte Datum lässt sich im selben Fenster jederzeit ändern.
//  VBA-Vergleich: SaveCopyAs in einen Testordner und dort ein Blatt mit
//  „Heute =“ statt der Funktion HEUTE().
// =====================================================================

using System.Globalization;
using System.IO;

namespace Wochenplaner.Daten;

public static class Testmodus
{
    /// <summary>true = dieser Programmlauf arbeitet in der Testkopie (gilt für alle Fenster).</summary>
    public static bool Aktiv { get; private set; }

    /// <summary>Gespieltes „heute“ (null = echtes Datum). Nur im Testmodus gesetzt.</summary>
    public static DateOnly? Heute { get; set; }

    /// <summary>Text für den Balken im Hauptfenster.</summary>
    public static string Hinweistext =>
        "TESTMODUS: Kopie der Datenbank" + (Heute is { } h ? $", gespielt ist heute der {Datumshilfe.AnzeigeMitWochentag(h)}" : "") +
        ". Nichts davon landet im echten Plan. Beenden: Strg + X › „Testmodus beenden“.";

    /// <summary>Ordner für die Testkopie.</summary>
    public static string Ordner => Path.Combine(Fehlerprotokoll.Ordner, "Test");

    /// <summary>Die Testkopie.</summary>
    public static string Datei => Path.Combine(Ordner, "wochenplaner_test.db");

    private static string Merkdatei => Path.Combine(Ordner, "teststart.txt");

    /// <summary>
    /// Beim Programmstart: Liegt eine Merkdatei da, für diesen Lauf in den Testmodus gehen.
    /// Die Merkdatei wird sofort gelöscht, der nächste normale Start ist wieder echt.
    /// </summary>
    public static void BeimStartPruefen()
    {
        try
        {
            if (!File.Exists(Merkdatei)) return;
            var zeilen = File.ReadAllLines(Merkdatei);
            File.Delete(Merkdatei);
            if (!File.Exists(Datei)) return;
            Aktiv = true;
            Heute = zeilen.Length > 0 && DateOnly.TryParseExact(zeilen[0].Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                                                 DateTimeStyles.None, out var h) ? h : null;
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Testmodus beim Start", f); }
    }

    /// <summary>
    /// Kopie anlegen und den Neustart vormerken (läuft im Hintergrund, nicht im Fenster-Thread).
    /// Rückgabe: Fehlertext oder null (= klappt, jetzt Neustarten aufrufen).
    /// </summary>
    public static string? Vorbereiten(PlanerDatenbank quelle, DateOnly? heute)
    {
        try
        {
            Directory.CreateDirectory(Ordner);
            OfflineKopie.KopieNach(quelle, Datei);
            File.WriteAllText(Merkdatei, heute?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "");
            return null;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Testmodus vorbereiten", f);
            return Fehlerprotokoll.Verstaendlich(f);
        }
    }

    /// <summary>
    /// Einstellungen für diesen Lauf auf die Testkopie stellen. Nur im Speicher: die json wird NICHT geändert.
    /// Benutzer und Abteilung bleiben (man ist der, der man ist).
    /// </summary>
    public static void Umstellen(Einstellungen e)
    {
        e.Datenbanktyp = "SQLite";
        e.SqliteDatei = Datei;
        e.Testdatenbank = false;
        e.TestdatenbankAusgesetzt = true;
        e.NurLesen = false;
        e.Arbeitskopie = false;
        e.OfflineGeoeffnet = true;    // sperrt das Schreiben der Offline-Kopie (OfflineKopie.Erstellen)
    }

    /// <summary>
    /// Planer neu starten (nach dem Vorbereiten oder zum Beenden des Testmodus). Der neue Planer wartet
    /// kurz, bis dieser zu ist (sonst holt die Einmal-Start-Sperre nur das alte Fenster nach vorn).
    /// </summary>
    public static void Neustarten()
    {
        string programm = Environment.ProcessPath ?? throw new InvalidOperationException("Programmpfad unbekannt.");
        string argumente = "";
        // Mit „dotnet Wochenplaner.dll“ gestartet: die dll mitgeben
        if (Path.GetFileNameWithoutExtension(programm).Equals("dotnet", StringComparison.OrdinalIgnoreCase)
            && Environment.GetCommandLineArgs() is { Length: > 0 } a)
            argumente = "\"" + a[0] + "\"";
        // 1.705 (Anwender 26.12.2026: beim Neustart ging ein schwarzes Konsolenfenster auf, Schließen beendete den Planer):
        // „start /b“ = ohne eigenes Fenster (dotnet ist ein Konsolenprogramm und bekäme sonst eins)
        string befehl = $"/c ping -n 4 127.0.0.1 >nul & start \"\" /b \"{programm}\" {argumente}";
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("cmd.exe", befehl)
        {
            CreateNoWindow = true, UseShellExecute = false, WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden,
        });
    }

    /// <summary>Den Testmodus beim nächsten Start nicht wieder aufnehmen (Merkdatei weg, falls noch da).</summary>
    public static void Beenden()
    {
        try { if (File.Exists(Merkdatei)) File.Delete(Merkdatei); }
        catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
    }
}
