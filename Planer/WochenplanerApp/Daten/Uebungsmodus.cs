// =====================================================================
//  Uebungsmodus.cs – Beispieldatenbank ausprobieren, ohne etwas umzustellen (1.475)
// =====================================================================
//  Wunsch 07.12.2026: Wer noch nie angemeldet war oder die Datenbank gerade
//  nicht erreicht, soll den Planer trotzdem ausprobieren können.
//  Knopf "Beispieldatenbank ausprobieren" im Anmeldefenster (SQL Server)
//  und in der Meldung "Datenbank nicht erreichbar".
//  * Legt bei JEDEM Start frisch %LOCALAPPDATA%\Wochenplaner\Uebung.db an
//    (erfundene Leute, siehe Beispieldatenbank.cs). Du bist Steuerer.
//  * Gilt nur für diesen Programmlauf: planer.einstellungen.json bleibt
//    unverändert, beim nächsten Start ist alles wie vorher.
//  * Keine Offline-Kopie, kein Outlook, kein Mehrnutzer, keine Urlaubsmails.
//  * Oben/unten ein deutlicher Balken "Übungsmodus".
//  VBA-Vergleich: wie eine Kopie der Mappe unter %TEMP% öffnen, in der man
//  frei herumprobieren darf; das Original wird gar nicht angefasst.
// =====================================================================

using System.IO;

namespace Wochenplaner.Daten;

public static class Uebungsmodus
{
    /// <summary>true = dieser Programmlauf arbeitet in der Übungsdatenbank (Entscheidung beim Start, gilt für alle Fenster).</summary>
    public static bool Aktiv { get; set; }

    /// <summary>Text für den Balken im Hauptfenster.</summary>
    public const string Hinweistext = "ÜBUNGSMODUS: Beispieldatenbank, nichts davon landet im echten Plan. " +
                                      "Für den echten Plan den Planer neu starten.";

    /// <summary>Wo die Übungsdatenbank liegt.</summary>
    public static string Datei => Path.Combine(Fehlerprotokoll.Ordner, "Uebung.db");

    /// <summary>
    /// Übungsdatenbank frisch anlegen (eine alte von früher wird vorher gelöscht) und den Modus einschalten.
    /// Rückgabe: Fehlertext oder null (= klappt).
    /// </summary>
    public static string? Starten()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Datei)!);
            // Alte Übung samt Nebendateien weg (SQLite legt -wal/-shm/-journal und die Anwesenheitsdatei daneben)
            foreach (string alt in Directory.GetFiles(Path.GetDirectoryName(Datei)!, "Uebung*"))
                File.Delete(alt);
            Beispieldatenbank.Anlegen(Datei, Environment.UserName);
            Aktiv = true;
            return null;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Übungsmodus anlegen", f);
            return Fehlerprotokoll.VerstaendlichKurz(f);
        }
    }

    /// <summary>
    /// Einstellungen für diesen Lauf auf die Übungsdatenbank stellen. Nur im Speicher:
    /// die json wird dabei NICHT geändert (wie OfflineKopie.Umstellen).
    /// </summary>
    public static void Umstellen(Einstellungen e)
    {
        e.Datenbanktyp = "SQLite";
        e.SqliteDatei = Datei;
        e.Testdatenbank = false;
        e.TestdatenbankAusgesetzt = true;
        e.NurLesen = false;
        e.Arbeitskopie = false;
        e.Benutzer = "";              // angemeldet ist die eigene Windows-Kennung ("Muster E.")
        e.AbteilungId = 1;
        e.OfflineGeoeffnet = true;    // sperrt das Schreiben der Offline-Kopie (OfflineKopie.Erstellen)
    }
}
