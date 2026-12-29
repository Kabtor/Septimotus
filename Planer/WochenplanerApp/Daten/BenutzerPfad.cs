// =====================================================================
//  BenutzerPfad.cs – Pfade mit Benutzerordner in der gemeinsamen Datenbank (1.777)
// =====================================================================
//  Anwender 29.12.2026: „Der vordere Teil des Pfades sollte immer vom User
//  unabhängig sein.“ Ordner wie der OneDrive-/SharePoint-Abgleich liegen bei
//  jedem im eigenen Benutzerordner (C:\Users\<Kennung>\...). Steht so ein Pfad
//  in der gemeinsamen Datenbank, kann ihn nur der öffnen, der ihn gespeichert hat.
//  Regel überall:
//    * Speichern: der eigene Benutzerordner wird zu {USERPROFILE}.
//    * Lesen: {USERPROFILE} und der Benutzerordner eines anderen werden zum
//      eigenen Benutzerordner. C:\Users\Public und Default bleiben, wie sie sind.
//  VBA-Vergleich: Environ("USERPROFILE") statt eines festen „C:\Users\Name“.
// =====================================================================

using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

public static class BenutzerPfad
{
    public const string Platzhalter = "{USERPROFILE}";

    private static string Ich => Environment.GetFolderPath(Environment.SpecialFolder.UserProfile).TrimEnd('\\');

    // Benutzerordner am Anfang des Werts oder nach „;“ (Listen), z. B. „C:\Users\X12345\“
    private static readonly Regex Fremd = new(@"(?<=^|;\s*)[A-Za-z]:\\Users\\(?<wer>[^\\;]+)(?=\\)", RegexOptions.IgnoreCase);
    private static readonly HashSet<string> Gemeinsam = new(StringComparer.OrdinalIgnoreCase) { "Public", "Default", "Default User", "All Users" };

    /// <summary>Zum Speichern: eigener Benutzerordner am Anfang (oder nach „;“) wird {USERPROFILE}.</summary>
    public static string? FuerDatenbank(string? wert)
    {
        if (string.IsNullOrEmpty(wert)) return wert;
        string ich = Ich;
        if (ich.Length <= 3) return wert;
        return Fremd.Replace(wert, m => string.Equals(m.Value, ich, StringComparison.OrdinalIgnoreCase) ? Platzhalter : m.Value);
    }

    /// <summary>
    /// Beim Lesen: Benutzerordner eines anderen wird der eigene. {USERPROFILE} bleibt stehen (für Einstellungen, die
    /// den Platzhalter selbst auflösen und im Grunddaten-Fenster so angezeigt werden).
    /// </summary>
    public static string? FremdeAnpassen(string? wert)
    {
        if (string.IsNullOrEmpty(wert) || wert.IndexOf(":\\Users\\", StringComparison.OrdinalIgnoreCase) < 0) return wert;
        string ich = Ich;
        if (ich.Length <= 3) return wert;
        return Fremd.Replace(wert, m => Gemeinsam.Contains(m.Groups["wer"].Value) ? m.Value : ich);
    }

    /// <summary>Beim Lesen eines Pfads, der gleich benutzt wird: {USERPROFILE} auflösen und fremde Benutzerordner anpassen.</summary>
    public static string? AusDatenbank(string? wert)
    {
        if (string.IsNullOrEmpty(wert)) return wert;
        return FremdeAnpassen(wert.Replace(Platzhalter, Ich, StringComparison.OrdinalIgnoreCase));
    }
}
