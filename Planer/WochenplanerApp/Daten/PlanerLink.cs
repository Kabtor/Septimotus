// =====================================================================
//  PlanerLink.cs – Links, die den Planer an einem Eintrag öffnen
// =====================================================================
//  1.709 (Anwender 26.12.2026): In einer Mail steht ein Link wie
//      septimotus://eintrag/1234/2027-01-18
//  Klick darauf startet den Planer (oder holt den offenen nach vorne)
//  und springt zu Eintrag 1234 in der Woche vom 18.01.2027.
//
//  Damit Windows weiß, welches Programm „septimotus://“ öffnet, trägt
//  der Planer sich bei jedem Start unter HKEY_CURRENT_USER ein
//  (Software\Classes\septimotus). Das braucht KEINE Adminrechte und
//  gilt nur für den angemeldeten Windows-Benutzer.
//
//  VBA-Vergleich: wie ein Hyperlink auf eine Excel-Zelle
//  ("Mappe.xlsb#Blatt!A1"), nur für den Planer.
// =====================================================================

using System.Globalization;
using System.IO;

namespace Wochenplaner.Daten;

public static class PlanerLink
{
    public const string Schema = "septimotus";

    /// <summary>Link auf einen Eintrag (Plugins dürfen ihn genauso selbst zusammensetzen).</summary>
    public static string Eintrag(int einsatzId, DateOnly datum) =>
        $"{Schema}://eintrag/{einsatzId}/{datum.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}";

    /// <summary>Ist das Programm-Argument ein solcher Link? Dann Eintrag und Tag herauslesen.</summary>
    public static bool Lesen(string? text, out int einsatzId, out DateOnly datum)
    {
        einsatzId = 0; datum = default;
        if (string.IsNullOrWhiteSpace(text) || !text.Trim().StartsWith(Schema + "://", StringComparison.OrdinalIgnoreCase)) return false;
        var teile = text.Trim().Substring(Schema.Length + 3).Trim('/').Split('/');
        return teile.Length >= 3 && teile[0].Equals("eintrag", StringComparison.OrdinalIgnoreCase)
               && int.TryParse(teile[1], NumberStyles.None, CultureInfo.InvariantCulture, out einsatzId)
               && DateOnly.TryParseExact(teile[2], "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out datum);
    }

    /// <summary>
    /// Bei jedem Start: „septimotus://“ auf dieses Programm zeigen lassen (nur HKCU, ohne Admin).
    /// Mit „dotnet run“ gestartet (Programm = dotnet.exe) wird nichts eingetragen.
    /// </summary>
    public static void Registrieren()
    {
        if (!OperatingSystem.IsWindows()) return;
        try
        {
            string? exe = Environment.ProcessPath;
            if (exe == null) return;
            // 1.718 (Anwender 26.12.2026: Link in der Mail -> „Holen Sie sich eine App“): Bei uns startet der Planer als
            // „dotnet Wochenplaner.dll“ (eigene .exe ist gesperrt). Dann dotnet.exe MIT der dll eintragen, statt gar nichts.
            // VBA-Vergleich: in der Verknüpfung steht „excel.exe "Mappe.xlsm"“ statt nur der Mappe.
            string befehl;
            if (Path.GetFileNameWithoutExtension(exe).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            {
                string dll = Path.GetFullPath(Environment.GetCommandLineArgs()[0]);
                if (!dll.EndsWith(".dll", StringComparison.OrdinalIgnoreCase) || !File.Exists(dll)) return;   // z. B. „dotnet run“
                befehl = $"\"{exe}\" \"{dll}\" \"%1\"";
            }
            else befehl = $"\"{exe}\" \"%1\"";
            using var schluessel = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + Schema);
            using var cmd = schluessel.CreateSubKey(@"shell\open\command");
            if (cmd.GetValue("") as string == befehl) return;   // steht schon so drin
            schluessel.SetValue("", "URL:Planer-Link");
            schluessel.SetValue("URL Protocol", "");
            cmd.SetValue("", befehl);
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Planer-Link eintragen", f); }
    }

    // ---- Übergabe an den schon laufenden Planer (zweiter Start, EinmalStarten.cs) ----
    private static string Ablage(string kennung) => Path.Combine(Path.GetTempPath(), "Planer_" + kennung + "_link.txt");

    internal static void Hinterlegen(string kennung, string link)
    {
        try { File.WriteAllText(Ablage(kennung), link); } catch (Exception) { /* dann kommt nur das Fenster nach vorne */ }
    }

    internal static string? Abholen(string kennung)
    {
        try
        {
            string datei = Ablage(kennung);
            if (!File.Exists(datei)) return null;
            string text = File.ReadAllText(datei);
            File.Delete(datei);
            return text;
        }
        catch (Exception) { return null; }
    }
}
