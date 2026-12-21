// =====================================================================
//  Aktualisierung.cs – gibt es eine neuere Version des Planers?
// =====================================================================
//  Beim Start schaut der Planer (im Hintergrund) nach, ob es eine neuere
//  Version gibt. Woher, steht in planer.einstellungen.json unter
//  "UpdateQuelle":
//    ""                         aus (Standard; z. B. wenn die IT installiert
//                               oder eine .bat die Updates holt)
//    "github:Besitzer/Projekt"  neuestes Release auf GitHub
//    "C:\Pfad\zum\Ordner"       Ordner mit den Release-Zips
//  Die Zips heißen  Septimotus-<Version>-win-x64.zip        (mit .NET)
//              und  Septimotus-<Version>-win-x64-klein.zip  (braucht .NET)
//
//  Ablauf beim Aktualisieren (HauptFenster.Aktualisierung.cs):
//    1. Zip in %LOCALAPPDATA%\Wochenplaner\Update laden, Prüfsumme prüfen
//    2. auspacken
//    3. kleines Hilfsskript starten, Planer beenden
//    4. das Skript wartet, bis der Planer zu ist, kopiert die neuen Dateien
//       über die alten (Einstellungen und Datenbanken bleiben) und startet
//       den Planer neu
//  1.620: Automatisch (Standard, Einstellung UpdateAutomatisch): Schritt 1-2
//  laufen still im Hintergrund, Schritt 3-4 erst, wenn der Nutzer den
//  Planer ohnehin schließt (dann ohne Neustart). Fährt Windows gerade
//  herunter, wird nicht kopiert (das Skript könnte mittendrin abbrechen);
//  dann beim nächsten Mal. Ohne Automatik: Rückfrage wie bisher.
//  1.621: Kopiert wird in einen Nebenordner, dann werden die Ordner per
//  Umbenennen getauscht (OrdnerTauschBefehle). So liegt nach einem Absturz
//  nie ein Gemisch aus alter und neuer Version im Programmordner.
//  Ein laufendes Programm kann seine eigenen Dateien nicht überschreiben,
//  deshalb der Umweg über das Skript.
//
//  Darf man im Programmordner nicht schreiben (z. B. von der IT unter
//  C:\Programme installiert), gibt es nur einen Hinweis.
//
//  VBA-Vergleich: wie ein Add-In, das beim Öffnen auf dem Netzlaufwerk
//  nach einer neueren .xlam schaut und sie nach Rückfrage austauscht.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Eine gefundene neuere Version.</summary>
/// <param name="Pruefsumme">SHA-256 als Hex-Text (von GitHub), null = unbekannt.</param>
public sealed record UpdateAngebot(Version Version, string Name, string Quelle, string? Pruefsumme, string? Notizen);

public static class Aktualisierung
{
    /// <summary>
    /// Update-Quelle, wenn in planer.einstellungen.json nichts steht. Intern aus ("", die Updates
    /// holt dort Wochenplaner_starten.bat); die öffentliche Fassung setzt hier ihr GitHub-Projekt ein.
    /// </summary>
    public const string Vorgabe = "github:Kabtor/Septimotus";

    /// <summary>Ordner für Download und Auspacken (gehört nur diesem Nutzer).</summary>
    public static string Arbeitsordner =>
        Path.Combine(Fehlerprotokoll.Ordner, "Update");

    /// <summary>Ordner, in dem das laufende Programm liegt.</summary>
    public static string Programmordner => AppContext.BaseDirectory;

    /// <summary>Läuft die Fassung mit eingebautem .NET (self-contained)? Dann liegt hostfxr.dll daneben.</summary>
    public static bool MitDotnet => File.Exists(Path.Combine(Programmordner, "hostfxr.dll"));

    /// <summary>Aus dem Quellcode gestartet (dotnet run)? Dann nie aktualisieren.</summary>
    public static bool AusQuellcode =>
        Programmordner.Replace('\\', '/').Contains("/bin/Debug/", StringComparison.OrdinalIgnoreCase)
        || Programmordner.Replace('\\', '/').Contains("/bin/Release/", StringComparison.OrdinalIgnoreCase);

    /// <summary>Darf dieser Nutzer im Programmordner schreiben? (Probedatei anlegen und löschen)</summary>
    public static bool ProgrammordnerBeschreibbar()
    {
        try
        {
            string probe = Path.Combine(Programmordner, $".schreibprobe_{Guid.NewGuid():N}");
            File.WriteAllText(probe, "");
            File.Delete(probe);
            return true;
        }
        catch { return false; }
    }

    /// <summary>"1.273" aus "v1.273", "Septimotus-1.273-win-x64.zip" usw.; null wenn keine Nummer drin ist.</summary>
    public static Version? VersionAus(string? text)
    {
        var m = Regex.Match(text ?? "", @"(\d+)\.(\d+)(?:\.(\d+))?");
        if (!m.Success) return null;
        return m.Groups[3].Success
            ? new Version(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value))
            : new Version(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value));
    }

    /// <summary>Die eigene Version (aus der csproj, z. B. 1.272).</summary>
    public static Version EigeneVersion => VersionAus(Programmversion.Nummer) ?? new Version(0, 0);

    /// <summary>Passt dieser Dateiname zur laufenden Fassung (mit oder ohne eingebautes .NET)?</summary>
    public static bool PasstZurFassung(string name, bool mitDotnet)
    {
        if (!name.StartsWith("Septimotus-", StringComparison.OrdinalIgnoreCase) || !name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            return false;
        bool klein = name.EndsWith("-klein.zip", StringComparison.OrdinalIgnoreCase);
        return mitDotnet ? !klein : klein;
    }

    /// <summary>
    /// Nach einer neueren Version suchen. null = keine (oder Quelle aus/nicht erreichbar).
    /// Fehler (kein Netz, GitHub gesperrt ...) landen nur im Fehlerprotokoll: der Start soll nie daran scheitern.
    /// </summary>
    public static async Task<UpdateAngebot?> SuchenAsync(string? quelle, CancellationToken abbruch = default)
    {
        quelle = (quelle ?? "").Trim();
        if (quelle == "" || AusQuellcode) return null;
        try
        {
            var angebot = quelle.StartsWith("github:", StringComparison.OrdinalIgnoreCase)
                ? await GitHubAsync(quelle["github:".Length..].Trim(), abbruch)
                : AusOrdner(quelle, MitDotnet);
            return angebot != null && angebot.Version > EigeneVersion ? angebot : null;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Update suchen", f);
            return null;
        }
    }

    private static HttpClient NeuerClient()
    {
        var c = new HttpClient { Timeout = TimeSpan.FromSeconds(30) };
        c.DefaultRequestHeaders.UserAgent.ParseAdd("Septimotus-Update");   // GitHub verlangt einen User-Agent
        return c;
    }

    /// <summary>Neuestes Release auf GitHub (öffentliche Schnittstelle, ohne Anmeldung).</summary>
    private static async Task<UpdateAngebot?> GitHubAsync(string projekt, CancellationToken abbruch)
    {
        if (!Regex.IsMatch(projekt, @"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$")) return null;
        using var client = NeuerClient();
        using var antwort = await client.GetAsync($"https://api.github.com/repos/{projekt}/releases/latest", abbruch);
        if (!antwort.IsSuccessStatusCode) return null;
        using var json = JsonDocument.Parse(await antwort.Content.ReadAsStringAsync(abbruch));
        var r = json.RootElement;
        var version = VersionAus(r.GetProperty("tag_name").GetString());
        if (version == null) return null;
        string? notizen = r.TryGetProperty("body", out var b) ? b.GetString() : null;
        foreach (var a in r.GetProperty("assets").EnumerateArray())
        {
            string name = a.GetProperty("name").GetString() ?? "";
            if (!PasstZurFassung(name, MitDotnet)) continue;
            string url = a.GetProperty("browser_download_url").GetString() ?? "";
            if (!url.StartsWith("https://github.com/", StringComparison.OrdinalIgnoreCase)) continue;
            // GitHub nennt die Prüfsumme als "sha256:abc..." (fehlt bei älteren Releases)
            string? summe = a.TryGetProperty("digest", out var d) && d.GetString() is { } dg && dg.StartsWith("sha256:")
                ? dg["sha256:".Length..] : null;
            return new UpdateAngebot(version, name, url, summe, notizen);
        }
        return null;
    }

    /// <summary>Höchste passende Zip in einem Ordner (z. B. Netzlaufwerk).</summary>
    public static UpdateAngebot? AusOrdner(string ordner, bool mitDotnet)
    {
        if (!Directory.Exists(ordner)) return null;
        return Directory.GetFiles(ordner, "Septimotus-*.zip")
            .Where(f => PasstZurFassung(Path.GetFileName(f), mitDotnet))
            .Select(f => (Datei: f, Version: VersionAus(Path.GetFileName(f))))
            .Where(x => x.Version != null)
            .OrderByDescending(x => x.Version)
            .Select(x => new UpdateAngebot(x.Version!, Path.GetFileName(x.Datei), x.Datei, null, null))
            .FirstOrDefault();
    }

    /// <summary>
    /// Zip holen, prüfen und auspacken. Gibt den Ordner zurück, in dem die neue Wochenplaner.dll liegt.
    /// </summary>
    public static async Task<string> VorbereitenAsync(UpdateAngebot angebot, CancellationToken abbruch = default)
    {
        if (Directory.Exists(Arbeitsordner)) Directory.Delete(Arbeitsordner, true);
        Directory.CreateDirectory(Arbeitsordner);
        string zip = Path.Combine(Arbeitsordner, angebot.Name);

        if (angebot.Quelle.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            using var client = NeuerClient();
            client.Timeout = TimeSpan.FromMinutes(10);
            await using var netz = await client.GetStreamAsync(angebot.Quelle, abbruch);
            await using var datei = File.Create(zip);
            await netz.CopyToAsync(datei, abbruch);
        }
        else File.Copy(angebot.Quelle, zip);

        if (angebot.Pruefsumme is { } soll)
        {
            string ist;
            await using (var s = File.OpenRead(zip))
                ist = Convert.ToHexString(await SHA256.HashDataAsync(s, abbruch));
            if (!ist.Equals(soll, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Die heruntergeladene Datei ist beschädigt oder verändert (Prüfsumme stimmt nicht). Update abgebrochen.");
        }

        string ausgepackt = Path.Combine(Arbeitsordner, "neu");
        ZipFile.ExtractToDirectory(zip, ausgepackt);
        string? dll = Directory.GetFiles(ausgepackt, "Wochenplaner.dll", SearchOption.AllDirectories).FirstOrDefault();
        if (dll == null) throw new InvalidDataException("In der Zip steckt kein Planer (Wochenplaner.dll fehlt).");
        return Path.GetDirectoryName(dll)!;
    }

    /// <summary>
    /// Inhalt des Hilfsskripts: warten, bis der Planer zu ist, Dateien kopieren, neu starten.
    /// Einstellungen, Ansicht und Datenbanken im Programmordner bleiben, wie sie sind.
    /// </summary>
    /// <param name="ordnerTauschen">
    /// 1.621: true = sicherer Weg über einen Nebenordner (siehe OrdnerTauschBefehle). false = wie bis 1.620
    /// die neuen Dateien direkt über die alten kopieren (nur, wenn man neben dem Programmordner nichts
    /// anlegen darf).
    /// </param>
    public static string SkriptText(int prozessId, string neu, string programmordner, string startDatei, string? startArgument,
                                    bool neuStarten = true, bool ordnerTauschen = false)
    {
        string start = startArgument == null ? $"\"{startDatei}\"" : $"\"{startDatei}\" \"{startArgument}\"";
        string merker = Path.Combine(Arbeitsordner, Fehlermerker);
        var zeilen = new List<string>
        {
            "@echo off",
            "chcp 65001 >nul",
            "echo Septimotus wird aktualisiert ...",
            ":warten",
            $"tasklist /FI \"PID eq {prozessId}\" | find \"{prozessId}\" >nul && (timeout /t 1 /nobreak >nul & goto warten)",
        };
        if (ordnerTauschen)
            zeilen.AddRange(OrdnerTauschBefehle(neu, programmordner, merker));
        else
        {
            zeilen.Add($"robocopy \"{neu.TrimEnd('\\')}\" \"{programmordner.TrimEnd('\\')}\" /E /R:5 /W:1 {Behalten} /NFL /NDL /NJH /NJS /NP >nul");
            // Fehler: Merker schreiben, der Planer meldet es beim nächsten Start (FehlgeschlagenMelden)
            zeilen.Add($"if errorlevel 8 echo fehlgeschlagen> \"{merker}\"");
        }
        // 1.620: beim automatischen Update (Planer wurde vom Nutzer geschlossen) nicht wieder starten
        zeilen.Add(neuStarten ? $"start \"\" {start}" : "rem ohne Neustart");
        zeilen.Add("");
        return string.Join("\r\n", zeilen);
    }

    /// <summary>Dateien, die ein Update nie überschreibt (robocopy /XF).</summary>
    private const string Behalten = "/XF planer.einstellungen.json planer.ansicht.json *.db *.db-wal *.db-shm";

    /// <summary>
    /// 1.621 (Anwender 21.12.2026: „was, wenn der Rechner beim Kopieren abstürzt?“): Update über einen Nebenordner.
    ///   1. Programmordner komplett nach „Programm.neu“ kopieren (mit Einstellungen, Datenbanken, eigenen Plugins)
    ///   2. neue Version über „Programm.neu“ kopieren (Einstellungen und Datenbanken bleiben)
    ///   3. „Programm“ in „Programm.alt“ umbenennen, „Programm.neu“ in „Programm“, „Programm.alt“ löschen
    /// Bricht etwas in 1. oder 2. ab (Absturz, Strom weg), ist „Programm“ unberührt; der Rest von „Programm.neu“
    /// wird beim nächsten Mal weggeräumt. Umbenennen dauert nur Millisekunden. Klappt ein Umbenennen nicht
    /// (z. B. Explorer zeigt gerade den Ordner), bleibt die alte Version und der Planer meldet es beim nächsten Start.
    /// Einzige Lücke: Absturz genau zwischen den zwei Umbenennungen. Dann „Programm.alt“ von Hand in „Programm“ umbenennen.
    /// VBA-Vergleich: erst unter neuem Namen speichern (SaveCopyAs), dann die Dateien tauschen, statt die
    /// offene Mappe Stück für Stück zu überschreiben.
    /// </summary>
    public static IEnumerable<string> OrdnerTauschBefehle(string neu, string programmordner, string merker)
    {
        string alt = programmordner.TrimEnd('\\', '/');
        string name = alt.Split('\\', '/').Last();   // letzter Ordnername, z. B. "Programm"
        string vorbereitet = alt + ".neu";
        string weg = alt + ".alt";
        const string still = "/NFL /NDL /NJH /NJS /NP >nul";
        return new[]
        {
            $"if exist \"{vorbereitet}\" rd /s /q \"{vorbereitet}\"",
            $"if exist \"{weg}\" rd /s /q \"{weg}\"",
            $"robocopy \"{alt}\" \"{vorbereitet}\" /E /R:5 /W:1 {still}",
            "if errorlevel 8 goto fehler",
            $"robocopy \"{neu.TrimEnd('\\')}\" \"{vorbereitet}\" /E /R:5 /W:1 {Behalten} {still}",
            "if errorlevel 8 goto fehler",
            $"ren \"{alt}\" \"{name}.alt\" || goto fehler",
            $"ren \"{vorbereitet}\" \"{name}\" || (ren \"{weg}\" \"{name}\" & goto fehler)",
            $"rd /s /q \"{weg}\"",
            "goto fertig",
            ":fehler",
            $"if exist \"{vorbereitet}\" rd /s /q \"{vorbereitet}\"",
            $"echo fehlgeschlagen> \"{merker}\"",
            ":fertig",
        };
    }

    /// <summary>
    /// 1.621: Geht der sichere Weg? Dafür muss man neben dem Programmordner Ordner anlegen dürfen
    /// (bei einer Installation pro Nutzer unter %LOCALAPPDATA% ist das so).
    /// </summary>
    public static bool OrdnerTauschMoeglich()
    {
        try
        {
            string? oben = Path.GetDirectoryName(Programmordner.TrimEnd('\\', '/'));
            if (oben == null) return false;
            string probe = Path.Combine(oben, $".schreibprobe_{Guid.NewGuid():N}");
            Directory.CreateDirectory(probe);
            Directory.Delete(probe);
            return true;
        }
        catch { return false; }
    }

    private const string Fehlermerker = "fehlgeschlagen.txt";

    /// <summary>1.620: Merker mit der Version, die beim Beenden eingespielt wurde (für die Meldung beim nächsten Start).</summary>
    private const string Erwartetmerker = "erwartet.txt";

    /// <summary>
    /// 1.620: Fertig geladenes und ausgepacktes Update, das beim Beenden eingespielt wird (null = keins).
    /// VBA-Vergleich: eine Modul-Variable, die bis zum Workbook_BeforeClose gemerkt wird.
    /// </summary>
    public static (Version Version, string Ordner)? Bereit { get; set; }

    /// <summary>1.620: Fährt Windows gerade herunter oder meldet sich der Nutzer ab? (App.xaml.cs, SessionEnding)</summary>
    public static bool WindowsEndet { get; set; }

    /// <summary>
    /// 1.620: Beim Beenden des Planers aufrufen (App.xaml.cs, Exit). Liegt ein fertiges Update bereit,
    /// wird es jetzt eingespielt, ohne den Planer neu zu starten. Fehler nur ins Protokoll.
    /// </summary>
    public static void BeimBeendenEinspielen()
    {
        if (Bereit is not { } b || WindowsEndet) return;
        try
        {
            File.WriteAllText(Path.Combine(Arbeitsordner, Erwartetmerker), b.Version.ToString());
            Starten(b.Ordner, neuStarten: false);
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Update beim Beenden", f); }
    }

    /// <summary>
    /// 1.620: Wurde beim letzten Beenden ein Update eingespielt und läuft jetzt diese Version?
    /// Gibt dann die Version zurück (einmal melden reicht, Merker wird gelöscht), sonst null.
    /// </summary>
    public static Version? GeradeAktualisiert()
    {
        try
        {
            string merker = Path.Combine(Arbeitsordner, Erwartetmerker);
            if (!File.Exists(merker)) return null;
            var soll = VersionAus(File.ReadAllText(merker));
            File.Delete(merker);
            return soll != null && EigeneVersion >= soll ? EigeneVersion : null;
        }
        catch { return null; }
    }

    /// <summary>
    /// Ist das letzte Update beim Kopieren gescheitert? Gibt dann true zurück und löscht den Merker
    /// (einmal melden reicht). Danach läuft einfach die alte Version weiter.
    /// </summary>
    public static bool LetztesFehlgeschlagen()
    {
        try
        {
            string merker = Path.Combine(Arbeitsordner, Fehlermerker);
            if (!File.Exists(merker)) return false;
            File.Delete(merker);
            return true;
        }
        catch { return false; }
    }

    /// <summary>Hilfsskript schreiben und starten. Danach muss sich der Planer selbst beenden.</summary>
    public static void Starten(string neu, bool neuStarten = true)
    {
        string startDatei = Environment.ProcessPath ?? throw new InvalidOperationException("Programmpfad unbekannt.");
        // Mit "dotnet Wochenplaner.dll" gestartet: so auch wieder starten
        string? argument = Path.GetFileNameWithoutExtension(startDatei).Equals("dotnet", StringComparison.OrdinalIgnoreCase)
            ? Path.Combine(Programmordner, "Wochenplaner.dll") : null;
        string skript = Path.Combine(Arbeitsordner, "aktualisieren.cmd");
        File.WriteAllText(skript, SkriptText(Environment.ProcessId, neu, Programmordner, startDatei, argument, neuStarten,
                                                    ordnerTauschen: OrdnerTauschMoeglich()));
        Process.Start(new ProcessStartInfo("cmd.exe", $"/c \"{skript}\"")
        {
            UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = Arbeitsordner
        });
    }
}
