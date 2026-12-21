// =====================================================================
//  Erweiterungen/PluginLader.cs – Plugins beim Start finden und laden
// =====================================================================
//  1.257 (Etappe 2): Zuerst kommen die für alle freigegebenen Plugins aus
//  der Datenbank (Tabelle erweiterung). Der Planer legt jede Datei in einen
//  Zwischenordner (%LOCALAPPDATA%\Wochenplaner\Plugins\<Prüfsumme>) und
//  lädt sie von dort. Danach, nur zum Testen auf diesem Rechner:
//  Gesucht wird im Ordner "Plugins" neben der Einstellungsdatei
//  (planer.einstellungen.json) und, falls anders, neben dem Programm:
//    Plugins\Name.dll              (Plugin ohne weitere Dateien)
//    Plugins\Name\Name.dll         (Plugin mit eigenen Zusatz-DLLs)
//  1.268: Eigene Plugins (nur für mich, kein Recht nötig) liegen in
//  %LOCALAPPDATA%\Wochenplaner\Eigene\Plugins. Sie werden wie die aus der
//  Datenbank erst in den Zwischenordner kopiert, damit man die Datei
//  jederzeit entfernen oder ersetzen kann.
//  Fehler beim Laden halten den Planer nicht auf: Das Plugin steht dann
//  mit dem Fehlertext in Grunddaten › Erweiterungen, und der Fehler kommt
//  ins Fehlerprotokoll.
//  Ausgeschaltete Plugins stehen in planer.einstellungen.json bei
//  "PluginsAus" (Dateinamen, mit ; getrennt). Das gilt nur für diesen Rechner.
//  Sicherheit P2: Gibt es eine planer.pluginschluessel.json, lädt der Planer
//  Plugins aus der Datenbank nur noch mit passender Unterschrift
//  (Daten/PluginSignatur.cs). Eigene Plugins und Plugins aus dem Ordner
//  wirken nur auf diesem Rechner und brauchen keine Unterschrift.
//  VBA-Vergleich: wie Workbooks.Open für jedes Add-In in einem Ordner,
//  mit "On Error Resume Next" je Datei.
// =====================================================================

using System.IO;
using System.Reflection;
using Wochenplaner.Daten;

namespace Wochenplaner.Erweiterungen;

/// <summary>Ein gefundenes Plugin: Datei, geladenes Objekt (oder null) und Zustand.</summary>
public sealed class PluginEintrag
{
    public required string Datei { get; init; }
    /// <summary>1.257: aus der Datenbank (für alle) oder aus dem Ordner (nur dieser Rechner)?</summary>
    public bool AusDatenbank { get; init; }
    /// <summary>1.268: eigenes Plugin (nur für mich); Datei = die Datei im eigenen Ordner.</summary>
    public bool Eigen { get; init; }
    /// <summary>1.257: Zeile in der Tabelle erweiterung (nur AusDatenbank).</summary>
    public int? ErweiterungId { get; init; }
    public IPlanerPlugin? Plugin { get; set; }
    public bool Aus { get; set; }
    public string? Fehler { get; set; }

    public string Dateiname => Path.GetFileName(Datei);
    public string Name => Plugin?.Name ?? Path.GetFileNameWithoutExtension(Datei);
    public string Zustand => Aus ? "ausgeschaltet" : Fehler != null ? "Fehler: " + Fehler : Plugin != null ? "läuft" : "kein Plugin gefunden";
}

public static partial class PluginLader
{
    /// <summary>Alle beim Start gefundenen Plugins (auch ausgeschaltete und fehlerhafte).</summary>
    public static List<PluginEintrag> Alle { get; } = new();

    /// <summary>Sicherheit P2: true = es gibt vertraute Schlüssel, Plugins aus der Datenbank brauchen eine Unterschrift.</summary>
    public static bool SignaturPflicht { get; private set; }

    public const string NichtSigniertText = "nicht signiert – wird aus Sicherheitsgründen nicht geladen";

    /// <summary>Ordner, in den neue Plugins kommen (neben der Einstellungsdatei).</summary>
    public static string HauptOrdner { get; private set; } = Path.Combine(AppContext.BaseDirectory, "Plugins");

    /// <summary>
    /// Plugins laden. Einmal beim Programmstart, wenn die Datenbank offen ist:
    /// erst die freigegebenen aus der Datenbank, dann die aus dem Ordner (gleicher Dateiname: die aus der Datenbank gilt).
    /// </summary>
    /// <param name="vertraut">Nur für Tests: vertraute Schlüssel vorgeben statt aus planer.pluginschluessel.json lesen.</param>
    /// <param name="benutzerId">1.616: wer angemeldet ist (nur wer das Recht 'erweiterungen' hat, räumt abgelöste Plugins aus der Datenbank).</param>
    public static void Laden(PlanerDatenbank? db, List<string>? vertraut = null, int? benutzerId = null)
    {
        Alle.Clear();
        var ausDb = new List<PluginEintrag>();
        vertraut ??= PluginSignatur.VertrauteSchluessel();
        SignaturPflicht = vertraut.Count > 0;
        if (db != null)
        {
            try
            {
                foreach (var (e, inhalt) in db.LadeFreigegebenePlugins())
                {
                    // 1.616: Ein abgelöstes Plugin (seine Aufgabe steckt inzwischen im Planer) kann der Planer
                    // selbst aus der Datenbank nehmen. Welche das sind, steht in einer eigenen Datei
                    // (AbgeloestAusDatenbank weiter unten); gibt es sie nicht, passiert hier nichts.
                    bool entfernt = false;
                    AbgeloestAusDatenbank(db, benutzerId, e, ref entfernt);
                    if (entfernt) continue;
                    PluginEintrag eintrag;
                    // Sicherheit P2: erst die Unterschrift prüfen, dann erst die Datei überhaupt ablegen
                    if (SignaturPflicht && !PluginSignatur.Pruefen(inhalt, e.Signatur, vertraut))
                    {
                        eintrag = new PluginEintrag { Datei = e.DateiName, AusDatenbank = true, ErweiterungId = e.Id, Fehler = NichtSigniertText };
                        Fehlerprotokoll.Schreiben("Plugin laden (Datenbank): " + e.DateiName,
                            new System.Security.SecurityException("Plugin " + NichtSigniertText));
                        ausDb.Add(eintrag);
                        continue;
                    }
                    try
                    {
                        string datei = Zwischenablegen(e.DateiName, inhalt);
                        eintrag = new PluginEintrag { Datei = datei, AusDatenbank = true, ErweiterungId = e.Id };
                        try { eintrag.Plugin = Erzeugen(datei); }
                        catch (Exception f)
                        {
                            eintrag.Fehler = (f as TargetInvocationException)?.InnerException?.Message ?? f.Message;
                            Fehlerprotokoll.Schreiben("Plugin laden (Datenbank): " + e.DateiName, f);
                        }
                    }
                    catch (Exception f)
                    {
                        eintrag = new PluginEintrag { Datei = e.DateiName, AusDatenbank = true, ErweiterungId = e.Id, Fehler = f.Message };
                        Fehlerprotokoll.Schreiben("Plugin ablegen: " + e.DateiName, f);
                    }
                    ausDb.Add(eintrag);
                }
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Plugins aus der Datenbank", f); }
        }
        // 1.268: eigene Plugins (gleicher Dateiname wie eines aus der Datenbank: das aus der Datenbank gilt)
        foreach (var datei in EigeneDateien())
        {
            if (ausDb.Any(e => e.Dateiname.Equals(Path.GetFileName(datei), StringComparison.OrdinalIgnoreCase))) continue;
            var eintrag = new PluginEintrag { Datei = datei, Eigen = true };
            try { eintrag.Plugin = Erzeugen(Zwischenablegen(Path.GetFileName(datei), File.ReadAllBytes(datei))); }
            catch (Exception f)
            {
                eintrag.Fehler = (f as TargetInvocationException)?.InnerException?.Message ?? f.Message;
                Fehlerprotokoll.Schreiben("Eigenes Plugin laden: " + datei, f);
            }
            ausDb.Add(eintrag);
        }
        var aus = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var ordner = new List<string>();
        try
        {
            var e = Einstellungen.Laden();
            HauptOrdner = Path.Combine(e.Ordner, "Plugins");
            foreach (var name in (e.PluginsAus ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                aus.Add(name);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Plugins: Einstellungen", stillerFehler); }
        ordner.Add(HauptOrdner);
        string nebenProgramm = Path.Combine(AppContext.BaseDirectory, "Plugins");
        if (!string.Equals(Path.GetFullPath(nebenProgramm), Path.GetFullPath(HauptOrdner), StringComparison.OrdinalIgnoreCase))
            ordner.Add(nebenProgramm);
        AbgeloestesAusOrdnern(ordner, ausDb);   // 1.616: vor dem Laden, eine geladene Datei ließe sich nicht mehr löschen
        LadenAus(ordner, aus, ausDb);
    }

    // ---- 1.616: abgelöste Plugins ----------------------------------------
    //  Drei Stellen fragen nach, ob ein Plugin abgelöst ist. Die Antworten stehen in einer eigenen
    //  Datei dieser Klasse. Fehlt sie, bleiben diese Methoden leer und die Aufrufe fallen beim
    //  Übersetzen weg (so arbeitet "partial" in C#).
    //  VBA-Vergleich: wie "If ModulVorhanden Then Application.Run ..." – ohne das Modul passiert nichts.
    static partial void AbgeloestAusDatenbank(PlanerDatenbank db, int? benutzerId, Erweiterung eintrag, ref bool entfernt);
    static partial void AbgeloestesAusOrdnern(List<string> ordner, List<PluginEintrag> ausDatenbank);
    static partial void AbgeloestPruefen(PluginEintrag eintrag, ref bool abgeloest);

    /// <summary>1.268: Ordner für eigene Plugins (nur für mich, auf diesem Rechner).</summary>
    public static string EigenerOrdner =>
        Path.Combine(Fehlerprotokoll.Ordner, "Eigene", "Plugins");

    /// <summary>Die eigenen Plugin-Dateien (nur .dll direkt im Ordner).</summary>
    public static List<string> EigeneDateien()
    {
        try { return Directory.Exists(EigenerOrdner) ? Directory.GetFiles(EigenerOrdner, "*.dll").OrderBy(d => d).ToList() : new(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return new(); }
    }

    /// <summary>Zwischenordner für Plugins aus der Datenbank (je Prüfsumme ein Unterordner).</summary>
    public static string ZwischenOrdner =>
        Path.Combine(Fehlerprotokoll.Ordner, "Plugins");

    /// <summary>
    /// Datei aus der Datenbank in den Zwischenordner legen (nur wenn sie dort noch nicht genau so liegt).
    /// Je Prüfsumme ein eigener Unterordner: Eine neue Version überschreibt nie eine gerade geladene Datei.
    /// </summary>
    private static string Zwischenablegen(string dateiName, byte[] inhalt)
    {
        string summe = PlanerDatenbank.Pruefsumme(inhalt);
        string ordner = Path.Combine(ZwischenOrdner, summe[..16]);
        string datei = Path.Combine(ordner, Path.GetFileName(dateiName));
        if (File.Exists(datei) && PlanerDatenbank.Pruefsumme(File.ReadAllBytes(datei)) == summe) return datei;
        Directory.CreateDirectory(ordner);
        File.WriteAllBytes(datei, inhalt);
        return datei;
    }

    /// <summary>Plugins aus diesen Ordnern laden (auch für die Tests).</summary>
    public static void LadenAus(IEnumerable<string> ordner, ISet<string> aus, List<PluginEintrag>? ausDatenbank = null)
    {
        Alle.Clear();
        if (ausDatenbank != null) Alle.AddRange(ausDatenbank);
        // 1.593: Nur ein Plugin aus der Datenbank, das hier auch LÄUFT, hat Vorrang. Braucht es z. B. einen neueren
        // Planer (ein Kollege mit neuerem Stand hat es eingespielt), gilt das mitgelieferte aus dem Programmordner
        // (Anwender 17.12.2026: sonst fehlte das Firmen-Plugin ganz – anderes Design, neutrales Startbild).
        var schonDa = new HashSet<string>(Alle.Where(e => e.Plugin != null && e.Fehler == null).Select(e => e.Dateiname),
                                          StringComparer.OrdinalIgnoreCase);
        foreach (var datei in ordner.SelectMany(DateienIn).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (schonDa.Contains(Path.GetFileName(datei))) continue;   // die aus der Datenbank gilt
            var eintrag = new PluginEintrag { Datei = datei, Aus = aus.Contains(Path.GetFileName(datei)) };
            if (eintrag.Aus) { if (!Alle.Any(e => e.Dateiname.Equals(eintrag.Dateiname, StringComparison.OrdinalIgnoreCase))) Alle.Add(eintrag); continue; }
            try { eintrag.Plugin = Erzeugen(datei); }
            catch (Exception f)
            {
                eintrag.Fehler = (f as TargetInvocationException)?.InnerException?.Message ?? f.Message;
                Fehlerprotokoll.Schreiben("Plugin laden: " + datei, f);
            }
            var kaputtAusDb = Alle.FirstOrDefault(e => e.AusDatenbank && e.Dateiname.Equals(eintrag.Dateiname, StringComparison.OrdinalIgnoreCase));
            if (kaputtAusDb != null)
            {
                if (eintrag.Plugin == null || eintrag.Fehler != null) continue;   // beide gehen nicht: die Meldung der Datenbank-Fassung bleibt
                Fehlerprotokoll.Schreiben("Plugin " + eintrag.Dateiname + ": Fassung aus der Datenbank geht hier nicht (" + kaputtAusDb.Fehler +
                                          "), nehme die aus dem Programmordner", new InvalidOperationException(kaputtAusDb.Fehler));
                Alle.Remove(kaputtAusDb);
            }
            Alle.Add(eintrag);
            schonDa.Add(eintrag.Dateiname);
        }
    }

    /// <summary>Plugins\X.dll und Plugins\X\X.dll</summary>
    private static IEnumerable<string> DateienIn(string ordner)
    {
        if (!Directory.Exists(ordner)) yield break;
        foreach (var dll in Directory.GetFiles(ordner, "*.dll").OrderBy(d => d))
            yield return dll;
        foreach (var unter in Directory.GetDirectories(ordner).OrderBy(d => d))
        {
            string dll = Path.Combine(unter, Path.GetFileName(unter) + ".dll");
            if (File.Exists(dll)) yield return dll;
        }
    }

    /// <summary>DLL laden und die erste Klasse mit IPlanerPlugin anlegen.</summary>
    private static IPlanerPlugin? Erzeugen(string datei)
    {
        // LoadFrom: Zusatz-DLLs im selben Ordner findet .NET dann von selbst
        var assembly = Assembly.LoadFrom(datei);
        Type[] typen;
        try { typen = assembly.GetTypes(); }
        catch (ReflectionTypeLoadException f) { typen = f.Types.Where(t => t != null).ToArray()!; }
        var typ = typen.FirstOrDefault(t => t is { IsClass: true, IsAbstract: false } && typeof(IPlanerPlugin).IsAssignableFrom(t));
        if (typ == null) return null;
        var plugin = (IPlanerPlugin)Activator.CreateInstance(typ)!;
        if (plugin.Schnittstelle > PlanerSchnittstelle.Version)
            throw new InvalidOperationException(
                $"braucht einen neueren Planer (Schnittstelle {plugin.Schnittstelle}, dieser Planer hat {PlanerSchnittstelle.Version})");
        return plugin;
    }

    /// <summary>
    /// 1.257: Vor dem Einspielen in die Datenbank nachsehen, was in der Datei steckt (Name, Version ...).
    /// Die Datei wird dafür in einem eigenen, wieder entladbaren Bereich geladen.
    /// Liefert null, wenn die Datei kein Plugin enthält; wirft bei einer kaputten Datei.
    /// </summary>
    public static (string Name, string Version, string Herausgeber, string Beschreibung)? Pruefen(byte[] inhalt)
    {
        var bereich = new System.Runtime.Loader.AssemblyLoadContext("Plugin pruefen", isCollectible: true);
        try
        {
            using var strom = new MemoryStream(inhalt);
            var assembly = bereich.LoadFromStream(strom);
            Type[] typen;
            try { typen = assembly.GetTypes(); }
            catch (ReflectionTypeLoadException f) { typen = f.Types.Where(t => t != null).ToArray()!; }
            var typ = typen.FirstOrDefault(t => t is { IsClass: true, IsAbstract: false } && typeof(IPlanerPlugin).IsAssignableFrom(t));
            if (typ == null) return null;
            var p = (IPlanerPlugin)Activator.CreateInstance(typ)!;
            if (p.Schnittstelle > PlanerSchnittstelle.Version)
                throw new InvalidOperationException(
                    $"Das Plugin braucht einen neueren Planer (Schnittstelle {p.Schnittstelle}, dieser Planer hat {PlanerSchnittstelle.Version}).");
            return (p.Name, p.Version, p.Herausgeber, p.Beschreibung);
        }
        finally { bereich.Unload(); }
    }

    /// <summary>Alle geladenen Plugins starten. Fehler eines Plugins halten die anderen nicht auf.</summary>
    /// <summary>Name des Plugins, das gerade startet (für Fehlermeldungen seiner Regeln).</summary>
    public static string? StartetGerade { get; private set; }

    public static void Starten(IPlanerKontext kontext)
    {
        foreach (var e in Alle.Where(e => e.Plugin != null && e.Fehler == null))
        {
            // 1.615: Ein abgelöstes Plugin (seine Aufgabe steckt inzwischen im Planer) nicht starten,
            // sonst kämen alle Fragen doppelt.
            bool abgeloest = false;
            AbgeloestPruefen(e, ref abgeloest);
            if (abgeloest) { e.Aus = true; continue; }
            StartetGerade = e.Name;
            try { e.Plugin!.Starten(kontext); }
            catch (Exception f)
            {
                e.Fehler = "beim Starten: " + f.Message;
                Fehlerprotokoll.Schreiben("Plugin starten: " + e.Datei, f);
            }
        }
        StartetGerade = null;
    }
}
