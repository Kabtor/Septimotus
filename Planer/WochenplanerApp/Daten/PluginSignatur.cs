// =====================================================================
//  Daten/PluginSignatur.cs – Plugins unterschreiben und prüfen (Sicherheit P2)
// =====================================================================
//  Warum: Plugins sind Programmcode. Ein Plugin aus der Tabelle erweiterung
//  läuft beim nächsten Start auf JEDEM Rechner. Die Prüfsumme in derselben
//  Zeile schützt nicht: Wer die Datei in der Datenbank austauschen kann,
//  kann auch die Prüfsumme neu ausrechnen.
//
//  Lösung: eine digitale Unterschrift (Signatur).
//    * Der Administrator legt EINMAL einen Signierschlüssel an. Der besteht
//      aus zwei Teilen: einem geheimen Teil (bleibt nur auf seinem Rechner,
//      mit Windows-Verschlüsselung DPAPI gesichert) und einem öffentlichen
//      Teil (darf jeder sehen).
//    * Beim Einspielen unterschreibt der Planer die Plugin-Datei mit dem
//      geheimen Teil. Die Unterschrift steht in erweiterung.signatur.
//    * Der öffentliche Teil kommt in die Datei planer.pluginschluessel.json
//      (neben das Programm und in den gemeinsamen Quellordner). Jeder Planer
//      prüft damit beim Start: Passt die Unterschrift zur Datei? Nur dann
//      wird das Plugin geladen.
//    * Ohne den geheimen Teil kann niemand eine passende Unterschrift
//      erzeugen, auch nicht mit vollem Zugriff auf die Datenbank.
//  Solange es noch keine planer.pluginschluessel.json gibt, lädt der Planer
//  Plugins wie bisher (sonst ginge beim Update alles aus) und zeigt in
//  Grunddaten › Erweiterungen einen Hinweis.
//
//  Verfahren: ECDSA mit Kurve P-256 und SHA-256, alles aus .NET selbst
//  (System.Security.Cryptography), kein zusätzliches Paket.
//  VBA-Vergleich: wie ein digital signiertes VBA-Projekt (Extras › Digitale
//  Signatur), bei dem Excel Makros nur von "vertrauenswürdigen Herausgebern"
//  ausführt. Nur prüfen wir hier selbst statt Excel.
// =====================================================================

using System.IO;
using System.Security.Cryptography;
using System.Text.Json;

namespace Wochenplaner.Daten;

public static class PluginSignatur
{
    public const string SchluesselDateiname = "planer.pluginschluessel.json";

    /// <summary>Inhalt von planer.pluginschluessel.json.</summary>
    public sealed class SchluesselDatei
    {
        public string Stand { get; set; } = "";
        /// <summary>Öffentliche Schlüssel (Base64). Mehrere erlaubt, z. B. für eine Vertretung.</summary>
        public List<string> Schluessel { get; set; } = new();
    }

    private static readonly JsonSerializerOptions Optionen = new()
    {
        ReadCommentHandling = JsonCommentHandling.Skip, AllowTrailingCommas = true, WriteIndented = true
    };

    // ---- Unterschreiben und prüfen (ohne Dateien, darum auch testbar) ----

    /// <summary>Unterschrift über den Dateiinhalt (Base64-Text, ca. 90 Zeichen).</summary>
    public static string Signieren(byte[] inhalt, ECDsa schluessel) =>
        Convert.ToBase64String(schluessel.SignData(inhalt, HashAlgorithmName.SHA256));

    /// <summary>Öffentlicher Teil eines Schlüssels als Base64-Text.</summary>
    public static string Oeffentlich(ECDsa schluessel) => Convert.ToBase64String(schluessel.ExportSubjectPublicKeyInfo());

    /// <summary>Neuen Schlüssel erzeugen (nur im Speicher).</summary>
    public static ECDsa NeuerSchluessel() => ECDsa.Create(ECCurve.NamedCurves.nistP256);

    /// <summary>
    /// Passt die Unterschrift zur Datei und zu einem der vertrauten öffentlichen Schlüssel?
    /// Kaputte Texte zählen einfach als "passt nicht".
    /// </summary>
    public static bool Pruefen(byte[] inhalt, string? signatur, IEnumerable<string> oeffentlicheSchluessel)
    {
        if (string.IsNullOrWhiteSpace(signatur)) return false;
        byte[] unterschrift;
        try { unterschrift = Convert.FromBase64String(signatur.Trim()); }
        catch (FormatException) { return false; }
        foreach (var text in oeffentlicheSchluessel)
        {
            try
            {
                using var k = ECDsa.Create();
                k.ImportSubjectPublicKeyInfo(Convert.FromBase64String(text.Trim()), out _);
                if (k.VerifyData(inhalt, unterschrift, HashAlgorithmName.SHA256)) return true;
            }
            catch (Exception) { /* unbrauchbarer Schlüssel: nächster */ }
        }
        return false;
    }

    // ---- Vertraute öffentliche Schlüssel (planer.pluginschluessel.json) ----

    /// <summary>
    /// Alle vertrauten öffentlichen Schlüssel: aus planer.pluginschluessel.json neben der
    /// Einstellungsdatei, neben dem Programm und im gemeinsamen Quellordner. Leer = noch keiner
    /// angelegt (dann gilt die Prüfung noch nicht).
    /// </summary>
    public static List<string> VertrauteSchluessel(Einstellungen? e = null)
    {
        var liste = new List<string>();
        foreach (var pfad in SchluesselDateien(e))
        {
            try
            {
                if (!File.Exists(pfad)) continue;
                var d = JsonSerializer.Deserialize<SchluesselDatei>(File.ReadAllText(pfad), Optionen);
                foreach (var s in d?.Schluessel ?? new())
                    if (!string.IsNullOrWhiteSpace(s) && !liste.Contains(s.Trim())) liste.Add(s.Trim());
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Plugin-Schlüssel lesen: " + pfad, fehler); }
        }
        return liste;
    }

    /// <summary>Wo nach planer.pluginschluessel.json gesucht wird.</summary>
    private static List<string> SchluesselDateien(Einstellungen? e)
    {
        var ordner = new List<string?> { AppContext.BaseDirectory };
        try
        {
            e ??= Einstellungen.Laden();
            ordner.Insert(0, e.Ordner);
            ordner.Add(e.QuellAppOrdner());
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Plugin-Schlüssel: Einstellungen", stillerFehler); }
        return ordner.Where(o => !string.IsNullOrEmpty(o)).Distinct(StringComparer.OrdinalIgnoreCase)
                     .Select(o => Path.Combine(o!, SchluesselDateiname)).ToList();
    }

    /// <summary>
    /// Öffentlichen Schlüssel allen bekannt machen: in planer.pluginschluessel.json neben der eigenen
    /// Einstellungsdatei und im gemeinsamen Quellordner (wie "Diese Datenbank allen vorgeben").
    /// Schon vorhandene Schlüssel bleiben drin. Rückgabe: geschriebene Dateien.
    /// </summary>
    public static List<string> OeffentlichVerteilen(Einstellungen e, string oeffentlich)
    {
        var ziele = new List<string?> { e.Ordner, e.QuellAppOrdner() };
        var geschrieben = new List<string>();
        foreach (var ordner in ziele.Where(o => !string.IsNullOrEmpty(o)).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string pfad = Path.Combine(ordner!, SchluesselDateiname);
            var d = new SchluesselDatei();
            try { if (File.Exists(pfad)) d = JsonSerializer.Deserialize<SchluesselDatei>(File.ReadAllText(pfad), Optionen) ?? d; }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Plugin-Schlüssel lesen: " + pfad, fehler); }
            if (!d.Schluessel.Contains(oeffentlich)) d.Schluessel.Add(oeffentlich);
            d.Stand = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            File.WriteAllText(pfad,
                "// Öffentliche Schlüssel für Plugins (Grunddaten › Erweiterungen › \"Signierschlüssel anlegen\").\n" +
                "// Plugins aus der Datenbank laufen nur, wenn ihre Unterschrift zu einem dieser Schlüssel passt.\n" +
                "// Hier steht nichts Geheimes. Die Datei nur vom Administrator ändern lassen.\n" +
                JsonSerializer.Serialize(d, Optionen));
            geschrieben.Add(pfad);
        }
        return geschrieben;
    }

    // ---- Eigener geheimer Schlüssel (nur auf dem Rechner des Administrators) ----

    /// <summary>%LOCALAPPDATA%\Wochenplaner\Signatur\plugin_schluessel.bin (mit DPAPI verschlüsselt).</summary>
    public static string EigeneSchluesselDatei =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                     "Wochenplaner", "Signatur", "plugin_schluessel.bin");

    /// <summary>Gibt es auf diesem Rechner einen eigenen Signierschlüssel?</summary>
    public static bool HatEigenenSchluessel => File.Exists(EigeneSchluesselDatei);

    /// <summary>Eigenen geheimen Schlüssel laden (null = keiner oder nicht lesbar).</summary>
    public static ECDsa? EigenerSchluessel()
    {
        try
        {
            if (!HatEigenenSchluessel) return null;
#if WINDOWS
            byte[] roh = ProtectedData.Unprotect(File.ReadAllBytes(EigeneSchluesselDatei), null, DataProtectionScope.CurrentUser);
            var k = ECDsa.Create();
            k.ImportPkcs8PrivateKey(roh, out _);
            CryptographicOperations.ZeroMemory(roh);
            return k;
#else
            return null;   // Tests unter Linux: DPAPI gibt es nur unter Windows
#endif
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Signierschlüssel laden", fehler); return null; }
    }

    /// <summary>Geheimen Schlüssel auf diesem Rechner speichern (DPAPI: nur dieser Windows-Benutzer kann ihn lesen).</summary>
    public static void EigenenSchluesselSpeichern(ECDsa schluessel)
    {
#if WINDOWS
        byte[] roh = schluessel.ExportPkcs8PrivateKey();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(EigeneSchluesselDatei)!);
            File.WriteAllBytes(EigeneSchluesselDatei, ProtectedData.Protect(roh, null, DataProtectionScope.CurrentUser));
        }
        finally { CryptographicOperations.ZeroMemory(roh); }
#else
        throw new PlatformNotSupportedException("Der Signierschlüssel kann nur unter Windows gespeichert werden.");
#endif
    }

    /// <summary>
    /// Sicherung des geheimen Schlüssels als Datei, mit Kennwort verschlüsselt (für einen neuen
    /// Rechner oder eine Vertretung). Ohne Sicherung ist der Schlüssel bei einem neuen Rechner weg;
    /// dann einfach einen neuen anlegen und alle Plugins neu signieren.
    /// </summary>
    public static void Sichern(ECDsa schluessel, string datei, string kennwort)
    {
        var p = new PbeParameters(PbeEncryptionAlgorithm.Aes256Cbc, HashAlgorithmName.SHA256, 600_000);
        File.WriteAllBytes(datei, schluessel.ExportEncryptedPkcs8PrivateKey(kennwort, p));
    }

    /// <summary>Sicherung wieder einlesen (wirft bei falschem Kennwort).</summary>
    public static ECDsa Einlesen(string datei, string kennwort)
    {
        var k = ECDsa.Create();
        k.ImportEncryptedPkcs8PrivateKey(kennwort, File.ReadAllBytes(datei), out _);
        return k;
    }
}
