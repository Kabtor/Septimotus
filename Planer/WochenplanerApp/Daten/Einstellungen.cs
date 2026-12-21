// =====================================================================
//  Einstellungen.cs – liest die Datei "planer.einstellungen.json"
// =====================================================================
//  In der Datei steht, WELCHE Datenbank das Programm benutzt. So kann man
//  später von SQLite auf SQL Server umschalten, ohne den Code zu ändern.
//
//  VBA-Vergleich: wie eine kleine Konfigurationstabelle in einem
//  versteckten Blatt, die man mit Range("...").Value ausliest. Nur liegt
//  sie hier als Textdatei neben dem Programm.
//
//  JSON ist ein einfaches Textformat:  "Name": Wert
//  Gelesen wird es mit System.Text.Json; das gehört zu .NET, ist also
//  kein zusätzliches Paket.
// =====================================================================

using System.IO;          // Dateien und Ordner (bei WPF-Projekten nicht automatisch dabei)
using System.Text.Json;

namespace Wochenplaner.Daten;

/// <summary>
/// Alle Werte aus planer.einstellungen.json.
/// Jede "Eigenschaft" (get; set;) entspricht einer Zeile in der Datei.
/// Die Werte hinter "=" gelten, wenn die Zeile in der Datei fehlt.
/// </summary>
public class Einstellungen
{
    /// <summary>1.592: flache Kopie (z. B. um nebenher die Offline-Kopie zu öffnen, ohne die echten Einstellungen zu ändern).</summary>
    public Einstellungen Kopie() => (Einstellungen)MemberwiseClone();

    // JSON-Optionen einmal anlegen und wiederverwenden (wie eine Modul-Konstante in VBA).
    // System.Text.Json merkt sich darin, wie es eine Klasse liest; neu anlegen kostet jedes Mal.
    private static readonly JsonSerializerOptions LeseOptionen = new()
    {
        ReadCommentHandling = JsonCommentHandling.Skip,   // // Kommentare in der Datei erlauben
        AllowTrailingCommas = true
    };
    private static readonly JsonSerializerOptions SchreibOptionen = new() { WriteIndented = true };

    /// <summary>"SQLite" oder (später) "SqlServer".</summary>
    public string Datenbanktyp { get; set; } = "SQLite";

    /// <summary>Pfad zur SQLite-Datei. Ein relativer Pfad gilt ab dem Ordner der Einstellungsdatei.</summary>
    public string SqliteDatei { get; set; } = "wochenplaner.db";

    /// <summary>Verbindungstext für SQL Server (immer ohne Kennwort).</summary>
    public string SqlServerVerbindung { get; set; } = "";

    /// <summary>
    /// 1.287: Kennwort der SQL-Server-Anmeldung, nur wenn "merken" angehakt war. Verschlüsselt mit
    /// dem Windows-Konto (DPAPI): Nur derselbe Windows-Benutzer auf demselben PC kann es lesen.
    /// Kopiert jemand die json, ist der Text für ihn wertlos. Leer = bei jedem Start fragen.
    /// </summary>
    public string SqlServerKennwort { get; set; } = "";

    /// <summary>
    /// 1.175 (Wunsch 30.11.2026, Mehrnutzer-Test): gemeinsame Testdatenbank, z. B. auf einem
    /// Netzlaufwerk "\\\\server\\freigabe\\Wochenplaner\\wochenplaner_mehrnutzer.db".
    /// Umschalten im Strg + X-Fenster. Für die Testdatenbank gibt es nie eine Arbeitskopie,
    /// sonst würde jeder in seine eigene Kopie schreiben.
    /// </summary>
    public string TestSqliteDatei { get; set; } = "";

    /// <summary>
    /// 1.270: Vorschläge für die gemeinsame Datenbank auf einem Netzlaufwerk, mit ; getrennt,
    /// z. B. "S:\Team\Wochenplaner\gemeinsam.db;\\server\freigabe\Wochenplaner\gemeinsam.db".
    /// Steht nur in planer.einstellungen.json (früher fest im Programm). Beim ersten Start gilt
    /// der erste Pfad, dessen Ordner es gibt, sonst der letzte. Leer = keine Vorgabe, lokal.
    /// </summary>
    public string NetzlaufwerkVorschlaege { get; set; } = "";

    /// <summary>
    /// 1.277: Datei mit Vorgaben einer Firma, die mit jedem Update mitkommt (anders als
    /// planer.einstellungen.json, die eine Installation nie überschreibt). Steht ein Wert in der
    /// Einstellungsdatei NICHT, gilt der aus dieser Datei. Heute: NetzlaufwerkVorschlaege.
    /// VBA-Vergleich: eine zweite Mappe mit Standardwerten, die man bei jedem Update austauscht.
    /// </summary>
    public const string VorgabenDateiname = "planer.vorgaben.json";

    /// <summary>1.277: Fehlende Werte aus planer.vorgaben.json übernehmen (neben der Einstellungsdatei oder dem Programm).</summary>
    private void FirmenVorgabenLesen(string einstellungsText)
    {
        StartDesignLesen(einstellungsText);
        FehlerSammelordnerLesen(einstellungsText);
        try
        {
            // Nur was in der eigenen Datei fehlt; wer "NetzlaufwerkVorschlaege": "" einträgt, schaltet es bewusst aus
            if (einstellungsText.Contains("\"NetzlaufwerkVorschlaege\"", StringComparison.OrdinalIgnoreCase)) return;
            foreach (var ordner in new[] { Ordner, AppContext.BaseDirectory })
            {
                string pfad = Path.Combine(ordner, VorgabenDateiname);
                if (!File.Exists(pfad)) continue;
                var vorgaben = JsonSerializer.Deserialize<Einstellungen>(File.ReadAllText(pfad),
                    LeseOptionen);
                if (vorgaben != null && !string.IsNullOrWhiteSpace(vorgaben.NetzlaufwerkVorschlaege))
                    NetzlaufwerkVorschlaege = vorgaben.NetzlaufwerkVorschlaege;
                return;
            }
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Firmenvorgaben lesen", fehler); }
    }

    /// <summary>
    /// 1.580 (Anwender 16.12.2026): Komplett-Design, das ein Fenster bekommt, solange es noch kein
    /// eigenes gemerktes Design hat (erste Installation). Eine eigene Wahl überschreibt es nie.
    /// Steht in planer.vorgaben.json, z. B. "StartDesign": "Old Robert". Leer = Programm-Standard.
    /// VBA-Vergleich: If Range("Design").Value = "" Then Range("Design").Value = Vorgabe.
    /// </summary>
    public string StartDesign { get; set; } = "";

    /// <summary>1.580: StartDesign aus planer.vorgaben.json holen, wenn es in der eigenen Datei nicht steht.</summary>
    private void StartDesignLesen(string einstellungsText)
    {
        try
        {
            if (einstellungsText.Contains("\"StartDesign\"", StringComparison.OrdinalIgnoreCase)) return;
            foreach (var ordner in new[] { Ordner, AppContext.BaseDirectory })
            {
                string pfad = Path.Combine(ordner, VorgabenDateiname);
                if (!File.Exists(pfad)) continue;
                var vorgaben = JsonSerializer.Deserialize<Einstellungen>(File.ReadAllText(pfad), LeseOptionen);
                if (vorgaben != null && !string.IsNullOrWhiteSpace(vorgaben.StartDesign))
                    StartDesign = vorgaben.StartDesign.Trim();
                return;
            }
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Start-Design lesen", fehler); }
    }

    /// <summary>
    /// 1.594 (Anwender 17.12.2026): Ordner, in den jeder Planer eine Kopie seines fehler.log legt
    /// (Name fehler_KENNUNG.log), damit man Fehler aller Kollegen an einer Stelle sieht.
    /// Steht in planer.vorgaben.json, z. B. "FehlerSammelordner": "%USERPROFILE%\\...\\Fehler".
    /// Leer = nur lokal wie bisher.
    /// VBA-Vergleich: wie ein zweites "Print #2" in eine Datei im gemeinsamen Ordner.
    /// </summary>
    public string FehlerSammelordner { get; set; } = "";

    /// <summary>1.594: FehlerSammelordner aus planer.vorgaben.json holen (eigene Datei hat Vorrang) und dem Protokoll geben.</summary>
    private void FehlerSammelordnerLesen(string einstellungsText)
    {
        try
        {
            if (!einstellungsText.Contains("\"FehlerSammelordner\"", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var ordner in new[] { Ordner, AppContext.BaseDirectory })
                {
                    string pfad = Path.Combine(ordner, VorgabenDateiname);
                    if (!File.Exists(pfad)) continue;
                    var vorgaben = JsonSerializer.Deserialize<Einstellungen>(File.ReadAllText(pfad), LeseOptionen);
                    if (vorgaben != null) FehlerSammelordner = vorgaben.FehlerSammelordner ?? "";
                    break;
                }
            }
            Fehlerprotokoll.SammelordnerSetzen(FehlerSammelordner);
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Fehler-Sammelordner lesen", fehler); }
    }

    /// <summary>Die Vorschläge als Liste (leere Teile weggelassen).</summary>
    private List<string> Vorschlaege() =>
        NetzlaufwerkVorschlaege.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToList();

    /// <summary>1.278: Gibt es den Ordner dieser Datei (Netzlaufwerk erreichbar)?</summary>
    private static bool OrdnerDa(string pfad)
    {
        try { return pfad.Trim().Length > 0 && Directory.Exists(Path.GetDirectoryName(pfad.Trim())); }
        catch { return false; }
    }

    /// <summary>
    /// 1.235: Den ersten Vorschlag nehmen, dessen Ordner es gibt (z. B. Laufwerk S:), sonst den
    /// letzten (falls ein Kollege das Laufwerk nicht verbunden hat). Ohne Vorschläge: "".
    /// VBA-Vergleich: For Each pfad In Split(liste, ";") : If Dir(ordner, vbDirectory) <> "" Then ...
    /// </summary>
    public string BesterNetzpfad()
    {
        var liste = Vorschlaege();
        foreach (var pfad in liste)
        {
            try { if (Directory.Exists(Path.GetDirectoryName(pfad))) return pfad; }
            catch { /* Laufwerk gibt es nicht */ }
        }
        return liste.Count > 0 ? liste[^1] : "";
    }

    /// <summary>
    /// 1.183: Vorgabe für die Testadresse der Urlaubsmails (Modus "Test" im Strg + X-Fenster).
    /// Stand früher fest im Programmcode. Leer = im Testmodus wird die Mail nur angezeigt.
    /// </summary>
    public string TestMailAdresse { get; set; } = "";

    /// <summary>
    /// 1.256: Ausgeschaltete Plugins (Dateinamen, mit ; getrennt), nur für diesen Rechner.
    /// Umschalten in Grunddaten › Erweiterungen (Erweiterungen/PluginLader.cs).
    /// </summary>
    public string PluginsAus { get; set; } = "";

    /// <summary>
    /// 1.273: Woher neue Versionen kommen (Daten/Aktualisierung.cs): "" = aus, "github:Besitzer/Projekt"
    /// oder ein Ordner mit den Release-Zips. Gefragt wird immer, bevor etwas ausgetauscht wird.
    /// Fehlt der Eintrag in der json-Datei, gilt die Vorgabe des Programms (Aktualisierung.Vorgabe);
    /// "" in der Datei schaltet es aus (z. B. wenn die IT installiert oder eine .bat die Updates holt).
    /// </summary>
    public string UpdateQuelle { get; set; } = Aktualisierung.Vorgabe;

    /// <summary>
    /// 1.284: Beim Start nach neuen Versionen suchen (Haken im Zahnrad-Menü). false = es geht gar keine Anfrage
    /// ins Internet. UpdateHinweis = der Nutzer wurde beim ersten Mal gefragt (Datenschutz: vorher Bescheid geben).
    /// </summary>
    public bool UpdateSuchen { get; set; } = true;
    public bool UpdateHinweis { get; set; } = false;

    /// <summary>
    /// 1.620: Neue Versionen automatisch laden und beim Schließen des Planers einspielen (Standard an,
    /// Haken im Zahnrad-Menü). false = wie bisher: beim Start fragen „Jetzt aktualisieren?“.
    /// Wirkt nur, wenn UpdateSuchen an ist und der Programmordner beschreibbar ist.
    /// </summary>
    public bool UpdateAutomatisch { get; set; } = true;

    /// <summary>1.175: true = mit TestSqliteDatei arbeiten statt mit SqliteDatei.</summary>
    public bool Testdatenbank { get; set; } = false;

    /// <summary>Wird gerade die gemeinsame Testdatenbank benutzt?</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public bool MitTestdatenbank => Testdatenbank && !TestdatenbankAusgesetzt && !string.IsNullOrWhiteSpace(TestSqliteDatei)
                                    && Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// 1.232: Netzlaufwerk beim Start nicht erreichbar und "lokal weiterarbeiten" gewählt.
    /// Gilt nur bis zum Schließen, in der Einstellungsdatei ändert sich nichts.
    /// </summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public bool TestdatenbankAusgesetzt { get; set; }

    /// <summary>
    /// 1.327: Datenbank beim Start nicht erreichbar, darum ist die Offline-Kopie dieses Rechners
    /// geöffnet (nur lesen, Daten/OfflineKopie.cs). Gilt nur bis zum Schließen.
    /// </summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public bool OfflineGeoeffnet { get; set; }

    /// <summary>Welche Abteilung angezeigt wird. Heute gibt es nur Abteilung 1.</summary>
    public int AbteilungId { get; set; } = 1;

    /// <summary>true = Datenbank nur lesend öffnen. Schützt die Daten, solange das Programm noch nichts ändern soll.</summary>
    public bool NurLesen { get; set; } = true;

    /// <summary>
    /// true = nicht in "SqliteDatei" selbst schreiben, sondern in eine Kopie daneben
    /// ("..._arbeitskopie.db"). Sie wird beim ersten Start angelegt. Die Testdatenbank
    /// bleibt so unverändert, und eine neue Zip-Lieferung überschreibt deine Einträge nicht.
    /// Zurücksetzen: Programm schließen, die Arbeitskopie löschen, neu starten.
    /// </summary>
    public bool Arbeitskopie { get; set; } = true;

    /// <summary>
    /// Leer = der angemeldete Windows-Benutzer (Spalte mitarbeiter.windows_user, z. B. "MUSTERE").
    /// Zum Testen kann hier ein Anzeigename stehen, z. B. "Erika".
    /// Seit der Sicherheitsprüfung (P1) gilt das nur, wenn die echte Windows-Kennung Administrator ist
    /// (Recht 'benutzer_wechseln'), siehe PlanerDatenbank.SucheAngemeldeten.
    /// </summary>
    public string Benutzer { get; set; } = "";

    /// <summary>
    /// Wie sich die Plantabelle gegenüber Bedienungshilfen verhält:
    /// "automatisch" (Standard, schnell; bei laufendem Bildschirmleser alle Zellen),
    /// "voll" (immer alle Zellen, langsamer) oder "schlank" (nie). Siehe PlanTabelle.cs.
    /// </summary>
    public string Bedienungshilfen { get; set; } = "automatisch";

    /// <summary>
    /// 1.210: true = Messprotokoll schreiben (%LOCALAPPDATA%\Wochenplaner\leistung.log):
    /// Fenster, Speicher, Prozessor, Hänger der Oberfläche, lange Ladezeiten.
    /// Schalter im Strg + X-Fenster. Siehe Oberflaeche/Leistungsprotokoll.cs.
    /// </summary>
    public bool Leistungsprotokoll { get; set; } = false;

    /// <summary>In welchem Ordner die Einstellungsdatei gefunden wurde (wird nicht in der Datei gespeichert).</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public string Ordner { get; set; } = "";

    /// <summary>Name der Datei, nach der gesucht wird.</summary>
    public const string Dateiname = "planer.einstellungen.json";

    /// <summary>
    /// Sucht die Einstellungsdatei und liest sie ein.
    /// Gesucht wird zuerst im aktuellen Ordner (dort, wo "dotnet run"
    /// gestartet wurde), dann im Programmordner und dessen übergeordneten
    /// Ordnern (bin\Debug\net9.0-windows liegt drei Ebenen unter dem Projekt).
    /// </summary>
    public static Einstellungen Laden()
    {
        // Liste der Ordner, in denen wir nachsehen (wie ein Array in VBA)
        var kandidaten = new List<string> { Environment.CurrentDirectory };

        // AppContext.BaseDirectory = Ordner, in dem das fertige Programm liegt
        var ordner = new DirectoryInfo(AppContext.BaseDirectory);
        for (int i = 0; i < 5 && ordner != null; i++)
        {
            kandidaten.Add(ordner.FullName);
            ordner = ordner.Parent;   // eine Ebene höher (wie "..")
        }
        // 1.265: zuletzt der persönliche Ordner (%LOCALAPPDATA%\Wochenplaner). Dorthin schreibt
        // das Startfenster die Datei, wenn es noch keine gibt (dort darf man immer schreiben).
        kandidaten.Add(Fehlerprotokoll.Ordner);

        foreach (var kandidat in kandidaten)
        {
            string pfad = Path.Combine(kandidat, Dateiname);
            if (File.Exists(pfad))
            {
                string text = File.ReadAllText(pfad);

                // JSON-Text in ein Einstellungen-Objekt verwandeln.
                // LeseOptionen erlauben // Kommentare in der Datei.
                var einstellungen = JsonSerializer.Deserialize<Einstellungen>(text, LeseOptionen)
                                    ?? new Einstellungen();
                einstellungen.Ordner = kandidat;
                einstellungen.FirmenVorgabenLesen(text);
                einstellungen.DatenbankVorgabeAnwenden();
                einstellungen.NetzlaufwerkVorgeben();
                return einstellungen;
            }
        }

        // Nicht gefunden: verständliche Fehlermeldung statt Absturz ohne Hinweis
        throw new FileNotFoundException(
            $"Die Datei '{Dateiname}' wurde nicht gefunden. " +
            $"Sie muss im Projektordner liegen (gesucht in: {string.Join("; ", kandidaten)}).");
    }

    /// <summary>
    /// Der vollständige Pfad zur SQLite-Datei.
    /// Path.GetFullPath macht aus "..\..\x.db" einen echten Pfad wie "C:\...\x.db".
    /// </summary>
    public string SqliteDateiVollstaendig()
    {
        // Schrägstriche vereinheitlichen, damit der Pfad unter Windows und Linux gilt
        string pfad = (MitTestdatenbank ? TestSqliteDatei.Trim() : SqliteDatei).Replace('\\', Path.DirectorySeparatorChar)
                                 .Replace('/', Path.DirectorySeparatorChar);
        return Path.GetFullPath(Path.Combine(Ordner, pfad));
    }

    /// <summary>
    /// 1.233: Merker, ob die Netzlaufwerk-Vorgabe schon einmal gesetzt wurde. Die Installation
    /// überschreibt planer.einstellungen.json bei Updates nicht, deshalb stellt das Programm
    /// beim ersten Start mit 1.233 einmal selbst auf die gemeinsame Testdatenbank um.
    /// Wer danach im Strg + X-Fenster "Lokal" wählt, bleibt auf lokal (Merker steht dann auf 1).
    /// </summary>
    public int NetzlaufwerkVorgabe { get; set; } = 0;

    // =================================================================
    //  Datenbank für alle vorgeben (Entscheidung Anwender 04.12.2026)
    // =================================================================
    //  Kollegen sollen ihre Datenbank nicht selbst umstellen (sie kommen gar nicht in die
    //  Einstellungen). Stattdessen legt ein Administrator im Planer fest: "Diese Datenbank allen
    //  vorgeben". Das schreibt die kleine Datei planer.datenbank.json neben das Programm und in
    //  den gemeinsamen Quellordner (OneDrive/SharePoint). Beim nächsten Start holt
    //  Wochenplaner_starten.bat sie wie jede andere geänderte Datei, und der Planer stellt sich
    //  EINMAL selbst um (Merker "DatenbankVorgabeStand" in der eigenen planer.einstellungen.json).
    //  Ein Kennwort steht nie darin; der SQL-Benutzer schon, das Kennwort fragt der Planer beim Start.
    //  Die Datei ist bewusst NICHT planer.vorgaben.json: die kommt mit jedem Update neu und würde
    //  die Vorgabe sonst wieder überschreiben.
    //  VBA-Vergleich: ein Zettel im gemeinsamen Ordner "ab heute Datei X benutzen", den jedes
    //  Makro beim Öffnen liest und sich merkt, dass es ihn schon befolgt hat.
    // =================================================================

    public const string DatenbankVorgabeDateiname = "planer.datenbank.json";

    /// <summary>Stand (Zeitstempel) der zuletzt übernommenen Datenbank-Vorgabe.</summary>
    public string DatenbankVorgabeStand { get; set; } = "";

    /// <summary>Inhalt von planer.datenbank.json.</summary>
    public sealed class DatenbankVorgabe
    {
        public string Stand { get; set; } = "";
        public string Datenbanktyp { get; set; } = "SqlServer";
        public string SqlServerVerbindung { get; set; } = "";
        public string SqliteDatei { get; set; } = "";
        public string Von { get; set; } = "";
        /// <summary>Kennwort des Kollegen-Zugangs (wp_kollegen), verschleiert. Leer = jeder gibt es selbst ein.</summary>
        public string Kennwort { get; set; } = "";
    }

    // =================================================================
    //  Kennwort für die Kollegen mitliefern (Entscheidung Anwender 06.12.2026)
    // =================================================================
    //  Damit die Kollegen kein Kennwort eintippen müssen, steht das Kennwort von
    //  wp_kollegen in planer.datenbank.json. Es ist nur VERSCHLEIERT, nicht wirklich
    //  verschlüsselt: Der Schlüssel steckt im Planer selbst, wer sucht, findet ihn.
    //  Das schützt nur gegen einen zufälligen Blick in die Datei. Darum gehört hier
    //  nur das Kennwort des eingeschränkten Kollegen-Zugangs hinein, nie das eigene
    //  (Administrator-)Kennwort.
    //  VBA-Vergleich: wie ein Blattschutz-Kennwort, das im Makro steht: hält
    //  Neugierige ab, aber nicht jemanden, der den VBA-Code liest.
    // =================================================================

    private static byte[] VerschleierSchluessel =>
        System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes("Wochenplaner.DatenbankVorgabe.v1"));

    /// <summary>Text verschleiern (AES, zufälliger Anfang, Ergebnis "v1:" + Base64).</summary>
    public static string Verschleiern(string klartext)
    {
        using var aes = System.Security.Cryptography.Aes.Create();
        aes.Key = VerschleierSchluessel;
        aes.GenerateIV();
        byte[] daten = aes.EncryptCbc(System.Text.Encoding.UTF8.GetBytes(klartext), aes.IV);
        return "v1:" + Convert.ToBase64String(aes.IV.Concat(daten).ToArray());
    }

    /// <summary>Verschleierten Text zurückholen (null = leer oder kaputt).</summary>
    public static string? Entschleiern(string? text)
    {
        if (string.IsNullOrWhiteSpace(text) || !text.StartsWith("v1:")) return null;
        try
        {
            byte[] alles = Convert.FromBase64String(text[3..]);
            using var aes = System.Security.Cryptography.Aes.Create();
            aes.Key = VerschleierSchluessel;
            return System.Text.Encoding.UTF8.GetString(aes.DecryptCbc(alles[16..], alles[..16]));
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Kennwort aus der Datenbank-Vorgabe", fehler); return null; }
    }

    /// <summary>
    /// Kennwort aus planer.datenbank.json, aber nur, wenn die Vorgabe genau zu dieser Anmeldung passt
    /// (gleicher Server, gleiche Datenbank, gleicher SQL-Benutzer). So bekommt nie eine andere
    /// Anmeldung, z. B. die des Administrators, dieses Kennwort untergeschoben. null = keins.
    /// </summary>
    public string? VorgabeKennwort()
    {
        try
        {
            var v = DatenbankVorgabeLesen();
            if (v == null || string.IsNullOrWhiteSpace(v.Kennwort) || string.IsNullOrWhiteSpace(v.SqlServerVerbindung)) return null;
            var vorgabe = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(v.SqlServerVerbindung);
            var meine = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(SqlServerVerbindung);
            bool passt = vorgabe.UserID.Length > 0
                && vorgabe.UserID.Equals(meine.UserID, StringComparison.OrdinalIgnoreCase)
                && vorgabe.DataSource.Equals(meine.DataSource, StringComparison.OrdinalIgnoreCase)
                && vorgabe.InitialCatalog.Equals(meine.InitialCatalog, StringComparison.OrdinalIgnoreCase);
            return passt ? Entschleiern(v.Kennwort) : null;
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Kennwort aus der Datenbank-Vorgabe", fehler); return null; }
    }

    private static readonly JsonSerializerOptions VorgabeOptionen = new()
    {
        ReadCommentHandling = JsonCommentHandling.Skip, AllowTrailingCommas = true, WriteIndented = true
    };

    /// <summary>Liest planer.datenbank.json (neben der Einstellungsdatei oder dem Programm). null = keine.</summary>
    /// <remarks>
    /// 1.332 (05.12.2026): auch direkt im gemeinsamen Quellordner nachsehen. Die Startdatei kopiert seit
    /// vbs 9 nur noch, wenn sich Programm oder vbs geändert haben; eine neue Vorgabe allein kam so nie an.
    /// Gibt es mehrere, gilt die neueste (Stand). VBA-Vergleich: in mehreren Ordnern nach dem Zettel suchen
    /// und den jüngsten nehmen.
    /// </remarks>
    public DatenbankVorgabe? DatenbankVorgabeLesen()
    {
        DatenbankVorgabe? beste = null;
        var ordnerListe = new List<string?> { Ordner, AppContext.BaseDirectory, QuellAppOrdner() };
        foreach (var ordner in ordnerListe.Where(o => !string.IsNullOrEmpty(o)).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string pfad = Path.Combine(ordner!, DatenbankVorgabeDateiname);
            try
            {
                if (!File.Exists(pfad)) continue;
                var v = JsonSerializer.Deserialize<DatenbankVorgabe>(File.ReadAllText(pfad), VorgabeOptionen);
                if (v != null && (beste == null || string.CompareOrdinal(v.Stand, beste.Stand) > 0)) beste = v;
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Datenbank-Vorgabe lesen", fehler); }
        }
        return beste;
    }

    /// <summary>Gemeinsamer Quellordner des Programms (aus Wochenplaner_quelle.txt, schreibt der Installer), sonst null.</summary>
    public string? QuellAppOrdner()
    {
        try
        {
            var wurzel = Directory.GetParent(Ordner)?.Parent?.FullName;
            string merker = wurzel == null ? "" : Path.Combine(wurzel, "Wochenplaner_quelle.txt");
            if (!File.Exists(merker)) return null;
            string app = Path.Combine(File.ReadAllText(merker).Trim(), "Planer", "WochenplanerApp");
            return Directory.Exists(app) ? app : null;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
    }

    /// <summary>Beim Start: neue Vorgabe da? Dann einmal umstellen und merken.</summary>
    public void DatenbankVorgabeAnwenden()
    {
        var v = DatenbankVorgabeLesen();
        if (v == null || string.IsNullOrWhiteSpace(v.Stand) || v.Stand == DatenbankVorgabeStand) return;
        bool sql = v.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase);
        if (sql ? string.IsNullOrWhiteSpace(v.SqlServerVerbindung) : string.IsNullOrWhiteSpace(v.SqliteDatei)) return;
        Datenbanktyp = sql ? "SqlServer" : "SQLite";
        if (sql) SqlServerVerbindung = SqlServer.OhneKennwort(v.SqlServerVerbindung);
        else SqliteDatei = v.SqliteDatei;
        Testdatenbank = false;
        NetzlaufwerkVorgabe = 3;
        DatenbankVorgabeStand = v.Stand;
        try
        {
            WertSpeichern("Datenbanktyp", JsonSerializer.Serialize(Datenbanktyp));
            if (sql) WertSpeichern("SqlServerVerbindung", JsonSerializer.Serialize(SqlServerVerbindung));
            else WertSpeichern("SqliteDatei", JsonSerializer.Serialize(SqliteDatei));
            WertSpeichern("Testdatenbank", "false");
            WertSpeichern("NetzlaufwerkVorgabe", "3");
            WertSpeichern("DatenbankVorgabeStand", JsonSerializer.Serialize(v.Stand));
            Fehlerprotokoll.Hinweis("Datenbank-Vorgabe", $"übernommen (Stand {v.Stand}, von {v.Von})");   // 1.607: hinweise.log
        }
        catch (Exception fehler)
        {
            // Datei schreibgeschützt o. Ä.: gilt dann nur für diesen Start, beim nächsten wieder
            Fehlerprotokoll.Schreiben("Datenbank-Vorgabe übernehmen", fehler);
        }
    }

    /// <summary>
    /// Die Datenbank dieses Planers allen vorgeben: planer.datenbank.json neben die eigene
    /// Einstellungsdatei und, wenn es ihn gibt, in den gemeinsamen Quellordner
    /// (Pfad aus Wochenplaner_quelle.txt, schreibt der Installer). Rückgabe: geschriebene Dateien.
    /// sqlBenutzer: Anmeldename, den die Kollegen bekommen (leer = Windows-Anmeldung).
    /// </summary>
    /// <param name="kennwort">Kennwort des Kollegen-Zugangs zum Mitliefern (verschleiert), null = nicht mitliefern.</param>
    public List<string> DatenbankVorgeben(string? sqlBenutzer, string von, string? kennwort = null)
    {
        bool sql = Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase);
        string verbindung = "";
        if (sql)
        {
            var b = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(SqlServer.OhneKennwort(SqlServerVerbindung));
            if (sqlBenutzer != null)
            {
                if (string.IsNullOrWhiteSpace(sqlBenutzer)) { b.Remove("User ID"); b.IntegratedSecurity = true; }
                else { b.IntegratedSecurity = false; b.UserID = sqlBenutzer.Trim(); }
            }
            verbindung = b.ConnectionString;
        }
        var vorgabe = new DatenbankVorgabe
        {
            Stand = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
            Datenbanktyp = sql ? "SqlServer" : "SQLite",
            SqlServerVerbindung = verbindung,
            SqliteDatei = sql ? "" : SqliteDateiVollstaendig(),
            Von = von,
            Kennwort = sql && !string.IsNullOrWhiteSpace(sqlBenutzer) && !string.IsNullOrEmpty(kennwort) ? Verschleiern(kennwort) : ""
        };
        string text = "// Datenbank für alle (Grunddaten › Einstellungen › \"Diese Datenbank allen vorgeben\").\n" +
                      "// Jeder Planer stellt sich beim nächsten Start einmal darauf um.\n" +
                      "// \"Kennwort\" ist nur das verschleierte Kennwort des Kollegen-Zugangs (nie das des Administrators).\n" +
                      JsonSerializer.Serialize(vorgabe, VorgabeOptionen);
        var ziele = new List<string> { Ordner };
        // Gemeinsamer Quellordner: <Benutzerordner>\Wochenplaner\Wochenplaner_quelle.txt -> <Quelle>\Planer\WochenplanerApp
        try
        {
            var wurzel = Directory.GetParent(Ordner)?.Parent?.FullName;
            string merker = wurzel == null ? "" : Path.Combine(wurzel, "Wochenplaner_quelle.txt");
            if (File.Exists(merker))
            {
                string quelle = File.ReadAllText(merker).Trim();
                string app = Path.Combine(quelle, "Planer", "WochenplanerApp");
                if (Directory.Exists(app)) ziele.Add(app);
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var geschrieben = new List<string>();
        foreach (var ordner in ziele.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string pfad = Path.Combine(ordner, DatenbankVorgabeDateiname);
            File.WriteAllText(pfad, text);
            geschrieben.Add(pfad);
        }
        // Der eigene Planer hat die Vorgabe ja schon: merken, damit er nicht "umstellt"
        DatenbankVorgabeStand = vorgabe.Stand;
        WertSpeichern("DatenbankVorgabeStand", JsonSerializer.Serialize(vorgabe.Stand));
        return geschrieben;
    }

    /// <summary>
    /// 1.233: Einmalig auf die gemeinsame Testdatenbank umstellen und das in die Datei schreiben.
    /// VBA-Vergleich: If Range("Merker") = 0 Then ... : Range("Merker") = 1
    /// </summary>
    public void NetzlaufwerkVorgeben()
    {
        if (NetzlaufwerkVorgabe >= 3 || !Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase)) return;
        // 1.270: ohne Vorschläge in der json-Datei gibt es nichts vorzugeben
        if (Vorschlaege().Count == 0) return;
        bool erstesMal = NetzlaufwerkVorgabe < 1;
        // 1.235: Wer schon einen der Vorschläge hat, bekommt den besten (z. B. S: statt langem Pfad).
        // "Lokal" oder ein eigener Pfad bleiben unangetastet.
        // 1.278 (Merker 3): Ein Pfad, dessen Ordner es nicht gibt, wird ersetzt, wenn ein Vorschlag
        // erreichbar ist (1.277 hatte kurz einen falschen Ordner vorgegeben).
        bool pfadNeu = erstesMal || string.IsNullOrWhiteSpace(TestSqliteDatei)
                       || Vorschlaege().Any(v => v.Equals(TestSqliteDatei.Trim(), StringComparison.OrdinalIgnoreCase))
                       || (!OrdnerDa(TestSqliteDatei) && Vorschlaege().Any(OrdnerDa));
        if (erstesMal) Testdatenbank = true;
        if (pfadNeu) TestSqliteDatei = BesterNetzpfad();
        NetzlaufwerkVorgabe = 3;
        try
        {
            if (pfadNeu) WertSpeichern("TestSqliteDatei", System.Text.Json.JsonSerializer.Serialize(TestSqliteDatei));
            if (erstesMal) WertSpeichern("Testdatenbank", "true");
            WertSpeichern("NetzlaufwerkVorgabe", "3");
        }
        catch (Exception fehler)
        {
            // Datei schreibgeschützt o. Ä.: gilt dann nur für diesen Start, beim nächsten wieder
            Fehlerprotokoll.Schreiben("Netzlaufwerk vorgeben", fehler);
        }
    }

    /// <summary>1.232: Die lokale Datenbank (SqliteDatei), egal ob gerade die Testdatenbank eingestellt ist.</summary>
    public string LokaleSqliteDatei()
    {
        string pfad = SqliteDatei.Replace('\\', Path.DirectorySeparatorChar).Replace('/', Path.DirectorySeparatorChar);
        return Path.GetFullPath(Path.Combine(Ordner, pfad));
    }

    /// <summary>1.234: Welche lokale Datei ins Netzlaufwerk kopiert wird (null = keine gefunden).</summary>
    public string? KopierQuelle()
    {
        string lokal = LokaleSqliteDatei();
        string kopie = Path.Combine(Path.GetDirectoryName(lokal) ?? "",
                                    Path.GetFileNameWithoutExtension(lokal) + "_arbeitskopie" + Path.GetExtension(lokal));
        string imProjekt = Path.GetFullPath(Path.Combine(Ordner, "..", "..", "Datenbankmodell", "SQLite", "wochenplaner_test.db"));
        foreach (var datei in new[] { lokal, imProjekt, kopie })
            if (File.Exists(datei)) return datei;
        return null;
    }

    /// <summary>
    /// 1.232: Gemeinsame Testdatenbank auf dem Netzlaufwerk beim ersten Start anlegen.
    /// Fehlt die Datei dort, wird die lokale Testdatenbank (SqliteDatei) hineinkopiert.
    /// Rückgabe true = gerade angelegt (für eine Meldung). Ist das Laufwerk nicht erreichbar,
    /// kommt eine Ausnahme (IOException, UnauthorizedAccessException).
    /// VBA-Vergleich: If Dir(ziel) = "" Then MkDir ordner: FileCopy quelle, ziel
    /// </summary>
    public bool TestdatenbankAnlegen(string? quelle = null)
    {
        if (!MitTestdatenbank) return false;
        string ziel = SqliteDateiVollstaendig();
        if (File.Exists(ziel)) return false;

        // 1.234: Quelle der Reihe nach suchen: von Hand gewählt, SqliteDatei, Arbeitskopie daneben
        quelle ??= KopierQuelle();
        if (quelle == null || !File.Exists(quelle))
            throw new FileNotFoundException("Die lokale Testdatenbank zum Kopieren wurde nicht gefunden:\n" + LokaleSqliteDatei());

        // Ordner anlegen. Ist das Netzlaufwerk nicht da, gibt es hier den Fehler.
        string ordner = Path.GetDirectoryName(ziel) ?? throw new IOException("Ungültiger Pfad: " + ziel);
        Directory.CreateDirectory(ordner);

        // Erst unter einem Zwischennamen kopieren, dann umbenennen. Starten zwei Kollegen
        // gleichzeitig, gewinnt einer, der andere nimmt einfach dessen Datei.
        string zwischen = ziel + "." + Guid.NewGuid().ToString("N") + ".kopie";
        try
        {
            File.Copy(quelle, zwischen);
            try { File.Move(zwischen, ziel); }
            catch (IOException) when (File.Exists(ziel)) { return false; }
            return true;
        }
        finally
        {
            try { if (File.Exists(zwischen)) File.Delete(zwischen); } catch { /* nur Aufräumen */ }
        }
    }

    /// <summary>Wird in eine Arbeitskopie geschrieben? (nur bei SQLite und wenn nicht "nur lesen")</summary>
    public bool MitArbeitskopie => Arbeitskopie && !NurLesen && !MitTestdatenbank
                                   && Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Die Datei, mit der das Programm wirklich arbeitet: die Arbeitskopie
    /// (z. B. wochenplaner_test_arbeitskopie.db) oder SqliteDatei selbst.
    /// </summary>
    public string SqliteDateiImBetrieb()
    {
        string original = SqliteDateiVollstaendig();
        if (!MitArbeitskopie) return original;
        string ordner = Path.GetDirectoryName(original) ?? "";
        return Path.Combine(ordner, Path.GetFileNameWithoutExtension(original) + "_arbeitskopie" + Path.GetExtension(original));
    }

    /// <summary>
    /// 1.265: Auf eine SQLite-Datei umstellen (Startfenster). Gibt es noch keine
    /// planer.einstellungen.json, wird eine neue im persönlichen Ordner angelegt,
    /// sonst werden in der vorhandenen nur diese Zeilen geändert.
    /// Direkt in der Datei arbeiten (keine Arbeitskopie), keine Testdatenbank.
    /// VBA-Vergleich: wie ein Makro, das in "Einstellungen.ini" den Pfad einträgt.
    /// </summary>
    public static void AufSqliteDateiUmstellen(string datei)
    {
        string pfad = Path.GetFullPath(datei);
        Einstellungen? vorhanden = null;
        try { vorhanden = Laden(); }
        catch (FileNotFoundException) { }

        if (vorhanden == null)
        {
            Directory.CreateDirectory(Fehlerprotokoll.Ordner);
            var neu = new Einstellungen
            {
                SqliteDatei = pfad, NurLesen = false, Arbeitskopie = false,
                Testdatenbank = false, TestSqliteDatei = "", NetzlaufwerkVorgabe = 3
            };
            File.WriteAllText(Path.Combine(Fehlerprotokoll.Ordner, Dateiname), JsonSerializer.Serialize(new
            {
                neu.Datenbanktyp, neu.SqliteDatei, neu.SqlServerVerbindung, neu.AbteilungId, neu.NurLesen,
                neu.Arbeitskopie, neu.Testdatenbank, neu.NetzlaufwerkVorgabe, neu.Benutzer, neu.Bedienungshilfen
            }, SchreibOptionen));
            return;
        }
        vorhanden.WertSpeichern("Datenbanktyp", "\"SQLite\"");
        vorhanden.WertSpeichern("SqliteDatei", JsonSerializer.Serialize(pfad));
        vorhanden.WertSpeichern("NurLesen", "false");
        vorhanden.WertSpeichern("Arbeitskopie", "false");
        vorhanden.WertSpeichern("Testdatenbank", "false");
        vorhanden.WertSpeichern("NetzlaufwerkVorgabe", "3");
    }

    /// <summary>
    /// 1.266: Auf einen SQL Server umstellen (Startfenster). Wie AufSqliteDateiUmstellen:
    /// fehlt planer.einstellungen.json, kommt eine neue in den persönlichen Ordner.
    /// </summary>
    public static void AufSqlServerUmstellen(string verbindungstext)
    {
        Einstellungen? vorhanden = null;
        try { vorhanden = Laden(); }
        catch (FileNotFoundException) { }
        if (vorhanden == null)
        {
            Directory.CreateDirectory(Fehlerprotokoll.Ordner);
            File.WriteAllText(Path.Combine(Fehlerprotokoll.Ordner, Dateiname), JsonSerializer.Serialize(new
            {
                Datenbanktyp = "SqlServer", SqliteDatei = "", SqlServerVerbindung = SqlServer.OhneKennwort(verbindungstext), AbteilungId = 1,
                NurLesen = false, Arbeitskopie = false, Testdatenbank = false, NetzlaufwerkVorgabe = 3,
                Benutzer = "", Bedienungshilfen = "automatisch"
            }, SchreibOptionen));
            return;
        }
        vorhanden.WertSpeichern("Datenbanktyp", "\"SqlServer\"");
        vorhanden.WertSpeichern("SqlServerVerbindung", JsonSerializer.Serialize(SqlServer.OhneKennwort(verbindungstext)));   // 1.287: nie mit Kennwort
        vorhanden.WertSpeichern("NurLesen", "false");
        vorhanden.WertSpeichern("Testdatenbank", "false");
        vorhanden.WertSpeichern("NetzlaufwerkVorgabe", "3");
    }

    /// <summary>
    /// 1.265: Fehlt die Datenbank, mit der das Programm arbeiten soll? (Dann zeigt App.xaml.cs
    /// das Startfenster.) Nur bei SQLite ohne gemeinsame Testdatenbank, die legt der Planer selbst an.
    /// </summary>
    public bool DatenbankFehlt() =>
        Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase) && !MitTestdatenbank
        && !File.Exists(SqliteDateiVollstaendig()) && !File.Exists(SqliteDateiImBetrieb());

    /// <summary>
    /// 1.175: Einen Wert in planer.einstellungen.json ändern, ohne den Rest der Datei
    /// (Kommentare, Reihenfolge) anzufassen. Fehlt die Zeile, kommt sie oben dazu.
    /// jsonWert ist schon fertig geschrieben, z. B. true oder "\\\\server\\x.db".
    /// VBA-Vergleich: wie Replace() auf eine Zeile einer Textdatei.
    /// </summary>
    /// <summary>
    /// 1.287: Verschlüsseltes SQL-Kennwort speichern ("" = vergessen). Ver- und entschlüsselt wird
    /// in Oberflaeche/KennwortFenster.cs (Windows-Funktion DPAPI), hier steht nur der fertige Text.
    /// </summary>
    public static void SqlKennwortSpeichern(string verschluesselt) =>
        Laden().WertSpeichern("SqlServerKennwort", JsonSerializer.Serialize(verschluesselt));

    public void WertSpeichern(string name, string jsonWert)
    {
        string pfad = Path.Combine(Ordner, Dateiname);
        string text = File.ReadAllText(pfad);
        var muster = new System.Text.RegularExpressions.Regex(
            "\"" + System.Text.RegularExpressions.Regex.Escape(name) + "\"\\s*:\\s*(\"(?:[^\"\\\\]|\\\\.)*\"|true|false|-?\\d+)");
        if (muster.IsMatch(text))
            text = muster.Replace(text, _ => $"\"{name}\": {jsonWert}", 1);
        else
        {
            int auf = text.IndexOf('{');
            if (auf < 0) throw new InvalidDataException($"{Dateiname} ist keine gültige Einstellungsdatei.");
            text = text.Insert(auf + 1, $"\n  \"{name}\": {jsonWert},");
        }
        File.WriteAllText(pfad, text);
    }
}
