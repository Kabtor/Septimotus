// =====================================================================
//  PlanerDatenbank.SyncSicherung.cs – Sicherung vor einer Übernahme (1.477)
// =====================================================================
//  Bevor ein Plugin (z. B. aus einem früheren Excel-Planer) Tage ersetzt oder Stammdaten
//  angleicht, wird gesichert:
//    * bei SQLite eine Kopie der ganzen Datenbankdatei,
//    * immer (auch SQL Server/Azure) eine JSON-Datei mit allen Zeilen, die
//      gelöscht oder geändert werden, im Zustand VORHER.
//  Die JSON-Datei wird in derselben Transaktion geschrieben, BEVOR die
//  Änderung bestätigt wird: klappt das Schreiben der Datei nicht, bleibt
//  die Datenbank, wie sie war.
//  Ablage: %LOCALAPPDATA%\Wochenplaner\Sicherungen\Uebernahme_<Abteilung>_<Zeit>.json
//  Es bleiben die neuesten 30 Übernahme-Sicherungen, ältere werden gelöscht.
//  VBA-Vergleich: wie vor einem Makro "ThisWorkbook.SaveCopyAs ..." – nur
//  dass hier nur das gesichert wird, was sich wirklich ändert.
// =====================================================================

using System.IO;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

/// <summary>
/// Sammelt die Zeilen im Zustand VORHER, getrennt nach Schritt ("stammdaten", "tage"), und schreibt sie als JSON.
/// Ein Schritt, der wegen Deadlock wiederholt wird, fängt mit <see cref="Schritt"/> wieder leer an.
/// </summary>
public sealed class UebernahmeSicherung
{
    private readonly Dictionary<string, Dictionary<string, List<Dictionary<string, object?>>>> _schritte = new();
    private readonly string _abteilung;
    private readonly int _abteilungId;
    private readonly int? _benutzerId;

    /// <summary>Pfad der JSON-Datei.</summary>
    public string Datei { get; }
    /// <summary>Kopie der ganzen Datenbank (nur SQLite), sonst null.</summary>
    public string? DatenbankKopie { get; }
    /// <summary>Wie viele Zeilen bisher gesichert sind.</summary>
    public int Zeilen => _schritte.Values.Sum(t => t.Values.Sum(l => l.Count));

    internal UebernahmeSicherung(string datei, string? kopie, string abteilung, int abteilungId, int? benutzerId)
    {
        Datei = datei; DatenbankKopie = kopie; _abteilung = abteilung; _abteilungId = abteilungId; _benutzerId = benutzerId;
    }

    /// <summary>Schritt (neu) beginnen: was dieser Schritt vorher gesammelt hatte, wird verworfen.</summary>
    internal Dictionary<string, List<Dictionary<string, object?>>> Schritt(string name) => _schritte[name] = new();

    /// <summary>Zeilen merken, die gleich gelöscht oder geändert werden (SELECT * ... WHERE wo).</summary>
    internal static void Merken(PlanerDatenbank.Schreiber s, Dictionary<string, List<Dictionary<string, object?>>>? schritt,
                                string tabelle, string wo, params (string, object?)[] parameter) =>
        MerkenAls(s, schritt, tabelle, tabelle, wo, parameter);

    /// <summary>Wie Merken, aber unter eigenem Namen in der JSON-Datei (z. B. "einsatz_vorgaenger_geleert").</summary>
    internal static void MerkenAls(PlanerDatenbank.Schreiber s, Dictionary<string, List<Dictionary<string, object?>>>? schritt,
                                   string schluessel, string tabelle, string wo, params (string, object?)[] parameter)
    {
        if (schritt == null) return;
        var alt = s.Zeilen($"SELECT * FROM {tabelle} WHERE {wo}", parameter);
        if (alt.Count == 0) return;
        if (!schritt.TryGetValue(schluessel, out var liste)) schritt[schluessel] = liste = new();
        liste.AddRange(alt);
    }

    /// <summary>JSON-Datei (neu) schreiben. Wird am Ende jeder Transaktion vor dem Bestätigen aufgerufen.</summary>
    internal void Schreiben() =>
        File.WriteAllText(Datei, JsonSerializer.Serialize(new
        {
            Abteilung = _abteilung, AbteilungId = _abteilungId, Zeitpunkt = DateTime.Now, Von = _benutzerId,
            Hinweis = "Sicherung vor einer Übernahme (z. B. Excel-Sync): alle gelöschten und geänderten Zeilen im Zustand VORHER. " +
                      "Neu angelegte Zeilen stehen nicht darin.",
            Schritte = _schritte
        }, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
}

public partial class PlanerDatenbank
{
    /// <summary>Wie viele Übernahme-Sicherungen (JSON + ggf. DB-Kopie) aufgehoben werden.</summary>
    public const int UebernahmeSicherungenBehalten = 30;

    /// <summary>
    /// Sicherung für eine Übernahme anlegen: bei SQLite sofort Kopie der ganzen Datenbank, JSON-Datei mit leerem Inhalt.
    /// Danach StammdatenUebernehmen/TageErsetzen mit dieser Sicherung aufrufen. Wirft eine Ausnahme, wenn das
    /// Sichern nicht geht – dann soll der Sync gar nicht erst anfangen.
    /// </summary>
    public UebernahmeSicherung UebernahmeSicherungAnlegen(int abteilungId, int? benutzerId)
    {
        Directory.CreateDirectory(SicherungsOrdner);
        string name = AbteilungName(abteilungId);
        string stempel = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss");
        string dateiName = string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
        string basis = Path.Combine(SicherungsOrdner, $"Uebernahme_{dateiName}_{stempel}");
        string? kopie = null;
        if (IstSqlite)
        {
            kopie = basis + ".db";
            using var quelle = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = _einstellungen.SqliteDateiImBetrieb(), Pooling = false }.ToString());
            using var ziel = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = kopie, Pooling = false }.ToString());
            quelle.Open();
            ziel.Open();
            quelle.BackupDatabase(ziel);
        }
        var sicherung = new UebernahmeSicherung(basis + ".json", kopie, name, abteilungId, benutzerId);
        sicherung.Schreiben();   // gleich prüfen, ob der Ordner beschreibbar ist
        AlteUebernahmeSicherungenAufraeumen();
        return sicherung;
    }

    /// <summary>Nur die neuesten <see cref="UebernahmeSicherungenBehalten"/> Übernahme-Sicherungen aufheben.</summary>
    private static void AlteUebernahmeSicherungenAufraeumen()
    {
        try
        {
            var alle = new DirectoryInfo(SicherungsOrdner).GetFiles("Uebernahme_*.json")
                                                         .OrderByDescending(f => f.Name.Length > 20 ? f.Name[^24..] : f.Name)
                                                         .ThenByDescending(f => f.LastWriteTimeUtc).ToList();
            foreach (var alt in alle.Skip(UebernahmeSicherungenBehalten))
            {
                alt.Delete();
                string db = Path.ChangeExtension(alt.FullName, ".db");
                if (File.Exists(db)) File.Delete(db);
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }
}
