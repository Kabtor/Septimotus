// =====================================================================
//  EinstellungsPaket.cs – Einstellungen exportieren und importieren (1.265)
// =====================================================================
//  Eine Datei "*.planeinstellungen" (Text im JSON-Format) mit allem, was
//  man zum Einrichten braucht:
//    * datenbank:     wo die Datenbank liegt (SQLite-Datei oder SQL Server)
//    * einstellungen: die Tabelle einstellung (Pfade, Farben, Regeln …)
//    * erweiterungen: Plugins und Designs aus der Datenbank, mit Datei
//  Zwei Wege:
//    1) Ein Kollege importiert sie im Startfenster: liegt die Datenbank
//       erreichbar da, arbeitet er einfach darin (dort steht schon alles).
//    2) Eine neue Datenbank (z. B. andere Abteilung) bekommt beim Anlegen
//       die Einstellungen und Erweiterungen aus der Datei.
//  Mitarbeiter, Fahrzeuge und Einträge sind NIE in der Datei.
//
//  VBA-Vergleich: wie ein Blatt "Einstellungen" als eigene Datei
//  speichern und in einer neuen Mappe wieder einlesen.
// =====================================================================

using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Wochenplaner.Daten;

public sealed class EinstellungsPaket
{
    public const string Endung = ".planeinstellungen";

    /// <summary>Kennzeichen der Datei (damit nicht irgendeine JSON-Datei durchgeht).</summary>
    public string Art { get; set; } = "planeinstellungen";
    public int Version { get; set; } = 1;
    public string? Programmversion { get; set; }
    public DateTime Erstellt { get; set; } = DateTime.Now;
    /// <summary>Ein Satz, wofür die Datei ist (z. B. "Abteilung Nord").</summary>
    public string? Beschreibung { get; set; }

    public DatenbankOrt? Datenbank { get; set; }
    public Dictionary<string, string?> Einstellungen { get; set; } = new();
    public List<ErweiterungDatei> Erweiterungen { get; set; } = new();

    public sealed class DatenbankOrt
    {
        /// <summary>"SQLite" oder "SqlServer".</summary>
        public string Typ { get; set; } = "SQLite";
        /// <summary>Vollständiger Pfad der SQLite-Datei (bei SQLite).</summary>
        public string? Datei { get; set; }
        /// <summary>Verbindungstext (bei SQL Server).</summary>
        public string? SqlServer { get; set; }
    }

    public sealed class ErweiterungDatei
    {
        public string Art { get; set; } = "plugin";
        public string Name { get; set; } = "";
        public string? Version { get; set; }
        public string? Herausgeber { get; set; }
        public string? Beschreibung { get; set; }
        public string DateiName { get; set; } = "";
        public bool Aktiv { get; set; }
        /// <summary>Dateiinhalt als Base64-Text (so passt eine DLL in eine Textdatei).</summary>
        public string Inhalt { get; set; } = "";
    }

    private static readonly JsonSerializerOptions Optionen = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping   // Umlaute lesbar lassen
    };

    // -----------------------------------------------------------------
    //  Exportieren
    // -----------------------------------------------------------------

    /// <summary>Paket aus der offenen Datenbank bauen. Was hinein soll, bestimmen die Schalter.</summary>
    public static EinstellungsPaket Aus(PlanerDatenbank db, Einstellungen? ort, bool mitOrt, bool mitEinstellungen, bool mitErweiterungen)
    {
        var p = new EinstellungsPaket { Programmversion = Daten.Programmversion.Nummer };
        if (mitOrt && ort != null)
            p.Datenbank = ort.Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase)
                ? new DatenbankOrt { Typ = "SQLite", Datei = ort.SqliteDateiVollstaendig() }
                : new DatenbankOrt { Typ = ort.Datenbanktyp, SqlServer = Daten.SqlServer.OhneKennwort(ort.SqlServerVerbindung) };
        if (mitEinstellungen)
        {
            // 1.617: Merkwerte von Plugins (z. B. ein Wert je Auftrag) gehören zu dieser Datenbank, nicht zu den
            // Einstellungen. Die Liste der Anfänge selbst (plugin_merkwerte) geht mit, damit auch die andere
            // Datenbank weiß, was Merkwerte sind (Daten/PlanerDatenbank.Merkwerte.cs).
            var merkwerte = db.MerkwertAnfaenge();
            foreach (var z in db.LadeEinstellungen().Where(z => !NichtMitnehmen(z.Schluessel) && !PlanerDatenbank.IstMerkwert(z.Schluessel, merkwerte)))
                p.Einstellungen[z.Schluessel] = z.Wert;
        }
        if (mitErweiterungen && db.HatErweiterungen)
            foreach (var art in new[] { "plugin", "design" })
                foreach (var e in db.LadeErweiterungen(art))
                    if (db.ErweiterungInhalt(e.Id) is { } inhalt)
                        p.Erweiterungen.Add(new ErweiterungDatei
                        {
                            Art = e.Art, Name = e.Name, Version = e.Version, Herausgeber = e.Herausgeber,
                            Beschreibung = e.Beschreibung, DateiName = e.DateiName, Aktiv = e.Aktiv,
                            Inhalt = Convert.ToBase64String(inhalt)
                        });
        return p;
    }

    /// <summary>Werte, die zu genau dieser Datenbank gehören (Zählerstände, Testdatum) – nie mitnehmen.</summary>
    public static bool NichtMitnehmen(string schluessel) =>
        schluessel is "grunddaten_stand" or "test_datum";

    public void Speichern(string datei) => File.WriteAllText(datei, JsonSerializer.Serialize(this, Optionen));

    // -----------------------------------------------------------------
    //  Importieren
    // -----------------------------------------------------------------

    /// <summary>Datei lesen. Ist es keine Einstellungsdatei des Planers, kommt ein verständlicher Fehler.</summary>
    public static EinstellungsPaket Laden(string datei)
    {
        EinstellungsPaket? p;
        try { p = JsonSerializer.Deserialize<EinstellungsPaket>(File.ReadAllText(datei), Optionen); }
        catch (JsonException f) { throw new InvalidDataException("Die Datei ist keine Einstellungsdatei des Planers:\n" + f.Message); }
        if (p == null || p.Art != "planeinstellungen")
            throw new InvalidDataException("Die Datei ist keine Einstellungsdatei des Planers.");
        if (p.Version > 1)
            throw new InvalidDataException("Die Datei ist für einen neueren Planer gemacht. Bitte erst den Planer aktualisieren.");
        return p;
    }

    /// <summary>Kurzer Text, was drin ist (für Rückfragen).</summary>
    public string Inhaltsangabe()
    {
        var teile = new List<string>();
        if (Datenbank is { } d) teile.Add("Datenbank: " + (d.Datei ?? d.SqlServer ?? "?"));
        if (Einstellungen.Count > 0) teile.Add($"{Einstellungen.Count} Einstellungen");
        int plugins = Erweiterungen.Count(e => e.Art == "plugin"), designs = Erweiterungen.Count - plugins;
        if (plugins > 0) teile.Add($"{plugins} Plugin(s): " + string.Join(", ", Erweiterungen.Where(e => e.Art == "plugin").Select(e => e.Name)));
        if (designs > 0) teile.Add($"{designs} Design-Paket(e)");
        return teile.Count == 0 ? "(leer)" : string.Join("\n", teile);
    }

    /// <summary>
    /// Einstellungen und Erweiterungen in die Datenbank schreiben. Vorhandene Werte werden
    /// überschrieben, Erweiterungen mit gleichem Dateinamen ersetzt (wie beim Einspielen).
    /// Ergebnis: (Einstellungen, Erweiterungen).
    /// </summary>
    public (int Einstellungen, int Erweiterungen) In(PlanerDatenbank db, int? vonId, bool mitErweiterungen = true)
    {
        // 1.617: Merkwerte von Plugins nicht annehmen. Eine Datei aus einem älteren Planer kann noch welche
        // enthalten. Es gelten die Anfänge aus der Datei und die der Datenbank, in die eingespielt wird.
        var merkwerte = PlanerDatenbank.MerkwertAnfaenge(Einstellungen.FirstOrDefault(w =>
                            w.Key.Equals(PlanerDatenbank.MerkwerteSchluessel, StringComparison.OrdinalIgnoreCase)).Value)
                        .Concat(db.MerkwertAnfaenge()).ToList();
        var werte = Einstellungen.Where(w => !NichtMitnehmen(w.Key) && !PlanerDatenbank.IstMerkwert(w.Key, merkwerte))
                                 .Select(w => (w.Key, w.Value)).ToList();
        if (werte.Count > 0) db.EinstellungenSpeichern(werte);
        int n = 0;
        foreach (var e in mitErweiterungen && db.HatErweiterungen ? Erweiterungen : new())
        {
            byte[] inhalt = Convert.FromBase64String(e.Inhalt);
            db.ErweiterungEinspielen(e.Art, e.Name, e.Version, e.Herausgeber, e.Beschreibung, e.DateiName, inhalt, e.Aktiv, vonId);
            n++;
        }
        return (werte.Count, n);
    }
}
