// =====================================================================
//  PlanerDatenbank.Merkwerte.cs – Merkwerte von Plugins sind keine Einstellungen
// =====================================================================
//  1.617 (Tempo-Prüfung 20.12.2026, Punkt D1): Ein Plugin darf sich in der
//  Tabelle einstellung Werte merken, z. B. einen je Auftrag. Das werden
//  schnell viele Zeilen. Bisher erschien jede davon als Feld unter
//  Grunddaten › Einstellungen › Sonstiges und landete im Einstellungs-Export.
//
//  Jetzt sagt eine Einstellung, welche Zeilen solche Merkwerte sind:
//    plugin_merkwerte = Anfänge der Schlüssel, mit ; getrennt
//                       (z. B. "beispiel_merk_;anderes_plugin_")
//  Ein Plugin trägt seinen Anfang dort selbst ein. Dafür reichen die
//  Methoden, die es schon gibt (LadeEinstellungswerte, EinstellungenVorgeben,
//  EinstellungenSpeichern); die Plugin-Schnittstelle bleibt, wie sie ist.
//  Zeilen, deren Schlüssel so anfängt,
//    * zeigt das Einstellungsfenster nicht,
//    * nimmt der Einstellungs-Export nicht mit und der Import nicht an.
//  In der Datenbank bleiben sie, wo sie sind; das Plugin liest und schreibt
//  sie wie bisher. Ein älterer Planer kennt die Einstellung nicht und zeigt
//  alles wie vorher.
//
//  Schutz vor Tippfehlern: Ein Anfang zählt nur, wenn er mindestens 5 Zeichen
//  hat und mit "_" endet. Sonst könnte ein zu kurzer Eintrag (z. B. "a")
//  echte Einstellungen verstecken.
//
//  VBA-Vergleich: wie ein Tabellenblatt "Einstellungen", in dem ein Add-In
//  ab einer bestimmten Zeile seine eigenen Notizen ablegt. Die UserForm für
//  die Einstellungen überspringt alle Zeilen, deren Name mit dem Kürzel des
//  Add-Ins beginnt.
//
//  1.757 (vierte Tempo-Prüfung, Punkte E1 und E5): Was ein Plugin speichert,
//  zählte bisher als "Grunddaten geändert". Dann warfen alle Fenster aller
//  Kollegen ihre gemerkten Wochen weg und luden alles neu, obwohl die Woche
//  diese Werte gar nicht zeigt. Ein Plugin kann jetzt zwei Dinge anmelden:
//    plugin_tabellen        = Anfänge seiner Tabellennamen (z. B. "beispiel_").
//                             Diese Tabellen bekommen keinen Grunddaten-Zähler.
//    plugin_merkwerte_still = Anfänge von Merkwerten, die nicht zählen. Sie
//                             müssen auch in plugin_merkwerte stehen.
//  Beides wirkt ab dem nächsten Programmstart: Der prüft dann einmal alle
//  Tabellen (SchemaErgaenzen), legt die Zähler um und merkt sich das.
//  Im Zweifel wird weiter gezählt: lieber einmal zu viel neu laden als alte
//  Werte zeigen. Einen stillen Merkwert, den ein Kollege geschrieben hat,
//  sieht man darum spätestens nach 5 Minuten (LadeEinstellungswerte).
//  VBA-Vergleich: Worksheet_Change für die Blätter eines Add-Ins ausschalten
//  (Application.EnableEvents = False), weil der Plan davon nicht abhängt.
// =====================================================================

using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Schlüssel der Einstellung mit den Anfängen (mit ; getrennt).</summary>
    public const string MerkwerteSchluessel = "plugin_merkwerte";

    /// <summary>Erklärung für die Spalte beschreibung (ein Plugin kann sie beim ersten Eintragen mitgeben).</summary>
    public const string MerkwerteBeschreibung =
        "Anfänge von Schlüsseln, unter denen sich Plugins Werte merken (mit ; getrennt, je Anfang mindestens 5 Zeichen und am Ende _). " +
        "Solche Zeilen sind keine Einstellungen: Sie stehen nicht im Einstellungsfenster und nicht im Export.";

    /// <summary>Die gültigen Anfänge aus dem Text der Einstellung (leer, wenn es keine gibt).</summary>
    public static List<string> MerkwertAnfaenge(string? wert) =>
        (wert ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                    .Where(a => a.Length >= 5 && a.EndsWith('_'))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

    /// <summary>Die Anfänge dieser Datenbank. Kostet keine eigene Abfrage: Die Einstellungswerte sind gemerkt.</summary>
    public List<string> MerkwertAnfaenge() =>
        MerkwertAnfaenge(LadeEinstellungswerte().GetValueOrDefault(MerkwerteSchluessel));

    /// <summary>Ist diese Zeile ein Merkwert eines Plugins (ihr Schlüssel beginnt mit einem der Anfänge)?</summary>
    public static bool IstMerkwert(string schluessel, IReadOnlyCollection<string> anfaenge) =>
        anfaenge.Any(a => schluessel.StartsWith(a, StringComparison.OrdinalIgnoreCase));

    // ---- 1.757: was nicht als Grunddaten zählt ---------------------------------

    /// <summary>Schlüssel der Einstellung mit den Anfängen der Plugin-Tabellen (mit ; getrennt).</summary>
    public const string PluginTabellenSchluessel = "plugin_tabellen";

    /// <summary>Schlüssel der Einstellung mit den Anfängen der Merkwerte, die nicht zählen (mit ; getrennt).</summary>
    public const string MerkwerteStillSchluessel = "plugin_merkwerte_still";

    /// <summary>Tabellen, die der Planer selbst anlegt, die aber nicht in Daten/Schema/sqlite_schema.sql stehen.</summary>
    private static readonly string[] KernTabellenOhneSchema =
        { "einsatz_verlauf", "infozeile", "outlook_kalender", "rolle_plangruppe", "uebernahme_zuordnung", "grunddaten_stand", "tag_stand" };

    /// <summary>Alle Tabellen des Planers selbst (aus dem eingebauten Schema). Ein Plugin-Anfang darf keine davon treffen.</summary>
    private static readonly Lazy<HashSet<string>> KernTabellen = new(() =>
        Regex.Matches(NeueDatenbank.Skript("sqlite_schema.sql"), @"CREATE TABLE\s+(?:IF NOT EXISTS\s+)?(\w+)", RegexOptions.IgnoreCase)
             .Select(m => m.Groups[1].Value).Concat(KernTabellenOhneSchema)
             .ToHashSet(StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Die gültigen Tabellen-Anfänge. Schutz vor Fehlern: mindestens 4 Zeichen, am Ende "_", und keine Tabelle
    /// des Planers darf so anfangen. Sonst würde z. B. "einsatz_" den Zähler echter Plandaten abschalten.
    /// </summary>
    public static List<string> PluginTabellenAnfaenge(string? wert) =>
        (wert ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                    .Where(a => a.Length >= 4 && a.EndsWith('_') && SichererName(a)
                                && !KernTabellen.Value.Any(k => k.StartsWith(a, StringComparison.OrdinalIgnoreCase)))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

    /// <summary>Die gültigen Anfänge stiller Merkwerte: Nur was auch als Merkwert angemeldet ist, darf still sein.</summary>
    public static List<string> StilleMerkwertAnfaenge(string? still, string? merkwerte)
    {
        var angemeldet = MerkwertAnfaenge(merkwerte);
        return MerkwertAnfaenge(still).Where(a => SichererName(a) && angemeldet.Contains(a, StringComparer.OrdinalIgnoreCase)).ToList();
    }

    /// <summary>Was die Plugins angemeldet haben, einmal frisch gelesen (nur beim Prüfen der Tabellen gebraucht).</summary>
    private (List<string> Tabellen, List<string> Still) PluginZaehlerAusnahmen(IReadOnlyDictionary<string, string?> werte) =>
        (PluginTabellenAnfaenge(werte.GetValueOrDefault(PluginTabellenSchluessel)),
         StilleMerkwertAnfaenge(werte.GetValueOrDefault(MerkwerteStillSchluessel), werte.GetValueOrDefault(MerkwerteSchluessel)));

    /// <summary>
    /// Kürzel der Ausnahmen für den Stempel schema_geprueft (leer ohne Ausnahmen). Meldet ein Plugin etwas Neues an,
    /// passt der Stempel nicht mehr, und der nächste Start prüft einmal alle Tabellen.
    /// </summary>
    private static string AusnahmenKennung((List<string> Tabellen, List<string> Still) a) =>
        a.Tabellen.Count + a.Still.Count == 0 ? "" : " " + Kuerzel(string.Join("|", a.Tabellen) + "#" + string.Join("|", a.Still));
}
