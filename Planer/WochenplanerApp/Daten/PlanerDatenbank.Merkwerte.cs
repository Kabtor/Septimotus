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
// =====================================================================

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
}
