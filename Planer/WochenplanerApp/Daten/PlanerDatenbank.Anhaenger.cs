// =====================================================================
//  PlanerDatenbank.Anhaenger.cs – welcher Führerschein für Fahrzeug + Anhänger?
// =====================================================================
//  Hängt ein Anhänger am Fahrzeug, braucht der Fahrer die Klasse des
//  Fahrzeugs mit "E" (Wunsch 28.11.2026):
//      Pkw (B)  + Anhänger  ->  BE
//      C1       + Anhänger  ->  C1E
//      C        + Anhänger  ->  CE
//  Ausnahme: kleiner Anhänger bis 750 kg (Haken in den Grunddaten),
//  dann reicht die Klasse des Fahrzeugs (die prüft der Planer sowieso).
//  Was beim Anhänger selbst als Führerschein eingetragen ist, gilt
//  weiter als Mindestklasse (Ansicht v_ausruestung_warnung).
//
//  Ob eine Klasse eine andere abdeckt (CE deckt BE ...), steht in der
//  Tabelle fuehrerschein_deckt. Hier wird nur in C# gerechnet, damit es
//  in SQLite und SQL Server gleich funktioniert.
//  VBA-Vergleich: PrüfeFahrerlaubnis, erweitert um den Anhänger.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Klasse für Fahrzeug + Anhänger: B -> BE, C1 -> C1E, C -> CE (hat sie schon ein E, bleibt sie).</summary>
    public static string? KlasseMitAnhaenger(string? fahrzeugKlasse)
    {
        if (string.IsNullOrWhiteSpace(fahrzeugKlasse)) return null;
        string k = fahrzeugKlasse.Trim().ToUpperInvariant();
        return k.EndsWith('E') ? k : k + "E";
    }

    /// <summary>Warnung, wenn der Fahrer die E-Klasse für Fahrzeug + Anhänger nicht hat.</summary>
    private void AnhaengerKlassePruefen(DateOnly von, DateOnly bis, Action<int, string> dazu)
    {
        if (!SpaltenVon("ausruestung").Contains("klein_ohne_e")) return;   // ältere Datenbank (nur lesen)

        // Welche Klasse deckt welche? ("CE" -> {"CE","C","C1E","C1","BE","B"})
        // 1.423: beide Listen gemerkt bis zur nächsten Grunddaten-Änderung (vorher 2 Abfragen je Woche)
        var (deckt, bekannt) = GrunddatenGemerkt("fsdeckt", () =>
            {
                var d = new HashSet<(string, string)>();
                Abfrage("SELECT vorhanden, erforderlich FROM fuehrerschein_deckt",
                        r => d.Add(((Text(r, "vorhanden") ?? "").ToUpperInvariant(), (Text(r, "erforderlich") ?? "").ToUpperInvariant())));
                var b = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Abfrage("SELECT klasse FROM fuehrerscheinklasse", r => b.Add(Text(r, "klasse") ?? ""));
                return Tuple.Create(d, b);
            },
            t => Tuple.Create(new HashSet<(string, string)>(t.Item1), new HashSet<string>(t.Item2, StringComparer.OrdinalIgnoreCase)));

        Abfrage("""
                SELECT e.id AS einsatz_id, m.anzeigename AS name, m.fuehrerscheinklasse AS hat,
                       f.fuehrerschein_erforderlich AS fahrzeug_klasse, a.bezeichnung AS anhaenger
                FROM einsatz_ausruestung ea
                JOIN einsatz e     ON e.id = ea.einsatz_id
                JOIN ausruestung a ON a.id = ea.ausruestung_id
                JOIN fahrzeug f    ON f.id = e.fahrzeug_id
                JOIN mitarbeiter m ON m.id = e.mitarbeiter_id
                WHERE a.art = 'Anhänger' AND a.klein_ohne_e = 0
                  AND e.datum BETWEEN @von AND @bis
                """,
            r =>
            {
                string? noetig = KlasseMitAnhaenger(Text(r, "fahrzeug_klasse"));
                if (noetig == null || !bekannt.Contains(noetig)) return;   // Fahrzeug ohne Klasse: nichts zu prüfen
                string hat = (Text(r, "hat") ?? "").Trim().ToUpperInvariant();
                if (deckt.Contains((hat, noetig))) return;
                dazu(Zahl(r, "einsatz_id")!.Value,
                     $"Mitarbeiter {Text(r, "name")} braucht für Fahrzeug + Anhänger „{Text(r, "anhaenger")}“ die Klasse {noetig}" +
                     (hat.Length > 0 ? $" (hat {hat})." : " (keine Klasse eingetragen)."));
            },
            ("@von", Datumshilfe.FuerDatenbank(von)),
            ("@bis", Datumshilfe.FuerDatenbank(bis)));
    }
}
