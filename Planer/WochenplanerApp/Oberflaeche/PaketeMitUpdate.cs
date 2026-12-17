// =====================================================================
//  PaketeMitUpdate.cs – Designpakete, die mit dem Update kommen, selbst einspielen
// =====================================================================
//  Wunsch 06.12.2026: Wer ein Update auspackt, soll die mitgelieferten
//  Designpakete (Ordner Planer\Designpakete\Eigene Pakete) nicht noch von
//  Hand über Grunddaten › Erweiterungen einspielen müssen.
//
//  Ablauf beim Start (nur wer das Recht 'erweiterungen' hat, also wer auch
//  von Hand einspielen dürfte):
//    1. Ordner "Eigene Pakete" neben dem Programm suchen.
//    2. Jede Datei mit der Prüfsumme in der Datenbank vergleichen.
//    3. Ist mindestens eine neu oder anders, alle Pakete aus dem Ordner
//       der Reihe nach einspielen: Firma zuerst, das Große Paket zuletzt.
//       Wer später eingespielt ist, gewinnt bei gleichem Designnamen.
//       Deshalb werden dann alle neu eingespielt, nicht nur das geänderte,
//       sonst stünde ein geändertes Firma-Paket plötzlich über dem Großen.
//  Ein Paket, das ein Admin gesperrt hat, bleibt gesperrt.
//
//  VBA-Vergleich: wie ein Workbook_Open, das nachschaut, ob im Ordner eine
//  neuere Vorlage liegt, und sie dann in die gemeinsame Mappe kopiert.
// =====================================================================

using System.IO;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class PaketeMitUpdate
{
    /// <summary>Nur einmal je Programmstart prüfen (nicht bei jedem weiteren Fenster).</summary>
    private static bool _geprueft;

    /// <summary>
    /// Neue oder geänderte Pakete aus "Eigene Pakete" einspielen.
    /// Liefert die Namen der eingespielten Pakete (leer = nichts zu tun).
    /// </summary>
    public static List<string> Einspielen(PlanerDatenbank db, int benutzerId)
    {
        var eingespielt = new List<string>();
        if (_geprueft) return eingespielt;
        _geprueft = true;
        try
        {
            string? ordner = OrdnerSuchen();
            if (ordner == null || !db.HatErweiterungen || !db.DarfErweiterungenSchreiben()) return eingespielt;   // P4: eingeschränkter SQL-Benutzer

            var dateien = Directory.GetFiles(ordner)
                .Where(d => d.EndsWith(DesignPakete.EndungPaket, StringComparison.OrdinalIgnoreCase)
                         || d.EndsWith(DesignPakete.EndungEinzeln, StringComparison.OrdinalIgnoreCase))
                .OrderBy(Rang).ThenBy(d => Path.GetFileName(d), StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (dateien.Count == 0) return eingespielt;

            // Was steht schon in der Datenbank? Dateiname -> Eintrag
            var vorhanden = db.LadeErweiterungen("design")
                .GroupBy(e => e.DateiName, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

            // Erst alle lesen. Eine kaputte Datei wird übersprungen (steht im Fehlerprotokoll).
            var pakete = new List<(string Datei, byte[] Inhalt, DesignPaket Paket)>();
            foreach (var datei in dateien)
            {
                try
                {
                    var inhalt = File.ReadAllBytes(datei);
                    pakete.Add((Path.GetFileName(datei), inhalt, DesignPakete.Lesen(inhalt)));
                }
                catch (Exception f)
                {
                    Fehlerprotokoll.Schreiben(new InvalidDataException($"Paket aus dem Update „{Path.GetFileName(datei)}“: {f.Message}", f));
                }
            }

            bool etwasNeu = pakete.Any(p => !vorhanden.TryGetValue(p.Datei, out var e) ||
                !string.Equals(e.Pruefsumme, PlanerDatenbank.Pruefsumme(p.Inhalt), StringComparison.OrdinalIgnoreCase));
            if (!etwasNeu) return eingespielt;

            // Je Paket eine Sekunde später, damit die Reihenfolge (Firma zuerst, Großes zuletzt) sicher stimmt
            var start = DateTime.Now;
            for (int i = 0; i < pakete.Count; i++)
            {
                var (datei, inhalt, p) = pakete[i];
                bool aktiv = !vorhanden.TryGetValue(datei, out var alt) || alt.Aktiv;
                // 1.524: Unverändertes Paket nicht noch einmal hochschicken (das Große Paket hat ~9 MB und lief auf
                // Azure in die 30-s-Grenze), nur seinen Zeitpunkt für die Reihenfolge nachziehen.
                if (alt != null && string.Equals(alt.Pruefsumme, PlanerDatenbank.Pruefsumme(inhalt), StringComparison.OrdinalIgnoreCase))
                {
                    db.ErweiterungZeitSetzen("design", datei, start.AddSeconds(i));
                    continue;
                }
                db.ErweiterungEinspielen("design", p.Name, p.Version, p.Herausgeber, p.Beschreibung,
                                         datei, inhalt, aktiv, benutzerId, am: start.AddSeconds(i));
                eingespielt.Add(p.Name);
            }
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Designpakete aus dem Update einspielen", f); }
        return eingespielt;
    }

    /// <summary>Firma zuerst (0), das Große Paket zuletzt (2), alle anderen dazwischen (1).</summary>
    private static int Rang(string datei)
    {
        string name = Path.GetFileNameWithoutExtension(datei);
        if (name.Contains("Firma", StringComparison.OrdinalIgnoreCase)) return 0;
        if (name.StartsWith("Gro", StringComparison.OrdinalIgnoreCase)) return 2;
        return 1;
    }

    /// <summary>
    /// Ordner "Designpakete\Eigene Pakete" suchen: vom Programmordner aus bis zu sechs Ebenen
    /// nach oben (Programm_braucht_dotnet, bin\Debug\... liegen unterschiedlich tief). null = keiner.
    /// </summary>
    private static string? OrdnerSuchen()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        for (int ebene = 0; ebene < 6 && dir != null; ebene++, dir = dir.Parent)
        {
            foreach (var teil in new[] { Path.Combine("Designpakete", "Eigene Pakete"),
                                         Path.Combine("Planer", "Designpakete", "Eigene Pakete") })
            {
                string pfad = Path.Combine(dir.FullName, teil);
                if (Directory.Exists(pfad)) return pfad;
            }
        }
        return null;
    }
}
