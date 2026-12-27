// =====================================================================
//  PluginsMitUpdate.cs – Plugins, die mit dem Update kommen, selbst einspielen
// =====================================================================
//  Wunsch Anwender 08.12.2026: Das Plugin soll mit dem Update kommen, ohne
//  dass man es jedes Mal über Grunddaten › Erweiterungen neu einspielt.
//
//  Ablauf beim Start (vor dem Laden der Plugins, nur mit Recht 'erweiterungen'):
//    1. Ordner "Plugins" neben dem Programm suchen (Planer\Plugins\<Name>\<Name>.dll).
//    2. Nur Plugins ERSETZEN, die schon in der Datenbank stehen (gleicher
//       Dateiname). Neue Plugins kommen nie von allein dazu – das bleibt
//       eine bewusste Entscheidung in den Grunddaten.
//    3. Nur wenn die Datei anders ist UND ihre Version höher ist. So spielt
//       ein Rechner mit altem Update-Stand kein älteres Plugin zurück.
//    4. Freigabe (aktiv/gesperrt) bleibt, wie sie war.
//    5. Gibt es vertraute Signierschlüssel, aber auf diesem Rechner keinen
//       eigenen, wird NICHT eingespielt: das Plugin wäre sonst unsigniert und
//       liefe bei den Kollegen nicht mehr.
//
//  VBA-Vergleich: wie ein Workbook_Open, das ein Add-In nur dann austauscht,
//  wenn im Update-Ordner eine neuere Version liegt.
// =====================================================================

using System.IO;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Erweiterungen;

public static class PluginsMitUpdate
{
    /// <summary>Nur einmal je Programmstart prüfen.</summary>
    private static bool _geprueft;

    /// <summary>
    /// Neuere Plugins aus dem Update-Ordner einspielen. Ergebnis: "Name Version" der eingespielten
    /// (leer = nichts zu tun) und ein Hinweis, falls etwas bewusst nicht eingespielt wurde.
    /// </summary>
    public static (List<string> Eingespielt, string? Hinweis) Einspielen(PlanerDatenbank db, int benutzerId)
    {
        var eingespielt = new List<string>();
        string? fehlerHinweis = null;
        if (_geprueft) return (eingespielt, null);
        _geprueft = true;
        try
        {
            var ordnerListe = OrdnerSuchen();
            // 1.626 (Anwender 21.12.2026: Firma-Plugin blieb bei 1.19.4 stehen, ohne Meldung): jeden Grund,
            // warum nichts eingespielt wird, in hinweise.log schreiben, damit man die Ursache findet.
            if (ordnerListe.Count == 0) { Grund("kein Ordner Plugins mit Unterordnern gefunden (gesucht ab " + AppContext.BaseDirectory + ")"); return (eingespielt, null); }
            if (!db.HatErweiterungen) { Grund("Datenbank hat keine Tabelle erweiterung"); return (eingespielt, null); }
            if (!db.DarfErweiterungenSchreiben()) { Grund("keine Schreibrechte auf die Tabelle erweiterung"); return (eingespielt, null); }

            // Dateiname -> Eintrag in der Datenbank
            var vorhanden = db.LadeErweiterungen("plugin")
                .GroupBy(e => e.DateiName, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            if (vorhanden.Count == 0) { Grund("noch kein Plugin in der Datenbank (neue kommen nie von allein dazu)"); return (eingespielt, null); }

            var kandidaten = new List<(string Datei, byte[] Inhalt, Erweiterung Alt)>();
            foreach (var unterordner in ordnerListe.SelectMany(Directory.GetDirectories))
            {
                string datei = Path.Combine(unterordner, Path.GetFileName(unterordner) + ".dll");
                if (!File.Exists(datei)) continue;
                if (!vorhanden.TryGetValue(Path.GetFileName(datei), out var alt))
                {
                    Grund($"{Path.GetFileName(datei)}: in der Datenbank steht keine Datei mit diesem Namen (dort: {string.Join(", ", vorhanden.Keys)})");
                    continue;
                }
                var inhalt = File.ReadAllBytes(datei);
                if (string.Equals(alt.Pruefsumme, PlanerDatenbank.Pruefsumme(inhalt), StringComparison.OrdinalIgnoreCase)) continue;
                kandidaten.Add((Path.GetFileName(datei), inhalt, alt));
            }
            if (kandidaten.Count == 0) return (eingespielt, null);

            // Sicherheit P2: ohne eigenen Schlüssel würde das Plugin unsigniert und liefe bei den anderen nicht mehr
            bool pflicht = (PluginSignatur.VertrauteSchluessel()?.Count ?? 0) > 0;
            if (pflicht && !PluginSignatur.HatEigenenSchluessel)
            {
                Grund("auf diesem Rechner liegt kein Signierschlüssel");
                return (eingespielt, "Neueres Plugin im Update nicht eingespielt: auf diesem Rechner liegt kein Signierschlüssel.");
            }

            // Stand je Datei: erst der aus der Datenbank, nach dem Einspielen der neue (liegt dasselbe
            // Plugin in mehreren Ordnern, gewinnt so die höchste Version; nie zurück auf eine ältere)
            var stand = kandidaten.GroupBy(k => k.Datei, StringComparer.OrdinalIgnoreCase)
                                  .ToDictionary(g => g.Key, g => g.First().Alt.Version, StringComparer.OrdinalIgnoreCase);
            var neu = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (datei, inhalt, alt) in kandidaten)
            {
                try
                {
                    if (PluginLader.Pruefen(inhalt) is not { } a) { Grund($"{datei}: Datei ist kein Plugin"); continue; }
                    if (!Neuer(a.Version, stand[datei])) { Grund($"{datei}: {a.Version} im Update ist nicht neuer als {stand[datei]} in der Datenbank"); continue; }
                    db.ErweiterungEinspielen("plugin", a.Name, a.Version, a.Herausgeber, a.Beschreibung,
                                             datei, inhalt, alt.Aktiv, benutzerId);
                    stand[datei] = a.Version;
                    neu[datei] = $"{a.Name} {a.Version}";
                }
                catch (Exception f)
                {
                    Fehlerprotokoll.Schreiben(new InvalidDataException($"Plugin aus dem Update „{datei}“: {f.Message}", f));
                    fehlerHinweis = $"Das Plugin {datei} konnte nicht erneuert werden. Es läuft die bisherige Version weiter.";   // 1.723 (Punkt 11): Original steht im Fehlerprotokoll   // 1.626: in die Statuszeile
                }
            }
            eingespielt.AddRange(neu.Values);
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Plugins aus dem Update einspielen", f);
            fehlerHinweis = "Die Plugins konnten nicht erneuert werden. Es läuft die bisherige Version weiter.";
        }
        return (eingespielt, eingespielt.Count == 0 ? fehlerHinweis : null);
    }

    /// <summary>1.626: Grund, warum nichts eingespielt wurde, nach hinweise.log (VBA: Debug.Print in eine Datei).</summary>
    private static void Grund(string text) => Fehlerprotokoll.Hinweis("Plugins aus dem Update", "nicht eingespielt: " + text);

    /// <summary>Ist Version neu höher als alt? ("1.8.2" > "1.8.1"; unlesbar = nein, alt leer = ja)</summary>
    public static bool Neuer(string? neu, string? alt)
    {
        if (!Version.TryParse(neu?.Trim(), out var n)) return false;
        if (!Version.TryParse(alt?.Trim(), out var a)) return string.IsNullOrWhiteSpace(alt);
        return n > a;
    }

    /// <summary>Alle Ordner "Plugins" (bzw. "Planer\Plugins") vom Programmordner aus bis zu sechs Ebenen nach oben.</summary>
    private static List<string> OrdnerSuchen()
    {
        var liste = new List<string>();
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        for (int ebene = 0; ebene < 6 && dir != null; ebene++, dir = dir.Parent)
        {
            foreach (var teil in new[] { Path.Combine("Planer", "Plugins"), "Plugins" })
            {
                string pfad = Path.Combine(dir.FullName, teil);
                // Nur der Update-Ordner mit Unterordnern je Plugin, nicht der Ordner mit fertigen dlls neben dem Programm
                if (Directory.Exists(pfad) && Directory.GetDirectories(pfad).Any(u => File.Exists(Path.Combine(u, Path.GetFileName(u) + ".dll"))))
                    liste.Add(pfad);
            }
        }
        return liste;
    }
}
