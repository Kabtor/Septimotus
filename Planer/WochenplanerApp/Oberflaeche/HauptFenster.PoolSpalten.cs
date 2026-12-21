// =====================================================================
//  HauptFenster.PoolSpalten.cs – Reihenfolge der Spalten im Auftragspool (1.625)
// =====================================================================
//  Wunsch Anwender 21.12.2026: Die Spalte „BS“ (Betriebsstelle) war da,
//  stand aber ganz rechts hinter „Bestellung“ und war ohne Bildlauf nicht
//  zu sehen. Deshalb:
//    * schmale Plugin-Spalten (bis 50 Pixel breit, z. B. „BS“) stehen
//      von Haus aus vor „Ort“, breitere bleiben hinten,
//    * jede Spalte lässt sich am Kopf mit der Maus verschieben, die
//      Reihenfolge wird je Benutzer gemerkt (planer.ansicht.json, „Pool“).
//  Die Logik zum Einsortieren neuer Spalten steht ohne WPF in
//  Daten/SpaltenReihenfolge.cs (dort getestet).
//  VBA-Vergleich: Spalten per Ziehen umstellen und die Reihenfolge beim
//  Schließen in ein verstecktes Blatt schreiben.
// =====================================================================

using System.Windows.Controls;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Plugin-Spalten bis zu dieser Breite stehen vor „Ort“.</summary>
    private const double SchmalePluginSpalte = 50;

    private static void PoolSpaltenOrdnen(DataGrid liste, Dictionary<DataGridColumn, string> namen, IEnumerable<DataGridColumn> pluginSpalten)
    {
        try
        {
            liste.CanUserReorderColumns = true;

            // eindeutige Namen (zwei gleich benannte Spalten bekommen „#2“)
            var name = new Dictionary<DataGridColumn, string>();
            var vergeben = new HashSet<string>();
            foreach (var sp in liste.Columns)
            {
                string n = namen.GetValueOrDefault(sp) ?? "Spalte";
                string eindeutig = n;
                for (int i = 2; !vergeben.Add(eindeutig); i++) eindeutig = $"{n}#{i}";
                name[sp] = eindeutig;
            }

            // eingebaute Reihenfolge: schmale Plugin-Spalten vor „Ort“
            var standard = liste.Columns.ToList();
            var schmal = pluginSpalten.Where(sp => sp.Width.IsAbsolute && sp.Width.Value <= SchmalePluginSpalte).ToList();
            var ort = standard.FirstOrDefault(sp => name[sp] == "Ort");
            if (ort != null && schmal.Count > 0)
            {
                standard.RemoveAll(schmal.Contains);
                standard.InsertRange(standard.IndexOf(ort), schmal);
            }

            var reihenfolge = SpaltenReihenfolge.Ordnen(standard.Select(sp => name[sp]).ToList(), _poolSpalten);
            var nachName = name.ToDictionary(p => p.Value, p => p.Key);
            for (int i = 0; i < reihenfolge.Count; i++) nachName[reihenfolge[i]].DisplayIndex = i;

            // Verschieben mit der Maus merken
            liste.ColumnReordered += (_, _) =>
            {
                _poolSpalten = liste.Columns.OrderBy(sp => sp.DisplayIndex).Select(sp => name[sp]).ToList();
                PoolAnsichtSchreiben();
            };
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Pool-Spalten ordnen", stillerFehler); }
    }
}
