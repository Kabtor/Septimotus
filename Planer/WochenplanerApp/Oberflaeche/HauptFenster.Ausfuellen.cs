// =====================================================================
//  HauptFenster.Ausfuellen.cs – Zellen nach unten ziehen und kopieren
// =====================================================================
//  Wie das Ausfüllkästchen in Excel: zwei, drei Zellen einer Zeile
//  markieren (z. B. Org, Fahrzeug, Tätigkeit), das kleine grüne Quadrat
//  unten rechts packen und über andere Zeilen ziehen. Beim Loslassen
//  bekommt jede dieser Zeilen den Inhalt der markierten Zellen, mit
//  Formatierung (fett, Farbe ...). So trägt man dasselbe schnell bei
//  mehreren Mitarbeitern ein.
//    * Leere Zeilen werden zu neuen Einträgen.
//    * Was in den anderen Spalten der Zielzeilen steht, bleibt.
//    * Tagesüberschriften werden übersprungen.
//    * Strg + Z nimmt alles in einem Schritt zurück.
//  Das Quadrat selbst (Zeichnen, Ziehen) steht in FuellGriff.cs.
//
//  VBA-Vergleich: Range.AutoFill mit xlFillCopy.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private FuellGriff? _fuellGriff;

    /// <summary>Legt das Quadrat über die Tabelle (nur wenn bearbeitet werden darf).</summary>
    private void FuellGriffEinrichten()
    {
        void Anlegen()
        {
            if (_fuellGriff != null || AdornerLayer.GetAdornerLayer(Plan) is not { } schicht) return;
            _fuellGriff = new FuellGriff(Plan)
            {
                QuelleErlaubt = (zeile, spalten) => zeile is PlanZeile { EinsatzId: not null } z
                                                    && KopierbareFelder(z, spalten).Count > 0,
                Ausfuellen = (quelle, spalten, ziele) =>
                    Ausfuellen((PlanZeile)quelle, spalten, ziele.OfType<PlanZeile>().ToList()),
                Rollen = () => _planScroller ??= SucheKind<ScrollViewer>(Plan),
            };
            schicht.Add(_fuellGriff);
        }
        if (Plan.IsLoaded) Anlegen();
        else Plan.Loaded += (_, _) => Anlegen();
    }

    /// <summary>Welche der markierten Spalten können kopiert werden? (Planer-Feldnamen wie "Org")</summary>
    private static List<PlanSpalte> KopierbareFelder(PlanZeile zeile, IEnumerable<DataGridColumn> spalten) =>
        spalten.OfType<PlanSpalte>()
               .Where(s => Aenderbar(zeile, s) && PlanerDatenbank.Spalten.ContainsKey(s.Feld))
               .GroupBy(s => s.Feld).Select(g => g.First())
               .ToList();

    /// <summary>
    /// Kopiert die markierten Spalten der Quellzeile in alle Zielzeilen.
    /// Jede Zielzeile wird vorher komplett gesichert, damit Strg + Z sie genau so zurückholt.
    /// </summary>
    private void Ausfuellen(PlanZeile quelle, IReadOnlyList<DataGridColumn> markiert, List<PlanZeile> ziele)
    {
        if (_db == null || Plan.IsReadOnly || quelle.EinsatzId is not int quellId) return;
        var felder = KopierbareFelder(quelle, markiert);
        ziele = ziele.Where(z => z.Art != Zeilenart.Tageskopf && !ReferenceEquals(z, quelle)
                                 && !(z.EinsatzId != null && z.EinsatzId == quellId)).ToList();
        if (felder.Count == 0 || ziele.Count == 0) return;

        // 1.185: alles in EINER Transaktion, jede Zielzeile mit Versionsprüfung (alles oder nichts).
        // Die Werte der Quelle kommen in derselben Transaktion aus der Datenbank (bei Listen die ID, nicht der Text).
        var dbSpalten = felder.Select(f => PlanerDatenbank.Spalten[f.Feld]).ToList();
        dbSpalten.AddRange(felder.Select(LinkSpalte).OfType<string>());           // Link hinter Ort/Auftrag
        if (felder.Any(f => f.Feld == "EingetragenVon")) dbSpalten.Add("eingetragen_am");
        var formatFelder = felder.Where(f => PlanerDatenbank.FormatFelder.ContainsKey(f.Feld))
                                 .Select(f => PlanerDatenbank.FormatFelder[f.Feld]).ToList();
        int anzahl = 0;
        var verbraucht = new List<PlanZeile>();
        try
        {
            var e = HandlungAusfuehren(h =>
            {
                anzahl = 0; verbraucht.Clear();
                var werte = dbSpalten.Distinct().Select(s => (s, h.Feld(quellId, s))).ToArray();
                // Formatierung (fett, Farbe, einzelne Wörter ...) der kopierten Felder
                var formate = formatFelder.Select(feld => (Feld: feld, Format: h.LeseFormat(quellId, feld))).ToList();
                bool allesLeer = werte.All(w => w.Item2 == null || w.Item2 is string t && t.Length == 0);
                foreach (var ziel in ziele)
                {
                    if (ziel.EinsatzId is int id)
                    {
                        h.Aendern(id, ziel.Version, werte);
                        foreach (var (feld, format) in formate) h.Format(id, null, feld, format);
                        h.LeerEntfernen(id);   // leere Zeilen speichern wir nicht
                    }
                    else
                    {
                        if (allesLeer) continue;                     // leer in leer kopieren: nichts zu tun
                        bool info = ziel.Art == Zeilenart.Info;
                        int neu = h.Neu(ziel.Datum, info ? null : ziel.MitarbeiterId, info ? ziel.StandortId : null, werte);
                        foreach (var (feld, format) in formate) h.Format(neu, null, feld, format);
                        verbraucht.Add(ziel);
                    }
                    anzahl++;
                }
            });
            if (e == null) return;   // veraltet: schon gemeldet und neu geladen
            foreach (var ziel in verbraucht) ExtraZeileVerbrauchen(ziel);
            if (e.HatAenderung)
            {
                string was = $"{string.Join(", ", felder.Select(Ueberschrift))} von {quelle.Name} in {anzahl} Zeile(n) kopiert";
                ZustandMerken(was, quelle.Datum, e);
                Statuszeile.Text = "Gespeichert: " + was;
            }
        }
        catch (Exception fehler)
        {
            Meldung.Show("Kopieren hat nicht geklappt (es wurde nichts geändert):\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        NeuLaden();
    }
}
