// =====================================================================
//  HauptFenster.Gruppe.cs – Spalte "Gruppe": Liste und "zum AV machen" (1.290)
// =====================================================================
//  Wunsch 04.12.2026:
//   * Die Liste "Gruppe" zeigt erst die AVs des Tages, dann alle anderen
//     Leute, beides nach ABC. Danach die anderen Abteilungen (gleich
//     aufgebaut, HauptFenster.Abteilungen.cs).
//   * Wählt man jemanden, der heute KEIN AV ist, wird die Person der
//     Zeile zum AV (Org "AV") und der Gewählte ihr erster Mitarbeiter
//     (seine Einträge des Tages bekommen sie in "Gruppe"). Hat er heute
//     noch keinen Eintrag, bekommt er einen. Alles mit einem Strg+Z.
//  VBA-Vergleich: wie ein Makro, das in zwei Zeilen gleichzeitig schreibt
//  und dabei Application.Undo für beide auf einmal merkt.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Eigene Leute für "Gruppe": AVs des Tages (ABC), dann der Rest (ABC), ohne die Person der Zeile.</summary>
    /// <param name="quelle">Zeilen der Woche (null = die gerade gezeigte; der Me-Planer gibt eine andere Woche mit)</param>
    private List<Auswahlwert> EigeneGruppenAuswahl(PlanZeile zeile, IEnumerable<PlanZeile>? quelle = null)
    {
        // Wer ist heute dabei? Je Person die erste Zeile (eigene Abteilung, keine fremden Leute)
        var personen = (quelle ?? _alleZeilen).Where(z => z.Datum == zeile.Datum && z.MitarbeiterId != null && z.Art == Zeilenart.Person
                                              && z.FremdeAbteilung == null && !z.NameFremd)
                                  .GroupBy(z => z.MitarbeiterId!.Value)
                                  .Select(g => (Zeile: g.First(), Av: g.Any(z => z.IstAv)))
                                  .ToList();
        var avs = personen.Where(p => p.Av)
                          .OrderBy(p => p.Zeile.Name, StringComparer.CurrentCultureIgnoreCase)
                          .Select(p => new Auswahlwert(p.Zeile.MitarbeiterId!.Value, p.Zeile.IdNummer ?? p.Zeile.Name, p.Zeile.Name + ", AV") { Av = true });
        var rest = personen.Where(p => !p.Av && p.Zeile.MitarbeiterId != zeile.MitarbeiterId)
                           .OrderBy(p => p.Zeile.Name, StringComparer.CurrentCultureIgnoreCase)
                           .Select(p => new Auswahlwert(p.Zeile.MitarbeiterId!.Value, p.Zeile.IdNummer ?? p.Zeile.Name, p.Zeile.Name)
                                        { KeinAv = true });
        return avs.Concat(rest).ToList();
    }

    /// <summary>1.328: Steht in dieser Zeile schon etwas, das eine Arbeit beschreibt? (nur Fahrzeug zählt nicht)</summary>
    private static bool ZeileHatArbeit(PlanZeile z) =>
        z.AvMitarbeiterId != null || new[] { z.Org, z.Taetigkeit, z.Ort, z.Auftrag, z.Produkt, z.Zeit, z.Hinweis }
                                         .Any(t => !string.IsNullOrWhiteSpace(t));

    /// <summary>
    /// Person der Zeile wird AV, "mitarbeiter" ihr erster Mitarbeiter (siehe oben).
    /// Alles in EINER Handlung: klappt etwas nicht, ist nichts geändert.
    /// </summary>
    private void ZumAvMachen(PlanZeile zeile, Auswahlwert mitarbeiter)
    {
        if (_db == null || zeile.MitarbeiterId is not int avId || zeile.Art != Zeilenart.Person) return;
        string avName = zeile.Name, maName = mitarbeiter.Erklaerung ?? mitarbeiter.Text;
        if (zeile.Abwesend)
        {
            Meldung.Show($"{avName} ist an dem Tag abwesend und kann kein AV sein.", "Gruppe",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
            return;
        }
        int? avOrg;
        try { avOrg = _db.AvOrgId(); }
        catch (Exception f) { Fehlerprotokoll.Schreiben("AV-Org suchen", f); avOrg = null; }
        if (avOrg == null)
        {
            Meldung.Show("Es gibt keine Org mit dem Haken „AV“ (Grunddaten › Org-Werte).", "Gruppe",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
            return;
        }
        int? mitarbeitOrg = _orgs.FirstOrDefault(o => o.Text.Equals("Mitarbeit", StringComparison.OrdinalIgnoreCase))?.Id;

        // Einträge des Gewählten an dem Tag in UNSERER Abteilung (die anderer Abteilungen fassen wir nicht an)
        var seine = _alleZeilen.Where(z => z.Datum == zeile.Datum && z.MitarbeiterId == mitarbeiter.Id
                                           && z.EinsatzId != null && z.FremdeAbteilung == null)
                               .GroupBy(z => z.EinsatzId).Select(g => g.First()).ToList();
        // 1.328 (Anwender 05.12.2026): Einträge, die schon zur Gruppe eines ANDEREN AV gehören, bleiben dort
        // (sonst wäre er plötzlich bei der falschen Arbeit). Dann bekommt er eine neue Zeile.
        var zuteilen = seine.Where(z => !z.Abwesend && !z.IstAv && (z.AvMitarbeiterId == null || z.AvMitarbeiterId == avId)).ToList();
        bool sonstBelegt = seine.Any(z => !z.Abwesend && !z.IstAv);
        if (seine.Count > 0 && zuteilen.Count == 0 && !sonstBelegt)
        {
            Meldung.Show($"{maName} ist an dem Tag abwesend oder selbst AV und kann nicht zugeteilt werden.", "Gruppe",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            NeuLaden();
            return;
        }

        string was = $"{avName} ist AV, {maName} in der Gruppe ({Datumshilfe.Anzeige(zeile.Datum)})";
        try
        {
            var e = HandlungAusfuehren(h =>
            {
                // 1. Die Person der Zeile wird AV (ihre Gruppe ist sie selbst)
                var avWerte = new (string, object?)[] { ("org_id", avOrg), ("av_mitarbeiter_id", avId) };
                // 1.328 (Anwender 05.12.2026): Steht in der Zeile schon eine Arbeit (Org, Gruppe, Auftrag ...),
                // wird nicht diese Arbeit zum AV, sondern es kommt eine neue Zeile dazu.
                // VBA-Vergleich: Rows.Insert statt in die belegte Zeile zu schreiben.
                if (zeile.EinsatzId is int eigene && !ZeileHatArbeit(zeile)) h.Aendern(eigene, zeile.Version, avWerte);
                else h.Neu(zeile.Datum, avId, null, avWerte);

                // 2. Der Gewählte kommt in ihre Gruppe (ohne Org bekommt er "Mitarbeit", wie im alten Planer)
                if (zuteilen.Count == 0)
                {
                    var neu = new List<(string, object?)> { ("av_mitarbeiter_id", avId) };
                    if (mitarbeitOrg != null) neu.Add(("org_id", mitarbeitOrg));
                    h.Neu(zeile.Datum, mitarbeiter.Id, null, neu.ToArray());
                }
                foreach (var z in zuteilen)
                {
                    var werte = new List<(string, object?)> { ("av_mitarbeiter_id", avId) };
                    if (string.IsNullOrWhiteSpace(z.Org) && mitarbeitOrg != null) werte.Add(("org_id", mitarbeitOrg));
                    h.Aendern(z.EinsatzId!.Value, z.Version, werte.ToArray());
                }
            });
            if (e == null) return;   // jemand anderes war schneller: Meldung kam schon, Plan ist neu geladen
            ZustandMerken(was, zeile.Datum, e);
            Statuszeile.Text = "Gespeichert: " + was;
        }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Zum AV machen", fehler);
            Meldung.Show("Speichern hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }
}
