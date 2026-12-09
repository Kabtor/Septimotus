// 1.482 (Meldung 08.12.2026): Steht beim AV selbst in "Gruppe" die Nummer eines anderen (aus Excel),
// ist das kein "ohne AV" (kein Orange), und der andere erscheint im Tooltip als zugeteilt.
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class AvGruppeTests
{
    [TestMethod]
    public void Nummer_eines_anderen_beim_AV_ist_seine_Gruppe_und_nicht_orange()
    {
        using var t = new Testdatenbank();
        // Erste Woche mit einem AV-Eintrag suchen (Testdatenbank und Beispieldatenbank sind verschieden)
        DateOnly montag = default;
        WochenplanErgebnis? woche = null;
        PlanZeile? av = null;
        for (var m = new DateOnly(2026, 12, 28); av == null && m > new DateOnly(2024, 1, 1); m = m.AddDays(-7))
        {
            woche = Wochenplan.Laden(t.Db, m);
            montag = m;
            av = woche.Zeilen.FirstOrDefault(z => z.IstAv && z.EinsatzId != null && z.MitarbeiterId != null);
        }
        if (av == null || woche == null) { Assert.Inconclusive("Keine AV-Zeile in der Testdatenbank"); return; }
        var frei = woche.Zeilen.FirstOrDefault(z => z.Art == Zeilenart.Person && z.Datum == av.Datum && z.MitarbeiterId is int m
                                                    && m != av.MitarbeiterId && z.Name.Length > 0
                                                    && !woche.Zeilen.Any(x => x.MitarbeiterId == m && x.Datum == av.Datum && x.EinsatzId != null));
        if (frei == null) { Assert.Inconclusive("Niemand ohne Eintrag an dem Tag"); return; }
        t.Sql($"UPDATE einsatz SET av_mitarbeiter_id = {frei.MitarbeiterId} WHERE id = {av.EinsatzId}");
        var db = t.Oeffnen();
        var neu = Wochenplan.Laden(db, montag).Zeilen.First(z => z.EinsatzId == av.EinsatzId);
        Assert.IsFalse(neu.OhneAv, "AV selbst darf nicht orange sein");
        StringAssert.Contains(neu.GruppeName, frei.Name.Trim());
        Assert.IsFalse(neu.GruppeName!.Contains("Noch niemand zugeteilt"));
    }
}
