// Tests für 1.658: alte Einträge im Fehlerprotokoll entfernen (14 Tage bzw. Rücksetzdatum).
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class FehlerprotokollAufraeumenTests
{
    private const string Text =
        "===== 01.12.2026 08:00:00  Version 1.500  Alt\nSystem.Exception: alt\n\n" +
        "===== 20.12.2026 09:00:00  Version 1.600  Mitte\nSystem.Exception: mitte\n\n" +
        "===== 22.12.2026 10:00:00  Version 1.656  Neu\nSystem.Exception: neu\n   at X\n\n";

    [TestMethod]
    public void Eintraege_vor_der_Grenze_fallen_weg_der_Rest_bleibt_unveraendert()
    {
        string neu = Fehlerprotokoll.AlteEintraegeEntfernen(Text, new DateTime(2026, 12, 21));
        Assert.AreEqual("===== 22.12.2026 10:00:00  Version 1.656  Neu\nSystem.Exception: neu\n   at X\n\n", neu);
    }

    [TestMethod]
    public void Grenze_ist_30_Tage_oder_das_spaetere_Ruecksetzdatum()
    {
        var heute = new DateTime(2026, 12, 22);
        Assert.AreEqual(new DateTime(2026, 11, 22), Fehlerprotokoll.Grenze(heute, null));
        Assert.AreEqual(new DateTime(2026, 12, 21), Fehlerprotokoll.Grenze(heute, new DateTime(2026, 12, 21)));
        Assert.AreEqual(new DateTime(2026, 11, 22), Fehlerprotokoll.Grenze(heute, new DateTime(2026, 11, 1)));
        string neu = Fehlerprotokoll.AlteEintraegeEntfernen(Text, Fehlerprotokoll.Grenze(heute, null));
        StringAssert.StartsWith(neu, "===== 01.12.2026");
    }

    [TestMethod]
    public void Ruecksetzdatum_wird_in_beiden_Schreibweisen_gelesen()
    {
        Assert.AreEqual(new DateTime(2026, 12, 21), Fehlerprotokoll.RuecksetzDatumLesen("2026-12-21"));
        Assert.AreEqual(new DateTime(2026, 12, 21), Fehlerprotokoll.RuecksetzDatumLesen("21.12.2026"));
        Assert.IsNull(Fehlerprotokoll.RuecksetzDatumLesen(""));
        Assert.IsNull(Fehlerprotokoll.RuecksetzDatumLesen("Quatsch"));
    }
}
