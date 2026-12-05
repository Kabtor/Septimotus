// 1.328: Rolle in einer anderen Abteilung vergeben und in eine andere Abteilung versetzen
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AbteilungWechselTests
{
    private static int RolleId(Testdatenbank t, string name) => Convert.ToInt32(t.Wert("SELECT id FROM rolle WHERE name = @n", ("@n", name)));

    [TestMethod]
    public void Rolle_drueben_macht_Person_dort_sichtbar_und_gibt_Rechte()
    {
        using var t = new Testdatenbank();
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        int m = t.Db.LadePersonen(new DateOnly(2026, 12, 2)).First().MitarbeiterId;
        var drueben = t.Oeffnen();
        drueben.AbteilungWechseln(b);
        Assert.IsFalse(drueben.MitarbeiterDerAbteilung()!.Contains(m));

        t.Db.RolleHinzufuegen(m, RolleId(t, "Hilfssteuerer"), null, null, null, abteilungId: b);
        Assert.IsTrue(drueben.MitarbeiterDerAbteilung()!.Contains(m), "steht jetzt in den Grunddaten drüben");
        Assert.IsTrue(drueben.HatRechtHier(m, "planen", adminUeberall: false));
        Assert.IsTrue(t.Db.HatRechtHier(m, "planen", adminUeberall: false, abteilungId: b));
        Assert.AreEqual(1, Convert.ToInt32(t.Wert("SELECT COUNT(*) FROM mitarbeiter WHERE id = @m", ("@m", m))), "nicht doppelt");
    }

    [TestMethod]
    public void Versetzen_in_andere_Abteilung_nimmt_Rollen_mit()
    {
        using var t = new Testdatenbank();
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        var drueben = t.Oeffnen();
        drueben.AbteilungWechseln(b);
        int standortB = drueben.LadeStandortWahl().Single().Id;
        int m = t.Db.LadePersonen(new DateOnly(2026, 12, 2)).First().MitarbeiterId;
        int heimat = t.Db.AbteilungId;
        int rollenVorher = Convert.ToInt32(t.Wert(
            "SELECT COUNT(*) FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND abteilung_id = @a AND gueltig_bis IS NULL", ("@m", m), ("@a", heimat)));
        Assert.IsTrue(rollenVorher > 0);

        var ab = DateOnly.FromDateTime(DateTime.Today);
        t.Db.Versetzen(m, standortB, ab, rollenMitnehmen: true);
        Assert.AreEqual(0, Convert.ToInt32(t.Wert(
            "SELECT COUNT(*) FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND abteilung_id = @a AND (gueltig_bis IS NULL OR gueltig_bis >= @ab)",
            ("@m", m), ("@a", heimat), ("@ab", Datumshilfe.FuerDatenbank(ab)))), "hier enden die Rollen am Vortag");
        Assert.AreEqual(rollenVorher, Convert.ToInt32(t.Wert(
            "SELECT COUNT(*) FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND abteilung_id = @b AND gueltig_bis IS NULL", ("@m", m), ("@b", b))));
        Assert.AreEqual(b, t.Db.HeimAbteilung(m));
        Assert.IsTrue(drueben.MitarbeiterDerAbteilung()!.Contains(m));
    }
}
