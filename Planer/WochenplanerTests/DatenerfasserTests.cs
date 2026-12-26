// 1.707 (Anwender 26.12.2026): Rolle "Datenerfasser" mit Recht 'datenpflege' kommt über die Grunddaten in jede Datenbank
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class DatenerfasserTests
{
    [TestMethod]
    public void Datenerfasser_darf_Datenpflege_aber_nicht_planen()
    {
        using var t = new Testdatenbank();
        int rolle = Convert.ToInt32(t.Wert("SELECT id FROM rolle WHERE name = 'Datenerfasser'"));
        Assert.IsTrue(rolle > 0, "Rolle ist angelegt");
        var p = t.Db.LadePersonen(new DateOnly(2026, 12, 2))
                    .First(x => !t.Db.HatRechtHier(x.MitarbeiterId, "stammdaten") && !t.Db.HatRechtHier(x.MitarbeiterId, "planen"));
        Assert.IsFalse(t.Db.HatRechtHier(p.MitarbeiterId, "datenpflege", adminUeberall: false));
        t.Db.RolleHinzufuegen(p.MitarbeiterId, rolle, null, null, null);
        Assert.IsTrue(t.Db.HatRechtHier(p.MitarbeiterId, "datenpflege", adminUeberall: false));
        Assert.IsFalse(t.Db.HatRechtHier(p.MitarbeiterId, "planen", adminUeberall: false));
        Assert.IsFalse(t.Db.HatRechtHier(p.MitarbeiterId, "stammdaten", adminUeberall: false));
    }
}
