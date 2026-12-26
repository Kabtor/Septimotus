// 1.709: Links „septimotus://eintrag/ID/Datum“ (Daten/PlanerLink.cs)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class PlanerLinkTests
{
    [TestMethod]
    public void Link_hin_und_zurueck()
    {
        string link = PlanerLink.Eintrag(1234, new DateOnly(2027, 1, 18));
        Assert.AreEqual("septimotus://eintrag/1234/2027-01-18", link);
        Assert.IsTrue(PlanerLink.Lesen(link + "/", out int id, out var tag));
        Assert.AreEqual(1234, id);
        Assert.AreEqual(new DateOnly(2027, 1, 18), tag);
    }

    [TestMethod]
    public void Fremdes_wird_nicht_gelesen()
    {
        Assert.IsFalse(PlanerLink.Lesen("https://example.org", out _, out _));
        Assert.IsFalse(PlanerLink.Lesen("septimotus://eintrag/abc/2027-01-18", out _, out _));
        Assert.IsFalse(PlanerLink.Lesen("septimotus://eintrag/12/18.01.2027", out _, out _));
        Assert.IsFalse(PlanerLink.Lesen(null, out _, out _));
    }
}
