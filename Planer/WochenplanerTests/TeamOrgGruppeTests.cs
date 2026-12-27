// 1.742: Varianten einer Team-Org (Team2, Team3) zählen im Report bei der Grund-Org
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class TeamOrgGruppeTests
{
    [TestMethod]
    public void Varianten_mit_Ziffer_gehoeren_zur_Grund_Org()
    {
        var alle = new[] { "Team", "Team2", "team3", "Bau7" };
        Assert.AreEqual("Team", TeamOrgGruppe.Grund("Team2", alle));
        Assert.AreEqual("Team", TeamOrgGruppe.Grund("team3", alle));
        Assert.AreEqual("Bau7", TeamOrgGruppe.Grund("Bau7", alle), "ohne Grund-Org bleibt das Kürzel");
        CollectionAssert.AreEqual(new[] { "Team", "Bau7" }, TeamOrgGruppe.NurGrund(alle));
    }
}
