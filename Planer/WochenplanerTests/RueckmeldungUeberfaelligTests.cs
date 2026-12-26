// 1.710: rotes „!“ hinter dem Namen, wenn eine Rückmeldung über 3 Arbeitstage offen ist
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class RueckmeldungUeberfaelligTests
{
    [TestMethod]
    public void Ueber_drei_Arbeitstage_ohne_Wochenende()
    {
        // Freitag 15.01.2027: Di, Mi, Do, Fr liegen nach Montag 11.01. -> Montag ist überfällig, Dienstag noch nicht
        Assert.AreEqual(new DateOnly(2027, 1, 11), Rueckmeldung.UeberfaelligBis(new DateOnly(2027, 1, 15)));
        // Dienstag 19.01.2027: Mi 13., Do 14., Fr 15., Mo 18., Di 19. -> bis Mittwoch 13.01.
        Assert.AreEqual(new DateOnly(2027, 1, 13), Rueckmeldung.UeberfaelligBis(new DateOnly(2027, 1, 19)));
        // Sonntag 17.01.2027: Arbeitstage zurück Fr, Do, Mi, Di -> bis Montag 11.01.
        Assert.AreEqual(new DateOnly(2027, 1, 11), Rueckmeldung.UeberfaelligBis(new DateOnly(2027, 1, 17)));
    }
}
