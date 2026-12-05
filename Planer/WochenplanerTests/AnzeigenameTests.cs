// Vorschlag für den Anzeigenamen (Daten/AnzeigenameRegel.cs)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AnzeigenameTests
{
    [TestMethod]
    public void Erst_Nachname_dann_Buchstabe_dann_Zahl()
    {
        Assert.AreEqual("Lehner", AnzeigenameRegel.Vorschlag("Anna", "Lehner", new[] { "Huber" }));
        Assert.AreEqual("Lehner A.", AnzeigenameRegel.Vorschlag("anna", "Lehner", new[] { "lehner" }));
        Assert.AreEqual("Lehner 2", AnzeigenameRegel.Vorschlag("Anton", "Lehner", new[] { "Lehner", "Lehner A." }));
        Assert.AreEqual("Lehner 3", AnzeigenameRegel.Vorschlag("Anton", "Lehner", new[] { "Lehner", "Lehner A.", "Lehner 2" }));
        Assert.AreEqual("Lehner 2", AnzeigenameRegel.Vorschlag(null, "Lehner", new[] { "Lehner" }));
        Assert.IsNull(AnzeigenameRegel.Vorschlag("Anna", " ", Array.Empty<string>()));
    }
}
