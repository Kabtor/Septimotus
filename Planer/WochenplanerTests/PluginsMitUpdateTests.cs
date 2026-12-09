// =====================================================================
//  PluginsMitUpdateTests.cs – Plugin aus dem Update nur bei höherer Version (1.491)
// =====================================================================

using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
public class PluginsMitUpdateTests
{
    [TestMethod]
    public void Nur_hoehere_Version_wird_eingespielt()
    {
        Assert.IsTrue(PluginsMitUpdate.Neuer("1.8.2", "1.8.1"));
        Assert.IsTrue(PluginsMitUpdate.Neuer("1.10", "1.9"));       // als Zahl, nicht als Text
        Assert.IsTrue(PluginsMitUpdate.Neuer("1.0", null));         // Datenbank ohne Version
        Assert.IsFalse(PluginsMitUpdate.Neuer("1.8.1", "1.8.1"));   // gleich: nichts tun
        Assert.IsFalse(PluginsMitUpdate.Neuer("1.7", "1.8"));       // nie zurück
        Assert.IsFalse(PluginsMitUpdate.Neuer("unbekannt", "1.8")); // unlesbar: lieber nicht
    }
}
