// Zeittext: Uhrzeit im freien Text "Zeit" erkennen (Me-Planer, 1.292)
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class ZeittextTests
{
    [DataTestMethod]
    [DataRow("7:00 bis 12:00", "07:00", "12:00")]
    [DataRow("8 bis 12 Uhr", "08:00", "12:00")]
    [DataRow("10:00 - 12:00", "10:00", "12:00")]
    [DataRow("7.30-9", "07:30", "09:00")]
    [DataRow("8-12 Uhr Kran", "08:00", "12:00")]
    [DataRow("ab 9:30 Uhr", "09:30", "10:30")]
    [DataRow("13:00 – 15:30 Besprechung", "13:00", "15:30")]
    public void Erkennt_Zeiten(string text, string von, string bis)
    {
        var z = Zeittext.Erkennen(text);
        Assert.IsNotNull(z, text);
        Assert.AreEqual(TimeSpan.Parse(von), z.Value.Von, text);
        Assert.AreEqual(TimeSpan.Parse(bis), z.Value.Bis, text);
    }

    [DataTestMethod]
    [DataRow("")]
    [DataRow("2-3 Mann")]
    [DataRow("Treffen 8")]
    [DataRow("bis 5.10.26")]
    [DataRow("vormittags")]
    [DataRow("2-3 Stunden")]
    [DataRow("2 bis 3 Std")]
    [DataRow("8 bis 12")]
    [DataRow("1:30 h")]
    [DataRow("ca. 2:00 Std.")]
    public void Sonst_Tagestermin(string text) => Assert.IsNull(Zeittext.Erkennen(text), text);

    [TestMethod]
    public void Ersetzen_laesst_Rest_stehen()
    {
        var von = TimeSpan.FromHours(8); var bis = TimeSpan.FromHours(12.5);
        Assert.AreEqual("ab 8:00 - 12:30 Kran", Zeittext.Ersetzen("ab 7 bis 9 Uhr Kran", von, bis));
        Assert.AreEqual("8:00 - 12:30", Zeittext.Ersetzen("9:00 Uhr", von, bis));
        Assert.AreEqual("8:00 - 12:30 vormittags", Zeittext.Ersetzen("vormittags", von, bis));
        Assert.AreEqual("8:00 - 12:30", Zeittext.Ersetzen(null, von, bis));
        Assert.AreEqual("Kran", Zeittext.Entfernen("8:00 - 12:00 Kran"));
        Assert.AreEqual("ab Kran", Zeittext.Entfernen("ab 9:00 Uhr Kran"));
        Assert.AreEqual("vormittags", Zeittext.Entfernen("vormittags"));
        Assert.AreEqual(new TimeSpan(8, 30, 0), Zeittext.Uhrzeit("830"));
        Assert.AreEqual(new TimeSpan(14, 0, 0), Zeittext.Uhrzeit("14"));
        Assert.AreEqual(new TimeSpan(7, 15, 0), Zeittext.Uhrzeit("7.15 Uhr"));
        Assert.IsNull(Zeittext.Uhrzeit("25"));
        Assert.IsNull(Zeittext.Uhrzeit("abc"));
    }
}
