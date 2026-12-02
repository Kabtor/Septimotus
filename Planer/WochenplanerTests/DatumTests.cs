// Datumseingabe und Kalenderwochen (Daten/Datumshilfe.cs)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class DatumTests
{
    private static readonly DateOnly Heute = new(2026, 11, 30);

    [DataTestMethod]
    [DataRow("05.10.2026", 2026, 10, 5)]
    [DataRow("5.10.26", 2026, 10, 5)]
    [DataRow("5.10.", 2026, 10, 5)]
    [DataRow("0510", 2026, 10, 5)]
    [DataRow("051027", 2027, 10, 5)]
    [DataRow("05102027", 2027, 10, 5)]
    public void Kurzeingaben_werden_verstanden(string eingabe, int j, int m, int t)
    {
        Assert.IsTrue(Datumshilfe.VersucheEingabe(eingabe, Heute, out var datum), eingabe);
        Assert.AreEqual(new DateOnly(j, m, t), datum);
    }

    [DataTestMethod]
    [DataRow("")]
    [DataRow("31.02.2026")]
    [DataRow("abc")]
    [DataRow("1.1.12345")]   // Prüfbericht N2: früher Absturz
    [DataRow("1.1.1850")]
    public void Unsinn_wird_abgelehnt(string eingabe) =>
        Assert.IsFalse(Datumshilfe.VersucheEingabe(eingabe, Heute, out _));

    [TestMethod]
    public void Datenbank_und_Anzeige()
    {
        var d = new DateOnly(2026, 3, 9);
        Assert.AreEqual("2026-03-09", Datumshilfe.FuerDatenbank(d));
        Assert.AreEqual("09.03.2026", Datumshilfe.Anzeige(d));
        Assert.AreEqual(d, Datumshilfe.AusDatenbank("2026-03-09"));
    }

    [TestMethod]
    public void Kalenderwoche_am_Jahreswechsel()
    {
        Assert.AreEqual((1, 2026), Datumshilfe.Kalenderwoche(new DateOnly(2025, 12, 29)));
        Assert.AreEqual(new DateOnly(2025, 12, 29), Datumshilfe.Montag(new DateOnly(2026, 1, 4)));
    }
}
