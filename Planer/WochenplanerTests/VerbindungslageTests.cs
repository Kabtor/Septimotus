// 1.592: Netz weg -> Verbindungslage, verständliche Meldung statt "abgelehnt"
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class VerbindungslageTests
{
    [TestMethod]
    public void Netz_weg_und_wieder_da()
    {
        Verbindungslage.WiederDa();
        var lagen = new List<bool>();
        Action<bool> h = lagen.Add;
        Verbindungslage.Geaendert += h;
        try
        {
            Assert.IsFalse(Verbindungslage.Melden(new InvalidDataException("kein Netzfehler")));
            Assert.IsFalse(Verbindungslage.Weg);
            Assert.IsTrue(Verbindungslage.Melden(new TimeoutException()));
            Assert.IsTrue(Verbindungslage.Melden(new System.Net.Sockets.SocketException()));   // zweites Mal: kein neues Ereignis
            Assert.IsTrue(Verbindungslage.Weg);
            Verbindungslage.WiederDa();
            Assert.IsFalse(Verbindungslage.Weg);
            CollectionAssert.AreEqual(new[] { true, false }, lagen);
        }
        finally { Verbindungslage.Geaendert -= h; Verbindungslage.WiederDa(); }
    }

    [TestMethod]
    public void Verbindungsfehler_heisst_keine_Verbindung()
    {
        string text = Fehlerprotokoll.Verstaendlich(new TimeoutException("x"));
        StringAssert.StartsWith(text, "Keine Verbindung zur Datenbank");
    }
}
