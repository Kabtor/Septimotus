// =====================================================================
//  FehlerprotokollVonHandTests.cs – 1.618: Fehler, die der Benutzer per
//  Knopf auslöst, stehen JEDES Mal im fehler.log (auch Netzfehler).
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class FehlerprotokollVonHandTests
{
    private static int Anzahl(string datei, string merkmal) =>
        File.Exists(datei) ? File.ReadAllText(datei).Split(merkmal).Length - 1 : 0;

    [TestMethod]
    public void Von_Hand_jedes_Mal_im_fehler_log_auch_bei_Netzfehler()
    {
        string merkmal = "VonHandTest_" + Guid.NewGuid().ToString("N");
        var f = new InvalidOperationException(merkmal);
        Fehlerprotokoll.Schreiben("Test", f);
        Fehlerprotokoll.Schreiben("Test", f);                  // Hintergrund: nur einmal
        Assert.AreEqual(1, Anzahl(Fehlerprotokoll.Datei, merkmal));
        Fehlerprotokoll.Schreiben("Test", f, vonHand: true);   // per Knopf: wieder
        Fehlerprotokoll.Schreiben("Test", f, vonHand: true);
        Assert.AreEqual(3, Anzahl(Fehlerprotokoll.Datei, merkmal));

        // Netzfehler: im Hintergrund nach netz.log, per Knopf nach fehler.log
        string netzMerkmal = "NetzTest_" + Guid.NewGuid().ToString("N");
        var netz = new TimeoutException(netzMerkmal);
        Fehlerprotokoll.Schreiben("Test", netz);
        Assert.AreEqual(0, Anzahl(Fehlerprotokoll.Datei, netzMerkmal));
        Assert.AreEqual(1, Anzahl(Fehlerprotokoll.NetzDatei, netzMerkmal));
        Fehlerprotokoll.Schreiben("Test", netz, vonHand: true);
        Assert.AreEqual(1, Anzahl(Fehlerprotokoll.Datei, netzMerkmal));
    }
}
