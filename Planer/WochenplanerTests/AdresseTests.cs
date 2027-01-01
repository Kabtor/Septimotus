// =====================================================================
//  AdresseTests.cs – 1.641: Adresse im Ort-Feld wird Karten-Link
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AdresseTests
{
    [TestMethod]
    public void Typische_Adressen_werden_erkannt()
    {
        foreach (var (text, ort, strasse, nr) in new[]
        {
            ("Musterdorf, Musterweg STr. 14", "Musterdorf", "Musterweg STr.", "14"),
            ("Beispielbruck, Beispielstr. 2", "Beispielbruck", "Beispielstr.", "2"),
            ("Neustadt, Poststr. 2A", "Neustadt", "Poststr.", "2A"),
            ("Oberdorf, Am Feldrain 1", "Oberdorf", "Am Feldrain", "1"),
            ("Unterau, Lindenallee 26", "Unterau", "Lindenallee", "26"),
            ("Bad Musterhausen, Hauptstraße 3-5", "Bad Musterhausen", "Hauptstraße", "3-5"),
        })
        {
            var a = Adresse.Erkennen(text);
            Assert.IsNotNull(a, text);
            Assert.AreEqual((ort, strasse, nr), a.Value, text);
        }
    }

    [TestMethod]
    public void Keine_Adresse_bleibt_ohne_Link()
    {
        Assert.IsNull(Adresse.Erkennen("Umspannwerk Nord"));
        Assert.IsNull(Adresse.Erkennen("Trafo 12"));
        Assert.IsNull(Adresse.Erkennen("48.10000, 11.50000"));
        Assert.IsNull(Adresse.Erkennen(null));
    }

    [TestMethod]
    public void Ohne_Hausnummer_nur_wenn_es_nach_Strasse_klingt()
    {
        Assert.AreEqual(("Musterdorf", "Hauptstraße", ""), Adresse.Erkennen("Musterdorf, Hauptstraße"));
        Assert.AreEqual(("Neustadt", "Poststr.", ""), Adresse.Erkennen("Neustadt, Poststr."));
        Assert.AreEqual(("Oberdorf", "Am Feldrain", ""), Adresse.Erkennen("Oberdorf, Am Feldrain"));
        Assert.AreEqual(("Unterau", "Birkenweg", ""), Adresse.Erkennen("Unterau, Birkenweg"));
        Assert.IsNull(Adresse.Erkennen("Musterdorf, Umspannwerk"));
        Assert.IsNull(Adresse.Erkennen("Musterdorf, Trafo Nord"));
        Assert.IsNull(Adresse.Erkennen("Musterdorf, Oberdorf"));
        Assert.AreEqual("https://www.google.com/maps/search/?api=1&query=Birkenweg%2C%20Unterau",
                        Adresse.KartenLink("Unterau, Birkenweg"));
    }

    [TestMethod]
    public void Link_sucht_Strasse_Ort_und_Zusatz()
    {
        Assert.AreEqual("https://www.google.com/maps/search/?api=1&query=Poststr.%202A%2C%20Neustadt%2C%20Bayern",
                        Adresse.KartenLink("Neustadt, Poststr. 2A\nzweite Zeile", "Bayern"));
        Assert.AreEqual("https://www.google.com/maps/search/?api=1&query=Poststr.%202A%2C%20Neustadt",
                        Adresse.KartenLink("Neustadt, Poststr. 2A"));
    }

    [TestMethod]
    public void Ohne_Adresse_sucht_der_Link_nach_Ort_und_Strasse()
    {
        // 1.802: ohne Hausnummer nur zur Straße, ohne Straße nur zum Ort; Stationen und Ähnliches fallen weg
        Assert.AreEqual("Musterdorf", Adresse.Suchtext("Musterdorf"));
        Assert.AreEqual("Musterdorf", Adresse.Suchtext("Musterdorf, Stat. 149A"));
        Assert.AreEqual("Musterdorf, Umspannwerk", Adresse.Suchtext("Musterdorf, Umspannwerk"));
        Assert.AreEqual("Unterau, Birkenweg 12", Adresse.Suchtext("Unterau, Birkenweg 12, Stat. 474M"));
        Assert.AreEqual("Oberdorf, Weiler 18", Adresse.Suchtext("Oberdorf, Weiler 18, LP 5"));
        Assert.AreEqual("Birkenweg 49, Neustadt", Adresse.Suchtext("Birkenweg 49, Neustadt"));
        Assert.AreEqual("Musterdorf", Adresse.Suchtext("Musterdorf, 20kV Ltg. O8P Stp. 16"));
        Assert.AreEqual("Ober-Au (Mühle)", Adresse.Suchtext("Ober-Au (Mühle)"));
        Assert.AreEqual("St. Mustern", Adresse.Suchtext("St. Mustern"));
        Assert.IsNull(Adresse.Suchtext("#"));
        Assert.IsNull(Adresse.Suchtext("Trafo 12"));
        Assert.IsNull(Adresse.Suchtext("48.10000, 11.50000"));
        Assert.IsNull(Adresse.Suchtext(null));
        Assert.AreEqual("https://www.google.com/maps/search/?api=1&query=Musterdorf%2C%20Bayern", Adresse.KartenLink("Musterdorf, Stat. 149A", "Bayern"));
    }
}
