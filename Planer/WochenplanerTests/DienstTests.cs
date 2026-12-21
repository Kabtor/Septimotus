// =====================================================================
//  DienstTests.cs – neutrale Tagesmarkierung "Dienst" (Etappe 3)
// =====================================================================
//  Der Planer fragt beim Umschalten die Regeln der Plugins. Geprüft wird:
//  ohne Plugin nur der eine Tag, Abbrechen, weitere Tage, ein Plugin-Fehler
//  stört nicht, Umbenennen.
// =====================================================================

using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class DienstTests
{
    private static readonly DateOnly Freitag = new(2026, 12, 4);

    [TestInitialize] public void Vorher() => Dienst.Zuruecksetzen();
    [TestCleanup] public void Nachher() => Dienst.Zuruecksetzen();

    [TestMethod]
    public void Ohne_Plugin_nur_der_eine_Tag_und_neutrale_Namen()
    {
        CollectionAssert.AreEqual(new[] { Freitag }, Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));
        Assert.AreEqual("Dienst", Dienst.Name);
        Assert.AreEqual("D", Dienst.Kurz);
    }

    [TestMethod]
    public void Regel_kann_abbrechen_und_Tage_dazunehmen()
    {
        Dienst.RegelHinzufuegen("A", a => new[] { a.Datum.AddDays(1), a.Datum.AddDays(2) });
        Dienst.RegelHinzufuegen("B", a => new[] { a.Datum.AddDays(2) });   // doppelt zählt einmal
        CollectionAssert.AreEqual(new[] { Freitag, Freitag.AddDays(1), Freitag.AddDays(2) },
                                  Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));

        Dienst.RegelHinzufuegen("C", a => a.An ? null : Array.Empty<DateOnly>());
        Assert.IsNull(Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)), "eine Regel bricht ab");
        Assert.IsNotNull(Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", false)));
    }

    [TestMethod]
    public void Fehler_in_einer_Regel_stoert_nicht()
    {
        Dienst.RegelHinzufuegen("kaputt", _ => throw new InvalidOperationException("Test"));
        CollectionAssert.AreEqual(new[] { Freitag }, Dienst.Tage(new DienstAenderung(Freitag, 1, "Test", true)));
    }

    [TestMethod]
    public void Plugin_kann_umbenennen()
    {
        Dienst.Benennen("Bereitschaft", "B", "Bereitschaften");
        Assert.AreEqual("Bereitschaft", Dienst.Name);
        Assert.AreEqual("B", Dienst.Kurz);
        Assert.AreEqual("Bereitschaften", Dienst.Mehrzahl);
        Dienst.Benennen("", "X");   // leer zählt nicht
        Assert.AreEqual("Bereitschaft", Dienst.Name);
    }

    [TestMethod]
    public void Eingebaute_Regel_bietet_Wochenende_an_und_entfernt_es_wieder()
    {
        // 1.615: früher Plugin "Bereitschaft", jetzt im Kern (Dienst.StandardRegel)
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        int m = Testdatenbank.Monteur;
        var fragen = new List<string>();
        bool Ja(string text, string titel) { fragen.Add(text); return true; }

        // Freitag ohne Feiertag am Montag: Samstag und Sonntag dazu
        var tage = Dienst.Tage(new DienstAenderung(Freitag, m, "Test", true), db, Ja);
        CollectionAssert.AreEqual(new[] { Freitag, Freitag.AddDays(1), Freitag.AddDays(2) }, tage);
        StringAssert.Contains(fragen[^1], "Samstag und Sonntag Dienst");

        // Mittwoch: keine Frage, nur der Tag
        int vorher = fragen.Count;
        CollectionAssert.AreEqual(new[] { Freitag.AddDays(-2) }, Dienst.Tage(new DienstAenderung(Freitag.AddDays(-2), m, "Test", true), db, Ja));
        Assert.AreEqual(vorher, fragen.Count);

        // Austragen: nur Tage anbieten, an denen wirklich Dienst ist
        // (die interne Testdatenbank hat dort evtl. schon Einträge: erst sauber machen)
        db.SetzeBereitschaft(Freitag.AddDays(2), m, false, null);
        db.SetzeBereitschaft(Freitag.AddDays(1), m, true, null);
        CollectionAssert.AreEqual(new[] { Freitag, Freitag.AddDays(1) }, Dienst.Tage(new DienstAenderung(Freitag, m, "Test", false), db, Ja));

        // Umbenannt (Firma-Plugin): Texte mit "Bereitschaft"
        Dienst.Benennen("Bereitschaft", "B", "Bereitschaften");
        Dienst.Tage(new DienstAenderung(Freitag, m, "Test", true), db, Ja);
        StringAssert.Contains(fragen[^1], "Samstag und Sonntag Bereitschaft");

        // Nein auf die Wochenend-Frage: nur der Freitag (eine Warnung "Fähigkeit fehlt" mit Ja übergehen)
        CollectionAssert.AreEqual(new[] { Freitag }, Dienst.Tage(new DienstAenderung(Freitag, m, "Test", true), db,
                                                                 (text, _) => text.Contains("Fähigkeit")));
        // Fehlt die Fähigkeit und man sagt Nein: abbrechen (nur wenn es die Fähigkeit in den Grunddaten gibt)
        if (db.HatFaehigkeit(m, "Bereitschaft") == false)
            Assert.IsNull(Dienst.Tage(new DienstAenderung(Freitag, m, "Test", true), db, (_, _) => false));
    }
}
