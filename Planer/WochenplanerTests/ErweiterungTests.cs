// Nachschlagen und Report-Abschnitte über Plugins (Erweiterungen/Nachschlagen.cs, ReportErweiterung.cs, 1.262)
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class ErweiterungTests
{
    [TestCleanup] public void Aufraeumen() { Nachschlagen.Zuruecksetzen(); ReportErweiterung.Zuruecksetzen(); }

    [TestMethod]
    public void Ohne_Plugin_ist_niemand_zustaendig()
    {
        Assert.IsFalse(Nachschlagen.Erkennt("310-26"));
        Assert.IsFalse(Nachschlagen.Suchen(new NachschlagAnfrage("310-26", new DateOnly(2026, 12, 1), "X", false)).Zustaendig);
    }

    [TestMethod]
    public void Plugin_liefert_nur_erlaubte_Spalten_und_leere_Werte_werden_null()
    {
        Nachschlagen.Hinzufuegen("Test", t => t == "123-45",
            a => new NachschlagErgebnis("aus dem Test", new (string, string?)[]
                 { ("taetigkeit", " Mastwechsel "), ("ort", "  "), ("org_id", "1"), ("auftrag_nr", a.Nummer) }));
        Assert.IsTrue(Nachschlagen.Erkennt(" 123-45 "));
        var (zustaendig, e) = Nachschlagen.Suchen(new NachschlagAnfrage(" 123-45 ", new DateOnly(2026, 12, 1), "X", false));
        Assert.IsTrue(zustaendig);
        CollectionAssert.AreEqual(new (string, string?)[] { ("taetigkeit", "Mastwechsel"), ("ort", null), ("auftrag_nr", "123-45") },
                                  e!.Werte.ToArray());
    }

    [TestMethod]
    public void Zustaendig_aber_nichts_gefunden()
    {
        Nachschlagen.Hinzufuegen("Test", _ => true, _ => null);
        var (zustaendig, e) = Nachschlagen.Suchen(new NachschlagAnfrage("1", new DateOnly(2026, 12, 1), null, true));
        Assert.IsTrue(zustaendig);
        Assert.IsNull(e);
    }

    [TestMethod]
    public void Fehler_im_Report_Abschnitt_stoert_die_anderen_nicht()
    {
        ReportErweiterung.Hinzufuegen("Kaputt", _ => throw new InvalidOperationException("kaputt"));
        ReportErweiterung.Hinzufuegen("Gut", a => new ReportAbschnitt("Inhalt " + a.Org, "Text"));
        var liste = ReportErweiterung.Bauen(new ReportAnfrage("Team", new DateOnly(2026, 1, 1), new DateOnly(2026, 1, 31),
                                                              Array.Empty<ReportEintrag>(), () => { }, _ => { }));
        Assert.AreEqual(2, liste.Count);
        Assert.AreEqual("kaputt", liste[0].Fehler);
        Assert.AreEqual("Inhalt Team", liste[1].Abschnitt!.Inhalt);
    }
}
