// 1.303: Planer-Termine in den Outlook-Kalender (Plan/OutlookKalender.cs, PlanerDatenbank.OutlookKalender.cs).
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class OutlookKalenderTests
{
    private static readonly DateOnly Tag = new(2026, 12, 8);

    private static PlanZeile Eintrag(int einsatz, int person, string name, string org, string? zeit = null, int? av = null, bool istAv = false,
                                     bool beantragt = false) =>
        new()
        {
            Datum = Tag, Art = Zeilenart.Person, MitarbeiterId = person, EinsatzId = einsatz, Name = name, Org = org,
            Taetigkeit = "Trafo tauschen\nzweite Zeile", Ort = "Musterort", Zeit = zeit, AvMitarbeiterId = av, IstAv = istAv,
            UrlaubBeantragt = beantragt
        };

    [TestMethod]
    public void Soll_mit_Team_Uhrzeit_und_Abwesend()
    {
        var zeilen = new List<PlanZeile>
        {
            Eintrag(1, 10, "Huber", "AV", "7:00 - 15:00", av: 10, istAv: true),
            Eintrag(2, 11, "Meier", "Mitarbeit", null, av: 10),
            Eintrag(3, 12, "Schulz", "Mitarbeit", null, av: 10),
            Eintrag(4, 13, "Wagner", "Abwesend"),
            Eintrag(5, 13, "Wagner", "Urlaub", beantragt: true),
        };
        var meier = OutlookKalender.SollAus(zeilen, 11, Tag, Tag);
        Assert.AreEqual(1, meier.Count);
        Assert.AreEqual("Mitarbeit Huber + Schulz – Trafo tauschen", meier[0].Betreff);
        Assert.IsTrue(meier[0].Ganztag);

        var huber = OutlookKalender.SollAus(zeilen, 10, Tag, Tag).Single();
        Assert.AreEqual("AV Meier, Schulz – Trafo tauschen", huber.Betreff);
        Assert.IsFalse(huber.Ganztag);
        Assert.AreEqual(Tag.ToDateTime(new TimeOnly(7, 0)), huber.Start);
        Assert.AreEqual(Tag.ToDateTime(new TimeOnly(15, 0)), huber.Ende);

        // Abwesend: nur das Wort, keine Details; beantragter Urlaub gar nicht
        var wagner = OutlookKalender.SollAus(zeilen, 13, Tag, Tag).Single();
        Assert.AreEqual("Abwesend", wagner.Betreff);
        Assert.AreEqual("", wagner.Ort);
        Assert.IsFalse(wagner.Text.Contains("Trafo"));
        Assert.IsTrue(wagner.Abwesend);
    }

    [TestMethod]
    public void Abgleich_neu_unveraendert_zurueckgesetzt_geloescht()
    {
        var a = new KalenderSoll(1, Tag, "AV – X", "Ort", "Text", null, null, false);
        var b = new KalenderSoll(2, Tag, "Mitarbeit – Y", "", "Text", TimeSpan.FromHours(8), TimeSpan.FromHours(12), false);
        var c = new KalenderSoll(3, Tag, "Neu", "", "Text", null, null, false);
        var ist = new List<KalenderIst>
        {
            new("e1", 1, a.Stand, a.Start, a.Ende, true, a.Betreff, a.Ort),                     // passt
            new("e2", 2, b.Stand, b.Start.AddHours(2), b.Ende.AddHours(2), false, b.Betreff, b.Ort),   // versehentlich verschoben
            new("e2b", 2, b.Stand, b.Start, b.Ende, false, b.Betreff, b.Ort),                   // doppelt
            new("e9", 9, "x", a.Start, a.Ende, true, "alt", ""),                               // Eintrag gibt es nicht mehr
        };
        var schritte = OutlookKalender.Abgleichen(new[] { a, b, c }, ist);
        Assert.IsFalse(schritte.Any(s => s.EntryId == "e1"));
        Assert.IsTrue(schritte.Any(s => s.Art == KalenderArt.Aendern && s.EntryId == "e2" && s.Soll == b));
        Assert.IsTrue(schritte.Any(s => s.Art == KalenderArt.Loeschen && s.EntryId == "e2b"));
        Assert.IsTrue(schritte.Any(s => s.Art == KalenderArt.Loeschen && s.EntryId == "e9"));
        Assert.IsTrue(schritte.Any(s => s.Art == KalenderArt.Neu && s.Soll == c));
        Assert.AreEqual(4, schritte.Count);
    }

    [TestMethod]
    public void Stand_aendert_sich_mit_dem_Inhalt()
    {
        var a = new KalenderSoll(1, Tag, "AV – X", "Ort", "Text", null, null, false);
        Assert.AreEqual(a.Stand, (a with { }).Stand);
        Assert.AreNotEqual(a.Stand, (a with { Ort = "Anderswo" }).Stand);
    }

    [TestMethod]
    public void Einschalten_und_Ticket()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        Assert.IsFalse(db.OutlookKalenderAn(5));
        db.OutlookKalenderSetzen(5, true);
        Assert.IsTrue(db.OutlookKalenderAn(5));
        Assert.IsTrue(db.OutlookKalenderPersonen().Any(p => p.Id == 5));

        // Rechner A nimmt das Ticket, B bekommt es nicht (Frist), A wieder schon, der eigene Rechner mit Vorrang immer
        Assert.IsTrue(db.OutlookKalenderTicket(5, "A", TimeSpan.FromMinutes(10)));
        Assert.IsFalse(db.OutlookKalenderTicket(5, "B", TimeSpan.FromMinutes(10)));
        Assert.IsTrue(db.OutlookKalenderTicket(5, "A", TimeSpan.FromMinutes(10)));
        Assert.IsTrue(db.OutlookKalenderTicket(5, "Eigener", TimeSpan.FromMinutes(10), vorrang: true));
        // abgelaufen: jeder darf
        Assert.IsTrue(db.OutlookKalenderTicket(5, "B", TimeSpan.Zero));
        // nie eingeschaltet: kein Ticket
        Assert.IsFalse(db.OutlookKalenderTicket(6, "A", TimeSpan.FromMinutes(10)));

        db.OutlookKalenderSetzen(5, false);
        Assert.IsFalse(db.OutlookKalenderPersonen().Any(p => p.Id == 5));
    }
}
