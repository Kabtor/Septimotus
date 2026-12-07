// 1.470 (Anwender 07.12.2026): Serien speichern jetzt viele Einträge in einem Befehl (Daten/PlanerDatenbank.Viele.cs).
// Dieser Test spielt denselben Ablauf zweimal durch, einmal auf dem alten Weg (je Eintrag eigene Befehle) und einmal
// gebündelt, und vergleicht nach jedem Schritt die Datenbank: anlegen (mehr als 200 Tage, mit Formatierung und einem
// schon belegten Tag), ändern ab einem Tag (mit einem von Hand geänderten Termin), Strg + Z, Strg + Y, entfernen,
// wiederherstellen. Läuft mit WOCHENPLANER_SQLSERVER auch gegen SQL Server.

using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class SerienGebuendeltTests
{
    private const string Stand = """
        SELECT datum, mitarbeiter_id, standort_id, reihenfolge, serientermin_id, taetigkeit, ort, hinweis, zeit,
               serie_geaendert, vorgaenger_id, eingetragen_von_id
        FROM einsatz WHERE datum >= '2029-01-01' ORDER BY datum, mitarbeiter_id, reihenfolge
        """;
    private const string Formate = """
        SELECT e.datum, e.reihenfolge, f.feld, f.text_html FROM einsatz_format f JOIN einsatz e ON e.id = f.einsatz_id
        WHERE e.datum >= '2029-01-01' ORDER BY e.datum, e.reihenfolge, f.feld
        """;
    private const string Vorlagen = "SELECT id, start_datum, end_datum, taetigkeit, ort FROM serientermin WHERE start_datum >= '2029-01-01' ORDER BY id";

    [TestMethod]
    public void Gebuendelt_ergibt_dasselbe_wie_einzeln()
    {
        var alt = Ablauf(gebuendelt: false);
        var neu = Ablauf(gebuendelt: true);
        Assert.AreEqual(alt.Count, neu.Count);
        for (int i = 0; i < alt.Count; i++)
            CollectionAssert.AreEqual(alt[i].Zeilen, neu[i].Zeilen, $"Schritt „{alt[i].Name}“ weicht ab");
    }

    private static List<(string Name, List<string> Zeilen)> Ablauf(bool gebuendelt)
    {
        bool vorher = PlanerDatenbank.Gebuendelt;
        PlanerDatenbank.Gebuendelt = gebuendelt;
        try
        {
            using var t = new Testdatenbank();
            var db = t.Db;
            var schritte = new List<(string, List<string>)>();
            void Merken(string name) => schritte.Add((name, t.Zeilen(Stand).Concat(t.Zeilen(Formate)).Concat(t.Zeilen(Vorlagen)).ToList()));
            int person = db.LadeAktiveMitarbeiterWahl().First().Id;

            // ein Tag ist schon belegt (Kollision melden, Serie kommt dahinter)
            var schon = db.Handeln(Testdatenbank.Steuerer, h => h.Neu(new DateOnly(2029, 3, 7), person, null, ("taetigkeit", "Schon da")));
            Assert.IsTrue(schon.Gespeichert);

            // 1. anlegen: werktäglich ein ganzes Jahr (über 200 Tage, also mehr als ein Befehl), mit Formatierung
            var regel = new SerienRegel("woechentlich", new DateOnly(2029, 1, 1), new DateOnly(2029, 12, 31), 1,
                                        new[] { true, true, true, true, true, false, false });
            var tage = Serienmuster.Tage(regel, null, out _);
            Assert.IsTrue(tage.Count > 200, "Test braucht mehr als 200 Tage");
            var r = db.SerieAnlegen(regel, tage, person, null, Testdatenbank.Steuerer,
                                    ("taetigkeit", "Wartung"), ("ort", "Halle"), ("taetigkeit_html", "<b>Wartung</b>"));
            Assert.AreEqual(tage.Count, r.EinsatzIds.Count);
            CollectionAssert.AreEqual(new[] { new DateOnly(2029, 3, 7) }, r.SchonBelegt.ToArray());
            for (int i = 0; i < tage.Count; i += 50)
                Assert.AreEqual(Datumshilfe.FuerDatenbank(tage[i]),
                                t.Zeilen($"SELECT datum FROM einsatz WHERE id = {r.EinsatzIds[i]}").Single(), "IDs in der Reihenfolge der Tage");
            Merken("anlegen");

            // ein Termin von Hand geändert: bleibt beim Ändern stehen und kommt zur neuen Serie
            t.Sql("UPDATE einsatz SET serie_geaendert = 1, ort = 'Werkstatt' WHERE id = @id", ("@id", r.EinsatzIds[150]));

            // 2. ab Juni ändern: nur noch Di/Do, anderer Inhalt
            var ab = new DateOnly(2029, 6, 4);
            var regel2 = regel with { Von = ab, Wochentage = new[] { false, true, false, true, false, false, false } };
            var a = db.SerieAendern(r.SerienId, ab, regel2, Serienmuster.Tage(regel2, null, out _), person, null, Testdatenbank.Steuerer,
                                    ("taetigkeit", "Prüfung"), ("hinweis", "neu"), ("taetigkeit_html", "<i>Prüfung</i>"));
            Assert.AreEqual(1, a.Umgehaengt.Count);
            Merken("ändern");

            db.SerieAenderungAnwenden(a, rueckwaerts: true);
            Merken("Strg + Z");
            db.SerieAenderungAnwenden(a, rueckwaerts: false);
            Merken("Strg + Y");

            // 3. die neue Serie ganz entfernen und wiederholen
            var weg = db.SerieEntfernen(a.NeuId, null, auchGeaenderte: true);
            Assert.IsTrue(weg.Count > 0);
            Assert.IsTrue(weg.All(x => x.Formate.Count > 0 || Convert.ToInt32(x.Einsatz["serie_geaendert"]) == 1), "Formatierung mitgesichert");
            Merken("entfernen");
            db.Wiederherstellen(weg);
            Merken("wiederherstellen");
            return schritte;
        }
        finally { PlanerDatenbank.Gebuendelt = vorher; }
    }
}
