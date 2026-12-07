// 1.475: Abteilung leeren (PlanerDatenbank.AbteilungLeeren.cs) und Tage ersetzen
// (PlanerDatenbank.Uebernahme.cs), beide für die Übernahme aus Excel gebraucht.
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AbteilungLeerenTests
{
    private static readonly DateOnly Tag = new(2026, 12, 2);      // Mittwoch (Beispieldaten)

    /// <summary>
    /// Abteilung "Test B" mit Standort, zwei Personen (eine meldet sich an, eine nicht), einem Fahrzeug
    /// und je einem Eintrag. Die Person mit Windows-Anmeldung hat dort die erste Rolle.
    /// </summary>
    private static (int B, int Standort, int Anmelder, int Ohne, int Fahrzeug) AbteilungB(Testdatenbank t)
    {
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        var dort = t.Oeffnen();
        dort.AbteilungWechseln(b);
        int standort = dort.LadePlangruppen().Single(g => g.StandortId != null).StandortId!.Value;
        t.Sql("INSERT INTO mitarbeiter (anzeigename, qs_nummer, windows_user) VALUES ('Anmelder A.', 'A1', 'test_anmelder_b')");
        t.Sql("INSERT INTO mitarbeiter (anzeigename, qs_nummer) VALUES ('Ohne O.', 'O1')");
        int anmelder = Convert.ToInt32(t.Wert("SELECT id FROM mitarbeiter WHERE anzeigename = 'Anmelder A.'"));
        int ohne = Convert.ToInt32(t.Wert("SELECT id FROM mitarbeiter WHERE anzeigename = 'Ohne O.'"));
        foreach (int m in new[] { anmelder, ohne })
            t.Sql("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, prioritaet) VALUES (@m, @s, 9)", ("@m", m), ("@s", standort));
        t.Sql("INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id) VALUES (@m, (SELECT MIN(id) FROM rolle), @b)", ("@m", anmelder), ("@b", b));
        t.Sql("INSERT INTO fahrzeug (bezeichnung, standort_id) VALUES ('B-Bühne 9', @s)", ("@s", standort));
        int fz = Convert.ToInt32(t.Wert("SELECT id FROM fahrzeug WHERE bezeichnung = 'B-Bühne 9'"));
        dort.Handeln(anmelder, h => h.Neu(Tag, anmelder, null, ("taetigkeit", "drüben 1")));
        dort.Handeln(anmelder, h => h.Neu(Tag, ohne, null, ("taetigkeit", "drüben 2")));
        return (b, standort, anmelder, ohne, fz);
    }

    private static int Anzahl(Testdatenbank t, string sql, params (string, object)[] p) => Convert.ToInt32(t.Wert(sql, p));

    [TestMethod]
    public void Leeren_loescht_nur_diese_Abteilung_und_laesst_Anmelder_stehen()
    {
        using var t = new Testdatenbank();
        var (b, standort, anmelder, ohne, fz) = AbteilungB(t);
        int eigeneEintraege = Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = 1");
        int eigeneLeute = Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter_standort WHERE standort_id NOT IN (SELECT id FROM standort WHERE abteilung_id = @b)", ("@b", b));
        int eigeneFahrzeuge = Anzahl(t, "SELECT COUNT(*) FROM fahrzeug WHERE standort_id NOT IN (SELECT id FROM standort WHERE abteilung_id = @b)", ("@b", b));
        Assert.AreEqual(2, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = @b", ("@b", b)));

        Assert.ThrowsException<InvalidOperationException>(() => t.Db.AbteilungLeeren(b, "Test", Testdatenbank.Steuerer), "Name falsch");
        Assert.AreEqual(2, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = @b", ("@b", b)), "bei falschem Namen bleibt alles");

        var e = t.Db.AbteilungLeeren(b, " Test B ", Testdatenbank.Steuerer);
        try
        {
            // Abteilung, Standort und Rolle des Anmelders bleiben
            Assert.IsTrue(t.Db.LadeAbteilungen().Any(a => a.Id == b));
            Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM standort WHERE id = @s", ("@s", standort)));
            Assert.AreEqual(0, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = @b", ("@b", b)));
            Assert.AreEqual(2, e.Eintraege);
            Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter WHERE id = @m", ("@m", anmelder)), "meldet sich an: bleibt");
            Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND abteilung_id = @b", ("@m", anmelder), ("@b", b)));
            CollectionAssert.AreEqual(new[] { "Anmelder A." }, e.BenutzerBehalten.ToArray());
            Assert.AreEqual(0, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter WHERE id = @m", ("@m", ohne)), "ohne Anmeldung: weg");
            Assert.AreEqual(0, Anzahl(t, "SELECT COUNT(*) FROM fahrzeug WHERE id = @f", ("@f", fz)));
            Assert.AreEqual(1, e.Fahrzeuge);

            // Die andere Abteilung ist unberührt
            Assert.AreEqual(eigeneEintraege, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = 1"));
            Assert.AreEqual(eigeneLeute, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter_standort WHERE standort_id NOT IN (SELECT id FROM standort WHERE abteilung_id = @b)", ("@b", b)));
            Assert.AreEqual(eigeneFahrzeuge, Anzahl(t, "SELECT COUNT(*) FROM fahrzeug WHERE standort_id NOT IN (SELECT id FROM standort WHERE abteilung_id = @b)", ("@b", b)));

            // Sicherung: JSON mit den gelöschten Zeilen, bei SQLite dazu eine Kopie der Datenbank
            Assert.IsTrue(File.Exists(e.Sicherung));
            string json = File.ReadAllText(e.Sicherung);
            StringAssert.Contains(json, "drüben 2");
            StringAssert.Contains(json, "B-Bühne 9");
            StringAssert.Contains(json, "Ohne O.");
            if (t.SqlServerVerbindung == null)
            {
                Assert.IsNotNull(e.DatenbankKopie);
                Assert.IsTrue(File.Exists(e.DatenbankKopie));
            }

            // Zweimal leeren schadet nicht
            var nochmal = t.Db.AbteilungLeeren(b, "Test B", Testdatenbank.Steuerer);
            Assert.AreEqual(0, nochmal.Eintraege);
            Aufraeumen(nochmal);
        }
        finally { Aufraeumen(e); }
    }

    [TestMethod]
    public void Leeren_laesst_Fahrzeug_stehen_das_eine_andere_Abteilung_benutzt()
    {
        using var t = new Testdatenbank();
        var (b, _, _, _, fz) = AbteilungB(t);
        // Ein Eintrag der eigenen Abteilung benutzt das Fahrzeug aus B
        int m = Convert.ToInt32(t.Wert("SELECT MIN(mitarbeiter_id) FROM einsatz WHERE abteilung_id = 1"));
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, fahrzeug_id, taetigkeit) VALUES (1, @d, @m, @f, 'geliehen')",
              ("@d", Datumshilfe.FuerDatenbank(Tag)), ("@m", m), ("@f", fz));
        var e = t.Db.AbteilungLeeren(b, "Test B", Testdatenbank.Steuerer);
        try
        {
            Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM fahrzeug WHERE id = @f", ("@f", fz)), "wird noch benutzt: bleibt");
            Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE taetigkeit = 'geliehen'"));
            Assert.IsTrue(e.AnderswoBenutzt.Any(x => x.Contains("B-Bühne 9")));
        }
        finally { Aufraeumen(e); }
    }

    private static void Aufraeumen(AbteilungLeerenErgebnis e)
    {
        try { File.Delete(e.Sicherung); if (e.DatenbankKopie != null) File.Delete(e.DatenbankKopie); } catch { }
    }

    // -----------------------------------------------------------------
    //  Tage ersetzen (Übernahme): zweimal dasselbe = derselbe Stand
    // -----------------------------------------------------------------
    [TestMethod]
    public void Tage_ersetzen_ist_wiederholbar_und_laesst_andere_Tage_und_Abteilungen_stehen()
    {
        using var t = new Testdatenbank();
        var (b, standort, anmelder, ohne, fz) = AbteilungB(t);
        var montag = new DateOnly(2026, 11, 30);
        var tage = Enumerable.Range(0, 7).Select(i => montag.AddDays(i)).ToList();
        var ausserhalb = montag.AddDays(14);
        var dort = t.Oeffnen();
        dort.AbteilungWechseln(b);
        dort.Handeln(anmelder, h => h.Neu(ausserhalb, ohne, null, ("taetigkeit", "bleibt")));
        int eigene = Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = 1");

        var eintraege = new List<UebernahmeEintrag>
        {
            new(montag, anmelder, null, 1) { Taetigkeit = "Montag 1", FahrzeugId = fz, EingetragenVonId = anmelder, EingetragenAm = new DateTime(2026, 11, 27, 8, 15, 0) },
            new(montag, anmelder, null, 2) { Taetigkeit = "Montag 2", Ort = "Ort", OrtLink = "https://example.invalid/ort" },
            new(montag.AddDays(1), ohne, null, 1) { Taetigkeit = "Dienstag" },
            new(montag.AddDays(2), null, standort, 1) { Taetigkeit = "Infozeile" },
        };
        var bereit = new[] { (montag.AddDays(5), anmelder) };

        var erst = dort.TageErsetzen(b, tage, eintraege, bereit, anmelder);
        Assert.AreEqual(4, erst.Neu);
        Assert.AreEqual(2, erst.Geloescht, "die beiden Einträge vom Mittwoch aus AbteilungB");
        string Stand() => string.Join("\n", t.Zeilen(
            "SELECT datum, mitarbeiter_id, standort_id, reihenfolge, taetigkeit, ort, ort_link, fahrzeug_id, eingetragen_von_id FROM einsatz " +
            $"WHERE abteilung_id = {b} ORDER BY datum, mitarbeiter_id, standort_id, reihenfolge"));
        string vorher = Stand();
        long version1 = Convert.ToInt64(t.Wert("SELECT MAX(version) FROM einsatz WHERE abteilung_id = @b", ("@b", b)));

        var zweit = dort.TageErsetzen(b, tage, eintraege, bereit, anmelder);
        Assert.AreEqual(4, zweit.Geloescht);
        Assert.AreEqual(vorher, Stand(), "zweimal übernehmen = derselbe Stand, keine doppelten Einträge");
        Assert.AreEqual(5, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = @b", ("@b", b)), "4 übernommen + 1 außerhalb");
        Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE taetigkeit = 'bleibt'"), "Tag außerhalb der Wochen bleibt");
        Assert.AreEqual(eigene, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = 1"), "andere Abteilung unberührt");
        Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM bereitschaft WHERE mitarbeiter_id = @m", ("@m", anmelder)));
        Assert.IsTrue(Convert.ToInt64(t.Wert("SELECT MAX(version) FROM einsatz WHERE abteilung_id = @b", ("@b", b))) > version1,
                      "neuer Stand: offene Planer laden nach");

        // Eintrag außerhalb der Tage oder ohne Person und Standort: abgelehnt, nichts geändert
        Assert.ThrowsException<ArgumentException>(() => dort.TageErsetzen(b, tage, new[] { new UebernahmeEintrag(ausserhalb, anmelder, null, 1) }, bereit, anmelder));
        Assert.ThrowsException<ArgumentException>(() => dort.TageErsetzen(b, tage, new[] { new UebernahmeEintrag(montag, null, null, 1) }, bereit, anmelder));
        Assert.AreEqual(vorher, Stand());
    }

    [TestMethod]
    public void Tage_ersetzen_viele_Eintraege_gebuendelt()
    {
        using var t = new Testdatenbank();
        var (b, _, anmelder, ohne, _) = AbteilungB(t);
        var dort = t.Oeffnen();
        dort.AbteilungWechseln(b);
        var start = new DateOnly(2026, 1, 5);
        var tage = Enumerable.Range(0, 7 * 30).Select(i => start.AddDays(i)).ToList();
        var eintraege = tage.SelectMany(d => new[]
        {
            new UebernahmeEintrag(d, anmelder, null, 1) { Taetigkeit = "A " + d.ToString("dd.MM.") },
            new UebernahmeEintrag(d, ohne, null, 1) { Taetigkeit = "O " + d.ToString("dd.MM.") },
        }).ToList();
        var erg = dort.TageErsetzen(b, tage, eintraege, Array.Empty<(DateOnly, int)>(), anmelder);
        Assert.AreEqual(eintraege.Count, Anzahl(t, "SELECT COUNT(*) FROM einsatz WHERE abteilung_id = @b AND taetigkeit LIKE '_ %'", ("@b", b)));
        // 420 Zeilen: 5 Einfüge-Befehle zu je 90 + 2 Lösch-Runden, nicht 420 einzelne
        Assert.IsTrue(erg.Befehle < 40, $"gebündelt schreiben ({erg.Befehle} Befehle)");
    }

    [TestMethod]
    public void Stammdaten_zweimal_uebernehmen_aendert_beim_zweiten_Mal_nichts()
    {
        using var t = new Testdatenbank();
        var (b, standort, _, _, _) = AbteilungB(t);
        var leute = new[]
        {
            new UebernahmeMitarbeiter("Neu N.") { QsNummer = "N1", Vorname = "Nils", Nachname = "Neu", StandortId = standort, Sortierung = 10 },
            new UebernahmeMitarbeiter("Ohne O.") { QsNummer = "O2", StandortId = standort, Sortierung = 20 },
        };
        var fahrzeuge = new[]
        {
            new UebernahmeFahrzeug("B-Kran 1") { Kennzeichen = "XX-1", StandortId = standort, Verfuegbar = true, Sortierung = 10, PrimaererFahrer = "Neu N." },
            new UebernahmeFahrzeug("B-Alt 1") { StandortId = standort, Aktiv = false },
        };
        var orgs = new[] { new UebernahmeOrg("ZZ", "Test", false) };

        var erst = t.Db.StammdatenUebernehmen(b, leute, fahrzeuge, orgs);
        Assert.AreEqual((1, 1, 2, 1), (erst.MitarbeiterNeu, erst.MitarbeiterGeaendert, erst.FahrzeugeNeu, erst.OrgsNeu));
        Assert.AreEqual("O2", t.Wert("SELECT qs_nummer FROM mitarbeiter WHERE anzeigename = 'Ohne O.'"));
        Assert.AreEqual(0, Anzahl(t, "SELECT COUNT(*) FROM fahrzeug WHERE bezeichnung = 'B-Alt 1' AND aktiv = 1"), "früheres Fahrzeug inaktiv");

        // Zweimal dasselbe: nichts neu, nichts geändert (auch auf SQL Server mit BIT-Spalten)
        var zweit = t.Db.StammdatenUebernehmen(b, leute, fahrzeuge, orgs);
        Assert.AreEqual((0, 0, 0, 0, 0), (zweit.MitarbeiterNeu, zweit.MitarbeiterGeaendert, zweit.FahrzeugeNeu, zweit.FahrzeugeGeaendert, zweit.OrgsNeu));
        Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter WHERE anzeigename = 'Neu N.'"));
        Assert.AreEqual(1, Anzahl(t, "SELECT COUNT(*) FROM mitarbeiter_standort WHERE standort_id = @s AND mitarbeiter_id = (SELECT id FROM mitarbeiter WHERE anzeigename = 'Neu N.')", ("@s", standort)));
    }
}
