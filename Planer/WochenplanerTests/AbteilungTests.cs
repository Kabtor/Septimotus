// 1.285: mehrere Abteilungen in einer Datenbank (PlanerDatenbank.Abteilungen.cs, Wochenplan.Laden)
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class AbteilungTests
{
    private static readonly DateOnly Tag = new(2026, 12, 2);      // Mittwoch (Beispieldaten)
    private static readonly DateOnly Montag = new(2026, 11, 30);

    /// <summary>Zweite Abteilung "Test B" mit Standort "Ort B" und einer Person "Fremd F." dort.</summary>
    private static (int B, int StandortB, int Fremd) ZweiteAbteilung(Testdatenbank t)
    {
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        var db = t.Oeffnen();
        db.AbteilungWechseln(b);
        int standort = db.LadePlangruppen().Single(g => g.StandortId != null).StandortId!.Value;
        t.Sql("INSERT INTO mitarbeiter (anzeigename, qs_nummer) VALUES ('Fremd F.', 'F1')");
        int fremd = db.LadeMitarbeiterStamm().Single(m => m.Anzeigename == "Fremd F.").Id;
        t.Sql("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, prioritaet) VALUES (@m, @s, 9)", ("@m", fremd), ("@s", standort));
        return (b, standort, fremd);
    }

    /// <summary>Irgendeine Person, die am Tag in Abteilung 1 im Plan steht.</summary>
    private static int EigenePerson(PlanerDatenbank db) => db.LadePersonen(Tag).First().MitarbeiterId;

    [TestMethod]
    public void Eine_Abteilung_aendert_nichts()
    {
        using var t = new Testdatenbank();
        Assert.IsFalse(t.Db.MehrereAbteilungen);
        var woche = Wochenplan.Laden(t.Db, Montag);
        Assert.IsFalse(woche.Zeilen.Any(z => z.NameFremd || z.FremdeAbteilung != null || z.NurInGruppen));
        Assert.IsNull(t.Db.MitarbeiterDerAbteilung(), "bei einer Abteilung zeigen die Grunddaten alle");
    }

    [TestMethod]
    public void Eintrag_der_anderen_Abteilung_steht_bei_der_eigenen_Person_und_ist_markiert()
    {
        using var t = new Testdatenbank();
        var (b, _, fremd) = ZweiteAbteilung(t);
        var db = t.Oeffnen();
        Assert.IsTrue(db.MehrereAbteilungen);
        int m = EigenePerson(db);
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, taetigkeit, eingetragen_von_id) VALUES (@b, @d, @m, 'Aushilfe dort', @f)",
              ("@b", b), ("@d", Datumshilfe.FuerDatenbank(Tag)), ("@m", m), ("@f", fremd));
        var zeilen = Wochenplan.Laden(db, Montag).Zeilen.Where(z => z.Datum == Tag && z.MitarbeiterId == m).ToList();
        var dort = zeilen.Single(z => z.Taetigkeit == "Aushilfe dort");
        Assert.AreEqual("Test B", dort.FremdeAbteilung);
        Assert.AreEqual(fremd, dort.FremdVonId);
        Assert.IsTrue(dort.NameFremd);
        Assert.IsFalse(dort.NurInGruppen, "eigene Leute: Eintrag der anderen Abteilung immer sichtbar");
        // nie als "nicht im Plan"
        Assert.IsFalse(Wochenplan.Laden(db, Montag).Zeilen.Any(z => z.Art == Zeilenart.NichtImPlan && z.Taetigkeit == "Aushilfe dort"));

        // in der anderen Abteilung: dieselbe Person ist dort fremd, ihr Eintrag dort ist normal
        db.AbteilungWechseln(b);
        var dortSicht = Wochenplan.Laden(db, Montag).Zeilen.Single(z => z.Taetigkeit == "Aushilfe dort");
        Assert.IsNull(dortSicht.FremdeAbteilung);
        Assert.IsTrue(dortSicht.NameFremd, "die Person gehört zu einer anderen Abteilung: Name markiert");
        Assert.IsFalse(dortSicht.NurInGruppen, "sie hat dort einen Eintrag: immer sichtbar");
    }

    [TestMethod]
    public void Fremder_AV_steht_nur_im_Gruppenmodus()
    {
        using var t = new Testdatenbank();
        var (b, _, fremd) = ZweiteAbteilung(t);
        var db = t.Oeffnen();
        int m = EigenePerson(db);
        string d = Datumshilfe.FuerDatenbank(Tag);
        // Fremd F. ist in seiner Abteilung AV, unser Mitarbeiter ist ihm zugeteilt
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, org_id, taetigkeit) VALUES (@b, @d, @f, (SELECT MIN(id) FROM org WHERE ist_av = 1), 'AV dort')",
              ("@b", b), ("@d", d), ("@f", fremd));
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, av_mitarbeiter_id, taetigkeit) VALUES (1, @d, @m, @f, 'bei Fremd')",
              ("@d", d), ("@m", m), ("@f", fremd));
        var tag = Wochenplan.Laden(db, Montag).Zeilen.Where(z => z.Datum == Tag).ToList();
        var av = tag.Single(z => z.MitarbeiterId == fremd);
        Assert.IsTrue(av.NurInGruppen && av.NameFremd && av.IstAv);
        Assert.IsFalse(Anordnung.Anwenden(tag, Sortierung.Liste, false, false, null).Any(z => z.MitarbeiterId == fremd));
        var gruppen = Anordnung.Anwenden(tag, Sortierung.Gruppen, false, false, null);
        int iAv = gruppen.FindIndex(z => z.MitarbeiterId == fremd);
        Assert.IsTrue(iAv >= 0, "im Gruppenmodus steht der fremde AV da");
        Assert.AreEqual("bei Fremd", gruppen[iAv + 1].Taetigkeit, "unser Mitarbeiter steht unter ihm");
        Assert.IsFalse(av.OhneAv);
        Assert.IsFalse(tag.Single(z => z.Taetigkeit == "bei Fremd").OhneAv, "der fremde AV ist heute AV: nicht orange umrandet");

        // Auswahl Gruppe: Leute der anderen Abteilung, AV des Tages vorn
        var wahl = db.LadeFremdeAvAuswahl(Tag);
        Assert.AreEqual(fremd, wahl.First().Id);
        Assert.IsTrue(wahl.First().Fremd && wahl.First().Erklaerung!.EndsWith(", AV"));
        Assert.IsFalse(wahl.First().KeinAv, "1.290: AV des Tages");

        // 1.290: der fremde AV steht in "Gruppe" kursiv in der Fremd-Farbe
        Assert.IsTrue(tag.Single(z => z.Taetigkeit == "bei Fremd").GruppeFremd);
        Assert.IsNotNull(db.AvOrgId());
    }

    [TestMethod]
    public void Feste_Infozeilen_stehen_jeden_Tag_und_nehmen_ihre_Eintraege()
    {
        using var t = new Testdatenbank();
        var gruppe = t.Db.LadePlangruppen().First(g => g.StandortId != null);
        t.Db.InfozeileAnlegen(gruppe.Id, "Info Netz");
        t.Db.InfozeileAnlegen(gruppe.Id, "Info Zähler");
        Assert.ThrowsException<InvalidOperationException>(() => t.Db.InfozeileAnlegen(gruppe.Id, "Info Netz"));
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, standort_id, info_titel, taetigkeit) VALUES (1, @d, @s, 'Info Zähler', 'Zählertausch')",
              ("@d", Datumshilfe.FuerDatenbank(Tag)), ("@s", gruppe.StandortId!.Value));
        var db = t.Oeffnen();
        var zeilen = Wochenplan.Laden(db, Montag).Zeilen.Where(z => z.Art == Zeilenart.Info && z.Plangruppe == gruppe.Name).ToList();
        for (int i = 0; i < 7; i++)
        {
            var tag = zeilen.Where(z => z.Datum == Montag.AddDays(i)).ToList();
            Assert.AreEqual("Info Netz", tag[0].Name, "Reihenfolge wie angelegt");
            Assert.AreEqual("Info Zähler", tag[1].Name);
            Assert.IsTrue(tag.Take(2).All(z => z.InfoTitelFest != null));
        }
        Assert.AreEqual("Zählertausch", zeilen.Single(z => z.Datum == Tag && z.Name == "Info Zähler").Taetigkeit);

        // Verschieben und Umbenennen (der Eintrag zieht mit)
        var feste = db.LadeInfozeilen();
        db.InfozeileVerschieben(feste.Single(f => f.Name == "Info Zähler").Id, -1);
        db.InfozeileUmbenennen(feste.Single(f => f.Name == "Info Zähler").Id, "Info Zähl");
        var neu = Wochenplan.Laden(t.Oeffnen(), Montag).Zeilen.Where(z => z.Datum == Tag && z.Art == Zeilenart.Info && z.Plangruppe == gruppe.Name).ToList();
        Assert.AreEqual("Info Zähl", neu[0].Name);
        Assert.AreEqual("Zählertausch", neu[0].Taetigkeit);
    }

    [TestMethod]
    public void Rechte_gelten_je_Abteilung()
    {
        using var t = new Testdatenbank();
        var (b, _, _) = ZweiteAbteilung(t);
        var db = t.Oeffnen();
        int s = Testdatenbank.Steuerer;
        Assert.IsTrue(db.HatRechtHier(s, "urlaub", adminUeberall: false));
        db.AbteilungWechseln(b);
        Assert.IsFalse(db.HatRechtHier(s, "urlaub", adminUeberall: false), "Urlaub/Krank der anderen Abteilung nur mit Rolle dort");
        Assert.IsFalse(db.HatRechtHier(Testdatenbank.Monteur, "planen"));
        // Hilfssteuerer-Rolle (o. Ä. mit 'planen') in der anderen Abteilung: dort planen
        t.Sql("""
            INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id)
            SELECT @m, MIN(rr.rolle_id), @b FROM rolle_recht rr WHERE rr.recht_code = 'planen'
              AND rr.rolle_id NOT IN (SELECT rolle_id FROM rolle_recht WHERE recht_code = 'benutzer_wechseln')
            """, ("@m", Testdatenbank.Monteur), ("@b", b));
        Assert.IsTrue(db.HatRechtHier(Testdatenbank.Monteur, "planen"));
    }

    [TestMethod]
    public void Fahrzeug_der_anderen_Abteilung_ist_fremd_und_bekommt_das_X()
    {
        using var t = new Testdatenbank();
        var (b, standortB, fremd) = ZweiteAbteilung(t);
        t.Sql("INSERT INTO fahrzeug (bezeichnung, standort_id) VALUES ('B-Kran', @s)", ("@s", standortB));
        var db = t.Oeffnen();
        var liste = db.LadeFahrzeugAuswahl();
        var kran = liste.Single(f => f.Text == "B-Kran");
        Assert.IsTrue(kran.Fremd);
        Assert.AreEqual(b, kran.AbteilungId);
        Assert.IsTrue(liste.TakeWhile(f => !f.Fremd).Count() == liste.Count(f => !f.Fremd), "eigene Fahrzeuge zuerst");
        Assert.IsFalse(db.LadeFahrzeuge().Any(f => f.Bezeichnung == "B-Kran"), "Grunddaten: nur eigene Fahrzeuge");

        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, fahrzeug_id) VALUES (@b, @d, @f, @k)",
              ("@b", b), ("@d", Datumshilfe.FuerDatenbank(Tag)), ("@f", fremd), ("@k", kran.Id));
        var belegt = db.LadeFremdeFahrzeugBelegung(Tag, Tag);
        StringAssert.Contains(belegt[(Tag, kran.Id)], "Test B");
        var blatt = db.LadeFahrzeugBlatt(kran.Id, Montag)!;
        Assert.AreEqual("Test B", blatt.Abteilung);
        Assert.AreEqual(1, blatt.Belegung.Count);
    }

    [TestMethod]
    public void Rolle_bekommt_je_Abteilung_eine_eigene_Plangruppe()
    {
        using var t = new Testdatenbank();
        var (b, _, _) = ZweiteAbteilung(t);
        var db = t.Oeffnen();
        var rolle = db.LadeListe("rolle").FirstOrDefault(r => r["plangruppe_id"] != null);
        if (rolle == null) Assert.Inconclusive("keine Rolle mit Plangruppe");
        int id = Convert.ToInt32(rolle["id"]);
        object alt = rolle["plangruppe_id"]!;
        db.AbteilungWechseln(b);
        Assert.IsNull(db.LadeListe("rolle").Single(r => Convert.ToInt32(r["id"]) == id)["plangruppe_id"], "in B noch keine Gruppe");
        int gruppeB = db.LadePlangruppen().First().Id;
        db.ListenZeileSpeichern("rolle", id, new Dictionary<string, object?> { ["plangruppe_id"] = gruppeB });
        Assert.AreEqual(gruppeB, Convert.ToInt32(db.LadeListe("rolle").Single(r => Convert.ToInt32(r["id"]) == id)["plangruppe_id"]));
        db.AbteilungWechseln(1);
        Assert.AreEqual(Convert.ToInt32(alt), Convert.ToInt32(db.LadeListe("rolle").Single(r => Convert.ToInt32(r["id"]) == id)["plangruppe_id"]),
                        "Abteilung 1 behält ihre Gruppe");
    }

    [TestMethod]
    public void Report_zaehlt_eigene_Leute_in_der_anderen_Abteilung_mit()
    {
        using var t = new Testdatenbank();
        var team = t.Db.LadeTeamOrgs().FirstOrDefault();
        if (team == null) Assert.Inconclusive("keine Team-Org");
        var (b, _, _) = ZweiteAbteilung(t);
        var db = t.Oeffnen();
        int m = EigenePerson(db);
        var sonntag = new DateOnly(2026, 12, 6);   // ein Tag ohne andere Einträge der Team-Org ist hier egal: es zählt der Eintrag
        var vorher = db.LadeReport(sonntag, sonntag, new[] { team }).Teams.Single().Tage.Count;
        t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, org_id, taetigkeit) VALUES (@b, @d, @m, (SELECT id FROM org WHERE kuerzel = @o), 'Team dort')",
              ("@b", b), ("@d", Datumshilfe.FuerDatenbank(sonntag)), ("@m", m), ("@o", team));
        var nachher = db.LadeReport(sonntag, sonntag, new[] { team }).Teams.Single();
        Assert.AreEqual(1, nachher.Tage.Count);
        Assert.IsTrue(nachher.Eintraege.Any(e => e.Text.Contains("Team dort")));
        Assert.IsTrue(vorher <= 1);
    }

    [TestMethod]
    public void Aenderung_der_anderen_Abteilung_aendert_den_Wochenstand_und_kommt_beim_Auffrischen()
    {
        using var t = new Testdatenbank();
        var (b, _, fremd) = ZweiteAbteilung(t);
        var hier = t.Oeffnen();          // Planer der Abteilung 1
        var dort = t.Oeffnen();          // Planer der Abteilung B, anderer Rechner
        dort.AbteilungWechseln(b);
        int m = EigenePerson(hier);
        Wochenplan.Laden(hier, Montag);  // Woche gemerkt (Zwischenspeicher)
        string vorher = hier.WochenStand(Montag, Montag.AddDays(7));
        var e = dort.Handeln(fremd, h => h.Neu(Tag, m, null, ("taetigkeit", "drüben eingeplant")));
        Assert.IsTrue(e.Gespeichert);
        Assert.AreNotEqual(vorher, hier.WochenStand(Montag, Montag.AddDays(7)), "der Planer merkt die Änderung (Takt 6 s) ...");
        var zeile = Wochenplan.Laden(hier, Montag).Zeilen.Single(z => z.Taetigkeit == "drüben eingeplant");
        Assert.AreEqual("Test B", zeile.FremdeAbteilung, "... und zeigt sie nach dem Neuladen");
    }

    [TestMethod]
    public void Leere_Abteilung_laesst_sich_loeschen_benutzte_nicht()
    {
        using var t = new Testdatenbank();
        // Frisch angelegt, nur mit Standort und Plangruppe: geht
        int leer = t.Db.AbteilungAnlegen("Leer", "Ort L");
        t.Db.AbteilungLoeschen(leer);
        Assert.IsFalse(t.Db.LadeAbteilungen().Any(a => a.Name == "Leer"));
        Assert.IsFalse(t.Db.MehrereAbteilungen);

        // Mit einer Person am Standort: bleibt, Meldung nennt den Grund
        var (b, _, _) = ZweiteAbteilung(t);
        var f = Assert.ThrowsException<InvalidOperationException>(() => t.Db.AbteilungLoeschen(b));
        StringAssert.Contains(f.Message, "Mitarbeiter an Standorten");
        Assert.IsTrue(t.Db.LadeAbteilungen().Any(a => a.Id == b));

        // Die gezeigte Abteilung nie
        Assert.ThrowsException<InvalidOperationException>(() => t.Db.AbteilungLoeschen(t.Db.AbteilungId));
    }
}
