// Rückmeldung in der Spalte Erledigt (1.671): Stichtag, Pflicht, Stufen, neue Status-Stufen, offene Rückmeldungen
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class RueckmeldungTests
{
    private static Rueckmeldung.PlanZeileDaten Z(DateOnly datum, int? ma = 5, int? av = null, string? auftrag = "123456", string? taetigkeit = null) =>
        new(datum, ma, av, auftrag, taetigkeit, null, null);

    [TestMethod]
    public void Stichtag_lesen()
    {
        Assert.AreEqual(new DateOnly(2027, 1, 4), Rueckmeldung.Ab("04.01.2027"));
        Assert.AreEqual(new DateOnly(2027, 1, 4), Rueckmeldung.Ab("2027-01-04"));
        Assert.AreEqual(new DateOnly(2027, 1, 4), Rueckmeldung.Ab(" 4.1.2027 "));
        Assert.IsNull(Rueckmeldung.Ab(""));
        Assert.IsNull(Rueckmeldung.Ab(null));
        Assert.IsNull(Rueckmeldung.Ab("bald"));
    }

    [TestMethod]
    public void Stufen_zaehlen_nur_Arbeitstage()
    {
        var freitag = new DateOnly(2026, 12, 18);
        Assert.AreEqual(0, Rueckmeldung.Stufe(freitag, freitag, false));                 // selber Tag: noch nichts
        Assert.AreEqual(0, Rueckmeldung.Stufe(freitag, freitag.AddDays(1), false));      // Samstag
        Assert.AreEqual(0, Rueckmeldung.Stufe(freitag, freitag.AddDays(2), false));      // Sonntag
        Assert.AreEqual(1, Rueckmeldung.Stufe(freitag, freitag.AddDays(3), false));      // Montag
        Assert.AreEqual(2, Rueckmeldung.Stufe(freitag, freitag.AddDays(4), false));
        Assert.AreEqual(3, Rueckmeldung.Stufe(freitag, freitag.AddDays(5), false));
        Assert.AreEqual(3, Rueckmeldung.Stufe(freitag, freitag.AddDays(30), false));
        Assert.AreEqual(0, Rueckmeldung.Stufe(freitag, freitag.AddDays(5), true));       // schon gemeldet
        Assert.IsTrue(Rueckmeldung.Takt(1) > Rueckmeldung.Takt(2) && Rueckmeldung.Takt(2) > Rueckmeldung.Takt(3));
    }

    [TestMethod]
    public void Pflicht_nach_Stichtag_Nummer_und_AV()
    {
        var ab = new DateOnly(2027, 1, 4);
        Assert.IsFalse(Rueckmeldung.Pflicht(Z(ab.AddDays(-1)), ab), "vor dem Stichtag");
        Assert.IsTrue(Rueckmeldung.Pflicht(Z(ab), ab), "am Stichtag mit Auftrag");
        Assert.IsFalse(Rueckmeldung.Pflicht(Z(ab), null), "ohne Stichtag aus");
        Assert.IsFalse(Rueckmeldung.Pflicht(Z(ab, auftrag: " "), ab), "ohne Nummer");
        Assert.IsFalse(Rueckmeldung.Pflicht(Z(ab, ma: 5, av: 7), ab), "einem anderen AV zugeteilt: der meldet");
        Assert.IsTrue(Rueckmeldung.Pflicht(Z(ab, ma: 7, av: 7), ab), "AV in eigener Zeile");
        Assert.AreEqual(7, Rueckmeldung.Verantwortlich(5, 7));
        Assert.AreEqual(5, Rueckmeldung.Verantwortlich(5, null));

        var vorher = Rueckmeldung.ZusatzPflicht;
        try
        {
            Rueckmeldung.ZusatzPflicht = d => d.Taetigkeit?.Contains("#") == true;
            Assert.IsTrue(Rueckmeldung.Pflicht(Z(ab, auftrag: null, taetigkeit: "Nummer #1"), ab), "Plugin meldet Pflicht");
            Rueckmeldung.ZusatzPflicht = _ => throw new InvalidOperationException("kaputt");
            Assert.IsFalse(Rueckmeldung.Pflicht(Z(ab, auftrag: null, taetigkeit: "x"), ab), "Fehler im Plugin = nein");
        }
        finally { Rueckmeldung.ZusatzPflicht = vorher; }
    }

    [TestMethod]
    public void Schema_hat_Stufen_Recht_und_Stichtag()
    {
        using var t = new Testdatenbank();
        var stufen = t.Db.LadeErledigtAuswahl().Select(w => w.Text).ToList();
        foreach (var s in PlanerDatenbank.RueckmeldeStufen) CollectionAssert.Contains(stufen, s.Symbol);
        Assert.IsTrue(t.Db.HatRechtHier(Testdatenbank.Monteur, Rueckmeldung.RechtEigenerStatus), "eigenen_status für alle Rollen");
        // Die interne Testdatenbank hat schon einen Stichtag (Kopie der echten Einstellungen), die Beispiel-DB keinen:
        // daher nicht „ab Werk leer“ prüfen, sondern dass Setzen und Lesen zusammenpassen.
        t.Db.EinstellungenSpeichern(new (string, string?)[] { (Rueckmeldung.StichtagSchluessel, "03.03.2031") });
        Assert.AreEqual(new DateOnly(2031, 3, 3), t.Db.RueckmeldungAb());
    }

    [TestMethod]
    public void Offene_Rueckmeldung_bis_Status_gesetzt()
    {
        using var t = new Testdatenbank();
        var tag = new DateOnly(2031, 3, 3);   // Montag
        var e = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("auftrag_nr", "900000000001"), ("taetigkeit", "Test")));
        Assert.IsTrue(e.Gespeichert);
        int id = e.NeueId!.Value;
        var offen = t.Db.OffeneRueckmeldungen(Testdatenbank.Monteur, tag, tag.AddDays(1));
        Assert.IsTrue(offen.Any(o => o.EinsatzId == id), "ohne Status offen");
        Assert.AreEqual(0, t.Db.OffeneRueckmeldungen(Testdatenbank.Monteur, tag, tag).Count(o => o.EinsatzId == id), "am selben Tag noch nicht");

        int status = t.Db.LadeErledigtAuswahl().First(w => w.Text == "✔").Id;
        var a = t.Db.Handeln(Testdatenbank.Monteur, h => h.Aendern(id, null, new (string, object?)[] { ("status_id", status) }));
        Assert.IsTrue(a.Gespeichert);
        Assert.IsFalse(t.Db.OffeneRueckmeldungen(Testdatenbank.Monteur, tag, tag.AddDays(1)).Any(o => o.EinsatzId == id), "mit Status nicht mehr offen");
    }

    [TestMethod]
    public void Org_Variante_kopiert_einmal()
    {
        using var t = new Testdatenbank();
        string vorlage = t.Db.LadeOrgAuswahl(true).First().Text;
        Assert.IsTrue(t.Db.OrgVarianteAnlegen(vorlage, vorlage + "2"), "neu");
        Assert.IsFalse(t.Db.OrgVarianteAnlegen(vorlage, vorlage + "2"), "nicht doppelt");
        Assert.IsFalse(t.Db.OrgVarianteAnlegen("GibtEsNicht", "GibtEsNicht2"), "ohne Vorlage");
        Assert.IsTrue(t.Db.LadeOrgAuswahl(true).Any(o => o.Text == vorlage + "2"), "in der ganzen Liste (getippt findbar)");
    }

    [TestMethod]
    public void Fehlende_Eintraege_ohne_Status_und_mit_Tag_erledigt()
    {
        using var t = new Testdatenbank();
        var tag = new DateOnly(2031, 3, 3);   // Montag
        int Neu(string nr) => t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("auftrag_nr", nr), ("taetigkeit", "Test"))).NeueId!.Value;
        int offen = Neu("900000000001"), erledigt = Neu("900000000002"), anders = Neu("900000000003");
        var auswahl = t.Db.LadeErledigtAuswahl();
        void Status(int id, string s) => t.Db.Handeln(Testdatenbank.Monteur, h => h.Aendern(id, null, new (string, object?)[] { ("status_id", auswahl.First(w => w.Text == s).Id) }));
        Status(erledigt, "✔");
        Status(anders, "✕");
        var alle = t.Db.FehlendeEintraege(null, tag, tag.AddDays(1));
        Assert.IsTrue(alle.Any(o => o.EinsatzId == offen && o.Symbol == null), "ohne Status");
        Assert.IsTrue(alle.Any(o => o.EinsatzId == erledigt && o.Symbol == "✔"), "Tag erledigt (Aufmaß prüft das Plugin)");
        Assert.IsFalse(alle.Any(o => o.EinsatzId == anders), "✕ fehlt nichts");
        Assert.AreEqual(2, t.Db.FehlendeEintraege(Testdatenbank.Monteur, tag, tag.AddDays(1)).Count(o => o.EinsatzId == offen || o.EinsatzId == erledigt), "eigene");
        Assert.IsFalse(t.Db.FehlendeEintraege(Testdatenbank.Steuerer, tag, tag.AddDays(1)).Any(o => o.EinsatzId == offen), "fremde nicht");
    }

    // 1.757 (E8): Der Steuerer sieht unter „Fehlende Rückmeldung“ und beim „!“ nur seine Abteilung.
    // Wer nur seine eigenen Einträge sieht, sieht sie aus jeder Abteilung (ausgeliehen).
    [TestMethod]
    public void Fehlende_Eintraege_nur_aus_der_gezeigten_Abteilung()
    {
        using var t = new Testdatenbank();
        var tag = new DateOnly(2031, 3, 3);   // Montag
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        var dort = t.Oeffnen();
        dort.AbteilungWechseln(b);
        int Neu(PlanerDatenbank db, string nr) =>
            db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, Testdatenbank.Monteur, null, ("auftrag_nr", nr), ("taetigkeit", "Test"))).NeueId!.Value;
        int hierId = Neu(t.Db, "900000000021"), dortId = Neu(dort, "900000000022");

        bool Hat(PlanerDatenbank db, int id) => db.FehlendeEintraege(null, tag, tag.AddDays(1)).Any(o => o.EinsatzId == id);
        Assert.IsTrue(Hat(t.Db, hierId)); Assert.IsFalse(Hat(t.Db, dortId), "Eintrag der anderen Abteilung");
        Assert.IsTrue(Hat(dort, dortId)); Assert.IsFalse(Hat(dort, hierId));
        Assert.AreEqual(1, t.Db.OffeneRueckmeldungenAlle(tag, tag).Count(o => o.Auftrag is "900000000021" or "900000000022"), "Zahl beim „!“");
        Assert.AreEqual("900000000022", dort.OffeneRueckmeldungenAlle(tag, tag).Single(o => o.Auftrag is "900000000021" or "900000000022").Auftrag);

        var eigene = t.Db.FehlendeEintraege(Testdatenbank.Monteur, tag, tag.AddDays(1)).Select(o => o.EinsatzId).ToList();
        CollectionAssert.IsSubsetOf(new[] { hierId, dortId }, eigene, "eigene aus beiden Abteilungen");
    }

    [TestMethod]
    public void Testkopie_ist_beschreibbar_mit_Triggern()
    {
        using var t = new Testdatenbank();
        string ziel = Path.Combine(Path.GetTempPath(), "wp_test_" + Guid.NewGuid().ToString("N") + ".db");
        try
        {
            OfflineKopie.KopieNach(t.Db, ziel);
            long Zahl(string datei, string sql)
            {
                using var v = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = datei, Pooling = false }.ToString());
                v.Open();
                using var c = v.CreateCommand();
                c.CommandText = sql;
                return Convert.ToInt64(c.ExecuteScalar());
            }
            if (t.SqlServerVerbindung == null)
                Assert.AreEqual(Zahl(t.Datei, "SELECT COUNT(*) FROM einsatz"), Zahl(ziel, "SELECT COUNT(*) FROM einsatz"));
            Assert.AreEqual(Zahl(t.Datei, "SELECT COUNT(*) FROM sqlite_master WHERE type = 'trigger'"),
                            Zahl(ziel, "SELECT COUNT(*) FROM sqlite_master WHERE type = 'trigger'"), "Trigger bleiben");
            var db = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SQLite", SqliteDatei = ziel, NurLesen = false, Arbeitskopie = false });
            Assert.IsFalse(db.NurLesen);
            var e = db.Handeln(Testdatenbank.Steuerer, h => h.Neu(new DateOnly(2031, 3, 4), Testdatenbank.Monteur, null, ("taetigkeit", "nur in der Kopie")));
            Assert.IsTrue(e.Gespeichert);
            Assert.AreEqual(0, Zahl(t.Datei, "SELECT COUNT(*) FROM einsatz WHERE taetigkeit = 'nur in der Kopie'"), "Original unverändert");
        }
        finally
        {
            SqliteConnection.ClearAllPools();
            foreach (var f in new[] { ziel, ziel + "-wal", ziel + "-shm" }) if (File.Exists(f)) File.Delete(f);
        }
    }

    [TestMethod]
    public void Menue_Reihenfolge_und_Gruppen()
    {
        var texte = new (string, string?)[]
        {
            ("✓", "erledigt"), ("o", null), ("x", null), ("neu planen (ausgefallen)", null), ("neu planen (nicht fertig)", null),
            ("Termin✓", "Termin vereinbart"), ("➽ Fertige", null), ("in Fertige", null), ("i", null),
            ("✔", "Tag erledigt"), ("✕", "nicht möglich"), ("fertig", null), ("abgerechnet", null), ("neu eingeplant", null),
        };
        // 1.680: ab dem Stichtag nur die neue Auswahl in fester Reihenfolge
        var m = Rueckmeldung.MenueOrdnung(texte.Append(("✔!", null)), neu: true);
        CollectionAssert.AreEqual(new[] { "✔", "✔!", "✕", "neu planen (ausgefallen)", "neu planen (nicht fertig)", "Termin✓", "➽ Fertige",
                                          "abgerechnet" }, m.Select(p => p.Text).ToArray());
        Assert.IsTrue(m.Single(p => p.Text == "✔!").Darunter);
        Assert.IsTrue(m.Single(p => p.Text == "neu planen (nicht fertig)").Darunter);
        Assert.AreEqual("neu planen", m.Single(p => p.Text == "neu planen (nicht fertig)").Zeichen);
        Assert.AreEqual("Aufgabe neu eingeplant", m.Single(p => p.Text == "Termin✓").Erklaerung);
        // davor die alte Auswahl, ohne die neuen Zeichen und ohne „in Fertige“
        var alt = Rueckmeldung.MenueOrdnung(texte, neu: false).Select(p => p.Text).ToList();
        CollectionAssert.Contains(alt, "o");
        CollectionAssert.Contains(alt, "Termin✓");
        foreach (var weg in new[] { "✔", "✕", "fertig", "abgerechnet", "neu eingeplant", "in Fertige" }) CollectionAssert.DoesNotContain(alt, weg);
        Assert.IsTrue(Rueckmeldung.NeueAuswahlAm(new DateOnly(2027, 1, 11), new DateOnly(2027, 1, 11)));
        Assert.IsFalse(Rueckmeldung.NeueAuswahlAm(new DateOnly(2027, 1, 8), new DateOnly(2027, 1, 11)));
        Assert.IsFalse(Rueckmeldung.NeueAuswahlAm(new DateOnly(2027, 1, 12), null));
    }

    [TestMethod]
    public void Termin_springt_um_wenn_neu_eingeplant_wird()
    {
        using var t = new Testdatenbank();
        var ab = new DateOnly(2031, 3, 3);
        t.Db.EinstellungenSpeichern(new (string, string?)[] { (Rueckmeldung.StichtagSchluessel, "03.03.2031") });
        // nur anlegen, wenn die Testdatenbank „Termin✓“ noch nicht hat (die interne hat es schon, Spalte symbol ist UNIQUE)
        t.Sql("INSERT INTO erledigt_status (symbol, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_neu_planen, sortierung, aktiv) " +
              "SELECT @t, 'Termin vereinbart', '#FFFFFF', '#000000', 0, 0, 50, 1 " +
              "WHERE NOT EXISTS (SELECT 1 FROM erledigt_status WHERE symbol = @t)", ("@t", "Termin✓"));   // als Parameter: SQL Server macht aus '✓' im Text sonst „?“
        int Status(string sym) => t.Db.LadeErledigtAuswahl().First(w => w.Text == sym || w.Text.StartsWith(sym + " (")).Id;
        var alt = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(ab.AddDays(1), Testdatenbank.Monteur, null,
                                                                  ("auftrag_nr", "900000000002"), ("status_id", Status("neu planen")))).NeueId!.Value;
        var kreuz = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(ab.AddDays(2), Testdatenbank.Monteur, null,
                                                                    ("auftrag_nr", "900000000002"), ("status_id", Status("✕")))).NeueId!.Value;
        var vorStichtag = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(ab.AddDays(-1), Testdatenbank.Monteur, null,
                                                                          ("auftrag_nr", "900000000002"), ("status_id", Status("neu planen")))).NeueId!.Value;
        string? Sym(int id) => t.Db.LeseFeld(id, "status_id") is { } v and not DBNull
            ? t.Db.LadeErledigtAuswahl().First(w => w.Id == Convert.ToInt32(v)).Text : null;
        // an einem späteren Tag neu eingeplant: beide springen auf Termin✓, der vor dem Stichtag nicht
        var e = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(ab.AddDays(7), Testdatenbank.Monteur, null, ("auftrag_nr", "900000000002")));
        Assert.IsTrue(e.Gespeichert);
        Assert.AreEqual("Termin✓", Sym(alt));
        Assert.AreEqual("Termin✓", Sym(kreuz));
        Assert.IsTrue(Sym(vorStichtag)!.StartsWith("neu planen"));
    }

    [TestMethod]
    public void Grund_wird_ergaenzt_und_alte_Punkte_haben_Text()
    {
        Assert.AreEqual("neu", Rueckmeldung.GrundErgaenzen(null, " neu "));
        Assert.AreEqual("alt; neu", Rueckmeldung.GrundErgaenzen("alt", "neu"));
        Assert.AreEqual("alt", Rueckmeldung.GrundErgaenzen("alt", "  "));
        Assert.IsTrue(Rueckmeldung.FragtNachGrund("✔!") && Rueckmeldung.FragtNachGrund("✕"));
        Assert.IsFalse(Rueckmeldung.FragtNachGrund("✔"));
        var alt = Rueckmeldung.MenueOrdnung(new (string, string?)[] { ("✓", null), ("o", null), ("neu planen (ausgefallen)", null) }, neu: false);
        Assert.IsTrue(alt.All(p => !string.IsNullOrWhiteSpace(p.Erklaerung)), "jeder Punkt hat einen Text");
    }

    [TestMethod]
    public void Eigene_Zeile_und_ganzer_Auftrag()
    {
        foreach (var t in new[] { "✔", "✔!", "✕", "neu planen (ausgefallen)", "➽ Fertige" }) Assert.IsTrue(Rueckmeldung.EigeneDarf(t), t);
        foreach (var t in new[] { "fertig", "abgerechnet", "Termin✓", "x", "o" }) Assert.IsFalse(Rueckmeldung.EigeneDarf(t), t);
        Assert.IsTrue(Rueckmeldung.IstTagErledigt("✔!"));
        Assert.IsFalse(Rueckmeldung.IstTagErledigt("✕"));
        Assert.IsTrue(Rueckmeldung.GiltFuerGanzenAuftrag("➽ Fertige"));
        Assert.IsFalse(Rueckmeldung.GiltFuerGanzenAuftrag("✔"));
        Assert.IsTrue(Rueckmeldung.GleicherAuftrag(" 123 ", "123"));
        Assert.IsFalse(Rueckmeldung.GleicherAuftrag("", ""));
    }

    [TestMethod]
    public void Feiertage_zaehlen_nicht_als_Arbeitstag()
    {
        var frei = new HashSet<DateOnly> { new(2026, 12, 24), new(2026, 12, 25) };
        var vorher = Rueckmeldung.FreierFeiertag;
        try
        {
            var heute = new DateOnly(2026, 12, 28);   // Montag
            Rueckmeldung.FreierFeiertag = null;
            // ohne Feiertage: Mo 28. -> Fr 25., Do 24., Mi 23. = 3 Arbeitstage -> überfällig bis Di 22.
            Assert.AreEqual(new DateOnly(2026, 12, 22), Rueckmeldung.UeberfaelligBis(heute));
            Rueckmeldung.FreierFeiertag = frei.Contains;
            // mit 24./25. frei: Mo 28., Mi 23., Di 22. = 3 Arbeitstage -> erst Mo 21. ist überfällig (Ergebnis: Tag davor)
            Assert.AreEqual(new DateOnly(2026, 12, 20), Rueckmeldung.UeberfaelligBis(heute));
            // Stufe: eingetragen Mi 23., heute Mo 28. -> nur Mo 28. zählt = 1
            Assert.AreEqual(1, Rueckmeldung.Stufe(new DateOnly(2026, 12, 23), heute, false));
        }
        finally { Rueckmeldung.FreierFeiertag = vorher; }
    }
}
