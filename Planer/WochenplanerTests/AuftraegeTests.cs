// Aufträge ohne und mit Plugin (Erweiterungen/Auftraege.cs, 1.263)
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class AuftraegeTests
{
    [TestCleanup] public void Aufraeumen() => Auftraege.Zuruecksetzen();

    [TestMethod]
    public void Ohne_Plugin_ist_jeder_Ordner_mit_Nummer_ein_Auftrag()
    {
        var a = Auftraege.OrdnerZerlegen("Kabel verlegen 4711000123 Hauptstraße");
        Assert.IsNotNull(a);
        Assert.AreEqual("4711000123", a.AuftragNr);
        Assert.AreEqual("Kabel verlegen 4711000123 Hauptstraße", a.Taetigkeit);
        Assert.IsNull(a.Ort);
        Assert.IsNull(Auftraege.OrdnerZerlegen("2 - Fertig"));
        Assert.AreEqual("Nord Test", Auftraege.BereichName("C:/Auftraege/Nord Test"));
        Assert.IsNull(Auftraege.PoolWerte(new PoolAuftrag()));
    }

    [TestMethod]
    public void PoolWerte_nur_erlaubte_Spalten_und_Org()
    {
        Auftraege.PoolWerteHinzufuegen(a => a.Quelle == "x" ? null
            : new EintragsWerte(new (string, string?)[] { ("produkt", " 2001 "), ("org_id", "5") }, "AV"));
        Assert.IsNull(Auftraege.PoolWerte(new PoolAuftrag { Quelle = "x" }));
        var w = Auftraege.PoolWerte(new PoolAuftrag { Quelle = "ordner" })!;
        CollectionAssert.AreEqual(new (string, string?)[] { ("produkt", "2001") }, w.Werte.ToArray());
        Assert.AreEqual("AV", w.Org);
    }

    [TestMethod]
    public void Quellenname_kommt_vom_Plugin()
    {
        Assert.AreEqual("Ordner", Auftraege.QuellenName("ordner"));
        Assert.AreEqual("liste", Auftraege.QuellenName("liste"));
        Auftraege.PoolQuelleHinzufuegen("liste", "Excel-Liste", () => null);
        Assert.AreEqual("Excel-Liste", Auftraege.QuellenName("liste"));
    }

    [TestMethod]
    public void Liste_abgleichen_neu_geaendert_weg()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        PoolAuftrag A(string nr, string taet) => new() { ListenNr = nr, Taetigkeit = taet, Bereich = "Liste" };
        var (n, g, w) = db.PoolListeAbgleichen("liste", new() { A("1-1", "eins"), A("2-2", "zwei") }, a => a.ListenNr);
        Assert.AreEqual((2, 0, 0), (n, g, w));
        (n, g, w) = db.PoolListeAbgleichen("liste", new() { A("1-1", "eins neu") }, a => a.ListenNr);
        Assert.AreEqual((0, 1, 1), (n, g, w));
        var pool = db.PoolLaden().Where(a => a.Quelle == "liste").ToList();
        Assert.AreEqual("eins neu", pool.Single(a => a.ListenNr == "1-1").Taetigkeit);
        Assert.AreEqual("weg", pool.Single(a => a.ListenNr == "2-2").Status);
    }

    [TestMethod]
    public void Platzhalter_verbindet_nichts_Listennummer_im_Text_zaehlt()
    {
        // 28.12.2026: Einträge mit Platzhalter statt Nummer zählten bei jedem Auftrag mit demselben Platzhalter.
        // Jetzt zählt bei Aufträgen mit Listen-Nummer die Nummer in Tätigkeit/Hinweis, auch nach der echten Nummer.
        Assert.IsTrue(PoolAuftrag.IstPlatzhalter("folgt"));
        Assert.IsTrue(PoolAuftrag.IstPlatzhalter("6no"));
        Assert.IsFalse(PoolAuftrag.IstPlatzhalter("64100426"));
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        db.PoolListeAbgleichen("liste", new()
        {
            new() { ListenNr = "901-24X", AuftragNr = "folgt", Bereich = "Liste" },
            new() { ListenNr = "902-24X", AuftragNr = "folgt", Bereich = "Liste" },
            new() { ListenNr = "903-24X", AuftragNr = "77770001", Bereich = "Liste" },
        }, a => a.ListenNr);
        int m = Convert.ToInt32(t.Wert("SELECT MIN(id) FROM mitarbeiter"));
        void E(string datum, string? nr, string taet) =>
            t.Sql("INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, auftrag_nr, taetigkeit) VALUES (1, @d, @m, @n, @t)",
                  ("@d", datum), ("@m", m), ("@n", (object?)nr ?? DBNull.Value), ("@t", taet));
        E("2031-03-03", "folgt", "Arbeit 901-24X Ort");
        E("2031-03-04", "folgt", "Arbeit 901-24X Ort");
        E("2031-03-05", "folgt", "andere Arbeit ohne Nummer");
        E("2031-03-06", "folgt", "Arbeit 903-24X vor der Nummer");
        E("2031-03-07", "77770001", "Arbeit 903-24X mit Nummer");   // zählt einmal, nicht doppelt
        E("2031-03-08", null, "Arbeit 1901-24X");                    // anderes Wort
        var pool = db.PoolLaden().Where(a => a.Quelle == "liste").ToDictionary(a => a.ListenNr!);
        Assert.AreEqual(2, pool["901-24X"].Eingeplant);
        Assert.AreEqual(new DateOnly(2031, 3, 4), pool["901-24X"].LetzterTag);
        Assert.AreEqual(0, pool["902-24X"].Eingeplant);
        Assert.AreEqual(2, pool["903-24X"].Eingeplant);
        Assert.AreEqual(2, db.PoolHistorie(pool["901-24X"]).Tage.Count);
        Assert.AreEqual(0, db.PoolHistorie(pool["902-24X"]).Tage.Count);
        Assert.AreEqual(2, db.PoolHistorie(pool["903-24X"]).Tage.Count);
    }

    [TestMethod]
    public void Ordner_abgleichen_zieht_Ablage_nach_und_setzt_Fremde_auf_weg()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        string w = "C:/Pool/Ablage Test";
        PoolAuftrag O(string name, string bereich) => new() { OrdnerName = name, OrdnerPfad = w + "/" + name, Bereich = bereich, AuftragNr = "123456" };
        db.PoolOrdnerAbgleichen(new() { O("Ort, Auftrag 123456", "Ablage Test"), O("Kein Auftrag 654321", "Ablage Test") }, new[] { w });
        var (n, g, weg) = db.PoolOrdnerAbgleichen(new() { O("Ort, Auftrag 123456", "Ablage") }, new[] { w });
        Assert.AreEqual((0, 1, 1), (n, g, weg));
        var pool = db.PoolLaden().Where(a => a.OrdnerPfad?.StartsWith(w) == true).ToList();
        Assert.AreEqual("Ablage", pool.Single(a => a.OrdnerName == "Ort, Auftrag 123456").Bereich);
        Assert.AreEqual("weg", pool.Single(a => a.OrdnerName == "Kein Auftrag 654321").Status);
    }

    [TestMethod]
    public void Externe_Liste_fuehrt_ueber_Nummern_zusammen()
    {
        // 1.488: externe Bestellliste (bei Firma Bestellportal): Ordner führend, die Liste füllt Lücken,
        // Nummern auch mit Leerzeichen; nachträglich verknüpfen; Ordner übernimmt eine reine externe Zeile.
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        Auftraege.ExternSetzen("web", "Portal", @"(?<!\d)(9\d{11}|21\d{8})(?!\d)");
        string w = "C:/Pool/Extern";
        PoolAuftrag O(string name, string nr) => new() { OrdnerName = name, OrdnerPfad = w + "/" + name, Bereich = "Ablage", AuftragNr = nr };
        db.PoolOrdnerAbgleichen(new() { O("Ort, Eins 921002928237", "921002928237") }, new[] { w });

        var liste = new List<PoolAuftrag>
        {
            new() { BestellNr = "2100000001", AuftragNr = "921 002 928 237", ExternPhase = "Neu", ExternUngelesen = true, Ort = "Woanders", Beschreibung = "aus dem Portal", Volltext = "Portal-Liste:\nA" },
            new() { BestellNr = "2100000002", ExternPhase = "In Planung", Taetigkeit = "nur extern", Volltext = "Portal-Liste:\nB",
                    AusfuehrungBis = new DateOnly(2026, 11, 27) },   // 1.490: Datum muss auch aus SQL Server (DATE) lesbar sein
        };
        Assert.AreEqual((1, 1, 0), db.PoolExternUebernehmen(liste.Select(a => a.Kopie()).ToList()));
        var pool = db.PoolLaden(mitPlan: false);
        var ordner = pool.Single(a => a.OrdnerName == "Ort, Eins 921002928237");
        Assert.AreEqual("2100000001", ordner.BestellNr);
        Assert.AreEqual("Neu", ordner.ExternPhase);
        Assert.AreEqual("aus dem Portal", ordner.Beschreibung);
        Assert.AreEqual("● Neu", ordner.ExternText);
        var nurExtern = pool.Single(a => a.BestellNr == "2100000002");
        Assert.AreEqual("web", nurExtern.Quelle);
        Assert.AreEqual("Portal", nurExtern.Bereich);
        Assert.AreEqual(new DateOnly(2026, 11, 27), nurExtern.AusfuehrungBis);
        Assert.AreEqual("Portal", Auftraege.QuellenName("web"));

        // Gleiche Liste noch einmal: nichts zu schreiben, der Text der Liste steht nur einmal drin
        Assert.AreEqual((0, 0, 0), db.PoolExternUebernehmen(liste.Select(a => a.Kopie()).ToList()));
        ordner = db.PoolLaden(mitPlan: false).Single(a => a.Id == ordner.Id);
        Assert.AreEqual(1, System.Text.RegularExpressions.Regex.Matches(ordner.Volltext ?? "", "Portal-Liste:").Count);

        // Nachträglich verknüpfen: Bestellnummer von Hand in einem Listen-Auftrag
        db.PoolListeAbgleichen("liste", new() { new PoolAuftrag { ListenNr = "7-7", Taetigkeit = "sieben", Bereich = "Liste" } }, a => a.ListenNr);
        var l = db.PoolLaden(mitPlan: false).Single(a => a.ListenNr == "7-7");
        Assert.AreEqual("✗ nicht in Portal", l.ExternText);
        l.BestellNr = "2100000002";
        db.PoolSpeichern(l);
        Assert.IsTrue(db.PoolMitExternVerknuepfen(l));
        pool = db.PoolLaden(mitPlan: false);
        Assert.AreEqual("In Planung", pool.Single(a => a.Id == l.Id).ExternPhase);
        Assert.AreEqual("weg", pool.Single(a => a.Id == nurExtern.Id).Status);

        // Ordner taucht später auf: übernimmt die reine externe Zeile (gleiche Id)
        db.PoolExternUebernehmen(new() { new PoolAuftrag { BestellNr = "2100000003", AuftragNr = "921000000003", ExternPhase = "Neu" } });
        int id = db.PoolLaden(mitPlan: false).Single(a => a.BestellNr == "2100000003").Id;
        db.PoolOrdnerAbgleichen(new() { O("Ort, Eins 921002928237", "921002928237"), O("Ort, Drei 921000000003", "921000000003") }, new[] { w });
        var drei = db.PoolLaden(mitPlan: false).Single(a => a.OrdnerName == "Ort, Drei 921000000003");
        Assert.AreEqual(id, drei.Id);
        Assert.AreEqual("Neu", drei.ExternPhase);

        // 1.492: Ordner wieder gelöscht -> wieder reine externe Zeile (kein Ordner-Symbol, nicht "weg")
        db.PoolOrdnerAbgleichen(new() { O("Ort, Eins 921002928237", "921002928237") }, new[] { w });
        drei = db.PoolLaden(mitPlan: false).Single(a => a.Id == id);
        Assert.IsNull(drei.OrdnerPfad);
        Assert.AreEqual("", drei.OrdnerText);
        Assert.AreEqual("offen", drei.Status);
        Assert.AreEqual("web", drei.Quelle);
        // Sofort beim Klick auf das Symbol: gleiche Wirkung; ein Ordner ohne externe Liste wird "weg"
        var eins = db.PoolLaden(mitPlan: false).Single(a => a.OrdnerName == "Ort, Eins 921002928237");
        db.PoolOrdnerFehlt(eins);
        Assert.IsNull(eins.OrdnerPfad);
        Assert.IsNull(db.PoolLaden(mitPlan: false).Single(a => a.Id == eins.Id).OrdnerPfad);
        db.PoolOrdnerAbgleichen(new() { O("Ort, Vier 921000000004", "921000000004") }, new[] { w });
        var vier = db.PoolLaden(mitPlan: false).Single(a => a.OrdnerName == "Ort, Vier 921000000004");
        db.PoolOrdnerFehlt(vier);
        Assert.AreEqual("weg", db.PoolLaden(mitPlan: false).Single(a => a.Id == vier.Id).Status);
    }

    [TestMethod]
    public void Erledigt_in_der_Liste_gilt_auch_fuer_den_Ordner()
    {
        // 1.496 (Anwender): Plugin-Liste "Erledigt" gefüllt -> derselbe Auftrag taucht unter "Offen" nicht mehr auf
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        Auftraege.ExternSetzen("web", "Portal", @"(?<!\d)(9\d{11}|21\d{8})(?!\d)");
        string w = "C:/Pool/Erledigt";
        PoolAuftrag O(string name, string nr) => new() { OrdnerName = name, OrdnerPfad = w + "/" + name, Bereich = "Ablage", AuftragNr = nr };
        db.PoolOrdnerAbgleichen(new() { O("Ort, Fünf 921000000005", "921000000005"), O("Ort, Sechs 921000000006", "921000000006") }, new[] { w });
        db.PoolListeAbgleichen("liste", new()
        {
            new PoolAuftrag { ListenNr = "123-45", AuftragNr = "921 000 000 005", Status = "fertig", Bereich = "Liste" },
            new PoolAuftrag { ListenNr = "123-46", AuftragNr = "921000000006", Status = "offen", Bereich = "Liste" },
        }, a => a.ListenNr);
        var pool = db.PoolLaden(mitPlan: false);
        var fuenf = pool.Single(a => a.OrdnerName == "Ort, Fünf 921000000005");
        Assert.AreEqual("offen", fuenf.Status);            // gespeichert bleibt der Ordner-Status
        Assert.AreEqual("fertig", fuenf.AnzeigeStatus);    // angezeigt und gefiltert als fertig
        Assert.AreEqual("fertig", fuenf.StatusText);
        Assert.AreEqual("offen", pool.Single(a => a.OrdnerName == "Ort, Sechs 921000000006").AnzeigeStatus);
    }

    [TestMethod]
    public void Externe_Liste_nur_bei_gleicher_Auftragsnummer_und_Ausblenden_bleibt()
    {
        // 1.489: gleiche Bestellung, andere Auftragsnummer = anderer Auftrag (Anwender: "eine Bestellung kann es mehrfach geben");
        // "ausgeblendet" bleibt beim neuen Einlesen erhalten.
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        Auftraege.ExternSetzen("web", "Portal", @"(?<!\d)(9\d{11}|21\d{8})(?!\d)");
        string w = "C:/Pool/Extern2";
        PoolAuftrag O(string name, string nr, string best) => new() { OrdnerName = name, OrdnerPfad = w + "/" + name, Bereich = "Ablage", AuftragNr = nr, BestellNr = best };
        db.PoolOrdnerAbgleichen(new() { O("Ort, Eins 921000000011", "921000000011", "2100000011") }, new[] { w });
        var (n, g, _) = db.PoolExternUebernehmen(new() { new PoolAuftrag { BestellNr = "2100000011", AuftragNr = "921000000012", ExternPhase = "Neu" } });
        Assert.AreEqual((1, 0), (n, g), "andere Auftragsnummer: eigene Zeile");
        var ordner = db.PoolLaden(mitPlan: false).Single(a => a.OrdnerName == "Ort, Eins 921000000011");
        Assert.IsNull(ordner.ExternPhase);

        ordner.Ausgeblendet = true;
        db.PoolSpeichern(ordner);
        db.PoolOrdnerAbgleichen(new() { O("Ort, Eins 921000000011", "921000000011", "2100000011") }, new[] { w });
        Assert.IsTrue(db.PoolLaden(mitPlan: false).Single(a => a.Id == ordner.Id).Ausgeblendet);

        db.PoolListeAbgleichen("liste", new() { new PoolAuftrag { ListenNr = "5-5", Taetigkeit = "fünf", Bereich = "Liste" } }, a => a.ListenNr);
        var l = db.PoolLaden(mitPlan: false).Single(a => a.ListenNr == "5-5");
        l.Ausgeblendet = true; db.PoolSpeichern(l);
        db.PoolListeAbgleichen("liste", new() { new PoolAuftrag { ListenNr = "5-5", Taetigkeit = "fünf neu", Bereich = "Liste" } }, a => a.ListenNr);
        Assert.IsTrue(db.PoolLaden(mitPlan: false).Single(a => a.ListenNr == "5-5").Ausgeblendet);
    }

    [TestMethod]
    public void Plugin_Haken_Einplanen_und_Doppelklick()
    {
        // 1.489: vorher darf abbrechen (null) oder einen anderen Auftrag liefern; Doppelklick je Spalte
        var anderer = new PoolAuftrag { Taetigkeit = "anderer" };
        Auftraege.EinplanenHinzufuegen((a, z) => a.Taetigkeit == "abbrechen" ? null : anderer, (a, id) => { });
        var zeile = new Wochenplaner.Plan.PlanZeile();
        Assert.IsNull(Auftraege.VorEinplanen(new PoolAuftrag { Taetigkeit = "abbrechen" }, zeile));
        Assert.AreSame(anderer, Auftraege.VorEinplanen(new PoolAuftrag { Taetigkeit = "x" }, zeile));
        bool gelaufen = false;
        Auftraege.DoppelklickHinzufuegen("Erledigt", z => () => gelaufen = true);
        Assert.IsNull(Auftraege.Doppelklick("Ort", zeile));
        Auftraege.Doppelklick("erledigt", zeile)!();
        Assert.IsTrue(gelaufen);
    }

    [TestMethod]
    public void Pool_ohne_Plan_hat_dieselben_Auftraege()
    {
        // 1.480: Abgleichen lädt den Pool ohne "Im Plan" (schneller); die Aufträge selbst müssen gleich sein
        using var t = new Testdatenbank();
        var db = t.Db;
        if (!db.HatAuftragspool) Assert.Inconclusive("Testdatenbank ohne Auftragspool");
        db.PoolListeAbgleichen("liste", new() { new PoolAuftrag { ListenNr = "9-9", Taetigkeit = "neun", AuftragNr = "999999", Bereich = "Liste" } }, a => a.ListenNr);
        var mit = db.PoolLaden(mitPlan: true);
        var ohne = db.PoolLaden(mitPlan: false);
        CollectionAssert.AreEquivalent(mit.Select(a => a.Id).ToList(), ohne.Select(a => a.Id).ToList());
        Assert.IsTrue(ohne.All(a => a.Eingeplant == 0 && a.ErsterTag == null));
        Assert.AreEqual(mit.Single(a => a.ListenNr == "9-9").Taetigkeit, ohne.Single(a => a.ListenNr == "9-9").Taetigkeit);
        Assert.IsFalse(string.IsNullOrEmpty(db.PoolSchluessel));
    }

    [TestMethod]
    public void OneDrive_Link_wird_lokaler_Ordner()
    {
        var zuordnung = new List<(string, string)> { ("https://firma.sharepoint.com/sites/team/Shared Documents", @"C:\Users\x\Firma\Team - Dokumente") };
        var ordner = OneDrivePfad.MoeglicheOrdner("../../../sites/team/Shared%20Documents/Ablage/123?web=1", zuordnung);
        Assert.AreEqual(@"C:\Users\x\Firma\Team - Dokumente\Ablage\123", ordner[0]);
    }

    [TestMethod]
    public void Ort_Link_Vorschlag_und_Menuepunkt_nur_fuer_eine_Spalte()
    {
        // 1.803 (Schnittstelle 33)
        var z = new Wochenplaner.Plan.PlanZeile { Ort = "Musterdorf, Stat. 1" };
        Assert.IsNull(Auftraege.OrtLinkVorschlag(z));
        Auftraege.OrtLinkHinzufuegen(_ => throw new InvalidOperationException("Fehler im Plugin"));
        Auftraege.OrtLinkHinzufuegen(x => x.Ort!.Contains("Stat.") ? "https://karte/1" : null);
        Assert.AreEqual("https://karte/1", Auftraege.OrtLinkVorschlag(z), "Fehler eines Plugins zählt als kein Vorschlag");
        Auftraege.EintragMenueHinzufuegen("überall", null, _ => true, _ => { });
        Auftraege.EintragMenueSpalteHinzufuegen("Ort", "nur Ort", null, _ => true, _ => { });
        Assert.IsNull(Auftraege.EintragMenueSpalte(0));
        Assert.AreEqual("Ort", Auftraege.EintragMenueSpalte(1));
        Assert.IsTrue(Auftraege.EintragMenueOben(1));
    }

    [TestMethod]
    public void Ort_ergaenzen_nimmt_den_ersten_Vorschlag()
    {
        // 1.807 (Schnittstelle 35)
        var z = new Wochenplaner.Plan.PlanZeile();
        Assert.IsNull(Auftraege.OrtErgaenzen(z, "Stat 1"));
        Auftraege.OrtErgaenzenHinzufuegen((_, t) => throw new InvalidOperationException("Fehler im Plugin"));
        Auftraege.OrtErgaenzenHinzufuegen((_, t) => t == "Stat 1" ? "Musterdorf, Stat 1" : t);
        Assert.AreEqual("Musterdorf, Stat 1", Auftraege.OrtErgaenzen(z, "Stat 1"));
        Assert.IsNull(Auftraege.OrtErgaenzen(z, "Unterau"), "gleicher Text = so lassen");
    }
}
