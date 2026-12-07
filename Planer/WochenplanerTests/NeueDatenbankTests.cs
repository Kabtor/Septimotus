// Neue leere Datenbank (Daten/NeueDatenbank.cs) und Einstellungen
// exportieren/importieren (Daten/EinstellungsPaket.cs).
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class NeueDatenbankTests
{
    private static string NeueDatei() => Path.Combine(Path.GetTempPath(), $"septimotus_neu_{Guid.NewGuid():N}.db");

    private static PlanerDatenbank Oeffnen(string datei) =>
        new(new Einstellungen { SqliteDatei = datei, Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false });

    private static void Wegraeumen(string datei)
    {
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        foreach (var d in new[] { datei, datei + "-wal", datei + "-shm", Path.ChangeExtension(datei, null) + "_anwesend.db" })
            try { File.Delete(d); } catch { }
    }

    [TestMethod]
    public void Neue_Datenbank_ist_benutzbar_und_der_Ersteller_ist_Steuerer()
    {
        string datei = NeueDatei();
        try
        {
            NeueDatenbank.Anlegen(datei, new("Testabteilung", "Nordwerk", "Erika", "Muster", "emuster"));
            Assert.IsTrue(File.Exists(datei));
            Assert.IsFalse(File.Exists(datei + ".neu"), "Zwischendatei weg");

            var db = Oeffnen(datei);
            db.SchemaErgaenzen();   // wie beim ersten Start
            var ich = db.SucheBenutzer("emuster", null);
            Assert.IsNotNull(ich, "Windows-Kennung gefunden");
            Assert.AreEqual("Muster E.", ich.Value.Name);
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "urlaub"), "Steuerer-Recht");
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "benutzer_wechseln"), "Ersteller ist Administrator (Strg + X)");
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "erweiterungen"), "Ersteller darf Plugins/Designs für alle");
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "stresstest"), "Ersteller darf Stresstest");
            Assert.IsTrue(db.GibtEsAdministrator(), "es gibt einen Administrator");

            // Eine Woche laden und einen Eintrag schreiben
            var montag = new DateOnly(2027, 2, 1);
            int id = db.NeuerEinsatz(montag, ich.Value.Id, null, ich.Value.Id, ("taetigkeit", "Erster Eintrag"));
            Assert.IsTrue(db.LadeEinsaetze(montag, montag).Any(e => e.Id == id));
            var woche = Wochenplan.Laden(db, montag);
            Assert.IsNotNull(woche);

            // Nie überschreiben
            Assert.ThrowsException<IOException>(() => NeueDatenbank.Anlegen(datei, new("x", "y", "", "Z", "")));
        }
        finally { Wegraeumen(datei); }
    }

    [TestMethod]
    public void Einstellungen_exportieren_und_in_neue_Datenbank_importieren()
    {
        string a = NeueDatei(), b = NeueDatei(), paketDatei = Path.Combine(Path.GetTempPath(), $"p_{Guid.NewGuid():N}{EinstellungsPaket.Endung}");
        try
        {
            NeueDatenbank.Anlegen(a, new("Abteilung A", "Ort A", "", "Alpha", "alpha"));
            NeueDatenbank.Anlegen(b, new("Abteilung B", "Ort B", "", "Beta", "beta"));
            var dbA = Oeffnen(a); dbA.SchemaErgaenzen();
            var dbB = Oeffnen(b); dbB.SchemaErgaenzen();

            dbA.EinstellungenSpeichern(new[] { ("bilder_ordner", (string?)@"X:\Bilder Ä"), ("test_datum", "2027-01-01") });
            dbA.ErweiterungEinspielen("design", "Testdesign", "1.0", "Test", null, "test.plandesign", new byte[] { 1, 2, 3 }, true, null);
            var paket = EinstellungsPaket.Aus(dbA, new Einstellungen { SqliteDatei = a }, true, true, true);
            paket.Speichern(paketDatei);

            var geladen = EinstellungsPaket.Laden(paketDatei);
            Assert.AreEqual(@"X:\Bilder Ä", geladen.Einstellungen["bilder_ordner"]);
            Assert.IsFalse(geladen.Einstellungen.ContainsKey("test_datum"), "datenbankeigene Werte bleiben draußen");
            Assert.AreEqual("SQLite", geladen.Datenbank!.Typ);

            var (werte, erw) = geladen.In(dbB, null);
            Assert.IsTrue(werte > 0);
            Assert.AreEqual(1, erw);
            var design = dbB.LadeErweiterungen("design").Single();
            CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, dbB.ErweiterungInhalt(design.Id));
            Assert.AreEqual(@"X:\Bilder Ä", dbB.LadeEinstellungen().Single(z => z.Schluessel == "bilder_ordner").Wert);

            // Irgendeine JSON-Datei wird abgelehnt
            File.WriteAllText(paketDatei, "{\"art\":\"etwas anderes\"}");
            Assert.ThrowsException<InvalidDataException>(() => EinstellungsPaket.Laden(paketDatei));
        }
        finally { Wegraeumen(a); Wegraeumen(b); try { File.Delete(paketDatei); } catch { } }
    }

    [TestMethod]
    public void Neue_Datenbank_auf_SQL_Server()
    {
        if (Testdatenbank.SqlServerVorgabe is not { } server) { Assert.Inconclusive("Nur mit WOCHENPLANER_SQLSERVER."); return; }
        string verbindung = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(server) { InitialCatalog = $"wp_neu_{Guid.NewGuid():N}" }.ConnectionString;
        try
        {
            NeueDatenbank.AnlegenSqlServer(verbindung, new("Testabteilung", "Südwerk", "Erika", "Muster", "emuster"));
            var db = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = verbindung, NurLesen = false, Arbeitskopie = false });
            db.SchemaErgaenzen();
            var ich = db.SucheBenutzer("emuster", null);
            Assert.IsNotNull(ich);
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "urlaub"));
            var montag = new DateOnly(2027, 2, 1);
            int id = db.NeuerEinsatz(montag, ich.Value.Id, null, ich.Value.Id, ("taetigkeit", "Erster Eintrag ✓"));
            Assert.AreEqual("Erster Eintrag ✓", db.LadeEinsaetze(montag, montag).Single(e => e.Id == id).Taetigkeit);
            Assert.IsNotNull(Wochenplan.Laden(db, montag));
            // Zweites Mal in dieselbe Datenbank: abgelehnt, nichts überschrieben
            Assert.ThrowsException<InvalidOperationException>(() => NeueDatenbank.AnlegenSqlServer(verbindung, new("x", "y", "", "Z", "")));
        }
        finally { Testdatenbank.SqlServerLoeschen(verbindung); }
    }

    [TestMethod]
    public void Kennwort_kommt_nie_in_die_Exportdatei()
    {
        string ohne = SqlServer.OhneKennwort("Server=x;Database=Wochenplaner;User ID=a;Password=geheim123");
        StringAssert.DoesNotMatch(ohne, new System.Text.RegularExpressions.Regex("geheim123"));
        StringAssert.Contains(ohne, "Wochenplaner");
        var db = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = "Server=x;Database=W;Password=geheim123" });
        Assert.IsFalse(db.Beschreibung.Contains("geheim123"), "Statusleiste zeigt kein Kennwort");
    }

    [TestMethod]
    public void Beispieldatenbank_hat_erfundene_Leute_und_Eintraege_in_dieser_Woche()
    {
        string datei = NeueDatei();
        try
        {
            var heute = new DateOnly(2027, 3, 3);
            Beispieldatenbank.Anlegen(datei, "erika", heute);
            var db = Oeffnen(datei);
            db.SchemaErgaenzen();
            var ich = db.SucheBenutzer("erika", null);
            Assert.AreEqual("Muster E.", ich!.Value.Name);
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "planen"));
            var montag = new DateOnly(2027, 3, 1);
            var woche = Wochenplan.Laden(db, montag);
            Assert.IsTrue(db.LadeEinsaetze(montag, montag.AddDays(4)).Count >= 50, "Einträge Mo–Fr");
            Assert.IsTrue(db.LadeEinsaetze(montag.AddDays(14), montag.AddDays(18)).Count > 0, "auch übernächste Woche");
            Assert.IsTrue(woche.Zeilen.Any(z => z.Org == "AV"));
            // keine Firmenwerte in den Einstellungen
            var werte = db.LadeEinstellungswerte();
            Assert.AreEqual("", werte["auftragsordner_bereiche"]);
            Assert.AreEqual("", werte["geraetekalender"]);
            Assert.IsFalse(werte.ContainsKey("auftragsliste_datei"), "gehört einem Plugin");
        }
        finally { Wegraeumen(datei); }
    }
    [TestMethod]
    public void Uebungsmodus_legt_frische_Beispieldatenbank_an_und_aendert_nur_den_Speicher()
    {
        // 1.475: zweimal starten = jedes Mal frisch, Einstellungen nur im Speicher umgestellt
        try
        {
            Assert.IsNull(Uebungsmodus.Starten());
            Assert.IsNull(Uebungsmodus.Starten(), "alte Übung wird ersetzt, nicht 'gibt es schon'");
            Assert.IsTrue(Uebungsmodus.Aktiv);
            var e = new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = "Server=x;Database=W", Benutzer = "Erika", NurLesen = true };
            Uebungsmodus.Umstellen(e);
            Assert.AreEqual("SQLite", e.Datenbanktyp);
            Assert.IsTrue(e.OfflineGeoeffnet, "keine Offline-Kopie aus der Übung");
            var db = new PlanerDatenbank(e);
            db.SchemaErgaenzen();
            var ich = db.SucheBenutzer(Environment.UserName, null);
            Assert.AreEqual("Muster E.", ich!.Value.Name);
            Assert.IsTrue(db.HatRecht(ich.Value.Id, "planen"));
        }
        finally
        {
            Uebungsmodus.Aktiv = false;
            Wegraeumen(Uebungsmodus.Datei);
        }
    }
}
