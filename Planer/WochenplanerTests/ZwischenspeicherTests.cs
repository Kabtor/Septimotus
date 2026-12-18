// 1.245: Woche schneller laden (Daten/PlanerDatenbank.Zwischenspeicher.cs).
// Geprüft wird immer: Was der Planer aus Gemerktem + Nachgeladenem zusammensetzt,
// ist GENAU das, was ein frisches Laden der ganzen Woche ergibt.
// Geschrieben wird absichtlich mit reinem SQL an der Planer-Klasse vorbei:
// die Trigger in der Datenbank müssen jede Änderung bemerken, egal woher sie kommt.
using System.Text;
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class ZwischenspeicherTests
{
    private static readonly DateOnly Montag = new(2027, 3, 1);   // KW 9/2027, ohne Feiertag

    private static void Sql(Testdatenbank t, string sql, params (string, object)[] p) => t.Sql(sql, p);

    private static string D(DateOnly d) => d.ToString("yyyy-MM-dd");

    /// <summary>Alles einer Woche als Text, sortiert, damit man zwei Ladevorgänge vergleichen kann.</summary>
    private static string Text(WochenDaten w)
    {
        var sb = new StringBuilder();
        foreach (var g in w.Plangruppen) sb.AppendLine(g.ToString());
        foreach (var (k, v) in w.Werte.OrderBy(x => x.Key)) sb.AppendLine($"{k}={v}");
        for (int i = 0; i < 7; i++) foreach (var p in w.Personen[i]) sb.AppendLine($"{i}:{p}");
        foreach (var (k, v) in w.Feiertage.OrderBy(x => x.Key)) sb.AppendLine($"F {k} {v}");
        foreach (var e in w.Einsaetze) sb.AppendLine(e.ToString());
        foreach (var (k, v) in w.Ausruestung.OrderBy(x => x.Key)) sb.AppendLine($"A {k} {string.Join(",", v)}");
        foreach (var (k, v) in w.Hervorhebungen.OrderBy(x => x.Key))
            foreach (var (f, h) in v.OrderBy(x => x.Key)) sb.AppendLine($"H {k} {f} {h}");
        foreach (var b in w.Bereitschaft.OrderBy(x => x.Datum).ThenBy(x => x.MitarbeiterId)) sb.AppendLine($"B {b}");
        foreach (var (k, v) in w.Warnungen.OrderBy(x => x.Key)) sb.AppendLine($"W {k} {string.Join(",", v)}");
        return sb.ToString();
    }

    /// <summary>Lädt mit dem Gemerkten von "db" und vergleicht mit einem frischen Laden; gibt die Art zurück.</summary>
    private static string LadenUndVergleichen(Testdatenbank t, PlanerDatenbank db)
    {
        var gemerkt = db.WochendatenLaden(Montag);
        var frisch = t.Oeffnen().AllesLaden(Montag);
        Assert.AreEqual(Text(frisch), Text(gemerkt), $"Art {gemerkt.Art}: anderes Ergebnis als frisch geladen");
        return gemerkt.Art;
    }

    [TestMethod]
    public void Zaehlertabellen_und_Trigger_werden_angelegt()
    {
        using var t = new Testdatenbank();
        Assert.IsTrue(t.Db.HatZwischenspeicher);
        // Ein zweiter Start legt nichts doppelt an (sonst Fehler "trigger already exists")
        t.Oeffnen().SchemaErgaenzen();
    }

    [TestMethod]
    public void Ohne_Aenderung_kommt_alles_aus_dem_Gemerkten()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        Assert.AreEqual("gemerkt", LadenUndVergleichen(t, db));
    }

    private static string K(DateOnly d) => Datumshilfe.Anzeige(d)[..6];   // "02.03."

    [TestMethod]
    public void Nur_geaenderte_Tage_werden_nachgeladen()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));

        var di = Montag.AddDays(1); var mi = Montag.AddDays(2); var do_ = Montag.AddDays(3); var fr = Montag.AddDays(4);
        // Neuer Eintrag am Dienstag (über die Planer-Klasse, wie ein Kollege)
        int id = t.Oeffnen().NeuerEinsatz(di, Testdatenbank.Monteur, null, Testdatenbank.Steuerer, ("taetigkeit", "Zwischenspeicher-Test"));
        Assert.AreEqual($"Tag {K(di)}", LadenUndVergleichen(t, db));

        // Nur Text ändern (reines SQL): nur die Einträge, Warnungen bleiben
        Sql(t, "UPDATE einsatz SET taetigkeit = 'geändert', ort = 'Nordhafen' WHERE id = @id", ("@id", id));
        Assert.AreEqual($"Text {K(di)}", LadenUndVergleichen(t, db));

        // Fahrzeug dazu: kann Warnungen ändern -> Tag ganz
        Sql(t, "UPDATE einsatz SET fahrzeug_id = (SELECT MIN(id) FROM fahrzeug) WHERE id = @id", ("@id", id));
        Assert.AreEqual($"Tag {K(di)}", LadenUndVergleichen(t, db));

        // Hervorhebung: nur die Hervorhebungen
        Sql(t, "INSERT INTO einsatz_format (einsatz_id, feld, fett, kursiv) VALUES (@id, 'taetigkeit', 1, 0)", ("@id", id));
        Assert.AreEqual($"Format {K(di)}", LadenUndVergleichen(t, db));
        // Anhänger: Tag ganz (Warnungen!)
        Sql(t, "INSERT INTO einsatz_ausruestung (einsatz_id, ausruestung_id) SELECT @id, MIN(id) FROM ausruestung", ("@id", id));
        Assert.AreEqual($"Tag {K(di)}", LadenUndVergleichen(t, db));

        // Auf Donnerstag ziehen: Dienstag UND Donnerstag sind betroffen
        Sql(t, "UPDATE einsatz SET datum = @d WHERE id = @id", ("@d", D(do_)), ("@id", id));
        Assert.AreEqual($"Tag {K(di)}–{K(do_)}", LadenUndVergleichen(t, db));

        // Bereitschaft am Freitag
        Sql(t, "INSERT INTO bereitschaft (datum, mitarbeiter_id) VALUES (@d, @m)", ("@d", D(fr)), ("@m", Testdatenbank.Monteur));
        Assert.AreEqual($"Bereitschaft {K(fr)}", LadenUndVergleichen(t, db));
        // Text am Montag und Format am Donnerstag gleichzeitig
        int id2 = t.Oeffnen().NeuerEinsatz(Montag, Testdatenbank.Monteur, null, null, ("taetigkeit", "zwei"));
        LadenUndVergleichen(t, db);
        Sql(t, "UPDATE einsatz SET hinweis = 'h' WHERE id = @id", ("@id", id2));
        Sql(t, "UPDATE einsatz_format SET fett = 0, kursiv = 1 WHERE einsatz_id = @id", ("@id", id));
        Assert.AreEqual($"Text {K(Montag)}, Format {K(do_)}", LadenUndVergleichen(t, db));

        // Hervorhebung wieder weg, dann Eintrag in eine andere Woche ziehen, zurück, dann ganz löschen
        Sql(t, "DELETE FROM einsatz_format WHERE einsatz_id = @id", ("@id", id));
        Assert.AreEqual($"Format {K(do_)}", LadenUndVergleichen(t, db));
        Sql(t, "UPDATE einsatz SET datum = @d WHERE id = @id", ("@d", D(Montag.AddDays(14))), ("@id", id));
        Assert.AreEqual($"Tag {K(do_)}", LadenUndVergleichen(t, db));
        Sql(t, "UPDATE einsatz SET datum = @d WHERE id = @id", ("@d", D(mi)), ("@id", id));
        LadenUndVergleichen(t, db);
        Sql(t, "DELETE FROM einsatz_ausruestung WHERE einsatz_id = @id", ("@id", id));
        Sql(t, "DELETE FROM einsatz WHERE id = @id", ("@id", id));
        Assert.AreEqual($"Tag {K(mi)}", LadenUndVergleichen(t, db));
        Assert.AreEqual("gemerkt", LadenUndVergleichen(t, db));
    }

    [TestMethod]
    public void Neue_Spalte_in_einsatz_zaehlt_als_ganzer_Tag()
    {
        using var t = new Testdatenbank();
        Sql(t, "ALTER TABLE einsatz ADD test_spalte INT NULL");
        t.Oeffnen().SchemaErgaenzen();   // nächster Start baut die Trigger mit der neuen Spalte
        var db = t.Oeffnen();
        int id = db.NeuerEinsatz(Montag, Testdatenbank.Monteur, null, null, ("taetigkeit", "x"));
        LadenUndVergleichen(t, db);
        Sql(t, "UPDATE einsatz SET test_spalte = 5 WHERE id = @id", ("@id", id));
        Assert.AreEqual($"Tag {K(Montag)}", LadenUndVergleichen(t, db));
        t.Oeffnen().SchemaErgaenzen();   // noch ein Start: keine doppelten Trigger
        Sql(t, "UPDATE einsatz SET taetigkeit = 'y' WHERE id = @id", ("@id", id));
        Assert.AreEqual($"Text {K(Montag)}", LadenUndVergleichen(t, db));
    }

    [TestMethod]
    public void Geaenderte_Grunddaten_laden_alles_neu()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        LadenUndVergleichen(t, db);
        // Ein Name ändert sich (steht in den Einträgen und bei den Personen)
        Sql(t, "UPDATE mitarbeiter SET anzeigename = CONCAT(anzeigename, ' (neu)') WHERE id = @m", ("@m", Testdatenbank.Monteur));
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        Assert.IsTrue(db.WochendatenLaden(Montag).Personen.Any(p => p.Any(x => x.Name.EndsWith(" (neu)"))));
        // Eine Farbe in den Einstellungen
        Sql(t, "UPDATE einstellung SET wert = '#123456' WHERE schluessel = 'farbe_montag'");
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        Assert.AreEqual("#123456", db.WochendatenLaden(Montag).Werte["farbe_montag"]);
    }

    [TestMethod]
    public void Neue_Tabelle_bekommt_beim_naechsten_Start_ihren_Trigger()
    {
        using var t = new Testdatenbank();
        Sql(t, Testdatenbank.SqlServerVorgabe == null
            ? "CREATE TABLE test_neu (id INTEGER PRIMARY KEY, name TEXT)"
            : "CREATE TABLE test_neu (id INT IDENTITY(1,1) PRIMARY KEY, name NVARCHAR(50))");
        t.Oeffnen().SchemaErgaenzen();   // nächster Start
        var db = t.Oeffnen();
        LadenUndVergleichen(t, db);
        Sql(t, "INSERT INTO test_neu (name) VALUES ('x')");
        Assert.AreEqual("voll", db.WochendatenLaden(Montag).Art, "Änderung an der neuen Tabelle zählt als Grunddaten");
    }

    [TestMethod]
    public void Nach_einiger_Zeit_wird_trotzdem_ganz_neu_geladen()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        var vorher = PlanerDatenbank.VollLadenNach;
        try
        {
            PlanerDatenbank.VollLadenNach = TimeSpan.Zero;
            LadenUndVergleichen(t, db);
            Thread.Sleep(20);
            Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        }
        finally { PlanerDatenbank.VollLadenNach = vorher; }
    }

    [TestMethod]
    public void WochenStand_bemerkt_Hervorhebung_und_Grunddaten()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        int id = db.NeuerEinsatz(Montag, Testdatenbank.Monteur, null, null, ("taetigkeit", "x"));
        string s1 = db.WochenStand(Montag, Montag.AddDays(7));
        Sql(t, "INSERT INTO einsatz_format (einsatz_id, feld, fett, kursiv) VALUES (@id, 'ort', 1, 0)", ("@id", id));
        string s2 = db.WochenStand(Montag, Montag.AddDays(7));
        Assert.AreNotEqual(s1, s2, "Hervorhebung");
        Sql(t, "UPDATE org SET farbe_hintergrund = '#ABCDEF' WHERE id = (SELECT MIN(id) FROM org)");
        Assert.AreNotEqual(s2, db.WochenStand(Montag, Montag.AddDays(7)), "Grunddaten");
    }

    // 1.246: eine Woche = ein Lesevorgang = eine Verbindung (Netzlaufwerk: einmal sperren statt 25-mal)
    [TestMethod]
    public void Woche_laden_oeffnet_nur_eine_Verbindung()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        db.WochendatenLaden(Montag.AddDays(-7));   // Spalten usw. schon einmal gelesen
        PlanerDatenbank.AbfragenSeitLetztem();
        var w = db.WochendatenLaden(Montag);
        Assert.AreEqual("voll", w.Art);
        Assert.AreEqual(1L, PlanerDatenbank.AbfragenSeitLetztem(), "alle Abfragen über eine Verbindung");
        Assert.AreEqual(Text(t.Oeffnen().AllesLaden(Montag)), Text(w));
    }

    [TestMethod]
    public void Im_Lesevorgang_wird_nicht_geschrieben_danach_schon()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        using (db.Lesevorgang())
            Assert.ThrowsException<InvalidOperationException>(() => db.NeuerEinsatz(Montag, Testdatenbank.Monteur, null, null, ("taetigkeit", "x")));
        Assert.IsTrue(db.NeuerEinsatz(Montag, Testdatenbank.Monteur, null, null, ("taetigkeit", "x")) > 0);
        // Ohne Lesevorgang (Vorladen im Hintergrund): wieder je Abfrage eine Verbindung
        PlanerDatenbank.AbfragenSeitLetztem();
        using (db.OhneLesevorgang()) db.WochendatenLaden(Montag.AddDays(7));
        Assert.IsTrue(PlanerDatenbank.AbfragenSeitLetztem() > 1);
    }

    [TestMethod]
    public void Messprotokoll_bekommt_Zeiten_je_Abfrage()
    {
        using var t = new Testdatenbank();
        var zeilen = new List<string>();
        PlanerDatenbank.Messprotokoll = zeilen.Add;
        try { t.Oeffnen().WochendatenLaden(Montag); }
        finally { PlanerDatenbank.Messprotokoll = null; }
        Assert.AreEqual(1, zeilen.Count);
        StringAssert.Contains(zeilen[0], "(voll)");
        StringAssert.Contains(zeilen[0], "Einsaetze");
        StringAssert.Contains(zeilen[0], "ein Lesevorgang");
    }

    // 1.423 (Tempo-Prüfung T1): Speichern über Handeln schreibt auch einsatz_verlauf. Das darf NICHT als
    // Grunddaten-Änderung zählen, sonst lädt danach jedes Fenster die ganze Woche neu.
    [TestMethod]
    public void Speichern_ueber_Handeln_laesst_die_Grunddaten_in_Ruhe()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        int id = db.NeuerEinsatz(Montag.AddDays(1), Testdatenbank.Monteur, null, Testdatenbank.Steuerer, ("taetigkeit", "T1"));
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        var andere = t.Oeffnen();   // wie ein Kollege oder ein zweites Fenster
        andere.Handeln(Testdatenbank.Steuerer, h => h.Aendern(id, null, ("taetigkeit", "T1 geändert")));
        Assert.AreEqual($"Text {K(Montag.AddDays(1))}", LadenUndVergleichen(t, db));
    }

    // 1.423 (T3a): Auswahllisten sind gemerkt, kommen nach einer Grunddaten-Änderung aber frisch
    [TestMethod]
    public void Gemerkte_Listen_kommen_nach_Grunddaten_Aenderung_frisch()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        db.WochendatenLaden(Montag);   // Grunddaten-Stand bekannt
        var org = db.LadeOrgAuswahl(true);
        Assert.AreEqual(string.Join(",", org.Select(o => o.Text)), string.Join(",", db.LadeOrgAuswahl(true).Select(o => o.Text)));
        // Ein Kollege benennt eine Org um (reines SQL, der Trigger zählt hoch)
        Sql(t, "UPDATE org SET kuerzel = 'ZZTEST' WHERE id = @id", ("@id", org[0].Id));
        db.WochendatenLaden(Montag);   // der Mehrnutzer-Takt bemerkt den neuen Stand
        Assert.AreEqual("ZZTEST", db.LadeOrgAuswahl(true).First(o => o.Id == org[0].Id).Text);
        // Eigene Änderung über die Planer-Klasse: sofort frisch
        int fz = db.LadeFahrzeugAuswahl()[0].Id;
        var daten = db.LadeFahrzeuge().First(f => f.Id == fz);
        db.FahrzeugSpeichern(daten with { Bezeichnung = "Testwagen 1.423" });
        Assert.AreEqual("Testwagen 1.423", db.LadeFahrzeugAuswahl().First(f => f.Id == fz).Text);
    }

    // 1.444: Rechte werden gemerkt (kein Weg zur Datenbank), eine Rollen-Änderung gilt trotzdem
    [TestMethod]
    public void Rechte_gemerkt_und_nach_Rollen_Aenderung_frisch()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        db.WochendatenLaden(Montag);   // Grunddaten-Stand bekannt
        int monteur = Testdatenbank.Monteur;
        Assert.IsFalse(db.HatRechtHier(monteur, "urlaub", adminUeberall: false));
        PlanerDatenbank.AbfragenSeitLetztem();
        Assert.IsFalse(db.HatRechtHier(monteur, "urlaub", adminUeberall: false));
        Assert.AreEqual(0L, PlanerDatenbank.AbfragenSeitLetztem(), "zweites Mal aus dem Gemerkten");
        // Eigene Änderung (Grunddaten): sofort frisch
        int rolle = Convert.ToInt32(t.Wert("SELECT MIN(rolle_id) FROM rolle_recht WHERE recht_code = 'urlaub'"));
        db.RolleHinzufuegen(monteur, rolle, null, null, "Test 1.444");
        Assert.IsTrue(db.HatRechtHier(monteur, "urlaub", adminUeberall: false));
        Assert.IsTrue(db.HatRecht(monteur, "urlaub"));
        // Ein Kollege nimmt die Rolle wieder weg (reines SQL, der Trigger zählt hoch)
        Sql(t, "DELETE FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND bemerkung = 'Test 1.444'", ("@m", monteur));
        db.WochendatenLaden(Montag);   // der Mehrnutzer-Takt bemerkt den neuen Stand
        Assert.IsFalse(db.HatRechtHier(monteur, "urlaub", adminUeberall: false));
        Assert.IsFalse(db.HatRecht(monteur, "urlaub"));
    }

    // 1.444: Berechtigungswarnungen gleichzeitig geholt = dasselbe wie nacheinander
    [TestMethod]
    public void Berechtigungswarnungen_gleichzeitig_wie_nacheinander()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        static string Text(Dictionary<int, List<string>> d) =>
            string.Join("|", d.OrderBy(x => x.Key).Select(x => x.Key + ":" + string.Join(";", x.Value)));
        var von = Montag.AddDays(-60);
        var bis = Montag.AddDays(60);
        string nacheinander = Text(db.LadeBerechtigungswarnungen(von, bis));
        PlanerDatenbank.ParallelAuchBeiSqlite = true;
        try { Assert.AreEqual(nacheinander, Text(db.LadeBerechtigungswarnungen(von, bis))); }
        finally { PlanerDatenbank.ParallelAuchBeiSqlite = false; }
    }

    // 1.423 (T3b): Personen der Woche in einer Abfrage = dasselbe wie je Tag einzeln
    [TestMethod]
    public void Personen_der_Woche_wie_je_Tag()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        var tage = Enumerable.Range(0, 7).Select(i => Montag.AddDays(i)).ToList();
        var woche = db.LadePersonenTage(tage);
        for (int i = 0; i < 7; i++)
            CollectionAssert.AreEqual(db.LadePersonen(tage[i]), woche[i], $"Tag {i}");
        Assert.IsTrue(woche[0].Count > 0);
    }

    // 1.423 (T2): Alle Fenster eines Programms teilen sich das Gemerkte, getrennt je Abteilung
    [TestMethod]
    public void Zweites_Fenster_nimmt_das_Gemerkte_des_ersten()
    {
        using var t = new Testdatenbank();
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");   // vorher: neue Abteilung = Grunddaten geändert
        var fenster1 = t.Oeffnen();
        Assert.AreEqual("voll", LadenUndVergleichen(t, fenster1));
        var fenster2 = t.Oeffnen();
        Assert.AreEqual("gemerkt", LadenUndVergleichen(t, fenster2), "zweites Fenster liest nicht alles noch einmal");

        // Andere Abteilung: eigenes Gemerktes, und zurück wieder das alte
        fenster2.AbteilungWechseln(b);
        Assert.AreEqual("voll", fenster2.WochendatenLaden(Montag).Art);
        Assert.AreEqual("gemerkt", LadenUndVergleichen(t, fenster1), "Fenster 1 zeigt weiter seine Abteilung");
        fenster2.AbteilungWechseln(fenster1.AbteilungId);
        Assert.AreEqual("gemerkt", fenster2.WochendatenLaden(Montag).Art);
    }

    // 1.423 (T3c): SQL Server lädt die Teile einer Woche gleichzeitig. Hier mit SQLite erzwungen:
    // das Ergebnis muss genau dasselbe sein wie nacheinander geladen, auch beim Nachladen einzelner Tage.
    [TestMethod]
    public void Gleichzeitig_laden_gibt_dasselbe_Ergebnis()
    {
        PlanerDatenbank.ParallelAuchBeiSqlite = true;
        try
        {
            using var t = new Testdatenbank();
            var db = t.Oeffnen();
            Assert.AreEqual("voll", LadenUndVergleichen(t, db));
            int id = t.Oeffnen().NeuerEinsatz(Montag.AddDays(2), Testdatenbank.Monteur, null, Testdatenbank.Steuerer, ("taetigkeit", "parallel"));
            Assert.AreEqual($"Tag {K(Montag.AddDays(2))}", LadenUndVergleichen(t, db));
            using (db.Lesevorgang()) db.WochendatenLaden(Montag.AddDays(7));   // im Lesevorgang: der bleibt danach nutzbar
        }
        finally { PlanerDatenbank.ParallelAuchBeiSqlite = false; }
    }

    // 1.423 (T5): mehrere Wochen auf einmal vorladen = genau dasselbe wie jede Woche einzeln
    [TestMethod]
    public void Mehrere_Wochen_vorladen_wie_einzeln()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        foreach (var start in new[] { new DateOnly(2026, 11, 2), Montag.AddDays(-14) })
        {
            var montage = Enumerable.Range(0, 5).Select(i => start.AddDays(7 * i)).ToList();
            db.WochenVorladen(montage);
            foreach (var m in montage)
            {
                var gemerkt = db.WochendatenLaden(m);
                Assert.AreEqual("gemerkt", gemerkt.Art, $"Woche {m} kommt aus dem Vorladen");
                Assert.AreEqual(Text(t.Oeffnen().AllesLaden(m)), Text(gemerkt), $"Woche {m}: anderes Ergebnis als einzeln geladen");
            }
        }
    }

    // =================================================================
    //  1.605 (zweite Tempo-Prüfung N1-N3)
    // =================================================================
    private static long Grunddatenstand(Testdatenbank t) => Convert.ToInt64(t.Wert("SELECT zaehler FROM grunddaten_stand WHERE id = 1"));

    // N1: Jeder Weg, der einen Urlaubsantrag schreibt, zeigt bei Kollegen den neuen Stand, ohne alle Grunddaten neu zu laden
    [TestMethod]
    public void Urlaubsantraege_aendern_die_Woche_ohne_Grunddaten()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        var kollege = t.Oeffnen();
        int m = Testdatenbank.Monteur, st = Testdatenbank.Steuerer;
        Assert.AreEqual("voll", LadenUndVergleichen(t, db));
        long gd = Grunddatenstand(t);

        void Pruefen(string schritt)
        {
            string art = LadenUndVergleichen(t, db);
            Assert.AreNotEqual("voll", art, $"{schritt}: Woche wurde ganz neu geladen");
            Assert.AreEqual(gd, Grunddatenstand(t), $"{schritt}: Grunddaten-Zähler gestiegen");
        }

        int a = kollege.UrlaubBeantragen(m, null, new List<DateOnly> { Montag.AddDays(1), Montag.AddDays(2) }, m);
        Pruefen("beantragen");
        var e = kollege.UrlaubEntscheiden(a, true, st);
        Pruefen("genehmigen");
        kollege.UrlaubEntscheidungZuruecknehmen(e);
        Pruefen("Entscheidung zurücknehmen");
        var teil = kollege.UrlaubsantragTeilen(a, new List<DateOnly> { Montag.AddDays(2) });
        Pruefen("teilen");
        kollege.UrlaubsantragZusammenfuehren(teil);
        Pruefen("zusammenführen");
        kollege.UrlaubsantragAendern(a, m, null, new List<DateOnly> { Montag.AddDays(2), Montag.AddDays(3) }, m);
        Pruefen("ändern");
        e = kollege.UrlaubEntscheiden(a, false, st);
        Pruefen("ablehnen");
        kollege.UrlaubEntscheidungZuruecknehmen(e);
        Pruefen("Ablehnung zurücknehmen");
        var weg = kollege.UrlaubsantragZurueckziehen(a);
        Pruefen("zurückziehen");
        kollege.UrlaubsantragWiederherstellen(weg);
        Pruefen("wiederherstellen");
        int a2 = Convert.ToInt32(t.Wert("SELECT MAX(id) FROM urlaubsantrag"));
        kollege.UrlaubsantragEntfernen(a2);
        Pruefen("entfernen");
        // Nur der Status geändert (reines SQL, wie ein künftiger Weg): der Trigger meldet die Tage trotzdem
        int a3 = kollege.UrlaubBeantragen(m, null, new List<DateOnly> { Montag.AddDays(4) }, m);
        Pruefen("beantragen 2");
        t.Sql("UPDATE urlaubsantrag SET status = 'genehmigt' WHERE id = @a", ("@a", a3));
        Pruefen("Status per SQL");
    }

    // N1: Serien, Wochen-Automatik und Verteilung zählen nicht als Grunddaten; andere Tabellen weiter
    [TestMethod]
    public void Serien_Automatik_Verteilung_zaehlen_nicht_als_Grunddaten()
    {
        using var t = new Testdatenbank();
        foreach (var tabelle in new[] { "serientermin", "urlaubsantrag", "wochen_automatik", "verteilung_konto", "verteilung_mitglied", "verteilung_regel" })
        {
            string katalog = t.SqlServerVerbindung != null ? "sys.triggers WHERE" : "sqlite_master WHERE type = 'trigger' AND";
            long n = Convert.ToInt64(t.Wert($"SELECT COUNT(*) FROM {katalog} name LIKE 'trg_gd_{tabelle}%'"));
            Assert.AreEqual(0L, n, $"{tabelle} hat noch einen Grunddaten-Trigger");
        }
        long gd = Grunddatenstand(t);
        t.Sql("UPDATE serientermin SET art = art");
        Assert.AreEqual(gd, Grunddatenstand(t), "Serie");
        t.Sql("UPDATE org SET kuerzel = kuerzel WHERE id = (SELECT MIN(id) FROM org)");
        Assert.AreEqual(gd + 1, Grunddatenstand(t), "Org zählt weiter");
    }

    // N2: Der Staffelstab der Excel-Lese-Kopie zählt nicht, jede andere Einstellung schon
    [TestMethod]
    public void Staffelstab_der_Lesekopie_zaehlt_nicht_als_Grunddaten()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        long gd = Grunddatenstand(t);
        db.EinstellungenSpeichern(new[] { ("excel_uebergang_1_lesekopie_sperre_1", (string?)"PC/ich|2026-12-17T22:00:00Z") });   // neu
        db.EinstellungenSpeichern(new[] { ("excel_uebergang_1_lesekopie_sperre_1", (string?)"PC/ich|2026-12-17T22:05:00Z") });   // ändern
        t.Sql("DELETE FROM einstellung WHERE schluessel = 'excel_uebergang_1_lesekopie_sperre_1'");
        Assert.AreEqual(gd, Grunddatenstand(t), "Staffelstab");
        db.EinstellungenSpeichern(new[] { ("excel_uebergang_1_lesekopie_auto_1", (string?)"ja") });
        Assert.AreEqual(gd + 1, Grunddatenstand(t), "andere Einstellung zählt weiter");
        // Zweiter Start: nichts doppelt, Trigger bleiben
        t.Oeffnen().SchemaErgaenzen();
        db.EinstellungenSpeichern(new[] { ("excel_uebergang_1_lesekopie_auto_1", (string?)"nein") });
        Assert.AreEqual(gd + 2, Grunddatenstand(t), "nach zweitem Start");
    }

    // N3: Die Zahl offener Urlaubsanträge teilen sich alle Fenster
    [TestMethod]
    public void Offene_Urlaubsantraege_gelten_fuer_alle_Fenster()
    {
        using var t = new Testdatenbank();
        var eins = t.Oeffnen();
        var zwei = t.Oeffnen();
        int vorher = eins.OffeneUrlaubsantraege();
        PlanerDatenbank.AbfragenSeitLetztem();
        Assert.AreEqual(vorher, zwei.OffeneUrlaubsantraege(TimeSpan.FromSeconds(50)));
        Assert.AreEqual(0L, PlanerDatenbank.AbfragenSeitLetztem(), "zweites Fenster nimmt das Gezählte");
        eins.UrlaubBeantragen(Testdatenbank.Monteur, null, new List<DateOnly> { Montag.AddDays(5) }, Testdatenbank.Monteur);
        Assert.AreEqual(vorher, zwei.OffeneUrlaubsantraege(TimeSpan.FromSeconds(50)), "noch das Gemerkte");
        Assert.AreEqual(vorher + 1, zwei.OffeneUrlaubsantraege(), "frisch gezählt");
        Assert.AreEqual(vorher + 1, eins.OffeneUrlaubsantraege(TimeSpan.FromSeconds(50)), "frisches Ergebnis gilt für alle");
    }
}
