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
}
