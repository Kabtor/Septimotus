// Eintragen, Ändern, Löschen, Rückgängig (Daten/PlanerDatenbank.Schreiben.cs).
// Diese Tests sichern das Verhalten, das beim Umbau auf die Versionsspalte
// (Schritt 3 des Prüfberichts) gleich bleiben muss.
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class SchreibenTests
{
    private static Testdatenbank _t = null!;
    private static readonly DateOnly Tag = new(2027, 2, 3);   // ein Mittwoch ohne Feiertag

    [ClassInitialize] public static void Start(TestContext _) => _t = new Testdatenbank();
    [ClassCleanup] public static void Ende() => _t.Dispose();

    private static Einsatz Lesen(int id) => _t.Db.LadeEinsaetze(Tag, Tag).Single(e => e.Id == id);

    [TestMethod]
    public void Neu_aendern_loeschen_und_zurueckholen()
    {
        var db = _t.Db;
        int id = db.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, Testdatenbank.Steuerer, ("taetigkeit", "Test ' \"Anführung\" ü"));
        Assert.AreEqual("Test ' \"Anführung\" ü", Lesen(id).Taetigkeit);

        Assert.AreEqual(Speicherergebnis.Gespeichert, db.AendereFelder(id, Lesen(id).Version, Testdatenbank.Steuerer, ("ort", "Nordhafen")));
        Assert.AreEqual("Nordhafen", Lesen(id).Ort);

        var sicherung = db.Sichern(id)!;
        db.Loeschen(id);
        Assert.IsFalse(db.LadeEinsaetze(Tag, Tag).Any(e => e.Id == id), "gelöscht");

        db.Wiederherstellen(sicherung);   // Strg + Z
        Assert.AreEqual("Nordhafen", Lesen(id).Ort, "mit gleicher Id und gleichem Inhalt zurück");
    }

    [TestMethod]
    public void Zwei_Steuerer_aendern_gleichzeitig_der_zweite_bekommt_Veraltet()
    {
        var a = _t.Db;
        var b = _t.Oeffnen();
        int id = a.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, Testdatenbank.Steuerer, ("taetigkeit", "Ausgangsstand"));
        long? geladen = Lesen(id).Version;   // beide haben denselben Stand auf dem Bildschirm

        Assert.AreEqual(Speicherergebnis.Gespeichert, a.AendereFelder(id, geladen, Testdatenbank.Steuerer, ("taetigkeit", "von A")));
        Assert.AreEqual(Speicherergebnis.Veraltet, b.AendereFelder(id, geladen, Testdatenbank.Monteur, ("taetigkeit", "von B")));
        Assert.AreEqual("von A", Lesen(id).Taetigkeit, "B hat A nicht überschrieben");
    }

    [TestMethod]
    public void Aendern_eines_geloeschten_Eintrags_meldet_Fehlt()
    {
        int id = _t.Db.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, null, ("taetigkeit", "weg"));
        _t.Db.Loeschen(id);
        Assert.AreEqual(Speicherergebnis.Fehlt, _t.Db.AendereFelder(id, null, null, ("taetigkeit", "x")));
    }

    [TestMethod]
    public void Neuer_Eintrag_kommt_ans_Ende_des_Tages()
    {
        int a = _t.Db.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, null, ("taetigkeit", "erster"));
        int b = _t.Db.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, null, ("taetigkeit", "zweiter"));
        Assert.IsTrue(Lesen(b).Reihenfolge > Lesen(a).Reihenfolge);
    }

    [TestMethod]
    public void Unbekannte_Spalte_wird_abgelehnt()
    {
        // Schutz gegen SQL-Einschleusung: nur bekannte Spaltennamen
        Assert.ThrowsException<ArgumentException>(() =>
            _t.Db.NeuerEinsatz(Tag, Testdatenbank.Monteur, null, null, ("taetigkeit; DROP TABLE einsatz", "x")));
    }

    [TestMethod]
    public void Eintrag_gehoert_zu_Person_oder_Standort()
    {
        Assert.ThrowsException<ArgumentException>(() => _t.Db.NeuerEinsatz(Tag, null, null, null));
    }
}
