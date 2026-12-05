// Eine Bedienhandlung = eine Transaktion, Rückgängig als "zurück auf Stand X"
// (Daten/PlanerDatenbank.Handlung.cs, Prüfbericht K1, H1, H4, M4)
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class HandlungTests
{
    private static Testdatenbank _t = null!;
    private static readonly DateOnly Tag = new(2027, 2, 4);
    private static int Ich => Testdatenbank.Steuerer;

    [ClassInitialize] public static void Start(TestContext _) => _t = new Testdatenbank();
    [ClassCleanup] public static void Ende() => _t.Dispose();

    private static Einsatz? Lesen(int id) => _t.Db.LadeEinsaetze(Tag, Tag).SingleOrDefault(e => e.Id == id);
    private static int Neu(string text) => _t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("taetigkeit", text))).NeueId!.Value;

    [TestMethod]
    public void Jede_Aenderung_bekommt_eine_hoehere_Versionsnummer()
    {
        int id = Neu("v");
        long v1 = Lesen(id)!.Version!.Value;
        _t.Db.Handeln(Ich, h => h.Aendern(id, v1, ("ort", "A")));
        long v2 = Lesen(id)!.Version!.Value;
        _t.Db.Handeln(Ich, h => h.Format(id, v2, "taetigkeit", new Hervorhebung(true, false, null, null)));
        long v3 = Lesen(id)!.Version!.Value;
        Assert.IsTrue(v1 < v2 && v2 < v3, $"{v1} < {v2} < {v3}");
    }

    [TestMethod]
    public void Loeschen_mit_altem_Stand_wird_abgelehnt()
    {
        int id = Neu("B ändert gleich");
        long alt = Lesen(id)!.Version!.Value;
        _t.Oeffnen().Handeln(Testdatenbank.Monteur, h => h.Aendern(id, alt, ("ort", "von B")));   // B ändert
        var ergebnis = _t.Db.Handeln(Ich, h => h.Loeschen(id, alt));                         // A löscht mit altem Stand
        Assert.AreEqual(Speicherergebnis.Veraltet, ergebnis.Ergebnis);
        Assert.AreEqual("von B", Lesen(id)!.Ort, "Änderung von B ist noch da");
    }

    [TestMethod]
    public void Handlung_mit_veraltetem_Eintrag_aendert_gar_nichts()
    {
        // A leert zwei Einträge auf einmal; einer davon wurde inzwischen von B geändert
        int x = Neu("x"), y = Neu("y");
        long vx = Lesen(x)!.Version!.Value, vy = Lesen(y)!.Version!.Value;
        _t.Oeffnen().Handeln(Testdatenbank.Monteur, h => h.Aendern(y, vy, ("ort", "von B")));
        var ergebnis = _t.Db.Handeln(Ich, h =>
        {
            h.Aendern(x, vx, ("taetigkeit", null)); h.LeerEntfernen(x);
            h.Aendern(y, vy, ("taetigkeit", null)); h.LeerEntfernen(y);
        });
        Assert.AreEqual(Speicherergebnis.Veraltet, ergebnis.Ergebnis);
        Assert.AreEqual("x", Lesen(x)?.Taetigkeit, "x ist NICHT halb geleert (alles oder nichts)");
    }

    [TestMethod]
    public void Rueckgaengig_und_Wiederholen_ueber_Zustaende()
    {
        int id = Neu("Original");
        long v = Lesen(id)!.Version!.Value;
        var leeren = _t.Db.Handeln(Ich, h => { h.Aendern(id, v, ("taetigkeit", null)); h.LeerEntfernen(id); });
        Assert.IsNull(Lesen(id), "leer geworden und entfernt");

        var zurueck = _t.Db.ZustaendeSetzen(leeren.Rueckgaengig, Ich);             // Strg + Z
        Assert.IsTrue(zurueck.Gespeichert);
        Assert.AreEqual("Original", Lesen(id)?.Taetigkeit);
        Assert.IsTrue(Lesen(id)!.Version > v, "zurückgeholt mit neuer Versionsnummer");

        var vor = _t.Db.ZustaendeSetzen(zurueck.Rueckgaengig, Ich);                // Strg + Y
        Assert.IsTrue(vor.Gespeichert);
        Assert.IsNull(Lesen(id));
    }

    [TestMethod]
    public void Rueckgaengig_ueberschreibt_keine_fremde_Aenderung()
    {
        int id = Neu("A");
        long v = Lesen(id)!.Version!.Value;
        var aendern = _t.Db.Handeln(Ich, h => h.Aendern(id, v, ("ort", "von A")));
        long nachA = Lesen(id)!.Version!.Value;
        _t.Oeffnen().Handeln(Testdatenbank.Monteur, h => h.Aendern(id, nachA, ("hinweis", "von B")));
        var zurueck = _t.Db.ZustaendeSetzen(aendern.Rueckgaengig, Ich);
        Assert.AreEqual(Speicherergebnis.Veraltet, zurueck.Ergebnis);
        Assert.AreEqual("von B", Lesen(id)!.Hinweis);
        Assert.AreEqual("von A", Lesen(id)!.Ort);
    }

    [TestMethod]
    public void Mehrmals_Rueckgaengig_am_selben_Eintrag_und_wiederholen()
    {
        // 1.209: Neu, dann Fahrzeug/Ort ändern, dann zweimal Strg + Z -> beim zweiten kam "jemand anderes hat geändert"
        var gleich = new Dictionary<(int Id, long Version), long>();
        var neu = _t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("taetigkeit", "aus dem Pool")));
        int id = neu.NeueId!.Value;
        var ort = _t.Db.Handeln(Ich, h => h.Aendern(id, Lesen(id)!.Version, ("ort", "Nordhafen")));
        var hinweis = _t.Db.Handeln(Ich, h => h.Aendern(id, Lesen(id)!.Version, ("hinweis", "mit Kran")));

        var z3 = _t.Db.ZustaendeSetzen(hinweis.Rueckgaengig, Ich, gleich);
        Assert.IsTrue(z3.Gespeichert);
        var z2 = _t.Db.ZustaendeSetzen(ort.Rueckgaengig, Ich, gleich);
        Assert.IsTrue(z2.Gespeichert, "zweites Strg + Z am selben Eintrag");
        Assert.IsNull(Lesen(id)!.Ort);
        var z1 = _t.Db.ZustaendeSetzen(neu.Rueckgaengig, Ich, gleich);
        Assert.IsTrue(z1.Gespeichert, "drittes Strg + Z löscht den neuen Eintrag");
        Assert.IsNull(Lesen(id));

        // Strg + Y dreimal
        Assert.IsTrue(_t.Db.ZustaendeSetzen(z1.Rueckgaengig, Ich, gleich).Gespeichert);
        Assert.IsTrue(_t.Db.ZustaendeSetzen(z2.Rueckgaengig, Ich, gleich).Gespeichert);
        Assert.IsTrue(_t.Db.ZustaendeSetzen(z3.Rueckgaengig, Ich, gleich).Gespeichert);
        Assert.AreEqual("mit Kran", Lesen(id)!.Hinweis);
        Assert.AreEqual("Nordhafen", Lesen(id)!.Ort);

        // Ändert danach jemand anderes, lehnt Strg + Z weiter ab
        _t.Oeffnen().Handeln(Testdatenbank.Monteur, h => h.Aendern(id, Lesen(id)!.Version, ("zeit", "7:00")));
        Assert.AreEqual(Speicherergebnis.Veraltet, _t.Db.ZustaendeSetzen(hinweis.Rueckgaengig, Ich, gleich).Ergebnis);
    }

    [TestMethod]
    public void Rueckgaengig_nach_Neu_loescht_den_Eintrag_wieder()
    {
        var neu = _t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("taetigkeit", "neu")));
        _t.Db.ZustaendeSetzen(neu.Rueckgaengig, Ich);
        Assert.IsNull(Lesen(neu.NeueId!.Value));
    }

    [TestMethod]
    public void Wochenstand_aendert_sich_bei_jeder_Aenderung_auch_bei_Bereitschaft()
    {
        var mo = Datumshilfe.Montag(Tag);
        string s0 = _t.Db.WochenStand(mo, mo.AddDays(7));
        int id = Neu("Stand");
        string s1 = _t.Db.WochenStand(mo, mo.AddDays(7));
        _t.Db.Handeln(Ich, h => h.Aendern(id, null, ("ort", "neu")));
        string s2 = _t.Db.WochenStand(mo, mo.AddDays(7));
        _t.Db.BereitschaftUmschalten(Tag, Testdatenbank.Monteur, Ich);
        string s3 = _t.Db.WochenStand(mo, mo.AddDays(7));
        Assert.AreEqual(4, new[] { s0, s1, s2, s3 }.Distinct().Count(), string.Join(" / ", s0, s1, s2, s3));
    }

    [TestMethod]
    public void Verschieben_mit_Rueckgaengig()
    {
        int id = Neu("wandert");
        long v = Lesen(id)!.Version!.Value;
        var weg = _t.Db.Handeln(Ich, h => h.Verschieben(id, v, Tag.AddDays(1), Testdatenbank.Monteur, null));
        Assert.IsNull(Lesen(id));
        _t.Db.ZustaendeSetzen(weg.Rueckgaengig, Ich);
        Assert.AreEqual("wandert", Lesen(id)?.Taetigkeit);
    }

    [TestMethod]
    public void AV_Eintrag_bleibt_beim_Verschieben_AV_der_neuen_Person()
    {
        // 1.293: AV-Eintrag (AV = die Person selbst) zu einer anderen Person ziehen
        int id = _t.Db.Handeln(Ich, h => h.Neu(Tag, Ich, null, ("av_mitarbeiter_id", Ich), ("taetigkeit", "AV-Arbeit"))).NeueId!.Value;
        int team = _t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("av_mitarbeiter_id", Ich), ("taetigkeit", "Mitarbeit"))).NeueId!.Value;
        _t.Db.Handeln(Ich, h => h.Verschieben(id, Lesen(id)!.Version, Tag, Testdatenbank.Monteur, null));
        Assert.AreEqual(Testdatenbank.Monteur, Lesen(id)!.AvMitarbeiterId, "AV zeigt auf die neue Person");
        Assert.AreEqual(Ich, Lesen(team)!.AvMitarbeiterId, "fremde Zuteilung fasst die Datenbank nicht an (macht das Ziehen im Plan)");
    }

    [TestMethod]
    public void Zu_langer_Text_wird_mit_klarer_Meldung_abgelehnt_Pruefbericht_N5()
    {
        var fehler = Assert.ThrowsException<InvalidOperationException>(() =>
            _t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("ort", new string('x', 201)))));
        StringAssert.Contains(fehler.Message, "Ort");
    }
}
