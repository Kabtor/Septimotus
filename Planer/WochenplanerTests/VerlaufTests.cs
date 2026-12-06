// 1.289: Änderungsverlauf je Eintrag (PlanerDatenbank.Verlauf.cs) und Abteilung komplett löschen
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class VerlaufTests
{
    private static readonly DateOnly Tag = new(2027, 2, 4);
    private static int Ich => Testdatenbank.Steuerer;

    [TestMethod]
    public void Aenderungen_und_Rueckgaengig_stehen_im_Verlauf()
    {
        using var t = new Testdatenbank();
        int id = t.Db.Handeln(Ich, h => h.Neu(Tag, Testdatenbank.Monteur, null, ("taetigkeit", "Zähler tauschen"))).NeueId!.Value;
        var aendern = t.Db.Handeln(Ich, h => h.Aendern(id, null, ("taetigkeit", "Kabel legen"), ("ort", "Nordhafen")));
        t.Db.ZustaendeSetzen(aendern.Rueckgaengig, Ich);   // Strg + Z
        var verlauf = t.Db.LadeVerlauf(id, true);
        Assert.AreEqual("Eintrag angelegt", verlauf[0].Feld);
        Assert.IsTrue(verlauf.Any(x => x.Feld == "Tätigkeit" && x.Alt == "Zähler tauschen" && x.Neu == "Kabel legen"));
        Assert.IsTrue(verlauf.Any(x => x.Feld == "Ort" && x.Alt == null && x.Neu == "Nordhafen"));
        Assert.IsTrue(verlauf.Any(x => x.Feld == "Tätigkeit" && x.Alt == "Kabel legen" && x.Neu == "Zähler tauschen"), "Strg + Z steht auch drin");
        Assert.IsTrue(verlauf.All(x => x.Wer.Length > 0 && x.Wer != "unbekannt"));

        t.Db.Handeln(Ich, h => h.Loeschen(id, null));
        Assert.AreEqual("Eintrag gelöscht", t.Db.LadeVerlauf(id, true).Last().Feld, "Verlauf bleibt nach dem Löschen");
    }

    [TestMethod]
    public void Ganze_Abteilung_loeschen_nur_mit_richtigem_Namen_und_mit_Sicherung()
    {
        using var t = new Testdatenbank();
        int b = t.Db.AbteilungAnlegen("Test B", "Ort B");
        var dort = t.Oeffnen();
        dort.AbteilungWechseln(b);
        int standort = dort.LadePlangruppen().Single(g => g.StandortId != null).StandortId!.Value;
        t.Sql("INSERT INTO mitarbeiter (anzeigename, qs_nummer) VALUES ('Fremd F.', 'F1')");
        int fremd = dort.LadeMitarbeiterStamm().Single(m => m.Anzeigename == "Fremd F.").Id;
        t.Sql("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id, prioritaet) VALUES (@m, @s, 9)", ("@m", fremd), ("@s", standort));
        t.Sql("INSERT INTO fahrzeug (bezeichnung, standort_id) VALUES ('B-Bühne 1', @s)", ("@s", standort));
        dort.Handeln(fremd, h => h.Neu(Tag, fremd, null, ("taetigkeit", "drüben")));
        int eigeneVorher = t.Db.LadeEinsaetze(Tag, Tag).Count;

        Assert.ThrowsException<InvalidOperationException>(() => t.Db.AbteilungLoeschen(b), "nicht leer");
        Assert.ThrowsException<InvalidOperationException>(() => t.Db.AbteilungKomplettLoeschen(b, "Test", Ich), "Name falsch");
        Assert.IsTrue(t.Db.LadeAbteilungen().Any(a => a.Id == b));

        var ergebnis = t.Db.AbteilungKomplettLoeschen(b, "Test B", Ich);
        Assert.IsFalse(t.Db.LadeAbteilungen().Any(a => a.Id == b));
        Assert.IsTrue(File.Exists(ergebnis.Sicherung));
        StringAssert.Contains(File.ReadAllText(ergebnis.Sicherung), "drüben");
        Assert.IsFalse(t.Db.LadeFahrzeugAuswahl().Any(f => f.Text.Contains("B-Bühne")));
        Assert.AreEqual(eigeneVorher, t.Db.LadeEinsaetze(Tag, Tag).Count, "eigene Abteilung unverändert");
        Assert.IsNotNull(t.Wert("SELECT gueltig_bis FROM mitarbeiter WHERE id = @m", ("@m", fremd)), "wer nirgends mehr hingehört, tritt aus");
        try { File.Delete(ergebnis.Sicherung); if (ergebnis.DatenbankKopie != null) File.Delete(ergebnis.DatenbankKopie); } catch { }
    }
}
