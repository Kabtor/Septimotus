// Tests zum Bericht Bedienbarkeit (1.723): Hilfe-Fenster (F1) und lesbare Erledigt-Zeichen.
using Wochenplaner.Erweiterungen;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class BedienbarkeitTests
{
    [TestCleanup]
    public void Aufraeumen() => Hilfe.Leeren();

    [TestMethod]
    public void Hilfe_zur_Spalte_zeigt_erst_die_Spalte_dann_Plugin_dann_alle()
    {
        Hilfe.ZeileHinzufuegen("Test", "Erledigt", "Doppelklick", "Aufmaß");
        var zeilen = Hilfe.ZurSpalte("Erledigt");
        Assert.AreEqual("Erledigt", zeilen[0].Wo);
        Assert.IsTrue(zeilen.Any(z => z.Plugin == "Test" && z.Wirkung == "Aufmaß"));
        Assert.AreEqual("*", zeilen[^1].Wo);
        Assert.IsFalse(Hilfe.ZurSpalte("Ort").Any(z => z.Plugin == "Test"));
    }

    [TestMethod]
    public void Hilfe_Suche_braucht_alle_Woerter_gross_klein_egal()
    {
        var z = new HilfeZeile("Plan", "Strg + H", "heute");
        Assert.IsTrue(Hilfe.Passt(z, "plan HEUTE"));
        Assert.IsFalse(Hilfe.Passt(z, "plan morgen"));
        Assert.IsTrue(Hilfe.Passt(z, "  "));
    }

    [TestMethod]
    public void Hilfe_alle_Tasten_enthaelt_F1_und_Plugin_Zeilen()
    {
        Hilfe.ZeileHinzufuegen("Test", "Auftragspool", "Rechtsklick", "Zuweisen");
        var alle = Hilfe.AlleTasten(f => f);
        Assert.IsTrue(alle.Any(z => z.Bedienung == "F1"));
        Assert.IsTrue(alle.Any(z => z.Wo == "Auftragspool" && z.Plugin == "Test"));
        Assert.IsTrue(alle.Any(z => z.Wo == "Spalte Zeit"));
    }

    [TestMethod]
    public void Hilfe_Programmseiten_haben_Spalten_Tasten_und_Kasten_fuer_F1()
    {
        Hilfe.ZeileHinzufuegen("Test", "Erledigt", "Doppelklick", "Aufmaß <öffnen>");
        string html = Hilfe.ProgrammHtml(new[] { "Name", "Zeit", "Erledigt" }, f => f == "Zeit" ? "Uhrzeit" : f);
        StringAssert.Contains(html, "<h2 id=\"prog-spalten\">");
        StringAssert.Contains(html, "<h3 id=\"prog-spalte-Zeit\">Uhrzeit</h3>");
        StringAssert.Contains(html, "<h2 id=\"prog-tasten\">");
        StringAssert.Contains(html, "Aufmaß &lt;öffnen&gt;");                 // Text der Plugins wird maskiert
        StringAssert.Contains(html, "id=\"hilfe-programm\"");
        StringAssert.Contains(html, "spalte:Zeit");                            // Kasten für F1 in der Spalte Zeit
        Assert.IsTrue(html.IndexOf("prog-spalte-Name") < html.IndexOf("prog-spalte-Zeit"));   // Reihenfolge wie im Plan
    }

    [TestMethod]
    public void Hilfe_Zeile_mit_Kapitel_und_Erklaersatz_der_Spalte()
    {
        try
        {
            Hilfe.ZeileHinzufuegen("Test", "Org", "Doppelklick auf „X“", "etwas anmelden", "#kap-x");
            string html = Hilfe.ProgrammHtml(new[] { "Org", "Zeit" }, f => f);
            StringAssert.Contains(html, "class=\"kapitel-link\" href=\"#kap-x\"");   // Link ins Handbuch, ohne doppeltes #
            StringAssert.Contains(html, "\"kap-x\"");                                 // auch im Kasten für F1
            StringAssert.Contains(html, "<p class=\"spalte-erkl\"><i>Von wann bis wann");  // eingebauter Erklärsatz

            Hilfe.SpalteErklaeren("Zeit", "Eigener Satz <b>");
            Hilfe.SpalteErklaeren("Org", "");
            html = Hilfe.ProgrammHtml(new[] { "Org", "Zeit" }, f => f);
            StringAssert.Contains(html, "<i>Eigener Satz &lt;b&gt;</i>");              // Satz des Plugins, maskiert
            Assert.IsNull(Hilfe.Erklaerung("Org"));                                   // leer = ausgeblendet
        }
        finally { Hilfe.Leeren(); }
    }

    [TestMethod]
    public void Hilfe_Seite_nimmt_Stil_und_Titel_aus_dem_Buch()
    {
        string vorlage = "<style>/*FARBEN*/ /*BUCH_STIL*/</style><title>__TITEL__</title><b __PDF__>pdf</b><div><!--BUCH--><!--PROGRAMM--></div>";
        string buch = "<meta name=\"hilfe-titel\" content=\"Mein Handbuch\"><style>.buch h2{color:red}</style><h2 id=\"k1\">Kapitel __TITEL__</h2>";
        string seite = Hilfe.SeiteBauen(vorlage, buch, "<h1 id=\"prog\">P</h1>", "--a:1;", mitPdf: false, titelVorgabe: "X");
        StringAssert.Contains(seite, "<title>Mein Handbuch</title>");
        StringAssert.Contains(seite, ".buch h2{color:red}");
        StringAssert.Contains(seite, "Kapitel __TITEL__");                     // Text im Buch bleibt, wie er ist
        StringAssert.Contains(seite, "<b hidden>");
        Assert.AreEqual(1, System.Text.RegularExpressions.Regex.Matches(seite, "<style>").Count);
        // Ohne Buch: Titel aus der Vorgabe, nur die Programmseiten
        seite = Hilfe.SeiteBauen(vorlage, null, "<h1 id=\"prog\">P</h1>", "", mitPdf: true, titelVorgabe: "Septimotus – Hilfe");
        StringAssert.Contains(seite, "<title>Septimotus – Hilfe</title>");
        StringAssert.Contains(seite, "<b >pdf</b>");
    }

    [TestMethod]
    public void Hilfe_Vorlage_steckt_im_Programm()
    {
        using var strom = typeof(Hilfe).Assembly.GetManifestResourceStream("HilfeVorlage.html");
        Assert.IsNotNull(strom);
        string text = new StreamReader(strom).ReadToEnd();
        foreach (var platzhalter in new[] { "/*FARBEN*/", "/*BUCH_STIL*/", "__TITEL__", "__PDF__", "<!--BUCH-->", "<!--PROGRAMM-->" })
            StringAssert.Contains(text, platzhalter);
        // Vorschau der ganzen Seite für den Browser-Test (nur wenn gewünscht)
        if (Environment.GetEnvironmentVariable("HILFE_VORSCHAU") is { Length: > 0 } ziel)
        {
            Hilfe.ZeileHinzufuegen("Firma", "Erledigt", "Doppelklick", "Aufmaß zum Auftrag und Tag");
            string buch = Environment.GetEnvironmentVariable("HILFE_BUCH") is { Length: > 0 } b ? File.ReadAllText(b) : "";
            var felder = new[] { "Bereitschaft", "Name", "IdNummer", "Org", "Gruppe", "Fahrzeug", "Taetigkeit", "Ort", "Hinweis", "Zeit", "Auftrag", "Produkt", "EingetragenVon", "Erledigt", "Gruende" };
            File.WriteAllText(ziel, Hilfe.SeiteBauen(text, buch, Hilfe.ProgrammHtml(felder, f => f), "--leiste:#2b3440; --leiste-schrift:#FFFFFF; --leiste-rand:color-mix(in srgb, #FFFFFF 40%, transparent); --leiste-hover:color-mix(in srgb, #FFFFFF 14%, transparent); --akzent:#2B5DFF; --fokus:#FFBF47;", true, "Septimotus – Hilfe"));
        }
    }

    [TestMethod]
    public void F1_gehoert_dem_Planer() =>
        Assert.IsTrue(Tastenkuerzel.IstEingebaut(Tastenkuerzel.Lesen("F1")!));

    [TestMethod]
    public void Erledigt_alte_Zeichen_werden_lesbar()
    {
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("x", "#FF0000", "#FF0000"));
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("o", "#FFFF00", "#FFFF00"));
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("i", "#FFFFFF", "#FFFFFF"));
        // Schrift gleich Hintergrund: schwarz auf hell, weiß auf dunkel
        Assert.AreEqual("#000000", Wochenplan.ErledigtLesbar("?", "#EEEEEE", "#EEEEEE"));
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("?", "#222222", "#222222"));
        // Gut lesbare Farbe bleibt
        Assert.AreEqual("#FFFFFF", Wochenplan.ErledigtLesbar("✓", "#00AB4E", "#FFFFFF"));
    }
}
