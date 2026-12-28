// =====================================================================
//  MerkwerteTests.cs – Merkwerte von Plugins sind keine Einstellungen (1.617)
// =====================================================================
//  Ein Plugin merkt sich Werte in der Tabelle einstellung (z. B. einen je
//  Auftrag) und meldet den Anfang seiner Schlüssel in der Einstellung
//  plugin_merkwerte an (Daten/PlanerDatenbank.Merkwerte.cs). Geprüft wird:
//    * welche Anfänge gelten (mindestens 5 Zeichen, am Ende "_"),
//    * der Export nimmt Merkwerte nicht mit, echte Einstellungen schon,
//    * der Import nimmt Merkwerte nicht an (auch aus einer älteren Datei),
//    * ohne die Einstellung bleibt alles wie vorher.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class MerkwerteTests
{
    [TestMethod]
    public void Anfaenge_nur_mit_fuenf_Zeichen_und_Unterstrich_am_Ende()
    {
        var a = PlanerDatenbank.MerkwertAnfaenge(" beispiel_merk_ ; a ; kurz ; ab_ ; ohne_ende ;; BEISPIEL_MERK_ ; zwei_ ");
        CollectionAssert.AreEqual(new[] { "beispiel_merk_", "zwei_" }, a);
        Assert.AreEqual(0, PlanerDatenbank.MerkwertAnfaenge(null).Count);
        Assert.AreEqual(0, PlanerDatenbank.MerkwertAnfaenge("").Count);

        Assert.IsTrue(PlanerDatenbank.IstMerkwert("beispiel_merk_4711", a));
        Assert.IsTrue(PlanerDatenbank.IstMerkwert("Beispiel_Merk_4711", a), "Groß/klein egal, wie bei den Schlüsseln überall");
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("beispiel_ordner", a), "nur der ganze Anfang zählt");
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("aufbewahrung_jahre", a));
        Assert.IsFalse(PlanerDatenbank.IstMerkwert("beispiel_merk_1", new List<string>()), "ohne Anfänge ist nichts ein Merkwert");
    }

    // ---- 1.757: was Plugins speichern, lädt keine Woche neu (Punkte E1 und E5) ----

    private static long Grunddatenstand(Testdatenbank t) => Convert.ToInt64(t.Wert("SELECT zaehler FROM grunddaten_stand WHERE id = 1"));

    [TestMethod]
    public void Tabellen_Anfang_darf_keine_Tabelle_des_Planers_treffen()
    {
        CollectionAssert.AreEqual(new[] { "beispiel_", "abc_" },
            PlanerDatenbank.PluginTabellenAnfaenge("beispiel_; einsatz_ ;rolle_;mitarbeiter_;ohne_ende;ab_;Beispiel_;bei'spiel_;info;abc_"));
        Assert.AreEqual(0, PlanerDatenbank.PluginTabellenAnfaenge("auftrag_;einstellung;tag_;grunddaten_;_").Count, "Tabellen des Planers sind geschützt");

        // still darf nur sein, was auch als Merkwert angemeldet ist
        CollectionAssert.AreEqual(new[] { "beispiel_merk_" },
            PlanerDatenbank.StilleMerkwertAnfaenge("beispiel_merk_;farbe_tag_", "beispiel_merk_;anderes_plugin_"));
    }

    // Wächter: Kommt später eine Tabelle dazu, die nur im Code angelegt wird, gehört sie in KernTabellenOhneSchema
    [TestMethod]
    public void Alle_Tabellen_des_Planers_sind_vor_Plugin_Anfaengen_geschuetzt()
    {
        using var t = new Testdatenbank();
        t.Db.SchemaErgaenzen();
        string sql = t.SqlServerVerbindung != null ? "SELECT name FROM sys.tables" : "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'";
        var angemeldet = PlanerDatenbank.PluginTabellenAnfaenge(t.Db.LadeEinstellungswerte().GetValueOrDefault(PlanerDatenbank.PluginTabellenSchluessel));
        var offen = t.Oeffnen().PluginLesen(sql).Select(z => (string)z["name"]!)
                     .Where(n => !angemeldet.Any(a => n.StartsWith(a)))   // Tabellen eines Plugins in der Testdatenbank
                     .Where(n => n.Contains('_') && PlanerDatenbank.PluginTabellenAnfaenge(n[..(n.IndexOf('_') + 1)]).Count > 0).ToList();
        Assert.AreEqual("", string.Join(", ", offen));
    }

    [TestMethod]
    public void Angemeldete_Tabellen_und_stille_Merkwerte_zaehlen_nicht_als_Grunddaten()
    {
        using var t = new Testdatenbank();
        Assert.IsNull(t.Db.PluginSchemaAnlegen(new[] { "CREATE TABLE beispiel_liste (id INT NOT NULL PRIMARY KEY, wert INT NULL)",
                                                       "CREATE TABLE fremd_liste (id INT NOT NULL PRIMARY KEY, wert INT NULL)" }));
        t.Oeffnen().SchemaErgaenzen();
        long gd = Grunddatenstand(t);
        t.Sql("INSERT INTO beispiel_liste (id, wert) VALUES (1, 1)");
        Assert.AreEqual(gd + 1, Grunddatenstand(t), "nicht angemeldet: zählt (wie bis 1.756)");

        t.Oeffnen().EinstellungenSpeichern(new (string, string?)[]
        {
            (PlanerDatenbank.PluginTabellenSchluessel, "beispiel_"),
            (PlanerDatenbank.MerkwerteSchluessel, "beispiel_merk_;beispiel_laut_"),
            (PlanerDatenbank.MerkwerteStillSchluessel, "beispiel_merk_;farbe_"),
        });
        t.Oeffnen().SchemaErgaenzen();   // nächster Start
        gd = Grunddatenstand(t);
        t.Sql("INSERT INTO beispiel_liste (id, wert) VALUES (2, 1)");
        t.Sql("UPDATE beispiel_liste SET wert = 5");
        t.Sql("DELETE FROM beispiel_liste WHERE id = 1");
        t.Oeffnen().EinstellungenSpeichern(new[] { ("beispiel_merk_4711", (string?)"A") });
        t.Oeffnen().EinstellungenSpeichern(new[] { ("beispiel_merk_4711", (string?)"B") });
        t.Sql("DELETE FROM einstellung WHERE schluessel = 'beispiel_merk_4711'");
        Assert.AreEqual(gd, Grunddatenstand(t), "angemeldet: zählt nicht");

        t.Oeffnen().EinstellungenSpeichern(new[] { ("beispiel_laut_4711", (string?)"A") });
        Assert.AreEqual(++gd, Grunddatenstand(t), "Merkwert ohne „still“ zählt");
        t.Oeffnen().EinstellungenSpeichern(new[] { ("beispielXmerkX1", (string?)"A") });
        Assert.AreEqual(++gd, Grunddatenstand(t), "der Unterstrich ist kein Platzhalter");
        t.Oeffnen().EinstellungenSpeichern(new[] { ("farbe_beispiel", (string?)"A") });
        Assert.AreEqual(++gd, Grunddatenstand(t), "nicht als Merkwert angemeldet: zählt weiter");
        t.Sql("INSERT INTO fremd_liste (id, wert) VALUES (1, 1)");
        Assert.AreEqual(++gd, Grunddatenstand(t), "Tabelle eines anderen Plugins zählt weiter");
        t.Sql("UPDATE org SET kuerzel = kuerzel WHERE id = (SELECT MIN(id) FROM org)");
        Assert.AreEqual(++gd, Grunddatenstand(t), "Org zählt weiter");
    }

    // Beim Start wird sonst nur der Stempel geprüft: Eine neue Anmeldung muss EINMAL die volle Prüfung auslösen
    [TestMethod]
    public void Neue_Anmeldung_aendert_den_Stempel()
    {
        using var t = new Testdatenbank();
        string? Stempel() => t.Wert("SELECT wert FROM einstellung WHERE schluessel = 'schema_geprueft'") as string;
        t.Sql("DELETE FROM einstellung WHERE schluessel IN ('plugin_tabellen', 'plugin_merkwerte_still')");
        t.Oeffnen().SchemaErgaenzen();
        string? ohne = Stempel();
        t.Oeffnen().EinstellungenSpeichern(new[] { (PlanerDatenbank.PluginTabellenSchluessel, (string?)"beispiel_") });
        t.Oeffnen().SchemaErgaenzen();
        Assert.AreNotEqual(ohne, Stempel());
        StringAssert.StartsWith(Stempel(), ohne);
        string? mit = Stempel();
        long gd = Grunddatenstand(t);
        t.Oeffnen().SchemaErgaenzen();
        Assert.AreEqual(mit, Stempel());
        Assert.AreEqual(gd, Grunddatenstand(t), "zweites Mal ändert nichts");
    }

    // Weil ein stiller Merkwert nicht zählt, muss das eigene Programm sein Gemerktes selbst wegwerfen
    [TestMethod]
    public void Eigener_stiller_Merkwert_ist_sofort_zu_sehen()
    {
        using var t = new Testdatenbank();
        t.Oeffnen().EinstellungenSpeichern(new (string, string?)[]
        { (PlanerDatenbank.MerkwerteSchluessel, "beispiel_merk_"), (PlanerDatenbank.MerkwerteStillSchluessel, "beispiel_merk_") });
        t.Oeffnen().SchemaErgaenzen();
        var fenster1 = t.Oeffnen();
        var fenster2 = t.Oeffnen();
        fenster1.WochendatenLaden(new DateOnly(2027, 1, 11));   // ab jetzt ist der Stand bekannt und die Werte werden gemerkt
        Assert.IsFalse(fenster1.LadeEinstellungswerte().ContainsKey("beispiel_merk_1"));
        fenster2.EinstellungenSpeichern(new[] { ("beispiel_merk_1", (string?)"neu") });
        Assert.AreEqual("neu", fenster1.LadeEinstellungswerte().GetValueOrDefault("beispiel_merk_1"));

        // Kollege (anderer PC, hier: direkt in der Datenbank): kommt spätestens nach der Haltezeit
        t.Sql("UPDATE einstellung SET wert = 'Kollege' WHERE schluessel = 'beispiel_merk_1'");
        Assert.AreEqual("neu", fenster1.LadeEinstellungswerte()["beispiel_merk_1"], "noch das Gemerkte");
        var haltezeit = PlanerDatenbank.VollLadenNach;
        try
        {
            PlanerDatenbank.VollLadenNach = TimeSpan.Zero;
            Assert.AreEqual("Kollege", fenster1.LadeEinstellungswerte()["beispiel_merk_1"]);
        }
        finally { PlanerDatenbank.VollLadenNach = haltezeit; }
    }

    [TestMethod]
    public void Datenbank_liest_die_Anfaenge_aus_der_Einstellung()
    {
        using var t = new Testdatenbank();
        var db = t.Db;
        Assert.IsFalse(db.MerkwertAnfaenge().Contains("beispiel_merk_"));
        db.EinstellungenSpeichern(new[] { (PlanerDatenbank.MerkwerteSchluessel, (string?)"beispiel_merk_;x") });
        var a = t.Oeffnen().MerkwertAnfaenge();
        CollectionAssert.AreEqual(new[] { "beispiel_merk_" }, a);
    }

    [TestMethod]
    public void Export_nimmt_Merkwerte_nicht_mit_und_Import_nimmt_sie_nicht_an()
    {
        using var quelle = new Testdatenbank();
        using var ziel = new Testdatenbank();
        var dbQ = quelle.Db;
        dbQ.EinstellungenSpeichern(new (string, string?)[]
        {
            ("beispiel_merk_4711", "A"), ("beispiel_merk_4712", "B"), ("beispiel_ordner", @"C:\Beispiel"),
        });

        // Ohne die Einstellung: alles wie vorher, die Werte gehen mit
        var ohne = EinstellungsPaket.Aus(quelle.Oeffnen(), null, false, true, false);
        Assert.IsTrue(ohne.Einstellungen.ContainsKey("beispiel_merk_4711"));

        // Mit der Einstellung: Merkwerte bleiben in der Datenbank, aber nicht im Export
        dbQ.EinstellungenSpeichern(new[] { (PlanerDatenbank.MerkwerteSchluessel, (string?)"beispiel_merk_") });
        var paket = EinstellungsPaket.Aus(quelle.Oeffnen(), null, false, true, false);
        Assert.IsFalse(paket.Einstellungen.Keys.Any(k => k.StartsWith("beispiel_merk_")), "Merkwerte nicht im Export");
        Assert.AreEqual(@"C:\Beispiel", paket.Einstellungen["beispiel_ordner"], "echte Einstellung geht mit");
        Assert.AreEqual("beispiel_merk_", paket.Einstellungen[PlanerDatenbank.MerkwerteSchluessel], "die Liste der Anfänge geht mit");
        Assert.AreEqual("A", quelle.Oeffnen().LadeEinstellungswerte()["beispiel_merk_4711"], "in der Datenbank bleibt der Wert");

        // Import einer älteren Datei, die noch Merkwerte enthält: Die Anfänge stehen in der Datei selbst
        paket.Einstellungen["beispiel_merk_4713"] = "aus alter Datei";
        paket.In(ziel.Db, null, false);
        var imZiel = ziel.Oeffnen().LadeEinstellungswerte();
        Assert.IsFalse(imZiel.ContainsKey("beispiel_merk_4713"), "Merkwert wird nicht angenommen");
        Assert.AreEqual(@"C:\Beispiel", imZiel["beispiel_ordner"]);
        Assert.AreEqual("beispiel_merk_", imZiel[PlanerDatenbank.MerkwerteSchluessel]);

        // Import einer Datei ganz ohne die Liste: Dann gelten die Anfänge der Ziel-Datenbank
        var alt = new EinstellungsPaket();
        alt.Einstellungen["beispiel_merk_4714"] = "X";
        alt.Einstellungen["beispiel_zweite"] = "Y";
        alt.In(ziel.Oeffnen(), null, false);
        imZiel = ziel.Oeffnen().LadeEinstellungswerte();
        Assert.IsFalse(imZiel.ContainsKey("beispiel_merk_4714"));
        Assert.AreEqual("Y", imZiel["beispiel_zweite"]);
    }
}
