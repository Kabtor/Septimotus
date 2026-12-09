// Sicherheitsprüfung 06.12.2026 (Bericht P1 bis P16): Tests zu den umgesetzten Punkten.
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Tests;

[TestClass]
public class SicherheitTests
{
    /// <summary>Kennung eines Mitarbeiters setzen und seinen Anzeigenamen liefern.</summary>
    private static string Kennung(Testdatenbank t, int id, string kennung)
    {
        t.Sql("UPDATE mitarbeiter SET windows_user = @k WHERE id = @id", ("@k", kennung), ("@id", id));
        return Convert.ToString(t.Wert("SELECT anzeigename FROM mitarbeiter WHERE id = @id", ("@id", id)))!;
    }

    [TestMethod]
    public void P1_Benutzer_aus_json_gilt_nicht_fuer_normale_Mitarbeiter()
    {
        using var t = new Testdatenbank();
        Kennung(t, Testdatenbank.Monteur, "TESTMONTEUR");
        string chef = Kennung(t, Testdatenbank.Steuerer, "TESTCHEF");
        t.Sql("DELETE FROM mitarbeiter_rolle WHERE mitarbeiter_id = @m AND rolle_id IN (SELECT rolle_id FROM rolle_recht WHERE recht_code = 'benutzer_wechseln')",
              ("@m", Testdatenbank.Monteur));
        var db = t.Oeffnen();
        // Ein Monteur trägt in seiner json "Benutzer": "<Steuerer>" ein: er bleibt er selbst
        Assert.AreEqual(Testdatenbank.Monteur, db.SucheAngemeldeten("TESTMONTEUR", chef)!.Value.Id);
        // Ohne Eintrag: wie bisher die Windows-Kennung
        Assert.AreEqual(Testdatenbank.Monteur, db.SucheAngemeldeten("TESTMONTEUR", "")!.Value.Id);
    }

    [TestMethod]
    public void P1_Administrator_darf_als_andere_Person_arbeiten()
    {
        using var t = new Testdatenbank();
        string monteur = Kennung(t, Testdatenbank.Monteur, "TESTMONTEUR");
        Kennung(t, Testdatenbank.Steuerer, "TESTCHEF");
        t.Sql("""
            INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id)
            SELECT @m, MIN(rolle_id), 1 FROM rolle_recht WHERE recht_code = 'benutzer_wechseln'
            """, ("@m", Testdatenbank.Steuerer));
        var db = t.Oeffnen();
        Assert.IsTrue(db.HatRecht(Testdatenbank.Steuerer, "benutzer_wechseln"));
        Assert.AreEqual(Testdatenbank.Monteur, db.SucheAngemeldeten("TESTCHEF", monteur)!.Value.Id);
    }

    [TestMethod]
    public void P5_Verlauf_zeigt_Krank_nur_mit_Recht_urlaub()
    {
        using var t = new Testdatenbank();
        var krank = t.Wert("SELECT MIN(id) FROM org WHERE nur_steuerer = 1");
        if (krank == null || krank is DBNull) { Assert.Inconclusive("keine vertrauliche Org in dieser Datenbank"); return; }
        string krankText = Convert.ToString(t.Wert("SELECT kuerzel FROM org WHERE id = @id", ("@id", krank)))!;
        var tag = new DateOnly(2027, 3, 3);
        int ich = Testdatenbank.Steuerer;
        int id = t.Db.Handeln(ich, h => h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Arzt"))).NeueId!.Value;
        t.Db.Handeln(ich, h => h.Aendern(id, null, ("org_id", Convert.ToInt32(krank))));
        t.Db.Handeln(ich, h => h.Loeschen(id, null));

        var steuerer = t.Db.LadeVerlauf(id, true);
        Assert.IsTrue(steuerer.Any(v => v.Feld == "Org" && v.Neu == krankText), "Steuerer sehen die echte Org");

        var leser = t.Db.LadeVerlauf(id, false);
        string alles = string.Join("\n", leser.Select(v => $"{v.Feld}|{v.Alt}|{v.Neu}"));
        Assert.IsFalse(alles.Contains(krankText, StringComparison.OrdinalIgnoreCase), "Leser sehen die vertrauliche Org nicht: " + alles);
        Assert.IsTrue(leser.Any(v => v.Feld == "Org" && v.Neu != null), "die Änderung selbst bleibt sichtbar (als Abwesend)");
    }
}

/// <summary>Sicherheit P2: Plugins aus der Datenbank nur mit passender Unterschrift.</summary>
[TestClass]
[DoNotParallelize]
public class PluginSignaturTests
{
    [TestMethod]
    public void P2_Unterschrift_passt_nur_zur_unterschriebenen_Datei_und_zum_eigenen_Schluessel()
    {
        using var echt = PluginSignatur.NeuerSchluessel();
        using var fremd = PluginSignatur.NeuerSchluessel();
        byte[] datei = { 1, 2, 3, 4, 5 };
        string sig = PluginSignatur.Signieren(datei, echt);
        var vertraut = new List<string> { PluginSignatur.Oeffentlich(echt) };
        Assert.IsTrue(PluginSignatur.Pruefen(datei, sig, vertraut));
        Assert.IsFalse(PluginSignatur.Pruefen(new byte[] { 1, 2, 3, 4, 6 }, sig, vertraut), "veränderte Datei");
        Assert.IsFalse(PluginSignatur.Pruefen(datei, PluginSignatur.Signieren(datei, fremd), vertraut), "fremder Schlüssel");
        Assert.IsFalse(PluginSignatur.Pruefen(datei, null, vertraut));
        Assert.IsFalse(PluginSignatur.Pruefen(datei, "kein base64!", vertraut));
        Assert.IsFalse(PluginSignatur.Pruefen(datei, sig, new[] { "kaputt" }));
    }

    [TestMethod]
    public void P2_Schluessel_sichern_und_einlesen()
    {
        using var k = PluginSignatur.NeuerSchluessel();
        string datei = Path.Combine(Path.GetTempPath(), $"wp_schluessel_{Guid.NewGuid():N}.p8");
        try
        {
            PluginSignatur.Sichern(k, datei, "ein langes Kennwort");
            using var wieder = PluginSignatur.Einlesen(datei, "ein langes Kennwort");
            Assert.AreEqual(PluginSignatur.Oeffentlich(k), PluginSignatur.Oeffentlich(wieder));
            Assert.ThrowsException<System.Security.Cryptography.CryptographicException>(() => PluginSignatur.Einlesen(datei, "falsch"));
        }
        finally { File.Delete(datei); }
    }

    [TestMethod]
    public void P2_Oeffentlicher_Schluessel_kommt_in_die_Datei_und_wird_gelesen()
    {
        string ordner = Path.Combine(Path.GetTempPath(), $"wp_sig_{Guid.NewGuid():N}", "a", "b");
        Directory.CreateDirectory(ordner);
        try
        {
            var e = new Einstellungen { Ordner = ordner };
            using var k1 = PluginSignatur.NeuerSchluessel();
            using var k2 = PluginSignatur.NeuerSchluessel();
            Assert.AreEqual(1, PluginSignatur.OeffentlichVerteilen(e, PluginSignatur.Oeffentlich(k1)).Count);
            PluginSignatur.OeffentlichVerteilen(e, PluginSignatur.Oeffentlich(k2));
            PluginSignatur.OeffentlichVerteilen(e, PluginSignatur.Oeffentlich(k1));   // doppelt: bleibt einmal drin
            var gelesen = PluginSignatur.VertrauteSchluessel(e);
            CollectionAssert.AreEquivalent(new[] { PluginSignatur.Oeffentlich(k1), PluginSignatur.Oeffentlich(k2) }, gelesen);
        }
        finally { Directory.Delete(Path.GetDirectoryName(Path.GetDirectoryName(ordner))!, true); }
    }

    [TestMethod]
    public void P2_Unsigniertes_Plugin_aus_der_Datenbank_wird_nicht_geladen()
    {
        using var t = new Testdatenbank();
        var db = t.Oeffnen();
        using var k = PluginSignatur.NeuerSchluessel();
        byte[] unsigniert = { 9, 9, 9 }, signiert = { 7, 7, 7 };
        db.ErweiterungEinspielen("plugin", "Ohne", "1", null, null, "ohne_test.dll", unsigniert, true, null);
        int mit = db.ErweiterungEinspielen("plugin", "Mit", "1", null, null, "mit_test.dll", signiert, true, null,
                                           signatur: PluginSignatur.Signieren(signiert, k));
        Assert.AreEqual(PluginSignatur.Signieren(signiert, k).Length, db.LadeErweiterungen().Single(e => e.Id == mit).Signatur!.Length);
        try
        {
            // Mit vertrautem Schlüssel: das unsignierte bleibt draußen, das signierte wird versucht (keine echte DLL -> anderer Fehler)
            PluginLader.Laden(db, new List<string> { PluginSignatur.Oeffentlich(k) });
            Assert.IsTrue(PluginLader.SignaturPflicht);
            Assert.AreEqual(PluginLader.NichtSigniertText, PluginLader.Alle.Single(p => p.Datei == "ohne_test.dll").Fehler);
            var mitEintrag = PluginLader.Alle.Single(p => p.ErweiterungId == mit);
            Assert.AreNotEqual(PluginLader.NichtSigniertText, mitEintrag.Fehler);
            // Ohne Schlüssel (noch keiner angelegt): wie bisher, keine Sperre
            PluginLader.Laden(db, new List<string>());
            Assert.IsFalse(PluginLader.SignaturPflicht);
            Assert.IsFalse(PluginLader.Alle.Any(p => p.Fehler == PluginLader.NichtSigniertText));
        }
        finally { PluginLader.Alle.Clear(); }
    }

    [TestMethod]
    public void P2_Alte_Datenbank_bekommt_die_Spalte_signatur()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung != null) { Assert.Inconclusive("nur SQLite"); return; }
        t.Sql("ALTER TABLE erweiterung DROP COLUMN signatur");
        t.Sql("DELETE FROM einstellung WHERE schluessel = 'schema_geprueft'");
        var db = t.Oeffnen();
        db.SpaltenNeuLesen();   // 1.482: der Katalog ist seit 1.464 je Datenbank geteilt und kennt die Spalte noch
        Assert.IsFalse(db.HatSignaturSpalte);
        db.ErweiterungEinspielen("plugin", "Alt", "1", null, null, "alt.dll", new byte[] { 1 }, true, null, signatur: "x");   // geht auch ohne Spalte
        db.SchemaErgaenzen();
        Assert.IsTrue(t.Oeffnen().HatSignaturSpalte);
    }
}

/// <summary>Sicherheit P4: eingeschränkter SQL-Benutzer für die Kollegen (nur mit WOCHENPLANER_SQLSERVER).</summary>
[TestClass]
public class KollegenZugangTests
{
    [TestMethod]
    public void P4_Kollegen_Zugang_arbeitet_aber_aendert_weder_Tabellen_noch_Plugins()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung is not { } sql) { Assert.Inconclusive("nur mit WOCHENPLANER_SQLSERVER"); return; }
        var b = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql);
        string login = "wpk_" + Guid.NewGuid().ToString("N")[..8], kennwort = "Pw-" + Guid.NewGuid().ToString("N") + "!A1";
        void Ausfuehren(string verbindung, string text)
        {
            using var v = new Microsoft.Data.SqlClient.SqlConnection(verbindung);
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = text;
            c.ExecuteNonQuery();
        }
        string master = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql) { InitialCatalog = "master" }.ConnectionString;
        Ausfuehren(master, $"CREATE LOGIN [{login}] WITH PASSWORD = '{kennwort}', CHECK_POLICY = OFF");
        try
        {
            // Das Skript aus dem Programm, nur statt des Benutzers mit Kennwort (Azure) ein Server-Login (Test-Server)
            string skript = PlanerDatenbank.KollegenZugangSkript()
                .Replace("CREATE USER wp_kollegen WITH PASSWORD = 'HIER_KENNWORT'", $"CREATE USER wp_kollegen FOR LOGIN [{login}]");
            foreach (var teil in System.Text.RegularExpressions.Regex.Split(skript, @"^\s*GO\s*$", System.Text.RegularExpressions.RegexOptions.Multiline))
                if (teil.Trim().Length > 0) Ausfuehren(sql, teil);

            var kollege = new PlanerDatenbank(new Einstellungen
            {
                Datenbanktyp = "SqlServer", Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false,
                SqlServerVerbindung = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql)
                    { IntegratedSecurity = false, UserID = login, Password = kennwort }.ConnectionString
            });
            Assert.IsFalse(kollege.DarfAufbauAendern());
            Assert.IsFalse(kollege.DarfErweiterungenSchreiben());
            Assert.IsTrue(t.Db.DarfAufbauAendern(), "Administrator-Zugang darf weiter alles");

            // Start nach einem Update (Stempel fehlt): kein Fehler, Aufbau bleibt unverändert
            t.Sql("DELETE FROM einstellung WHERE schluessel = 'schema_geprueft'");
            kollege.SchemaErgaenzen();
            Assert.IsNull(t.Wert("SELECT wert FROM einstellung WHERE schluessel = 'schema_geprueft'"));

            // Einträge schreiben geht, Plugins einspielen nicht
            int vorher = Convert.ToInt32(t.Wert("SELECT COUNT(*) FROM einstellung"));
            kollege.EinstellungenSpeichern(new List<(string, string?)> { ("p4_test", "1") });
            Assert.AreEqual(vorher + 1, Convert.ToInt32(t.Wert("SELECT COUNT(*) FROM einstellung")));
            Assert.ThrowsException<Microsoft.Data.SqlClient.SqlException>(() =>
                kollege.ErweiterungEinspielen("design", "x", null, null, null, "x.planpaket", new byte[] { 1 }, true, null));
            // Normale Arbeit: anlegen, ändern, löschen und Strg+Z (braucht IDENTITY_INSERT = Recht ALTER auf einsatz)
            int id = kollege.Handeln(Testdatenbank.Steuerer, h => h.Neu(new DateOnly(2027, 3, 4), Testdatenbank.Monteur, null, ("taetigkeit", "P4"))).NeueId!.Value;
            kollege.Handeln(Testdatenbank.Steuerer, h => h.Aendern(id, null, ("taetigkeit", "P4 geändert")));
            var sicherung = kollege.Sichern(id)!;
            kollege.Loeschen(id);
            kollege.Wiederherstellen(sicherung);
            Assert.AreEqual("P4 geändert", Convert.ToString(t.Wert("SELECT taetigkeit FROM einsatz WHERE id = @id", ("@id", id))));
        }
        finally
        {
            Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
            try { Ausfuehren(sql, "IF DATABASE_PRINCIPAL_ID('wp_kollegen') IS NOT NULL DROP USER wp_kollegen"); } catch { }
            try { Ausfuehren(master, $"DROP LOGIN [{login}]"); } catch { }
        }
    }
}

/// <summary>Sicherheit P4: Der Planer richtet den Kollegen-Zugang selbst ein (ohne Azure-Portal).</summary>
[TestClass]
public class KollegenZugangEinrichtenTests
{
    [TestMethod]
    public void P4_Planer_legt_wp_kollegen_an_und_Kollege_kann_sich_anmelden()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung is not { } sql) { Assert.Inconclusive("nur mit WOCHENPLANER_SQLSERVER"); return; }
        void Ausfuehren(string verbindung, string text)
        {
            using var v = new Microsoft.Data.SqlClient.SqlConnection(verbindung);
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = text;
            c.ExecuteNonQuery();
        }
        // Wie Azure: Benutzer mit Kennwort nur in der Datenbank ("contained"). Beim Test-Server erst einschalten.
        string db = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql).InitialCatalog;
        string master = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql) { InitialCatalog = "master" }.ConnectionString;
        Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
        Ausfuehren(master, "EXEC sp_configure 'contained database authentication', 1; RECONFIGURE;");
        Ausfuehren(master, $"ALTER DATABASE [{db}] SET CONTAINMENT = PARTIAL");

        string kennwort = "Kw'" + Guid.NewGuid().ToString("N")[..10] + "!A1";   // mit ' (muss verdoppelt werden)
        var (aufbau, plugins, eintraege) = t.Db.KollegenZugangEinrichten(kennwort);
        Assert.IsFalse(aufbau);
        Assert.IsFalse(plugins);
        Assert.IsTrue(eintraege);

        var kollege = new PlanerDatenbank(new Einstellungen
        {
            Datenbanktyp = "SqlServer", Ordner = Path.GetTempPath(), NurLesen = false, Arbeitskopie = false,
            SqlServerVerbindung = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql)
                { IntegratedSecurity = false, UserID = "wp_kollegen", Password = kennwort }.ConnectionString
        });
        Assert.IsFalse(kollege.DarfAufbauAendern());
        int id = kollege.Handeln(Testdatenbank.Steuerer, h => h.Neu(new DateOnly(2027, 3, 8), Testdatenbank.Monteur, null, ("taetigkeit", "P4b"))).NeueId!.Value;
        Assert.IsTrue(id > 0);

        // Zweites Mal = neues Kennwort, altes geht nicht mehr
        string neu = "Neu-" + Guid.NewGuid().ToString("N")[..10] + "!A1";
        t.Db.KollegenZugangEinrichten(neu);
        Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
        string mitAlt = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql)
            { IntegratedSecurity = false, UserID = "wp_kollegen", Password = kennwort }.ConnectionString;
        Assert.ThrowsException<Microsoft.Data.SqlClient.SqlException>(() => Ausfuehren(mitAlt, "SELECT 1"));
        Ausfuehren(new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(sql)
            { IntegratedSecurity = false, UserID = "wp_kollegen", Password = neu }.ConnectionString, "SELECT 1");
    }
}
