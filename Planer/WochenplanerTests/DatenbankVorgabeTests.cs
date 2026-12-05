// Datenbank allen vorgeben (04.12.2026): planer.datenbank.json schreiben und beim Kollegen einmal übernehmen
using System.IO;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class DatenbankVorgabeTests
{
    private static string Ordner()
    {
        string o = Path.Combine(Path.GetTempPath(), "wp_vorgabe_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(o);
        return o;
    }

    [TestMethod]
    public void Vorgabe_wird_einmal_uebernommen_ohne_Kennwort()
    {
        // Admin: arbeitet mit SQL Server, gibt Benutzer "planer_kollegen" vor
        string admin = Ordner();
        File.WriteAllText(Path.Combine(admin, Einstellungen.Dateiname),
            "{ \"Datenbanktyp\": \"SqlServer\", \"SqlServerVerbindung\": \"Data Source=x.database.windows.net;Initial Catalog=wp;User ID=chef;Password=geheim\" }");
        var a = new Einstellungen { Ordner = admin, Datenbanktyp = "SqlServer",
                                    SqlServerVerbindung = "Data Source=x.database.windows.net;Initial Catalog=wp;User ID=chef;Password=geheim" };
        var dateien = a.DatenbankVorgeben("planer_kollegen", "test");
        Assert.AreEqual(1, dateien.Count);
        string inhalt = File.ReadAllText(dateien[0]);
        StringAssert.Contains(inhalt, "planer_kollegen");
        Assert.IsFalse(inhalt.Contains("geheim"), "Kennwort darf nicht in der Vorgabe stehen");
        Assert.IsFalse(inhalt.Contains("chef"));

        // Kollege: SQLite auf dem Netzlaufwerk, bekommt die Datei per Update
        string kollege = Ordner();
        File.WriteAllText(Path.Combine(kollege, Einstellungen.Dateiname), "{ \"Datenbanktyp\": \"SQLite\", \"Testdatenbank\": true }");
        File.Copy(dateien[0], Path.Combine(kollege, Einstellungen.DatenbankVorgabeDateiname));
        var k = new Einstellungen { Ordner = kollege, Testdatenbank = true };
        k.DatenbankVorgabeAnwenden();
        Assert.AreEqual("SqlServer", k.Datenbanktyp);
        Assert.IsFalse(k.Testdatenbank);
        StringAssert.Contains(k.SqlServerVerbindung, "planer_kollegen");
        string json = File.ReadAllText(Path.Combine(kollege, Einstellungen.Dateiname));
        StringAssert.Contains(json, "\"DatenbankVorgabeStand\"");
        StringAssert.Contains(json, "SqlServer");

        // Danach selbst etwas anderes gewählt: dieselbe Vorgabe stellt NICHT wieder um
        var k2 = new Einstellungen { Ordner = kollege, Datenbanktyp = "SQLite", DatenbankVorgabeStand = k.DatenbankVorgabeStand };
        k2.DatenbankVorgabeAnwenden();
        Assert.AreEqual("SQLite", k2.Datenbanktyp);
    }

    [TestMethod]
    public void Vorgabe_wird_auch_direkt_im_Quellordner_gefunden()
    {
        // 1.332: Kollege hat die Datei NICHT bei sich (Startdatei hat nicht kopiert), sie liegt nur in der Quelle
        string wurzel = Ordner();                                    // %USERPROFILE%\Wochenplaner
        string kollege = Path.Combine(wurzel, "Planer", "WochenplanerApp");
        Directory.CreateDirectory(kollege);
        string quelle = Ordner();                                    // "Wochenplaner Hilfe"
        string quellApp = Path.Combine(quelle, "Planer", "WochenplanerApp");
        Directory.CreateDirectory(quellApp);
        File.WriteAllText(Path.Combine(wurzel, "Wochenplaner_quelle.txt"), quelle);
        File.WriteAllText(Path.Combine(kollege, Einstellungen.Dateiname), "{ \"Datenbanktyp\": \"SQLite\" }");
        File.WriteAllText(Path.Combine(quellApp, Einstellungen.DatenbankVorgabeDateiname),
            "{ \"Stand\": \"2026-12-05 00:50:00\", \"Datenbanktyp\": \"SqlServer\", \"SqlServerVerbindung\": \"Data Source=x;Initial Catalog=wp;User ID=k\" }");
        // eine ältere Vorgabe beim Kollegen darf die neuere nicht verdecken
        File.WriteAllText(Path.Combine(kollege, Einstellungen.DatenbankVorgabeDateiname),
            "{ \"Stand\": \"2026-12-01 10:00:00\", \"Datenbanktyp\": \"SQLite\", \"SqliteDatei\": \"alt.db\" }");
        var k = new Einstellungen { Ordner = kollege, DatenbankVorgabeStand = "2026-12-01 10:00:00" };
        k.DatenbankVorgabeAnwenden();
        Assert.AreEqual("SqlServer", k.Datenbanktyp);
        Assert.AreEqual("2026-12-05 00:50:00", k.DatenbankVorgabeStand);
    }
}
