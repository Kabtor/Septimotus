// 1.273: Selbst-Update (Daten/Aktualisierung.cs): Versionen erkennen, passende Zip wählen, Hilfsskript
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AktualisierungTests
{
    [TestMethod]
    public void Version_aus_Tag_und_Dateiname()
    {
        Assert.AreEqual(new Version(1, 273), Aktualisierung.VersionAus("v1.273"));
        Assert.AreEqual(new Version(1, 273), Aktualisierung.VersionAus("Septimotus-1.273-win-x64-klein.zip"));
        Assert.IsNull(Aktualisierung.VersionAus("neu"));
        Assert.IsTrue(Aktualisierung.VersionAus("1.300") > Aktualisierung.VersionAus("1.29"), "1.300 ist neuer als 1.29");
    }

    [TestMethod]
    public void Passende_Fassung_wird_gewaehlt()
    {
        Assert.IsTrue(Aktualisierung.PasstZurFassung("Septimotus-1.273-win-x64.zip", mitDotnet: true));
        Assert.IsFalse(Aktualisierung.PasstZurFassung("Septimotus-1.273-win-x64-klein.zip", mitDotnet: true));
        Assert.IsTrue(Aktualisierung.PasstZurFassung("Septimotus-1.273-win-x64-klein.zip", mitDotnet: false));
        Assert.IsFalse(Aktualisierung.PasstZurFassung("Quellcode.zip", mitDotnet: false));
    }

    [TestMethod]
    public void Ordner_liefert_die_hoechste_Version()
    {
        string o = Path.Combine(Path.GetTempPath(), "wp_upd_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(o);
        try
        {
            foreach (var n in new[] { "Septimotus-1.29-win-x64-klein.zip", "Septimotus-1.300-win-x64-klein.zip", "Septimotus-1.400-win-x64.zip" })
                File.WriteAllText(Path.Combine(o, n), "x");
            var a = Aktualisierung.AusOrdner(o, mitDotnet: false)!;
            Assert.AreEqual(new Version(1, 300), a.Version);
            Assert.AreEqual(new Version(1, 400), Aktualisierung.AusOrdner(o, mitDotnet: true)!.Version);
        }
        finally { Directory.Delete(o, true); }
    }

    [TestMethod]
    public void Skript_laesst_Einstellungen_und_Datenbanken_in_Ruhe()
    {
        string s = Aktualisierung.SkriptText(4711, @"C:\Temp\neu\Programm", @"C:\Programme\Planer\", @"C:\Programme\Planer\Wochenplaner.exe", null);
        StringAssert.Contains(s, "PID eq 4711");
        StringAssert.Contains(s, "/XF planer.einstellungen.json planer.ansicht.json *.db");
        StringAssert.Contains(s, "\"C:\\Programme\\Planer\"");   // ohne \ am Ende, sonst versteht robocopy das " falsch
        StringAssert.Contains(s, "start \"\" \"C:\\Programme\\Planer\\Wochenplaner.exe\"");
        string d = Aktualisierung.SkriptText(1, "n", "p", @"C:\dotnet\dotnet.exe", @"p\Wochenplaner.dll");
        StringAssert.Contains(d, "start \"\" \"C:\\dotnet\\dotnet.exe\" \"p\\Wochenplaner.dll\"");
    }

    [TestMethod]
    public void Ohne_Quelle_wird_nicht_gesucht()
    {
        Assert.IsNull(Aktualisierung.SuchenAsync("").GetAwaiter().GetResult());
        Assert.AreEqual(Aktualisierung.Vorgabe, new Einstellungen().UpdateQuelle, "ohne Eintrag gilt die Vorgabe");
    }

    // 1.620: automatisches Update wird beim Schließen eingespielt, ohne den Planer wieder zu starten
    [TestMethod]
    public void Automatisch_ohne_Neustart_und_standardmaessig_an()
    {
        string s = Aktualisierung.SkriptText(7, "n", "p", @"C:\p\Wochenplaner.exe", null, neuStarten: false);
        StringAssert.Contains(s, "robocopy");
        Assert.IsFalse(s.Contains("start \"\""), "nach dem Schließen nicht wieder starten");
        Assert.IsTrue(new Einstellungen().UpdateAutomatisch, "Standard: automatisch");
    }

    [TestMethod]
    public void Ohne_bereites_Update_passiert_beim_Beenden_nichts()
    {
        Aktualisierung.Bereit = null;
        Aktualisierung.BeimBeendenEinspielen();   // darf nichts tun und nichts werfen
        Assert.IsNull(Aktualisierung.Bereit);
    }

    // 1.621: sicherer Weg über einen Nebenordner, erst kopieren, dann umbenennen
    [TestMethod]
    public void Ordnertausch_kopiert_erst_in_Nebenordner_und_benennt_dann_um()
    {
        string s = Aktualisierung.SkriptText(7, @"C:\U\neu", @"C:\Sept\Programm\", @"C:\Sept\Programm\Wochenplaner.exe", null,
                                             neuStarten: false, ordnerTauschen: true);
        int kopieAlt = s.IndexOf("robocopy \"C:\\Sept\\Programm\" \"C:\\Sept\\Programm.neu\"");
        int kopieNeu = s.IndexOf("robocopy \"C:\\U\\neu\" \"C:\\Sept\\Programm.neu\"");
        int weg = s.IndexOf("ren \"C:\\Sept\\Programm\" \"Programm.alt\"");
        int rein = s.IndexOf("ren \"C:\\Sept\\Programm.neu\" \"Programm\"");
        Assert.IsTrue(kopieAlt >= 0 && kopieAlt < kopieNeu && kopieNeu < weg && weg < rein, s);
        StringAssert.Contains(s, "/XF planer.einstellungen.json");
        StringAssert.Contains(s, "(ren \"C:\\Sept\\Programm.alt\" \"Programm\" & goto fehler)");   // zurück, wenn das zweite Umbenennen scheitert
        Assert.IsFalse(s.Contains("robocopy \"C:\\U\\neu\" \"C:\\Sept\\Programm\" "), "nie direkt über den laufenden Ordner kopieren");
    }
}
