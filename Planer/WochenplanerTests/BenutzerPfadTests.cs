using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

/// <summary>1.777: Pfade mit Benutzerordner in der gemeinsamen Datenbank (Daten/BenutzerPfad.cs).</summary>
[TestClass]
public class BenutzerPfadTests
{
    private static readonly string Ich = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile).TrimEnd('\\');

    [TestMethod]
    public void Fremder_Benutzerordner_wird_der_eigene_auch_in_Listen()
    {
        string wert = @"C:\Users\X12345\Firma\Ablage A;C:\Users\Y99\Firma\Ablage B";
        Assert.AreEqual(Ich + @"\Firma\Ablage A;" + Ich + @"\Firma\Ablage B", BenutzerPfad.FremdeAnpassen(wert));
    }

    [TestMethod]
    public void Gemeinsame_Ordner_und_andere_Texte_bleiben()
    {
        Assert.AreEqual(@"C:\Users\Public\Dokumente", BenutzerPfad.FremdeAnpassen(@"C:\Users\Public\Dokumente"));
        Assert.AreEqual("29.12.2026 01:00 X12345", BenutzerPfad.FremdeAnpassen("29.12.2026 01:00 X12345"));
        Assert.AreEqual(@"\\server\freigabe\C:\Users\X\a", BenutzerPfad.FremdeAnpassen(@"\\server\freigabe\C:\Users\X\a"));
        Assert.IsNull(BenutzerPfad.FremdeAnpassen(null));
    }

    [TestMethod]
    public void Platzhalter_wird_beim_Lesen_aufgeloest()
    {
        Assert.AreEqual(Ich + @"\Downloads", BenutzerPfad.AusDatenbank(@"{USERPROFILE}\Downloads"));
        Assert.AreEqual(Ich + @"\Downloads", BenutzerPfad.AusDatenbank(@"C:\Users\Fremd\Downloads"));
    }
}
