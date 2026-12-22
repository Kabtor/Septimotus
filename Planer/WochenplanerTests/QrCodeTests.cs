// =====================================================================
//  QrCodeTests.cs – QR-Code aus Daten/QrCode.cs (1.636)
// =====================================================================
//  Die Vergleichsmuster stammen aus einer bekannten, freien QR-Bibliothek
//  (python-qrcode) mit gleicher Maske. Stimmt jedes Kästchen, kann jedes
//  Handy den Code lesen.
// =====================================================================

using System.Security.Cryptography;
using System.Text;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class QrCodeTests
{
    private static string[] AlsZeilen(bool[,] f)
    {
        int n = f.GetLength(0);
        var z = new string[n];
        for (int y = 0; y < n; y++)
        {
            var sb = new StringBuilder();
            for (int x = 0; x < n; x++) sb.Append(f[y, x] ? '#' : '.');
            z[y] = sb.ToString();
        }
        return z;
    }

    [TestMethod]
    public void Kurzer_Link_gleicht_Referenz_Kaestchen_fuer_Kaestchen()
    {
        string[] erwartet =
        {
            "#######....#####..#######",
            "#.....#.#.....###.#.....#",
            "#.###.#...#.#..##.#.###.#",
            "#.###.#..#....##..#.###.#",
            "#.###.#.###..###..#.###.#",
            "#.....#..##.####..#.....#",
            "#######.#.#.#.#.#.#######",
            "..........#####.#........",
            "#.#.#.#..##..####...#..#.",
            "#.#.....#.#.......#.....#",
            "..#..##.##...#.....##.###",
            "####.#.###..######.....#.",
            ".########..###..###..#.##",
            ".#.###...#.###..###..#..#",
            "#.#...####.##.#.#.##..###",
            ".#.#.#..##..#####...#..#.",
            "#..#.###.#.#..########...",
            "........#..#...##...##.##",
            "#######..#...#.##.#.##.##",
            "#.....#...##....#...##...",
            "#.###.#.##..#...######.##",
            "#.###.#..#.###.#...####..",
            "#.###.#.#####.#.#...#...#",
            "#.....#...#.###.#.#.##.#.",
            "#######.####..######...##"
        };
        CollectionAssert.AreEqual(erwartet, AlsZeilen(QrCode.Erzeugen("https://example.com/a", 0)!));
    }

    [TestMethod]
    public void Langer_Link_Version_13_gleicht_Referenz()
    {
        // Version 13 hat Versionsinformation und mehrere Blöcke: Vergleich über eine Prüfsumme
        var f = QrCode.Erzeugen("https://x.de/" + new string('b', 300), 5)!;
        Assert.AreEqual(69, f.GetLength(0));
        string pruef = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(string.Join("|", AlsZeilen(f))))).ToLowerInvariant();
        Assert.AreEqual("ad63e7b2383971cee7cb0a4d5607d98c22864f22f84bf894288be6b124d1144c", pruef);
    }

    [TestMethod]
    public void Groesse_passt_zur_Laenge_und_zu_lang_gibt_null()
    {
        Assert.AreEqual(25, QrCode.Erzeugen("tel:+498331123456")!.GetLength(0));
        Assert.IsNotNull(QrCode.Erzeugen(new string('a', 660)));
        Assert.IsNull(QrCode.Erzeugen(new string('a', 700)));
    }

    [TestMethod]
    public void Nur_Web_Telefon_und_Mail_bekommen_QR()
    {
        Assert.IsTrue(QrCode.FuersHandy("https://example.com"));
        Assert.IsTrue(QrCode.FuersHandy("tel:+498331123456"));
        Assert.IsTrue(QrCode.FuersHandy("mailto:max@firma.de"));
        Assert.IsFalse(QrCode.FuersHandy(@"C:\Daten\Ordner"));
        Assert.IsFalse(QrCode.FuersHandy(null));
    }
}
