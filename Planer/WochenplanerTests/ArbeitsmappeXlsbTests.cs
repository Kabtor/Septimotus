// 1.475: .xlsb lesen ohne Zusatzpaket (Daten/ArbeitsmappeXlsb.cs).
// Die Testdatei baut der Test selbst (erfundene Werte), damit keine echte
// Excel-Datei im Testprojekt liegt. Aufbau wie von Excel gespeichert:
// Zip mit Binär-Records (Nummer + Länge + Daten).
using System.IO.Compression;
using System.Text;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class ArbeitsmappeXlsbTests
{
    // ---- kleine Record-Schreibhilfe (Gegenstück zu ArbeitsmappeXlsb.Records) ----
    private static void Zahl7(List<byte> ziel, int wert, int maxBytes)
    {
        for (int i = 0; i < maxBytes; i++)
        {
            byte b = (byte)(wert & 0x7F);
            wert >>= 7;
            if (wert != 0) b |= 0x80;
            ziel.Add(b);
            if (wert == 0) break;
        }
    }

    private static void Record(List<byte> ziel, int typ, params byte[][] teile)
    {
        var daten = teile.SelectMany(t => t).ToArray();
        Zahl7(ziel, typ, 2);
        Zahl7(ziel, daten.Length, 4);
        ziel.AddRange(daten);
    }

    private static byte[] I(int x) => BitConverter.GetBytes(x);
    private static byte[] D(double x) => BitConverter.GetBytes(x);
    private static byte[] B(byte x) => new[] { x };
    private static byte[] W(string? s) => s == null ? I(-1) : I(s.Length).Concat(Encoding.Unicode.GetBytes(s)).ToArray();
    /// <summary>Zellanfang: Spalte (ab 0) und Formatnummer.</summary>
    private static byte[] Z(int spalte) => I(spalte).Concat(I(0)).ToArray();
    private static byte[] Zeile(int zeileAb0) => I(zeileAb0).Concat(new byte[21]).ToArray();

    private static void Eintrag(ZipArchive zip, string name, byte[] inhalt)
    {
        using var s = zip.CreateEntry(name).Open();
        s.Write(inhalt);
    }

    private static void Eintrag(ZipArchive zip, string name, string text) => Eintrag(zip, name, Encoding.UTF8.GetBytes(text));

    private const string Rels = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>Testmappe: Blatt "Woche" mit allen Zellsorten, Blatt "Leer" ohne Zellen.</summary>
    internal static string TestmappeBauen()
    {
        string datei = Path.Combine(Path.GetTempPath(), $"xlsb_test_{Guid.NewGuid():N}.xlsb");
        using (var zip = ZipFile.Open(datei, ZipArchiveMode.Create))
        {
            Eintrag(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                <Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>
                """);
            Eintrag(zip, "xl/_rels/workbook.bin.rels", $"""
                <?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{Rels}">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet2.bin"/>
                <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/>
                </Relationships>
                """);
            var wb = new List<byte>();
            Record(wb, 131);                                                  // BrtBeginBook
            Record(wb, 143);                                                  // BrtBeginBundleShs
            Record(wb, 156, I(0), I(1), W("rId1"), W("Woche"));               // BrtBundleSh
            Record(wb, 156, I(0), I(2), W("rId2"), W("Leer"));
            Record(wb, 144);                                                  // BrtEndBundleShs
            Record(wb, 132);                                                  // BrtEndBook
            Eintrag(zip, "xl/workbook.bin", wb.ToArray());

            var sst = new List<byte>();
            Record(sst, 159, I(3), I(3));                                     // BrtBeginSst
            Record(sst, 19, B(0), W("Org"));
            Record(sst, 19, B(0), W("Tätigkeit"));
            Record(sst, 19, B(1), W("Müller M."), I(0));                      // mit Formatierung (wird ignoriert)
            Record(sst, 160);                                                 // BrtEndSst
            Eintrag(zip, "xl/sharedStrings.bin", sst.ToArray());

            var sh = new List<byte>();
            Record(sh, 129);                                                  // BrtBeginSheet
            Record(sh, 148, I(0), I(9999), I(0), I(16383));                   // BrtWsDim: benutzter Bereich A1:XFD10000
            Record(sh, 145);                                                  // BrtBeginSheetData
            Record(sh, 0, Zeile(0));                                          // Zeile 1
            Record(sh, 7, Z(0), I(0));                                        // A1 gemeinsamer Text "Org"
            Record(sh, 7, Z(1), I(1));                                        // B1 "Tätigkeit"
            Record(sh, 1, Z(2));                                              // C1 leer (nur Format)
            Record(sh, 0, Zeile(2));                                          // Zeile 3
            Record(sh, 2, Z(0), I((46000 << 2) | 2));                         // A3 RK ganze Zahl (Datum 08.12.2025)
            Record(sh, 2, Z(1), I((150 << 2) | 3));                           // B3 RK 1,5 (ganz und /100)
            Record(sh, 2, Z(2), I(0x3FE00000));                               // C3 RK 0,5 (Kommazahl)
            Record(sh, 2, Z(3), I((-7 << 2) | 2));                            // D3 RK -7
            Record(sh, 5, Z(4), D(0.3125));                                   // E3 echte Kommazahl
            Record(sh, 4, Z(5), B(1));                                        // F3 WAHR
            Record(sh, 3, Z(6), B(0x2A));                                     // G3 #N/A
            Record(sh, 6, Z(7), W("direkt"));                                 // H3 Text in der Zelle
            Record(sh, 7, Z(8), I(2));                                        // I3 "Müller M."
            Record(sh, 62, Z(9), B(0), W("formatiert"));                      // J3 Text mit Formatierung
            Record(sh, 9, Z(10), D(42), I(0), I(0), I(0));                    // K3 Formel mit Zahl (Formelteil leer)
            Record(sh, 8, Z(11), W("aus Formel"), I(0), I(0), I(0));          // L3 Formel mit Text
            Record(sh, 11, Z(12), B(0x07), I(0), I(0), I(0));                 // M3 Formel mit #DIV/0!
            Record(sh, 0, Zeile(9999));                                       // Zeile 10000 (weit unten)
            Record(sh, 6, Z(16383), W("ganz rechts"));                        // XFD10000
            Record(sh, 146);                                                  // BrtEndSheetData
            Record(sh, 494, I(2), I(2), I(7), I(8), W("rId7"), W(""), W(""), W(""));   // Link auf H3:I3
            Record(sh, 494, I(2), I(2), I(9), I(9), W("rIdFehlt"), W(""), W(""), W(""));   // Ziel fehlt: kein Link
            Record(sh, 130);                                                  // BrtEndSheet
            Eintrag(zip, "xl/worksheets/sheet1.bin", sh.ToArray());
            Eintrag(zip, "xl/worksheets/_rels/sheet1.bin.rels", $"""
                <?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{Rels}">
                <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/auftrag?nr=1" TargetMode="External"/>
                </Relationships>
                """);

            var leer = new List<byte>();
            Record(leer, 129);
            Record(leer, 148, I(0), I(0), I(0), I(0));
            Record(leer, 145);
            Record(leer, 146);
            Record(leer, 130);
            Eintrag(zip, "xl/worksheets/sheet2.bin", leer.ToArray());
        }
        return datei;
    }

    [TestMethod]
    public void Alle_Zellsorten_werden_gelesen()
    {
        string datei = TestmappeBauen();
        try
        {
            using var mappe = Arbeitsmappe.Oeffnen(datei);
            Assert.IsInstanceOfType<ArbeitsmappeXlsb>(mappe, "an xl/workbook.bin erkannt");
            CollectionAssert.AreEqual(new[] { "Woche", "Leer" }, mappe.Blaetter.ToArray());
            var b = mappe.Blatt("Woche");

            Assert.AreEqual("Org", b.Wert(1, 1));
            Assert.AreEqual("Tätigkeit", b.Wert(1, 2));
            Assert.IsNull(b.Wert(1, 3), "nur formatierte Zelle = leer");
            Assert.AreEqual(46000.0, b.Wert(3, 1));
            Assert.AreEqual(1.5, b.Wert(3, 2));
            Assert.AreEqual(0.5, b.Wert(3, 3));
            Assert.AreEqual(-7.0, b.Wert(3, 4));
            Assert.AreEqual(0.3125, b.Wert(3, 5));
            Assert.AreEqual(true, b.Wert(3, 6));
            Assert.AreEqual("#N/A", b.Wert(3, 7)?.ToString());
            Assert.IsInstanceOfType<Arbeitsmappe.Tabellenblatt.Fehlerwert>(b.Wert(3, 7));
            Assert.AreEqual("direkt", b.Wert(3, 8));
            Assert.AreEqual("Müller M.", b.Wert(3, 9));
            Assert.AreEqual("formatiert", b.Wert(3, 10));
            Assert.AreEqual(42.0, b.Wert(3, 11));
            Assert.AreEqual("aus Formel", b.Wert(3, 12));
            Assert.AreEqual("#DIV/0!", b.Wert(3, 13)?.ToString());
            Assert.AreEqual("ganz rechts", b.Wert(10000, 16384));

            Assert.AreEqual("https://example.invalid/auftrag?nr=1", b.Link(3, 8));
            Assert.AreEqual("https://example.invalid/auftrag?nr=1", b.Link(3, 9), "Link über zwei Zellen");
            Assert.IsNull(b.Link(3, 10), "Link ohne Ziel in der .rels-Datei");

            var zeilen = b.Zeilen();
            CollectionAssert.AreEqual(new[] { 1, 3, 10000 }, zeilen.Keys.ToArray());
            Assert.AreEqual("Müller M.", zeilen[3][8], "Zeilen(): Index 0 = Spalte A");
            Assert.AreEqual(0, mappe.Blatt("Leer").Zellen().Count());
        }
        finally { File.Delete(datei); }
    }

    [TestMethod]
    public void Rk_Zahlen_wie_Excel()
    {
        Assert.AreEqual(1.0, ArbeitsmappeXlsb.Rk((1 << 2) | 2));
        Assert.AreEqual(0.01, ArbeitsmappeXlsb.Rk((1 << 2) | 3), 1e-12);
        Assert.AreEqual(-0.5, ArbeitsmappeXlsb.Rk(unchecked((int)0xBFE00000)));
        Assert.AreEqual(1234.56, ArbeitsmappeXlsb.Rk((123456 << 2) | 3), 1e-9);
    }

    [TestMethod]
    public void Abgeschnittene_oder_falsche_Datei_stuerzt_nicht_ab()
    {
        // Abgeschnittener Record: hört auf, statt zu lesen, was nicht da ist
        var kaputt = new List<byte>();
        Record(kaputt, 7, Z(0), I(0));
        var bytes = kaputt.Take(kaputt.Count - 3).ToArray();
        Assert.AreEqual(0, ArbeitsmappeXlsb.Records(bytes).Count());

        // Zweibyte-Nummern und lange Records
        var lang = new List<byte>();
        Record(lang, 494, new byte[300]);
        var r = ArbeitsmappeXlsb.Records(lang.ToArray()).Single();
        Assert.AreEqual(494, r.Typ);
        Assert.AreEqual(300, r.Daten.Length);

        // Keine Excel-Datei: verständliche Meldung
        string datei = Path.Combine(Path.GetTempPath(), $"xlsb_test_{Guid.NewGuid():N}.xlsb");
        File.WriteAllText(datei, "kein Zip");
        try { Assert.ThrowsException<InvalidDataException>(() => new ArbeitsmappeXlsb(datei)); }
        finally { File.Delete(datei); }
    }
}
