// Vermerke (Kommentare) in ein PDF schreiben (Daten/PdfVermerk.cs, 1.551)
// und Aufmaß-PDFs lesen (Firma-Plugin Daten/Aufmass.cs, nur intern)
using System.Text;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class PdfVermerkTests
{
    /// <summary>Kleinstes PDF mit einer Seite und klassischem Verzeichnis (xref), Versatz richtig ausgerechnet.</summary>
    private static byte[] EinfachesPdf()
    {
        string inhalt = "BT /F1 12 Tf 72 700 Td (Hallo) Tj ET";
        var objekte = new[]
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R >>",
            $"<< /Length {inhalt.Length} >>\nstream\n{inhalt}\nendstream",
        };
        var sb = new StringBuilder("%PDF-1.4\n");
        var versatz = new List<int>();
        for (int i = 0; i < objekte.Length; i++)
        {
            versatz.Add(sb.Length);
            sb.Append($"{i + 1} 0 obj\n{objekte[i]}\nendobj\n");
        }
        int xref = sb.Length;
        sb.Append($"xref\n0 {objekte.Length + 1}\n0000000000 65535 f\r\n");
        foreach (int v in versatz) sb.Append($"{v:D10} 00000 n\r\n");
        sb.Append($"trailer\n<< /Size {objekte.Length + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n");
        return Encoding.Latin1.GetBytes(sb.ToString());
    }

    [TestMethod]
    public void Vermerk_wird_angehaengt_und_der_alte_Inhalt_bleibt()
    {
        byte[] alt = EinfachesPdf();
        byte[] neu = PdfVermerk.Nachtrag(alt, new[] { new PdfNotiz(1, 160, 600, 520, 611, "erfasst: 3 ST", true) }, "Test");

        CollectionAssert.AreEqual(alt, neu.Take(alt.Length).ToArray(), "Der alte Inhalt muss vorne unverändert bleiben");
        var pdf = PdfText.Lesen(neu);
        Assert.AreEqual(1, pdf.Seiten);
        Assert.AreEqual(3, pdf.SeitenObjekte[0]);
        Assert.IsTrue(pdf.Volltext().Contains("Hallo"));
        Assert.AreEqual(1, pdf.Notizen.Count);
        Assert.AreEqual("✓ erfasst: 3 ST", pdf.Notizen[0].Text);
    }

    [TestMethod]
    public void Zweiter_Nachtrag_behaelt_die_ersten_Vermerke()
    {
        byte[] eins = PdfVermerk.Nachtrag(EinfachesPdf(), new[] { new PdfNotiz(1, 160, 600, 520, 611, "erste", true) });
        byte[] zwei = PdfVermerk.Nachtrag(eins, new[] { new PdfNotiz(1, 160, 580, 520, 591, "zweite (Problem)", false) });

        var pdf = PdfText.Lesen(zwei);
        CollectionAssert.AreEquivalent(new[] { "✓ erste", "✗ zweite (Problem)" }, pdf.Notizen.Select(n => n.Text).ToArray());
        Assert.IsTrue(pdf.ObjektText(3).Contains("/Annots"));
    }

    [TestMethod]
    public void Seite_ausserhalb_wird_ignoriert() =>
        Assert.AreEqual(0, PdfText.Lesen(PdfVermerk.Nachtrag(EinfachesPdf(), new[] { new PdfNotiz(5, 0, 0, 10, 10, "x", true) })).Notizen.Count);

}
