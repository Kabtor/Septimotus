// =====================================================================
//  LinkQrTests.cs – 1.636: Links im Outlook-Termin und Rückweg
//  lokaler OneDrive-Ordner -> Web-Adresse (für den QR-Code fürs Handy)
// =====================================================================

using System.Text;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Tests;

[TestClass]
public class LinkQrTests
{
    [TestMethod]
    public void Outlook_Termin_bekommt_Web_Telefon_und_Mail_Links()
    {
        string html = Textformat.Schreiben(new[]
        {
            new Abschnitt("Anruf bei "), new Abschnitt("Herr Muster", Link: "tel:+498331123456"),
            new Abschnitt(" und "), new Abschnitt("Ordner", Link: @"C:\Daten\Ordner")
        })!;
        var z = new PlanZeile
        {
            OrtLink = "https://maps.example.com/?q=1",
            AuftragLink = "https://example.sharepoint.com/sites/team/Ablage/123",
            TaetigkeitFormat = new Hervorhebung(false, false, null, null, Html: html)
        };
        var text = new StringBuilder();
        OutlookKalender.LinksAnhaengen(text, z);
        string t = text.ToString();
        StringAssert.Contains(t, "Ort-Link: https://maps.example.com/?q=1");
        StringAssert.Contains(t, "Auftrag-Link: https://example.sharepoint.com/sites/team/Ablage/123");
        StringAssert.Contains(t, "Link (Tätigkeit „Herr Muster“): tel:+498331123456");
        Assert.IsFalse(t.Contains(@"C:\Daten"), "Ordner auf dem PC gehören nicht in den Termin");
    }

    [TestMethod]
    public void Ohne_Links_bleibt_der_Termin_wie_er_war()
    {
        var text = new StringBuilder("Org: A");
        OutlookKalender.LinksAnhaengen(text, new PlanZeile());
        Assert.AreEqual("Org: A", text.ToString());
    }

    [TestMethod]
    public void Lokaler_Ordner_wird_zur_Web_Adresse()
    {
        var zuordnungen = new List<(string SharePoint, string Lokal)>
        {
            ("https://example.sharepoint.com/:f:/r/sites/team/Shared Documents", @"C:\Users\name\Firma\Team - Dokumente"),
            ("https://example.sharepoint.com/:f:/r/sites/team/Shared Documents/Fertig", @"C:\Users\name\Firma\Team - Dokumente\Fertig"),
        };
        Assert.AreEqual("https://example.sharepoint.com/:f:/r/sites/team/Shared%20Documents/Ablage/Auftr%C3%A4ge%20123",
            OneDrivePfad.WebAdresse(@"C:\Users\name\Firma\Team - Dokumente\Ablage\Aufträge 123", zuordnungen));
        // Längster passender Anfang gewinnt
        Assert.AreEqual("https://example.sharepoint.com/:f:/r/sites/team/Shared%20Documents/Fertig/123",
            OneDrivePfad.WebAdresse(@"C:\Users\name\Firma\Team - Dokumente\Fertig\123\", zuordnungen));
        // Ähnlicher Name ist kein Treffer
        Assert.IsNull(OneDrivePfad.WebAdresse(@"C:\Users\name\Firma\Team - Dokumente2\123", zuordnungen));
    }
}
