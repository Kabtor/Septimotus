// =====================================================================
//  HauptFenster.Testmodus.cs – Strg + X › Testmodus (1.671)
// =====================================================================
//  Starten: Kopie der Datenbank im Hintergrund ziehen (Daten/Testmodus.cs),
//  dann Planer neu starten. Im Testmodus: roter Balken oben, gespieltes
//  Datum änderbar (gilt sofort in allen Fenstern), Beenden = Neustart echt.
//  VBA-Vergleich: wie ein Makro, das eine Kopie speichert und öffnet.
// =====================================================================

using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Roter Balken oben, solange der Testmodus läuft.</summary>
    private void TestmodusBalkenZeigen()
    {
        VerbindungsHinweis.Text = Testmodus.Hinweistext;
        VerbindungsHinweisFeld.Background = new SolidColorBrush(Color.FromRgb(0xC0, 0x00, 0x00));
        VerbindungsHinweisFeld.ToolTip = "Kopie der Datenbank in " + Testmodus.Datei +
                                         "\nMails, Outlook und Plugin-Zugriffe nach außen (Bestellportal, SAP …) sind gesperrt." +
                                         "\nAusnahmen zeigt das jeweilige Fenster mit einem orangen Balken." +
                                         "\nDie Einstellungen des Planers bleiben unverändert.";
        VerbindungsHinweisFeld.Visibility = Visibility.Visible;
    }

    /// <summary>Nach dem Strg + X-Fenster: Testmodus starten, Datum ändern oder beenden.</summary>
    private async void TestmodusBehandeln(BenutzerWechsel fenster)
    {
        if (_db == null) return;
        if (fenster.TestHeuteGeaendert && Testmodus.Aktiv)
        {
            Testmodus.Heute = fenster.TestHeute;
            foreach (var f in AlleFenster.ToList())
            {
                f.TestmodusBalkenZeigen();
                f.NeuLaden(weitersagen: false);
            }
            StatusMelden("Testmodus: heute ist jetzt der " + Datumshilfe.AnzeigeMitWochentag(Datumshilfe.Heute));
        }
        if (fenster.TestmodusBeenden)
        {
            if (Meldung.Show("Testmodus beenden? Der Planer startet neu, mit der echten Datenbank.\n\n" +
                             "Die Testkopie bleibt liegen und wird beim nächsten Testmodus überschrieben.",
                             "Testmodus", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
            Testmodus.Beenden();
            Testmodus.Neustarten();
            Application.Current.Shutdown();
            return;
        }
        if (!fenster.TestmodusStarten) return;
        if (Meldung.Show("Testmodus starten?\n\n" +
                         "1. Der Planer zieht eine Kopie der Datenbank (bei SQL Server bis etwa eine Minute).\n" +
                         "2. Er startet neu und arbeitet nur in der Kopie" +
                         (fenster.TestHeute is { } h ? $", „heute“ ist der {Datumshilfe.AnzeigeMitWochentag(h)}" : "") + ".\n" +
                         "3. Mails, Outlook, Bestellportal und SAP sind gesperrt.\n" +
                         "   Ausnahmen zeigt das jeweilige Fenster mit einem orangen Balken.\n\n" +
                         "Andere Fenster des Planers schließen sich mit.",
                         "Testmodus", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
        var db = _db;
        DateOnly? heute = fenster.TestHeute;
        Mouse.OverrideCursor = Cursors.Wait;
        StatusMelden("Testmodus: Kopie der Datenbank wird gezogen …");
        string? fehler;
        try { fehler = await Task.Run(() => Testmodus.Vorbereiten(db, heute)); }
        finally { Mouse.OverrideCursor = null; }
        if (fehler != null)
        {
            Meldung.Show("Die Kopie hat nicht geklappt:\n\n" + fehler, "Testmodus", MessageBoxButton.OK, MessageBoxImage.Warning);
            StatusMelden("Testmodus: Kopie fehlgeschlagen.");
            return;
        }
        Testmodus.Neustarten();
        Application.Current.Shutdown();
    }
}
