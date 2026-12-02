// =====================================================================
//  HauptFenster.Aktualisierung.cs – beim Start nach einer neuen Version fragen
// =====================================================================
//  Die eigentliche Arbeit (suchen, laden, prüfen, auspacken, Dateien
//  tauschen) steht in Daten/Aktualisierung.cs. Hier nur die Fragen an
//  den Nutzer. Es wird NIE ohne Rückfrage aktualisiert.
//  Aus, solange in planer.einstellungen.json keine "UpdateQuelle" steht.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Nach dem Start im Hintergrund nachsehen (App.xaml.cs). Der Planer ist währenddessen ganz normal bedienbar.</summary>
    public async void UpdatePruefen()
    {
        try
        {
            if (Aktualisierung.LetztesFehlgeschlagen())
                Statuszeile.Text = "Das letzte Update konnte nicht kopiert werden (Datei gesperrt?). Es läuft die bisherige Version.";

            string quelle = Einstellungen.Laden().UpdateQuelle;
            var angebot = await Aktualisierung.SuchenAsync(quelle);
            if (angebot == null) return;

            // Installiert über die IT (kein Schreibrecht im Programmordner): nur Bescheid geben
            if (!Aktualisierung.ProgrammordnerBeschreibbar())
            {
                Statuszeile.Text = $"Neue Version {angebot.Version} verfügbar. Bitte über die IT bzw. das Softwareportal aktualisieren.";
                return;
            }

            string notizen = string.IsNullOrWhiteSpace(angebot.Notizen) ? ""
                : "\n\nNeu:\n" + (angebot.Notizen!.Length > 600 ? angebot.Notizen[..600] + " …" : angebot.Notizen);
            if (Meldung.Show(this,
                    $"Es gibt eine neue Version: {angebot.Version} (du hast {Programmversion.Nummer}).{notizen}\n\n" +
                    "Jetzt aktualisieren? Der Planer schließt sich dafür kurz und startet von selbst neu. " +
                    "Deine Einstellungen und Datenbanken bleiben, wie sie sind.\n\n" +
                    "Ungespeicherte Eingaben vorher speichern.",
                    "Neue Version", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            {
                Statuszeile.Text = $"Neue Version {angebot.Version} verfügbar (beim nächsten Start wird wieder gefragt).";
                return;
            }

            Statuszeile.Text = $"Version {angebot.Version} wird geladen …";
            string neu = await Aktualisierung.VorbereitenAsync(angebot);
            Aktualisierung.Starten(neu);
            Application.Current.Shutdown();   // schließt alle Fenster wie beim normalen Beenden
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Update", f);
            Meldung.Show(this, "Das Update hat nicht geklappt:\n\n" + f.Message + "\n\nDer Planer läuft in der bisherigen Version weiter.",
                         "Neue Version", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }
}
