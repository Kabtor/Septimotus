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
    /// <summary>
    /// 1.284 (Datenschutz): Darf der Planer im Internet nachsehen? Beim allerersten Mal fragen. Eine Quelle im
    /// Internet (github:) erfährt dabei die IP-Adresse des Rechners, wie bei jedem Aufruf einer Webseite;
    /// sonst wird nichts gesendet. Ein Ordner im Netz braucht keine Frage.
    /// </summary>
    private bool UpdateSuchenErlaubt(Einstellungen einst)
    {
        if (!einst.UpdateSuchen) return false;
        if (einst.UpdateHinweis || !einst.UpdateQuelle.StartsWith("github:", StringComparison.OrdinalIgnoreCase)) return true;
        bool ja = Meldung.Show(this,
            "Soll der Planer beim Start auf GitHub nachsehen, ob es eine neue Version gibt?\n\n" +
            "Dabei erfährt GitHub (Microsoft) die IP-Adresse dieses Rechners, wie bei jedem Aufruf einer Webseite. " +
            "Sonst wird nichts gesendet, keine Daten aus dem Plan. Installiert wird nie ohne Rückfrage.\n\n" +
            "Ändern geht jederzeit: Zahnrad › „Beim Start nach neuen Versionen suchen“.",
            "Nach Updates suchen?", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Ja, nachsehen", "Nein, nie" }) == MessageBoxResult.Yes;
        try
        {
            einst.WertSpeichern("UpdateSuchen", ja ? "true" : "false");
            einst.WertSpeichern("UpdateHinweis", "true");
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Update-Hinweis", f); }
        return ja;
    }

    /// <summary>Zahnrad-Menü: Haken „Beim Start nach neuen Versionen suchen“ (nur wenn eine Update-Quelle eingestellt ist).</summary>
    private void UpdatePunktAnhaengen(System.Windows.Controls.ContextMenu menue)
    {
        Einstellungen einst;
        try { einst = Einstellungen.Laden(); } catch { return; }
        if (string.IsNullOrWhiteSpace(einst.UpdateQuelle)) return;
        var punkt = new System.Windows.Controls.MenuItem
        {
            Header = "Beim Start nach neuen Versionen suchen", IsCheckable = true, IsChecked = einst.UpdateSuchen,
            ToolTip = "Fragt beim Start bei der Update-Quelle nach (" + einst.UpdateQuelle + "). Installiert wird nie ohne Rückfrage.",
        };
        punkt.Click += (_, _) =>
        {
            try
            {
                einst.WertSpeichern("UpdateSuchen", punkt.IsChecked ? "true" : "false");
                einst.WertSpeichern("UpdateHinweis", "true");
                Statuszeile.Text = punkt.IsChecked ? "Der Planer sucht beim nächsten Start nach neuen Versionen."
                                                   : "Der Planer sucht nicht mehr nach neuen Versionen.";
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Update-Haken", f); Statuszeile.Text = "Konnte nicht gespeichert werden: " + f.Message; }
        };
        menue.Items.Add(punkt);
    }

    /// <summary>Nach dem Start im Hintergrund nachsehen (App.xaml.cs). Der Planer ist währenddessen ganz normal bedienbar.</summary>
    public async void UpdatePruefen()
    {
        try
        {
            if (Aktualisierung.LetztesFehlgeschlagen())
                Statuszeile.Text = "Das letzte Update konnte nicht kopiert werden (Datei gesperrt?). Es läuft die bisherige Version.";

            var einst = Einstellungen.Laden();
            string quelle = einst.UpdateQuelle;
            if (string.IsNullOrWhiteSpace(quelle) || !UpdateSuchenErlaubt(einst)) return;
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
                    "Neue Version", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Jetzt aktualisieren", "Später" }) != MessageBoxResult.Yes)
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
            Meldung.Show(this, "Das Update hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f) + "\n\nDer Planer läuft in der bisherigen Version weiter.",
                         "Neue Version", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }
}
