// =====================================================================
//  HauptFenster.Aktualisierung.cs – beim Start nach einer neuen Version fragen
// =====================================================================
//  Die eigentliche Arbeit (suchen, laden, prüfen, auspacken, Dateien
//  tauschen) steht in Daten/Aktualisierung.cs. Hier nur die Fragen an
//  den Nutzer.
//  1.620: Standard ist „automatisch“: neue Version still im Hintergrund
//  laden, beim Schließen des Planers einspielen. Ohne Haken im Zahnrad
//  („Neue Versionen automatisch installieren“) wird wie bisher gefragt.
//  Aus, solange in planer.einstellungen.json keine "UpdateQuelle" steht
//  (der interne Planer: dort holt Wochenplaner_starten.vbs die Updates).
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
            "Soll der Planer beim Start auf GitHub nachsehen, ob es eine neue Version gibt, und sie automatisch installieren?\n\n" +
            "Dabei erfährt GitHub (Microsoft) die IP-Adresse dieses Rechners, wie bei jedem Aufruf einer Webseite. " +
            "Sonst wird nichts gesendet, keine Daten aus dem Plan. Eine neue Version wird im Hintergrund geladen " +
            "und eingespielt, wenn du den Planer das nächste Mal schließt.\n\n" +
            "Ändern geht jederzeit: Zahnrad › „Beim Start nach neuen Versionen suchen“ bzw. „Neue Versionen automatisch installieren“.",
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

        // 1.620: automatisch installieren (Standard an); ohne Haken wird beim Start gefragt
        var auto = new System.Windows.Controls.MenuItem
        {
            Header = "Neue Versionen automatisch installieren", IsCheckable = true, IsChecked = einst.UpdateAutomatisch,
            IsEnabled = einst.UpdateSuchen,
            ToolTip = "Lädt eine neue Version im Hintergrund und spielt sie ein, wenn du den Planer schließt. Ohne Haken wird beim Start gefragt.",
        };
        auto.Click += (_, _) =>
        {
            try
            {
                einst.WertSpeichern("UpdateAutomatisch", auto.IsChecked ? "true" : "false");
                Statuszeile.Text = auto.IsChecked ? "Neue Versionen werden automatisch installiert (beim Schließen des Planers)."
                                                  : "Vor jeder neuen Version wird wieder gefragt.";
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Update-Automatik", f); Statuszeile.Text = "Konnte nicht gespeichert werden: " + f.Message; }
        };
        menue.Items.Add(auto);

        // 1.620: Update liegt schon bereit: auf Wunsch gleich einspielen statt erst beim Schließen
        if (Aktualisierung.Bereit is { } bereit)
        {
            var jetzt = new System.Windows.Controls.MenuItem { Header = $"Version {bereit.Version} jetzt installieren (Planer startet neu)" };
            jetzt.Click += (_, _) =>
            {
                try
                {
                    Aktualisierung.Bereit = null;   // nicht beim Beenden ein zweites Mal
                    Aktualisierung.Starten(bereit.Ordner);
                    Application.Current.Shutdown();
                }
                catch (Exception f)
                {
                    Fehlerprotokoll.Schreiben("Update jetzt", f, vonHand: true);
                    Statuszeile.Text = "Das Update hat nicht geklappt: " + Fehlerprotokoll.Verstaendlich(f);
                }
            };
            menue.Items.Add(jetzt);
        }
    }

    /// <summary>Nach dem Start im Hintergrund nachsehen (App.xaml.cs). Der Planer ist währenddessen ganz normal bedienbar.</summary>
    public async void UpdatePruefen()
    {
        try
        {
            if (Aktualisierung.LetztesFehlgeschlagen())
                Statuszeile.Text = "Das letzte Update konnte nicht kopiert werden (Datei gesperrt?). Es läuft die bisherige Version.";
            else if (Aktualisierung.GeradeAktualisiert() is { } neueVersion)
                Statuszeile.Text = $"Der Planer wurde auf Version {neueVersion} aktualisiert.";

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

            // 1.620: automatisch = still laden, beim Schließen einspielen (Aktualisierung.BeimBeendenEinspielen)
            if (einst.UpdateAutomatisch)
            {
                try
                {
                    string ordner = await Aktualisierung.VorbereitenAsync(angebot);
                    Aktualisierung.Bereit = (angebot.Version, ordner);
                    Statuszeile.Text = $"Neue Version {angebot.Version} ist geladen und wird beim Schließen des Planers installiert.";
                }
                catch (Exception f)
                {
                    // still: nur Protokoll und Statuszeile, beim nächsten Start wird es wieder versucht
                    Fehlerprotokoll.Schreiben("Update automatisch laden", f);
                    Statuszeile.Text = $"Neue Version {angebot.Version} konnte nicht geladen werden, nächster Versuch beim nächsten Start.";
                }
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
