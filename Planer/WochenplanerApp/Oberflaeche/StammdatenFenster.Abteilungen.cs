// =====================================================================
//  StammdatenFenster.Abteilungen.cs – feste Infozeilen und Abteilungen (1.285)
// =====================================================================
//  Grunddaten › Einstellungen:
//    * "Feste Infozeilen": je Standort-Plangruppe beliebig viele Zeilen
//      mit eigenem Namen, die IMMER im Plan stehen (z. B. "Info Netz",
//      "Info Zähler"). Ohne feste Zeilen bleibt alles wie bisher (eine
//      Zeile "Info <Gruppe>").
//    * "Abteilungen" (nur Administratoren): neue Abteilung anlegen und
//      umbenennen. Eine neue Abteilung fängt leer an; Rollen, Orgs,
//      Qualifikationen, Fahrzeuggruppen und Einstellungen sind gemeinsam.
//  VBA-Vergleich: zwei kleine Listen mit "Neu", "Umbenennen", "▲▼".
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Ist die angemeldete Person Administrator (Recht 'benutzer_wechseln' oder 'erweiterungen')?</summary>
    private bool IstAdministrator()
    {
        if (BenutzerId is not int b) return false;
        try { return _db.HatRecht(b, "benutzer_wechseln") || _db.HatRecht(b, "erweiterungen"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
    }

    /// <summary>Abschnitt "Abteilungen" (nur Administratoren): Liste, neu anlegen, umbenennen.</summary>
    private FrameworkElement AbteilungenBauen()
    {
        var stapel = new StackPanel();
        var liste = new WrapPanel();
        void Fuellen()
        {
            liste.Children.Clear();
            foreach (var a in Sicher(() => _db.LadeAbteilungen()) ?? new())
            {
                var teil = new StackPanel { Orientation = Orientation.Horizontal };
                teil.Children.Add(new TextBlock { Text = a.Name + (a.Id == _db.AbteilungId ? "  (gerade gezeigt)" : ""),
                                                  Foreground = _schrift, VerticalAlignment = VerticalAlignment.Center });
                var umbenennen = new TextBlock { Text = "  ✎", Foreground = _leise, Cursor = Cursors.Hand,
                                                 VerticalAlignment = VerticalAlignment.Center, ToolTip = "Umbenennen" };
                umbenennen.MouseLeftButtonUp += (_, _) =>
                {
                    var neu = Eingabe.Frage(this, "Neuer Name der Abteilung:", "Abteilung umbenennen", a.Name, 0, "Umbenennen");
                    if (string.IsNullOrWhiteSpace(neu) || neu.Trim() == a.Name) return;
                    if (Sicher(() => _db.AbteilungUmbenennen(a.Id, neu))) Gespeichert();
                    Fuellen();
                };
                teil.Children.Add(umbenennen);
                if (a.Id != _db.AbteilungId)
                {
                    // 1.288: löschen, nur wenn die Abteilung leer ist (PlanerDatenbank.AbteilungLoeschen prüft das)
                    var loeschen = new TextBlock { Text = "  ✕", Foreground = _leise, Cursor = Cursors.Hand,
                                                   VerticalAlignment = VerticalAlignment.Center, ToolTip = "Löschen (nur wenn sie leer ist)" };
                    loeschen.MouseLeftButtonUp += (_, _) =>
                    {
                        // leer = einfach löschen, sonst "komplett löschen" mit Sicherung (AbteilungEntfernenDialog.cs)
                        if (AbteilungEntfernenDialog.Ausfuehren(this, _db, a.Id, a.Name, BenutzerId)) Gespeichert();
                        Fuellen();
                    };
                    teil.Children.Add(loeschen);
                }
                liste.Children.Add(new Border
                {
                    Child = teil, Background = Rahmenfarben.Pinsel("FlaecheHintergrund"), CornerRadius = new CornerRadius(10),
                    Padding = new Thickness(10, 3, 10, 3), Margin = new Thickness(0, 2, 6, 2)
                });
            }
        }
        Fuellen();
        stapel.Children.Add(liste);

        var formular = new Formular(this, 220);
        var name = formular.Zeile("Name der neuen Abteilung", Textfeld(null, 100), "z. B. „Team 4“", 260);
        var standort = formular.Zeile("Erster Standort (optional)", Textfeld(null, 50),
                                      "Legt gleich Standort und Plangruppe mit Infozeile an. Weitere unter „Standorte und Gruppen“.", 260);
        stapel.Children.Add(formular.Gitter);
        var anlegen = Knopf("Neue Abteilung anlegen", () =>
        {
            if (string.IsNullOrWhiteSpace(name.Text)) { Meldung.Show(this, "Bitte einen Namen eingeben.", "Neue Abteilung", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            if (Meldung.Show(this, $"Abteilung „{name.Text.Trim()}“ anlegen?\n\nSie fängt leer an. Zum Einrichten oben im Planer auf den " +
                                   "Abteilungsnamen klicken, in die neue Abteilung umschalten und dort Standorte, Mitarbeiter und " +
                                   "Fahrzeuge anlegen. Rollen, Orgs, Qualifikationen und Einstellungen gelten für alle Abteilungen.",
                             "Neue Abteilung", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
            if (Sicher(() => { _db.AbteilungAnlegen(name.Text, standort.Text); }))
            {
                Gespeichert();
                name.Clear(); standort.Clear();
                Fuellen();
                Meldung.Show(this, "Angelegt. Der Planer zeigt die Abteilungen nach einem Neustart oben am Abteilungsnamen zum Umschalten.",
                             "Neue Abteilung", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }, "Neue, leere Abteilung in dieser Datenbank");
        anlegen.IsEnabled = !_db.NurLesen;
        anlegen.HorizontalAlignment = HorizontalAlignment.Left;
        stapel.Children.Add(anlegen);
        return stapel;
    }
}
