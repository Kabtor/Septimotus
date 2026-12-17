// =====================================================================
//  HauptFenster.NetzWeg.cs – Netz weg: still die Offline-Kopie (1.592)
// =====================================================================
//  Anwender 17.12.2026: Wer nichts einträgt, soll bei einem kurzen
//  Netzausfall (Mobilfunk) keine Meldungsflut bekommen. Darum:
//    * Netz weg (Daten/Verbindungslage.cs): Wochen, die nicht schon im
//      Speicher sind, kommen aus der Offline-Kopie dieses Rechners (nur
//      lesen), unten steht ein roter Hinweis mit ihrem Stand. Eintragen ist
//      gesperrt (Zelle geht nicht auf).
//    * Netz wieder da (Mehrnutzer-Takt prüft alle 20 s): Hinweis weg, die
//      Woche wird frisch aus der Datenbank geladen.
//  VBA-Vergleich: wie ein Makro, das bei fehlendem Netzlaufwerk still die
//  lokale Sicherungskopie schreibgeschützt öffnet.
// =====================================================================

using System.Windows;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // Eine Verbindung zur Offline-Kopie für alle Fenster; neu, wenn die Datei neuer ist
    private static PlanerDatenbank? _offlineDb;
    private static DateTime _offlineDbStand;
    private bool _netzLageAbonniert;

    /// <summary>Datenbank auf der Offline-Kopie (nur lesen), null = keine Kopie da oder nicht lesbar.</summary>
    private PlanerDatenbank? OfflineDb()
    {
        try
        {
            if (_db == null || !OfflineKopie.Vorhanden) return null;
            var stand = System.IO.File.GetLastWriteTime(OfflineKopie.Datei);
            if (_offlineDb == null || stand != _offlineDbStand)
            {
                var e = _db.Einstellungen.Kopie();
                OfflineKopie.Umstellen(e);
                _offlineDb = new PlanerDatenbank(e);
                _offlineDbStand = stand;
            }
            return _offlineDb;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Offline-Kopie öffnen (Netz weg)", f);
            return null;
        }
    }

    /// <summary>Einmal je Fenster anmelden (beim Laden).</summary>
    private void NetzLageEinrichten()
    {
        if (_netzLageAbonniert) return;
        _netzLageAbonniert = true;
        Action<bool> handler = weg => Dispatcher.BeginInvoke(() => NetzLageGeaendert(weg));
        Verbindungslage.Geaendert += handler;
        Closed += (_, _) => Verbindungslage.Geaendert -= handler;
    }

    private void NetzLageGeaendert(bool weg)
    {
        if (weg)
        {
            NetzWegHinweis();
            return;
        }
        VerbindungsHinweisFeld.Visibility = Visibility.Collapsed;
        // Offline-Kopie loslassen, sonst kann sie nachher nicht neu geschrieben werden (Datei wäre noch offen)
        _offlineDb = null;
        try { Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        Statuszeile.Text = $"Verbindung zur Datenbank wieder da ({DateTime.Now:HH:mm:ss}).";
        _wochenStand = "";
        NeuLaden(weitersagen: false);
    }

    /// <summary>Roter Hinweis unten: keine Verbindung, nur lesen, Stand der Offline-Kopie.</summary>
    private void NetzWegHinweis()
    {
        if (Verbindungslage.WegSeit is not { } seit) return;
        string kopie = OfflineKopie.Stand() is var (zeit, _) ? $"Ältere Wochen aus der Offline-Kopie vom {zeit:dd.MM. HH:mm} Uhr. " : "";
        VerbindungsHinweis.Text = $"KEINE VERBINDUNG seit {seit:HH:mm} Uhr · nur lesen · {kopie}" +
                                  "Der Planer verbindet sich von selbst wieder, sobald das Netz da ist.";
        VerbindungsHinweisFeld.Background = new SolidColorBrush(Color.FromRgb(0xB0, 0x20, 0x20));
        VerbindungsHinweisFeld.ToolTip = "Netz, VPN oder Mobilfunk weg. Eintragen ist so lange gesperrt.";
        VerbindungsHinweisFeld.Visibility = Visibility.Visible;
    }
}
