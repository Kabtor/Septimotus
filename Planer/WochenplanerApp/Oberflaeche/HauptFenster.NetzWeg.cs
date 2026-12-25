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
            WiederDaPruefenStarten();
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

    // -----------------------------------------------------------------
    //  1.700 (Anwender 25.12.2026: nach einem kurzen Abbruch um 17:07 blieb ein Fenster auf
    //  „KEINE VERBINDUNG · nur lesen“, obwohl die Datenbank erreichbar war): eigener Prüftakt,
    //  unabhängig vom Mehrnutzer-Takt der Fenster. Alle 20 s im Hintergrund eine kleine Abfrage
    //  über eine FRISCHE Verbindung (abgebrochene Verbindungen im Pool werden vorher verworfen).
    //  Klappt sie, gilt das Netz als wieder da – für alle Fenster.
    //  VBA-Vergleich: Application.OnTime alle 20 s „ist das Laufwerk wieder da?“.
    // -----------------------------------------------------------------
    private static System.Windows.Threading.DispatcherTimer? _wiederDaTakt;
    private static bool _wiederDaLaeuft;

    private void WiederDaPruefenStarten()
    {
        if (_wiederDaTakt != null || _db == null) return;
        var db = _db;
        _wiederDaTakt = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(20) };
        _wiederDaTakt.Tick += async (_, _) =>
        {
            if (!Verbindungslage.Weg) { _wiederDaTakt?.Stop(); _wiederDaTakt = null; return; }
            if (_wiederDaLaeuft) return;
            _wiederDaLaeuft = true;
            try
            {
                var probe = Task.Run(() =>
                {
                    try { Microsoft.Data.SqlClient.SqlConnection.ClearAllPools(); } catch (Exception) { /* nur SQL Server */ }
                    db.AnwesendeSitzungen();   // wirft, solange keine Verbindung besteht
                });
                // höchstens 45 s warten; hängt die Abfrage, gilt es als „noch weg“
                if (await Task.WhenAny(probe, Task.Delay(TimeSpan.FromSeconds(45))) == probe && probe.IsCompletedSuccessfully)
                    Verbindungslage.WiederDa();
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Verbindung wieder da? (Prüftakt)", f); }
            finally { _wiederDaLaeuft = false; }
        };
        _wiederDaTakt.Start();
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
