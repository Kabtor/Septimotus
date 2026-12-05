// =====================================================================
//  HauptFenster.Offline.cs – Offline-Kopie schreiben und rote Warnung (1.327)
// =====================================================================
//  Normaler Betrieb: Ein Takt im Hintergrund schreibt die ganze Datenbank
//  etwa alle 30 Minuten nach %LOCALAPPDATA%\Wochenplaner\Offline
//  (Daten/OfflineKopie.cs). Das Fenster bleibt dabei bedienbar.
//  Datenschutz: Die Kopie enthält auch Urlaub und Krank. Darum bekommt sie
//  nur, wer Urlaub/Krank ohnehin sehen darf (Recht "urlaub", Steuerer).
//  Bei allen anderen wird eine alte Kopie gelöscht.
//
//  Offline gestartet (Netz weg, beim Start "Ja" gewählt): unten rote
//  Warnung mit dem Stand der Kopie, alles nur lesen.
//  VBA-Vergleich: Application.OnTime, das alle 30 Minuten eine Sicherung
//  speichert, und ein rotes Feld in der Statusleiste "SCHREIBGESCHÜTZT".
// =====================================================================

using System.Windows;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Ein Takt für das ganze Programm (nicht je Fenster).</summary>
    private static DispatcherTimer? _offlineTakt;
    private static bool _offlineLaeuft;
    private static readonly TimeSpan OfflineAbstand = TimeSpan.FromMinutes(30);

    private void OfflineEinrichten()
    {
        if (_db == null) return;
        if (OfflineKopie.Modus)
        {
            OfflineHinweisZeigen();
            return;
        }
        if (_offlineTakt != null) return;
        // Erster Lauf 2 Minuten nach dem Start (der Start soll nicht langsamer werden), dann alle 5 Minuten
        // nachsehen, ob die Kopie älter als 30 Minuten ist.
        _offlineTakt = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMinutes(2) };
        _offlineTakt.Tick += (_, _) =>
        {
            _offlineTakt!.Interval = TimeSpan.FromMinutes(5);
            OfflineKopieAuffrischen();
        };
        _offlineTakt.Start();
    }

    /// <summary>Kopie im Hintergrund neu schreiben, wenn sie fehlt oder älter als 30 Minuten ist.</summary>
    private async void OfflineKopieAuffrischen(bool sofort = false)
    {
        var db = _db;
        if (db == null || db.Einstellungen.OfflineGeoeffnet || _offlineLaeuft) return;
        if (!_darfUrlaub)
        {
            // Darf Urlaub/Krank nicht sehen: keine Kopie mit diesen Daten auf dem Rechner lassen
            try
            {
                foreach (var datei in new[] { OfflineKopie.Datei, OfflineKopie.Datei + ".neu" })
                    if (System.IO.File.Exists(datei)) System.IO.File.Delete(datei);
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Offline-Kopie löschen", f); }
            return;
        }
        if (!sofort && OfflineKopie.Stand() is var (stand, _) && DateTime.Now - stand < OfflineAbstand) return;

        _offlineLaeuft = true;
        try
        {
            var uhr = System.Diagnostics.Stopwatch.StartNew();
            int zeilen = await Task.Run(() => OfflineKopie.Erstellen(db));
            Leistungsprotokoll.Notiz($"Offline-Kopie geschrieben: {uhr.ElapsedMilliseconds} ms" + (zeilen >= 0 ? $", {zeilen} Zeilen" : ""));
        }
        catch (Exception f)
        {
            // Netz weg o. Ä.: die alte Kopie bleibt, beim nächsten Takt wieder versuchen
            Fehlerprotokoll.Schreiben("Offline-Kopie schreiben", f);
        }
        finally { _offlineLaeuft = false; }
    }

    /// <summary>Rote Warnung unten: Offline-Kopie, nur lesen, mit Stand.</summary>
    private void OfflineHinweisZeigen()
    {
        string stand = OfflineKopie.Stand() is var (zeit, _) ? $"{zeit:ddd dd.MM.yyyy, HH:mm} Uhr" : "unbekannt";
        VerbindungsHinweis.Text = $"OFFLINE-KOPIE · nur lesen · Stand {stand} · Spätere Änderungen fehlen. " +
                                  "Für den aktuellen Stand den Planer mit Netz neu starten.";
        VerbindungsHinweisFeld.ToolTip = "Die Datenbank war beim Start nicht erreichbar. Gezeigt wird die Kopie auf diesem Rechner:\n" +
                                         OfflineKopie.Datei + (OfflineKopie.Stand() is var (_, quelle) ? "\nKopiert von: " + quelle : "");
        VerbindungsHinweisFeld.Visibility = Visibility.Visible;
    }
}
