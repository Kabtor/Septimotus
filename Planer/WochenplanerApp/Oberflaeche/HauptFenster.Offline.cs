// =====================================================================
//  HauptFenster.Offline.cs – Offline-Kopie schreiben und rote Warnung (1.327)
// =====================================================================
//  Normaler Betrieb: Ein Takt im Hintergrund schreibt die ganze Datenbank
//  etwa alle 30 Minuten nach %LOCALAPPDATA%\Wochenplaner\Offline
//  (Daten/OfflineKopie.cs). Das Fenster bleibt dabei bedienbar.
//  Datenschutz (1.465, Anwender 07.12.2026): Die Kopie bekommt jeder, mit
//  denselben Rechten wie online. Wer Urlaub/Krank nicht sehen darf (kein
//  Recht "urlaub"), bekommt eine Kopie, in der dort schon "Abwesend" steht
//  (OfflineKopie.UrlaubAbdecken), auch in der Datei selbst.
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
        if (Uebungsmodus.Aktiv)
        {
            // 1.475: Übung: keine Offline-Kopie, dafür der deutliche Balken
            VerbindungsHinweis.Text = Uebungsmodus.Hinweistext;
            VerbindungsHinweisFeld.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0xB8, 0x5C, 0x00));
            VerbindungsHinweisFeld.ToolTip = "Erfundene Daten in " + Uebungsmodus.Datei + "\nDie Einstellungen des Planers bleiben unverändert.";
            VerbindungsHinweisFeld.Visibility = Visibility.Visible;
            return;
        }
        if (Testmodus.Aktiv)
        {
            // 1.671: Testmodus: keine Offline-Kopie (sie würde die Testdaten verteilen), dafür ein roter Balken
            TestmodusBalkenZeigen();
            return;
        }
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
        if (db == null || db.Einstellungen.OfflineGeoeffnet || _offlineLaeuft || Verbindungslage.Weg) return;
        // Liegt noch eine Kopie MIT Urlaub/Krank da (z. B. von einem Steuerer an diesem Rechner), sofort abgedeckt neu schreiben
        if (!_darfUrlaub && OfflineKopie.Vorhanden && !OfflineKopie.Abgedeckt) sofort = true;
        if (!sofort && OfflineKopie.Stand() is var (stand, _) && DateTime.Now - stand < OfflineAbstand) return;
        // 1.784 (Anwender 29.12.2026: „2 min passt schon, wenn man das nie gleichzeitig mit dem Pool-Einlesen macht“):
        // Liest der Auftragspool gerade ein, in 30 Sekunden noch einmal schauen. VBA-Vergleich: Application.OnTime Now + 30 s.
        if (PoolArbeitLaeuft)
        {
            Leistungsprotokoll.Notiz("Offline-Kopie wartet: Auftragspool liest gerade ein");
            _ = Task.Delay(TimeSpan.FromSeconds(30)).ContinueWith(_ => Dispatcher.BeginInvoke(() => OfflineKopieAuffrischen(sofort)));
            return;
        }

        bool mitUrlaub = _darfUrlaub;
        int? ich = _benutzer?.Id;
        _offlineLaeuft = true;
        try
        {
            var uhr = System.Diagnostics.Stopwatch.StartNew();
            int zeilen;
            try { zeilen = await Task.Run(() => OfflineKopie.Erstellen(db, mitUrlaub, ich)); }
            catch (Exception erster)
            {
                // 1.463: Kurzer Verbindungsabbruch (z. B. Azure schließt die Verbindung beim Anmelden):
                // nach 10 Sekunden ein zweiter Versuch, erst wenn der auch scheitert, steht es im fehler.log.
                // VBA-Vergleich: On Error -> Application.Wait 10 s -> Resume (einmal).
                Leistungsprotokoll.Notiz($"Offline-Kopie: erster Versuch gescheitert ({erster.Message.Split('\n')[0]}), neuer Versuch in 10 s");
                await Task.Delay(TimeSpan.FromSeconds(10));
                zeilen = await Task.Run(() => OfflineKopie.Erstellen(db, mitUrlaub, ich));
            }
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
