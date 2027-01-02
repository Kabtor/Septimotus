// =====================================================================
//  HauptFenster.UrlaubSignal.cs – Knopf "Urlaub" meldet offene Anträge (1.499)
// =====================================================================
//  Wunsch Anwender 09.12.2026: Gibt es neue Urlaubsanträge, bekommt der
//  Knopf "Urlaub" bei den Steuerern (Recht 'urlaub') die Signalfarbe des
//  Designs und ein Ausrufezeichen ("Urlaub !"). Gezählt wird beim Laden
//  der Woche (höchstens alle 10 Sekunden) und jede Minute im Hintergrund,
//  damit auch Anträge von Kollegen bald auffallen. Seit 1.605 teilen sich
//  alle Fenster das Gezählte (höchstens 50 s alt), statt dass jedes
//  Fenster selbst fragt.
//  VBA-Vergleich: Application.OnTime, das jede Minute zählt und die Farbe
//  eines Buttons setzt.
// =====================================================================

using System.Windows;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private DispatcherTimer? _urlaubSignalTimer;
    private DateTime _urlaubSignalGeprueft = DateTime.MinValue;
    private bool _urlaubSignalLaeuft;
    private int _urlaubOffen;

    /// <summary>Offene Anträge zählen (im Hintergrund) und den Knopf setzen. sofort = auch wenn gerade erst gezählt.
    /// frisch (1.810) = nicht das von einem anderen Fenster Gezählte nehmen, sondern jetzt in der Datenbank zählen
    /// (nach Genehmigen/Ablehnen; vorher blieb das „!“ bis zu zwei Minuten stehen).</summary>
    private async void UrlaubSignalPruefen(bool sofort = false, bool frisch = false)
    {
        if (_urlaubSignalTimer == null)
        {
            _urlaubSignalTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(1) };
            _urlaubSignalTimer.Tick += (_, _) => { if (IsVisible) UrlaubSignalPruefen(sofort: true); };
            _urlaubSignalTimer.Start();
            Closed += (_, _) => _urlaubSignalTimer.Stop();
        }
        var db = _db;
        if (db == null || !_darfUrlaub) { UrlaubKnopfSetzen(0); return; }
        if (Verbindungslage.Weg) return;   // 1.592
        if ((_urlaubSignalLaeuft && !frisch) || (!sofort && DateTime.Now - _urlaubSignalGeprueft < TimeSpan.FromSeconds(10))) return;
        _urlaubSignalGeprueft = DateTime.Now;
        _urlaubSignalLaeuft = true;
        try
        {
            int anzahl = await Task.Run(() => db.OffeneUrlaubsantraege(frisch ? null : TimeSpan.FromSeconds(sofort ? 50 : 10)));
            if (_db == db) UrlaubKnopfSetzen(_darfUrlaub ? anzahl : 0);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        finally { _urlaubSignalLaeuft = false; }
    }

    /// <summary>Knopf "Urlaub" normal (0) oder mit Signalfarbe und "!" (offene Anträge).</summary>
    private void UrlaubKnopfSetzen(int anzahl)
    {
        if (anzahl == _urlaubOffen && (anzahl > 0) == (Symbole.Text(KnopfUrlaub) == "Urlaub !")) return;
        _urlaubOffen = anzahl;
        KnopfUrlaub.Content = anzahl > 0 ? "Urlaub !" : "Urlaub";
        KnopfUrlaub.ToolTip = anzahl > 0
            ? $"{anzahl} Urlaubsantr{(anzahl == 1 ? "ag wartet" : "äge warten")} auf Entscheidung. " +
              "Klick öffnet den Abwesenheitsplaner beim ersten Antrag (Doppelklick auf „beantragt“: Genehmigen oder Ablehnen). " +
              "Eigenen Urlaub beantragen: Rechtsklick auf den Knopf."
            : "Eigenen Urlaub beantragen, mit Überblick, wie viele schon fehlen";
        Symbole.Signal(KnopfUrlaub, anzahl > 0);
    }
}
