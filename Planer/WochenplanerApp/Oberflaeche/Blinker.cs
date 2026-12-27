// =====================================================================
//  Blinker.cs – gemeinsamer Takt für blinkende Zellen (Spalte Erledigt)
// =====================================================================
//  Bis 1.740 blinkte jede Zelle mit einer eigenen Animation (Storyboard im
//  Stil-Trigger). WPF ließ diese Animation manchmal weiterlaufen, obwohl
//  nichts mehr fehlte (Anwender 27.12.2026: „der blinkt trotz Aufmaß“),
//  z. B. wenn die Tabelle Zeilen wiederverwendet.
//  Jetzt: Der Trigger setzt nur noch Opacity = {Binding Stufe1, Source=Blinker}.
//  Endet der Trigger, fällt der Setter weg und die Zelle ist sofort normal –
//  ohne Animation, die hängen bleiben kann. Ein Takt für alle Zellen.
//  VBA-Vergleich: ein einziges Application.OnTime, das eine Variable
//  umschaltet, statt je Zelle eine eigene Schleife.
// =====================================================================

using System.ComponentModel;
using System.Windows.Threading;

namespace Wochenplaner.Oberflaeche;

public sealed class Blinker : INotifyPropertyChanged
{
    public static Blinker Instanz { get; } = new();
    public event PropertyChangedEventHandler? PropertyChanged;

    private readonly DateTime _start = DateTime.Now;
    private DispatcherTimer? _takt;

    /// <summary>Deckkraft für Stufe 1 (langsam, 1 s), 2 (0,5 s), 3 (schnell, 0,2 s).</summary>
    public double Stufe1 { get; private set; } = 1;
    public double Stufe2 { get; private set; } = 1;
    public double Stufe3 { get; private set; } = 1;

    private Blinker() { }

    /// <summary>Takt starten (einmal, beim ersten Hauptfenster). Läuft im Fenster-Thread.</summary>
    public void Starten()
    {
        if (_takt != null) return;
        _takt = new DispatcherTimer(DispatcherPriority.Render) { Interval = TimeSpan.FromMilliseconds(50) };
        _takt.Tick += (_, _) => Weiter();
        _takt.Start();
    }

    /// <summary>Wie die alte Animation: 1 → 0,2 → 1 hin und her (Dauer = eine Richtung).</summary>
    private static double Wert(double sekunden, double dauer)
    {
        double t = sekunden % (2 * dauer) / dauer;          // 0..2
        double anteil = t <= 1 ? t : 2 - t;                 // 0..1..0
        return Math.Round(1 - 0.8 * anteil, 2);
    }

    private void Weiter()
    {
        double s = (DateTime.Now - _start).TotalSeconds;
        Setzen(nameof(Stufe1), Wert(s, 1.0), v => Stufe1 = v, Stufe1);
        Setzen(nameof(Stufe2), Wert(s, 0.5), v => Stufe2 = v, Stufe2);
        Setzen(nameof(Stufe3), Wert(s, 0.2), v => Stufe3 = v, Stufe3);
    }

    private void Setzen(string name, double neu, Action<double> setzen, double alt)
    {
        if (Math.Abs(neu - alt) < 0.005) return;
        setzen(neu);
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}
