// =====================================================================
//  KartenStapel.cs – Termine eines Tages in der Monatsansicht (My-Planer)
// =====================================================================
//  1.723 (Bericht Bedienbarkeit, Punkt 25): Passen nicht alle Termine in
//  die Tageszelle, zeigt der Stapel nur die ganz passenden und darunter
//  „+ 2 weitere“. Ein Klick darauf öffnet den Tag. Die Wochenhöhe bleibt.
//  Per Tastatur: Tab geht nur durch die sichtbaren Termine und danach auf
//  „+ 2 weitere“; Enter öffnet dann den Tag (MyPlaner.TastaturImGitter).
//  VBA-Vergleich: wie eine Zelle, die statt „###“ einen Hinweis zeigt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public sealed class KartenStapel : Panel
{
    private readonly TextBlock _mehr;
    private readonly Action _mehrKlick;
    private (Brush? Hinter, Brush? Schrift)? _vorher;

    /// <summary>Wie viele Termine gerade nicht zu sehen sind (0 = alle passen).</summary>
    public int Versteckt { get; private set; }

    /// <summary>Termine, die gerade zu sehen sind (für Tab).</summary>
    public IEnumerable<UIElement> SichtbareKarten => Karten.Where(k => k.RenderSize.Height > 0);

    /// <summary>„+ n weitere“ per Tastatur markieren (true) oder die Markierung wegnehmen.</summary>
    public void MehrMarkieren(bool an)
    {
        if (an && _vorher == null)
        {
            _vorher = (_mehr.Background, _mehr.Foreground);
            _mehr.Background = Rahmenfarben.Pinsel("FokusFarbe");
            _mehr.Foreground = Farben.Helligkeit((_mehr.Background as SolidColorBrush)?.Color ?? Colors.Black) > 140 ? Brushes.Black : Brushes.White;
            _mehr.BringIntoView();
            Vorlesen.Sagen(_mehr, _mehr.Text + ". Enter öffnet den Tag mit allen Terminen.");
        }
        else if (!an && _vorher is { } v)
        {
            _mehr.Background = v.Hinter;
            _mehr.Foreground = v.Schrift;
            _vorher = null;
        }
    }

    public bool MehrMarkiert => _vorher != null;

    public void MehrOeffnen() => _mehrKlick();

    public KartenStapel(Action mehrKlick)
    {
        _mehrKlick = mehrKlick;
        _mehr = new TextBlock
        {
            FontSize = 11, FontWeight = FontWeights.SemiBold, Margin = new Thickness(4, 0, 0, 0), Cursor = Cursors.Hand,
            TextDecorations = TextDecorations.Underline, ToolTip = "Den Tag mit allen Terminen öffnen",
        };
        _mehr.MouseLeftButtonDown += (_, e) => { mehrKlick(); e.Handled = true; };
        Children.Add(_mehr);
    }

    private IEnumerable<UIElement> Karten => InternalChildren.Cast<UIElement>().Where(c => !ReferenceEquals(c, _mehr));

    protected override Size MeasureOverride(Size verfuegbar)
    {
        double breite = 0, hoehe = 0;
        var frei = new Size(verfuegbar.Width, double.PositiveInfinity);
        foreach (var k in Karten) { k.Measure(frei); breite = Math.Max(breite, k.DesiredSize.Width); hoehe += k.DesiredSize.Height; }
        _mehr.Measure(frei);
        return new Size(double.IsInfinity(verfuegbar.Width) ? breite : verfuegbar.Width,
                        double.IsInfinity(verfuegbar.Height) ? hoehe : Math.Min(hoehe, verfuegbar.Height));
    }

    protected override Size ArrangeOverride(Size platz)
    {
        var karten = Karten.ToList();
        double summe = karten.Sum(k => k.DesiredSize.Height);
        bool allePassen = summe <= platz.Height + 0.5;
        double grenze = allePassen ? platz.Height : platz.Height - _mehr.DesiredSize.Height;
        double y = 0;
        int versteckt = 0;
        foreach (var k in karten)
        {
            double h = k.DesiredSize.Height;
            if (versteckt == 0 && y + h <= grenze + 0.5) { k.Arrange(new Rect(0, y, platz.Width, h)); y += h; }
            else { versteckt++; k.Arrange(new Rect(0, 0, 0, 0)); }
        }
        string text = versteckt == 0 ? "" : versteckt == 1 ? "+ 1 weiterer" : $"+ {versteckt} weitere";
        if (_mehr.Text != text) { _mehr.Text = text; System.Windows.Automation.AutomationProperties.SetName(_mehr, text); }
        Versteckt = versteckt;
        if (versteckt == 0) _mehr.Arrange(new Rect(0, 0, 0, 0));
        else _mehr.Arrange(new Rect(0, y, platz.Width, _mehr.DesiredSize.Height));
        return platz;
    }
}
