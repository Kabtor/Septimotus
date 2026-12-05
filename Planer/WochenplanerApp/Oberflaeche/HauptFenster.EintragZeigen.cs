// =====================================================================
//  HauptFenster.EintragZeigen.cs – "Im Plan zeigen" zeilengenau (1.371)
// =====================================================================
//  1.371 (Wunsch 05.12.2026): "Im Plan zeigen" (Terminfenster und
//  Rechtsklick im My-Planer) sprang bisher nur an den Anfang des Tages.
//  Jetzt:
//   * der Plan scrollt direkt zur Zeile des Eintrags (etwa ein Drittel
//     von oben, damit man die Nachbarzeilen noch sieht),
//   * die Zelle "Tätigkeit" wird ausgewählt (Cursor steht dort),
//   * die Zeile leuchtet ganz leicht auf (halbtransparent in der
//     Markierfarbe des Designs, dünner Rahmen in der Akzentfarbe) und
//     verblasst nach ein paar Sekunden.
//  Der Leuchtrahmen liegt wie der Zeilenrahmen über der Tabelle
//  (HauptFenster.xaml, "EintragLeuchten"), Klicks gehen hindurch.
//  VBA-Vergleich: Application.Goto Range, Scroll:=False, dann die Zeile
//  per Interior.Color kurz einfärben und mit OnTime wieder zurücksetzen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Eintrag, dessen Zeile gerade leuchtet (null = keiner).</summary>
    private int? _leuchtId;
    private DispatcherTimer? _leuchtUhr;
    private DateTime _leuchtStart;

    // Wie lange voll zu sehen, wie lange verblassen (Sekunden)
    private const double LeuchtVoll = 2.5, LeuchtVerblassen = 2.0;

    /// <summary>
    /// 1.371 (Wunsch 05.12.2026): in den normalen Plan an den Tag wechseln und dann zeilengenau zum Eintrag.
    /// Ohne Eintrag (neuer Termin) oder wenn die Zeile ausgeblendet ist: wie bisher an den Anfang des Tages.
    /// </summary>
    private void ZumEintrag(DateOnly tag, int? einsatzId)
    {
        ZumTag(tag);
        if (einsatzId is not int id) return;
        // Nach ScrolleZuTag (gleiche Priorität, kommt also danach), wenn die Tabelle die Zeilen gebaut hat
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => ZeileDesEintragsZeigen(id, tag));
    }

    private void ZeileDesEintragsZeigen(int id, DateOnly tag)
    {
        var zeile = _zeilen.FirstOrDefault(z => z.EinsatzId == id);
        if (zeile == null)
        {
            Statuszeile.Text = $"Der Eintrag am {Datumshilfe.AnzeigeMitWochentag(tag)} ist hier ausgeblendet " +
                               "(Gruppe abgehakt oder Me-Modus). Gezeigt wird der Anfang des Tages.";
            return;
        }
        _ankerTag = null;   // nicht mehr an den Tagesanfang zurückspringen (HauptFenster.xaml.cs)

        // Cursor auf die Tätigkeit (oder die erste sichtbare Spalte) dieser Zeile
        DataGridColumn? spalte = SpalteVon("Taetigkeit") is { Visibility: Visibility.Visible } t ? t
                               : Plan.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).FirstOrDefault();
        if (spalte != null)
        {
            var info = new DataGridCellInfo(zeile, spalte);
            Plan.CurrentCell = info;
            Plan.SelectedCells.Clear();
            Plan.SelectedCells.Add(info);
        }

        ZeileInsBild(zeile);

        if (spalte != null && Plan.ItemContainerGenerator.ContainerFromItem(zeile) is DataGridRow reihe
            && spalte.GetCellContent(reihe)?.Parent is DataGridCell zelle)
            zelle.Focus();

        EintragLeuchtenStarten(id);
        Statuszeile.Text = $"Im Plan: {zeile.Name}, {Datumshilfe.AnzeigeMitWochentag(tag)}";
    }

    /// <summary>
    /// Zeile so hinscrollen, dass sie etwa ein Drittel von oben steht. Wie bei ScrolleZuTag: erst grob
    /// (ScrollIntoView), dann nachmessen und nachschieben, weil die Tabelle Zeilenhöhen nur schätzt.
    /// </summary>
    private void ZeileInsBild(PlanZeile zeile)
    {
        Plan.ScrollIntoView(zeile);
        Plan.UpdateLayout();
        _planScroller ??= SucheKind<ScrollViewer>(Plan);
        if (_planScroller == null) return;
        for (int versuch = 0; versuch < 5; versuch++)
        {
            if (Plan.ItemContainerGenerator.ContainerFromItem(zeile) is not DataGridRow reihe)
            {
                Plan.ScrollIntoView(zeile);
                Plan.UpdateLayout();
                continue;
            }
            double kopf = Spaltenkopfhoehe();
            double y = reihe.TranslatePoint(new Point(0, 0), _planScroller).Y;
            double ziel = kopf + Math.Max(0, (_planScroller.ActualHeight - kopf) / 3 - reihe.ActualHeight / 2);
            double abweichung = y - ziel;
            if (Math.Abs(abweichung) < 1) break;
            double vorher = _planScroller.VerticalOffset;
            _planScroller.ScrollToVerticalOffset(vorher + abweichung);
            Plan.UpdateLayout();
            if (Math.Abs(_planScroller.VerticalOffset - vorher) < 0.5) break;   // Anfang/Ende erreicht: weiter geht es nicht
        }
    }

    /// <summary>Leuchten für diesen Eintrag starten (ein laufendes Leuchten wird ersetzt).</summary>
    private void EintragLeuchtenStarten(int id)
    {
        _leuchtId = id;
        _leuchtStart = DateTime.Now;
        if (_leuchtUhr == null)
        {
            // Läuft nur, solange etwas leuchtet: Lage nachführen (Zeilen können frisch geladen werden) und verblassen
            _leuchtUhr = new DispatcherTimer(DispatcherPriority.Render) { Interval = TimeSpan.FromMilliseconds(50) };
            _leuchtUhr.Tick += (_, _) => EintragLeuchtenSetzen();
        }
        _leuchtUhr.Start();
        EintragLeuchtenSetzen();
    }

    /// <summary>Leuchtrahmen über die Zeile legen (auch beim Scrollen), Deckkraft nach der Zeit.</summary>
    private void EintragLeuchtenSetzen()
    {
        if (_leuchtId is not int id) return;
        double sekunden = (DateTime.Now - _leuchtStart).TotalSeconds;
        if (sekunden >= LeuchtVoll + LeuchtVerblassen)
        {
            _leuchtId = null;
            _leuchtUhr?.Stop();
            EintragLeuchten.Visibility = Visibility.Collapsed;
            return;
        }
        var zeile = _zeilen.FirstOrDefault(z => z.EinsatzId == id);
        if (zeile == null || !Plan.IsVisible || Plan.ItemContainerGenerator.ContainerFromItem(zeile) is not DataGridRow reihe || !reihe.IsVisible)
        {
            EintragLeuchten.Visibility = Visibility.Collapsed;
            return;
        }
        double y = reihe.TranslatePoint(new Point(0, 0), Plan).Y;
        double h = reihe.ActualHeight;
        double kopf = Spaltenkopfhoehe();
        if (y + h <= kopf || y >= Plan.ActualHeight)
        {
            EintragLeuchten.Visibility = Visibility.Collapsed;   // Zeile ist gerade nicht zu sehen
            return;
        }
        double oben = Math.Max(y, kopf);
        EintragLeuchten.Margin = new Thickness(0, oben, BreiteSenkrechteLeiste(), 0);
        EintragLeuchten.Height = Math.Max(0, y + h - oben);
        EintragLeuchten.Opacity = sekunden <= LeuchtVoll ? 1 : Math.Max(0, 1 - (sekunden - LeuchtVoll) / LeuchtVerblassen);
        EintragLeuchten.Visibility = Visibility.Visible;
    }
}
