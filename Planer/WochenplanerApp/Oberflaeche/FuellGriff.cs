// =====================================================================
//  FuellGriff.cs – das kleine Quadrat unten rechts an der Markierung
// =====================================================================
//  Wie in Excel ("Ausfüllkästchen"): Markiert man eine oder mehrere
//  Zellen EINER Zeile, erscheint unten rechts ein kleines Quadrat.
//  Packt man es mit der Maus und zieht nach unten (oder oben), zeigt
//  ein gestrichelter Rahmen, bis wohin kopiert wird. Beim Loslassen
//  bekommen alle Zeilen im Rahmen den Inhalt der markierten Zellen.
//
//  Technik: ein "Adorner" ist eine durchsichtige Schicht, die WPF über
//  ein Steuerelement legt (hier über die Tabelle). Gezeichnet wird nur
//  das Quadrat und beim Ziehen der Rahmen; nur das Quadrat reagiert auf
//  die Maus, alles andere geht durch zur Tabelle darunter.
//  Was beim Loslassen gespeichert wird, macht HauptFenster.Ausfuellen.cs.
//
//  VBA-Vergleich: Range("C5:E5").AutoFill Destination:=Range("C5:E9"),
//  Type:=xlFillCopy – nur dass hier jede Zeile ein eigener Eintrag ist.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public class FuellGriff : Adorner
{
    private const double Groesse = 7;   // Kantenlänge des Quadrats in Pixel

    private readonly DataGrid _tabelle;
    private Rect? _quelle;           // Rechteck der markierten Zellen (Koordinaten der Tabelle)
    private object? _quellZeile;      // die Zeile, aus der kopiert wird
    private List<DataGridColumn> _spalten = new();
    private bool _ziehen;
    private Rect? _rahmen;           // beim Ziehen: Quelle + Zielzeilen
    private object? _zielZeile;       // beim Ziehen: Zeile unter der Maus

    private static readonly Brush Fuellung = new SolidColorBrush(Color.FromRgb(0x21, 0x73, 0x46));   // Excel-Grün
    private static readonly Pen Rand = new(Brushes.White, 1);
    private static readonly Pen Gestrichelt = new(new SolidColorBrush(Color.FromRgb(0x21, 0x73, 0x46)), 2)
        { DashStyle = DashStyles.Dash };

    /// <summary>Darf aus dieser Zeile und diesen Spalten kopiert werden? (fragt das Hauptfenster)</summary>
    public Func<object, IReadOnlyList<DataGridColumn>, bool>? QuelleErlaubt { get; set; }

    /// <summary>Losgelassen: Quellzeile, Spalten, Zielzeilen (in der Reihenfolge der Tabelle).</summary>
    public Action<object, IReadOnlyList<DataGridColumn>, List<object>>? Ausfuellen { get; set; }

    /// <summary>Die Bildlaufleiste der Tabelle (zum Weiterscrollen beim Ziehen am Rand).</summary>
    public Func<ScrollViewer?>? Rollen { get; set; }

    public FuellGriff(DataGrid tabelle) : base(tabelle)
    {
        _tabelle = tabelle;
        IsHitTestVisible = true;
        Cursor = Cursors.Cross;
        // Neu berechnen, wenn sich etwas bewegt: Markierung, Scrollen, Größe, Neuaufbau
        tabelle.SelectedCellsChanged += (_, _) => Aktualisieren();
        tabelle.LayoutUpdated += (_, _) => { if (!_ziehen) Aktualisieren(); };
    }

    /// <summary>Wo ist die Markierung gerade? Ist es keine Markierung in EINER Zeile, verschwindet das Quadrat.</summary>
    public void Aktualisieren()
    {
        Rect? neu = null;
        object? zeile = null;
        var spalten = new List<DataGridColumn>();
        var zellen = _tabelle.SelectedCells;
        if (zellen.Count > 0 && !_tabelle.IsReadOnly && zellen.All(c => Equals(c.Item, zellen[0].Item)))
        {
            zeile = zellen[0].Item;
            spalten = zellen.Select(c => c.Column).Distinct().ToList();
            if (QuelleErlaubt?.Invoke(zeile, spalten) == true)
                foreach (var c in zellen)
                    if (ZellRechteck(c.Item, c.Column) is Rect r)
                        neu = neu is Rect bisher ? Rect.Union(bisher, r) : r;
        }
        // Nur neu zeichnen, wenn sich wirklich etwas geändert hat (LayoutUpdated kommt sehr oft)
        if (neu != _quelle || !Equals(zeile, _quellZeile))
        {
            _quelle = neu;
            _quellZeile = neu == null ? null : zeile;
            _spalten = spalten;
            InvalidateVisual();
        }
    }

    /// <summary>Rechteck einer Zelle in Koordinaten der Tabelle (null = gerade nicht zu sehen).</summary>
    private Rect? ZellRechteck(object item, DataGridColumn spalte)
    {
        if (_tabelle.ItemContainerGenerator.ContainerFromItem(item) is not DataGridRow reihe || !reihe.IsVisible) return null;
        if (spalte.GetCellContent(reihe)?.Parent is not DataGridCell zelle || !zelle.IsVisible) return null;
        try { return zelle.TransformToAncestor(_tabelle).TransformBounds(new Rect(zelle.RenderSize)); }
        catch (InvalidOperationException) { return null; }   // gerade nicht im Baum (beim Neuaufbau)
    }

    /// <summary>Rechteck einer ganzen Zeile in Koordinaten der Tabelle.</summary>
    private Rect? ZeilenRechteck(object item)
    {
        if (_tabelle.ItemContainerGenerator.ContainerFromItem(item) is not DataGridRow reihe || !reihe.IsVisible) return null;
        try { return reihe.TransformToAncestor(_tabelle).TransformBounds(new Rect(reihe.RenderSize)); }
        catch (InvalidOperationException) { return null; }
    }

    private Rect? Quadrat => _quelle is Rect q
        ? new Rect(q.Right - Groesse / 2 - 1, q.Bottom - Groesse / 2 - 1, Groesse, Groesse)
        : null;

    protected override void OnRender(DrawingContext dc)
    {
        if (_ziehen && _rahmen is Rect rahmen)
            dc.DrawRectangle(null, Gestrichelt, rahmen);
        if (!_ziehen && Quadrat is Rect quadrat)
        {
            // Etwas größere, durchsichtige Fläche: leichter zu treffen
            var greifen = quadrat;
            greifen.Inflate(3, 3);
            dc.DrawRectangle(Brushes.Transparent, null, greifen);
            dc.DrawRectangle(Fuellung, Rand, quadrat);
        }
    }

    // ---- Maus -----------------------------------------------------------

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        if (_quelle == null || _quellZeile == null) return;
        _ziehen = true;
        _rahmen = _quelle;
        _zielZeile = _quellZeile;
        CaptureMouse();
        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        if (!_ziehen || _quelle is not Rect quelle) return;
        var punkt = e.GetPosition(_tabelle);

        // Am Rand oben/unten: automatisch weiterscrollen (wie Excel)
        if (Rollen?.Invoke() is ScrollViewer rollen)
        {
            if (punkt.Y > _tabelle.ActualHeight - 20) rollen.LineDown();
            else if (punkt.Y < 40) rollen.LineUp();
        }

        // Welche Zeile liegt unter der Maus? (in der Mitte der Quelle gemessen)
        var x = Math.Clamp(quelle.Left + quelle.Width / 2, 0, Math.Max(0, _tabelle.ActualWidth - 1));
        var y = Math.Clamp(punkt.Y, 0, Math.Max(0, _tabelle.ActualHeight - 1));
        if (_tabelle.InputHitTest(new Point(x, y)) is DependencyObject getroffen
            && SucheVorfahr<DataGridRow>(getroffen) is { } reihe && reihe.Item != null)
            _zielZeile = reihe.Item;

        // Rahmen: von der Quelle bis zur Zielzeile, so breit wie die markierten Zellen
        _rahmen = quelle;
        if (_zielZeile != null && ZeilenRechteck(_zielZeile) is Rect ziel)
            _rahmen = new Rect(new Point(quelle.Left, Math.Min(quelle.Top, ziel.Top)),
                               new Point(quelle.Right, Math.Max(quelle.Bottom, ziel.Bottom)));
        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        if (!_ziehen) return;
        _ziehen = false;
        ReleaseMouseCapture();
        e.Handled = true;
        var quelle = _quellZeile;
        var ziel = _zielZeile;
        _rahmen = null;
        InvalidateVisual();
        if (quelle == null || ziel == null || Equals(quelle, ziel)) return;

        // Alle Zeilen zwischen Quelle und Ziel (ohne die Quelle selbst)
        var items = _tabelle.Items.Cast<object>().ToList();
        int von = items.IndexOf(quelle), bis = items.IndexOf(ziel);
        if (von < 0 || bis < 0) return;
        var ziele = von < bis ? items.GetRange(von + 1, bis - von) : items.GetRange(bis, von - bis);
        Ausfuellen?.Invoke(quelle, _spalten, ziele);
    }

    protected override void OnLostMouseCapture(MouseEventArgs e)
    {
        // Z. B. Alt + Tab beim Ziehen: abbrechen, nichts kopieren
        if (_ziehen) { _ziehen = false; _rahmen = null; InvalidateVisual(); }
        base.OnLostMouseCapture(e);
    }

    private static T? SucheVorfahr<T>(DependencyObject? element) where T : DependencyObject
    {
        while (element != null && element is not T)
            element = element is Visual or System.Windows.Media.Media3D.Visual3D
                ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element);
        return element as T;
    }
}
