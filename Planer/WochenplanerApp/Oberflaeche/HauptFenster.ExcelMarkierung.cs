// =====================================================================
//  HauptFenster.ExcelMarkierung.cs – Markieren wie im Excel (1.101)
// =====================================================================
//  Wunsch (29.11.2026, Old Robert): Beim Markieren soll es aussehen
//  wie im Excel und nicht wie mit der Zeilenmarkierung des neuen
//  Planers; die kann man bei Bedarf dazuschalten.
//
//  Excel-Art:
//    * die markierten Zellen behalten ihre Farbe (kein Einfärben),
//    * ein grüner Rahmen (#217346, 2 Pixel) um die Markierung,
//    * bei mehreren Zellen leicht grau getönt,
//    * kein Rahmen um die ganze Zeile.
//  Das Einfärben der Zellen schaltet die geerbte Eigenschaft
//  Markierung.Aus an der Tabelle ab (Stile im HauptFenster.xaml).
//  Den Rahmen zeichnet die Ebene ExcelRahmen über der Tabelle.
//  Das kleine Quadrat unten rechts gibt es schon (FuellGriff.cs).
//  VBA-Vergleich: wie Application.Selection, nur selbst gezeichnet.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

/// <summary>Geerbte Eigenschaft: true = markierte Zellen nicht einfärben (Excel-Markierung).</summary>
public static class Markierung
{
    public static readonly DependencyProperty AusProperty = DependencyProperty.RegisterAttached(
        "Aus", typeof(bool), typeof(Markierung), new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.Inherits));
    public static bool GetAus(DependencyObject d) => (bool)d.GetValue(AusProperty);
    public static void SetAus(DependencyObject d, bool wert) => d.SetValue(AusProperty, wert);

    /// <summary>1.114: Doppelbelegung wie im Excel zeichnen (an der Tabelle gesetzt, gilt für alle Zellen).</summary>
    public static readonly DependencyProperty ExcelDoppeltProperty = DependencyProperty.RegisterAttached(
        "ExcelDoppelt", typeof(bool), typeof(Markierung), new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.Inherits));
    public static bool GetExcelDoppelt(DependencyObject d) => (bool)d.GetValue(ExcelDoppeltProperty);
    public static void SetExcelDoppelt(DependencyObject d, bool wert) => d.SetValue(ExcelDoppeltProperty, wert);

    /// <summary>1.121: Zelle als "Knopf in der Zeile" zeichnen (Zero Day), mit dieser Füllfarbe.</summary>
    public static readonly DependencyProperty KnopfProperty = DependencyProperty.RegisterAttached(
        "Knopf", typeof(bool), typeof(Markierung), new FrameworkPropertyMetadata(false));
    public static bool GetKnopf(DependencyObject d) => (bool)d.GetValue(KnopfProperty);
    public static void SetKnopf(DependencyObject d, bool wert) => d.SetValue(KnopfProperty, wert);
    public static readonly DependencyProperty KnopfFarbeProperty = DependencyProperty.RegisterAttached(
        "KnopfFarbe", typeof(System.Windows.Media.Brush), typeof(Markierung), new FrameworkPropertyMetadata(null));
    public static System.Windows.Media.Brush? GetKnopfFarbe(DependencyObject d) => (System.Windows.Media.Brush?)d.GetValue(KnopfFarbeProperty);
    public static void SetKnopfFarbe(DependencyObject d, System.Windows.Media.Brush? wert) => d.SetValue(KnopfFarbeProperty, wert);

    /// <summary>1.129: halbdurchsichtiger Verlauf über der Zellfarbe, unter dem Text (Mitternacht: Ränder dunkler).</summary>
    public static readonly DependencyProperty RandDunkelProperty = DependencyProperty.RegisterAttached(
        "RandDunkel", typeof(System.Windows.Media.Brush), typeof(Markierung), new FrameworkPropertyMetadata(null));
    public static System.Windows.Media.Brush? GetRandDunkel(DependencyObject d) => (System.Windows.Media.Brush?)d.GetValue(RandDunkelProperty);
    public static void SetRandDunkel(DependencyObject d, System.Windows.Media.Brush? wert) => d.SetValue(RandDunkelProperty, wert);
}

public partial class HauptFenster
{
    private bool ExcelMarkierungAn => Wirksam?.ExcelMarkierung == true;

    /// <summary>Nach einem Designwechsel: Einfärben an/aus, Rahmen neu.</summary>
    private void ExcelMarkierungSetzen()
    {
        Markierung.SetAus(Plan, ExcelMarkierungAn);
        Markierung.SetExcelDoppelt(Plan, Wirksam?.ExcelDoppelt == true);   // 1.114
        ZeilenRahmenSetzen();
        ExcelRahmenSetzen();
    }

    /// <summary>Grünen Rahmen um alle gerade sichtbaren markierten Zellen legen.</summary>
    private void ExcelRahmenSetzen()
    {
        if (!ExcelMarkierungAn || Plan.SelectedCells.Count == 0)
        {
            ExcelRahmen.Visibility = Visibility.Collapsed;
            return;
        }
        Rect? alles = null;
        foreach (var info in Plan.SelectedCells)
        {
            if (info.Column?.GetCellContent(info.Item)?.Parent is not DataGridCell zelle || !zelle.IsVisible) continue;
            var r = zelle.TransformToAncestor(Plan).TransformBounds(new Rect(zelle.RenderSize));
            alles = alles is { } a ? Rect.Union(a, r) : r;
        }
        double oben = Spaltenkopfhoehe();
        if (alles is not { } g || g.Bottom <= oben)
        {
            ExcelRahmen.Visibility = Visibility.Collapsed;
            return;
        }
        double y = Math.Max(g.Top - 1, oben);
        ExcelRahmen.Margin = new Thickness(g.Left - 1, y, 0, 0);
        ExcelRahmen.Width = g.Width + 2;
        ExcelRahmen.Height = Math.Max(0, g.Bottom + 1 - y);
        ExcelRahmen.Background = Plan.SelectedCells.Count > 1 ? MehrereTon : Brushes.Transparent;
        ExcelRahmen.Visibility = Visibility.Visible;
    }

    /// <summary>Leichtes Grau über mehreren markierten Zellen (wie Excel).</summary>
    private static readonly Brush MehrereTon = Farbumwandler.Pinsel("#22000000") ?? Brushes.Transparent;
}
