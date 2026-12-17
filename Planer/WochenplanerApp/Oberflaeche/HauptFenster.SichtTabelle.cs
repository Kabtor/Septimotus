using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

/// <summary>
/// 1.519 (Anwender 10.12.2026): Sicht "Horizontal" als Excel-Tabelle wie die Arbeitsplanung einer
/// anderen Abteilung. Statt Kärtchen bekommt jeder Tag feste Unterspalten (Rolle, Name, Tätigkeit, Ort,
/// Auftrag, Fahrzeug) mit dünnen Linien, jede Person eine eigene Zeile, jedes Team mindestens vier Zeilen
/// (AV und drei Mitarbeit), auch wenn sie leer sind, zwischen den Tagen eine dicke Linie.
/// Eingeschaltet über die Design-Eigenschaft SichtTabelle.
///
/// VBA-Vergleich: wie ein Blatt, auf dem für jeden Tag derselbe Spaltenblock A:I nebeneinander steht.
/// </summary>
public partial class HauptFenster
{
    /// <summary>Horizontal als Excel-Tabelle zeichnen?</summary>
    private bool SichtAlsTabelle => _sicht == "Horizontal" && Wirksam?.SichtTabelle == true;

    /// <summary>Breiten der Unterspalten je Tag (Anteile, wie die Spaltenbreiten im Excel-Blatt).</summary>
    private static readonly double[] TabellenAnteile = { 9.5, 9.3, 40.6, 9.7, 13.6, 10.1 };   // 1.542: wie A:I im Excel-Blatt

    /// <summary>Überschriften der Unterspalten.</summary>
    private static readonly string[] TabellenKoepfe = { "", "Name:", "Tätigkeit", "KA Nr.", "Auftrag", "Fahrzeug" };

    /// <summary>1.542: Ausrichtung je Unterspalte wie im Excel (Rolle und Name links, Rest mittig).</summary>
    private static readonly HorizontalAlignment[] TabellenAusrichtung =
        { HorizontalAlignment.Left, HorizontalAlignment.Left, HorizontalAlignment.Center, HorizontalAlignment.Center, HorizontalAlignment.Center, HorizontalAlignment.Center };

    /// <summary>Schriftgröße in der Tabelle (Arial 10 im Excel entspricht etwa 13 Bildpunkten).</summary>
    private const double TabellenSchrift = 12;

    /// <summary>Ein Raster mit den sechs Unterspalten. Jede Zelle hat rechts eine dünne Linie (außer der letzten).</summary>
    private Grid TabellenRaster(IReadOnlyList<UIElement?> inhalte, bool kopf = false)
    {
        var g = new Grid { Background = Brushes.Transparent };
        for (int i = 0; i < TabellenAnteile.Length; i++)
        {
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(TabellenAnteile[i], GridUnitType.Star) });
            var zelle = new Border
            {
                Child = i < inhalte.Count ? inhalte[i] : null,
                Padding = new Thickness(2, 0, 2, 0),
                BorderThickness = new Thickness(0, 0, i < TabellenAnteile.Length - 1 ? 1 : 0, 0),
                MinHeight = 17
            };
            if (zelle.Child is FrameworkElement fe) { fe.HorizontalAlignment = TabellenAusrichtung[i]; fe.VerticalAlignment = VerticalAlignment.Center; }
            zelle.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
            if (kopf) zelle.SetResourceReference(Border.BackgroundProperty, "KopfHintergrund");
            Grid.SetColumn(zelle, i);
            g.Children.Add(zelle);
        }
        return g;
    }

    /// <summary>Kopfzeile unter dem Tag: "Name: | Tätigkeit | Ort | Auftrag | Fahrzeug", fett auf der Kopffarbe.</summary>
    private FrameworkElement TabellenKopf()
    {
        var texte = TabellenKoepfe.Select(k =>
        {
            var t = T(k, TabellenSchrift, true);
            t.SetResourceReference(TextBlock.ForegroundProperty, "KopfSchrift");
            t.HorizontalAlignment = HorizontalAlignment.Center;
            return (UIElement?)t;
        }).ToList();
        return TabellenRaster(texte, kopf: true);
    }

    /// <summary>
    /// Eine Zeile der Tabelle: Rolle, Name, Tätigkeit, Ort, Auftrag, Fahrzeug.
    /// e = null: leere Zeile (im Excel stehen die Zeilen eines Teams immer da, auch ohne Namen).
    /// Unten eine dünne Linie; die letzte Zeile einer Zelle bekommt sie nicht (die Zelle hat selbst eine).
    /// </summary>
    private Border TabellenZeile(string rolle, PlanZeile? e, bool mitName, bool avFett)
    {
        TextBlock Text(string? s, bool fett = false) => T(s, TabellenSchrift, fett);
        var name = e != null && mitName ? NameMitStrich(e, TabellenSchrift, avFett) : null;
        var fahrzeug = e == null ? null : Text(Kurz(e.Fahrzeug));
        if (e is { FahrzeugDoppelt: true } && fahrzeug is TextBlock ft) ft.Foreground = P("#C00000", "#C00000");
        var raster = TabellenRaster(new UIElement?[]
        {
            // 1.542: Spalten wie im Excel: Tätigkeit (mit Ort dahinter), KA Nr. = Auftrag, Auftrag = Produkt
            Text(rolle), name,
            e == null ? null : Text(string.Join(" – ", new[] { Kurz(e.Taetigkeit), Kurz(e.Ort) }.Where(x => x != ""))),
            e == null ? null : Text(e.Auftrag), e == null ? null : Text(e.Produkt), fahrzeug
        });
        var zeile = new Border { Child = raster, BorderThickness = new Thickness(0, 0, 0, 1), Background = Brushes.Transparent };
        zeile.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
        if (e != null)
        {
            zeile.ToolTip = string.Join("\n", new[] { e.Name, e.Org, e.Taetigkeit, e.Ort, e.Hinweis, e.Zeit, e.Auftrag, e.Fahrzeug }
                                         .Where(x => !string.IsNullOrWhiteSpace(x)));
            SichtEintrag(zeile, e);
        }
        return zeile;
    }

    /// <summary>Alle Einträge einer Person als Tabellenzeilen (Name nur in der ersten).</summary>
    private IEnumerable<Border> TabellenPerson(List<PlanZeile> eintraege, string rolle)
    {
        string text = rolle switch { "AV" => "AV", "MA" => "Mitarbeit", _ => rolle };
        bool erste = true;
        foreach (var e in eintraege)
        {
            yield return TabellenZeile(erste ? text : "", e, erste, rolle == "AV");
            erste = false;
        }
    }

    /// <summary>
    /// Zelle eines Teams fertig machen: mit leeren Zeilen auf mindestens <paramref name="mindestens"/> auffüllen
    /// (erste leere Zeile "AV", wenn noch kein AV dasteht, sonst "Mitarbeit"), die letzte Linie weglassen.
    /// </summary>
    private StackPanel TabellenAuffuellen(StackPanel st, int mindestens, string leerRolle = "Mitarbeit")
    {
        while (st.Children.Count < mindestens)
            st.Children.Add(TabellenZeile(st.Children.Count == 0 && leerRolle == "Mitarbeit" ? "AV" : leerRolle, null, false, false));
        if (st.Children.Count > 0 && st.Children[^1] is Border letzte) letzte.BorderThickness = new Thickness(0);
        return st;
    }

    /// <summary>
    /// 1.542: Kopf eines Tages wie im Excel: links ein Kasten "KW 51" über Rolle und Name, rechts groß
    /// "Montag, 16. Dezember 2026", beides in der Tagesfarbe (bei Gersthofen hellgrau mit schwarzer Schrift).
    /// </summary>
    private FrameworkElement TabellenTagKopf(PlanZeile tag)
    {
        var schrift = P(tag.TagSchrift, "#000000");
        var g = new Grid { Background = P(tag.TagFarbe, "#D9D9D9") };
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(TabellenAnteile[0] + TabellenAnteile[1], GridUnitType.Star) });
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(TabellenAnteile.Skip(2).Sum(), GridUnitType.Star) });
        int kw = System.Globalization.ISOWeek.GetWeekOfYear(tag.Datum.ToDateTime(TimeOnly.MinValue));
        var links = new Border { BorderThickness = new Thickness(0, 0, 1, 0), Padding = new Thickness(4, 2, 4, 2),
                                 Child = T("KW " + kw.ToString("00"), 20, false, schrift) };
        links.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
        ((TextBlock)links.Child).HorizontalAlignment = HorizontalAlignment.Center;
        var text = tag.Datum.ToString("dddd, d. MMMM yyyy", De) + (tag.Feiertag != null ? "  " + tag.Feiertag : "");
        var rechts = T(text, 20, false, schrift);
        rechts.HorizontalAlignment = HorizontalAlignment.Center;
        rechts.Margin = new Thickness(4, 2, 4, 2);
        Grid.SetColumn(rechts, 1);
        g.Children.Add(links); g.Children.Add(rechts);
        return g;
    }
}
