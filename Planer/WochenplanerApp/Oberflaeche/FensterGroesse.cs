// =====================================================================
//  FensterGroesse.cs – kleine Fenster mit dem Blindfischmodus vergrößern
// =====================================================================
//  Urlaubsantrag, Serie eintragen, Urlaubssperren usw. werden mit dem
//  Faktor des Hauptfensters (Blindfisch Stufe 1 bis 3) größer gezeichnet.
//  Damit sie trotzdem auf den Bildschirm passen:
//    - Das Fenster wird höchstens 95 % so groß wie der Bildschirm
//      (ohne Taskleiste).
//    - Der ganze Inhalt steckt in einem Bildlauf (ScrollViewer). Passt
//      er nicht, erscheint rechts ein Scrollbalken, und das Mausrad
//      scrollt das Fenster.
//
//  VBA-Vergleich: wie bei einem UserForm .Zoom = 140 setzen und dazu
//  .ScrollBars = fmScrollBarsVertical, falls das Formular zu hoch wird.
// =====================================================================
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public static class FensterGroesse
{
    /// <summary>Unter diesem Namen merkt sich das Fenster seinen Faktor (für spätere Größenänderungen).</summary>
    public const string FaktorSchluessel = "BlindFaktor";
    private const string GrundSchluessel = "BlindGrundgroesse", SetztSchluessel = "BlindSetztGroesse";

    /// <summary>Faktor, den <see cref="Anpassen"/> dem Fenster gegeben hat (sonst 1).</summary>
    public static double FaktorVon(Window fenster)
        => fenster.Resources[FaktorSchluessel] is double f ? f : 1.0;

    /// <summary>
    /// Vergrößert den Inhalt um <paramref name="faktor"/> und sorgt dafür, dass das
    /// Fenster auf den Bildschirm passt (sonst Scrollbalken). Vor ShowDialog aufrufen.
    /// Auch bei Faktor 1 sinnvoll: dann gibt es zumindest den Scrollbalken,
    /// wenn ein Fenster auf einem kleinen Bildschirm zu hoch ist.
    /// </summary>
    public static void Anpassen(Window fenster, double faktor)
    {
        if (fenster.Content is not FrameworkElement inhalt) return;
        fenster.Resources[FaktorSchluessel] = faktor;

        // 1) Inhalt vergrößern. LayoutTransform = größer zeichnen UND mehr Platz belegen.
        if (faktor != 1) inhalt.LayoutTransform = new ScaleTransform(faktor, faktor);

        // 2) In einen Bildlauf stecken. Waagrecht abgeschaltet: so bleiben Zeilenumbrüche
        //    und "Rest der Breite"-Spalten wie gewohnt, das Fenster wird stattdessen breiter.
        fenster.Content = null;   // erst lösen, ein Element darf nur einen Platz haben
        var rollen = new ScrollViewer
        {
            Content = inhalt,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
            Focusable = false
        };
        fenster.Content = rollen;
        MausradWeitergeben(rollen);

        // 3) Größe: feste Breite/Höhe mitwachsen lassen, aber nie größer als der Bildschirm.
        Rect bildschirm = SystemParameters.WorkArea;
        // Eine schon gesetzte Höchstgröße (z. B. damit lange Texte umbrechen) wächst mit.
        fenster.MaxWidth = Math.Min(fenster.MaxWidth * faktor, bildschirm.Width * 0.95);
        fenster.MaxHeight = Math.Min(fenster.MaxHeight * faktor, bildschirm.Height * 0.95);
        if (!double.IsNaN(fenster.Width)) fenster.Width = Math.Min(fenster.Width * faktor, fenster.MaxWidth);
        if (!double.IsNaN(fenster.Height)) fenster.Height = Math.Min(fenster.Height * faktor, fenster.MaxHeight);

        // Wenn das Fenster nachträglich wächst (z. B. Namensliste im Serienfenster aufklappen),
        // bleibt es im Bildschirm.
        fenster.SizeChanged += (_, _) => ImBildschirmHalten(fenster);
    }

    /// <summary>
    /// Blindfischstufe geändert, während das Fenster offen ist: Inhalt und Breite
    /// auf den neuen Faktor umstellen (nur bei Fenstern, die schon <see cref="Anpassen"/> hatten).
    /// </summary>
    public static void Umstellen(Window fenster, double faktor)
    {
        if (fenster.Content is not ScrollViewer { Content: FrameworkElement inhalt }) return;
        double alt = FaktorVon(fenster);
        if (Math.Abs(alt - faktor) < 0.001) return;
        fenster.Resources[FaktorSchluessel] = faktor;
        inhalt.LayoutTransform = faktor == 1 ? Transform.Identity : new ScaleTransform(faktor, faktor);
        Rect b = SystemParameters.WorkArea;
        if (!double.IsNaN(fenster.Width)) fenster.Width = Math.Min(fenster.Width / alt * faktor, b.Width * 0.95);
        if (!double.IsNaN(fenster.Height)) fenster.Height = Math.Min(fenster.Height / alt * faktor, b.Height * 0.95);
        fenster.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => ImBildschirmHalten(fenster));
    }

    /// <summary>
    /// Wie viel Platz (in ungezoomten Punkten) eine Liste im Fenster höchstens haben darf,
    /// damit das ganze Fenster auf den Bildschirm passt. Für Listen, die lieber kürzer werden
    /// als dass das Fenster scrollt (Fundliste im Suchfenster).
    /// </summary>
    public static double PlatzFuer(Window fenster, FrameworkElement liste)
    {
        if (fenster.Content is not ScrollViewer { Content: FrameworkElement inhalt } rollen || !fenster.IsLoaded)
            return double.PositiveInfinity;
        double f = FaktorVon(fenster);
        double rahmen = fenster.ActualHeight - rollen.ActualHeight;                 // Titelleiste und Ränder
        double ohneListe = (inhalt.ActualHeight - liste.ActualHeight) * f;          // alles andere im Fenster
        double frei = SystemParameters.WorkArea.Height * 0.95 - rahmen - ohneListe;
        return frei / f;
    }

    /// <summary>
    /// Große Listenfenster (Auftragspool, Aufmaße): den ganzen Inhalt mit dem Blindfisch-Faktor zeichnen,
    /// ohne Bildlauf drumherum (die Liste rollt selbst). Fenstergröße wächst mit, höchstens 95 % des Bildschirms.
    /// Darf beliebig oft aufgerufen werden (auch zum Umstellen auf eine neue Stufe).
    /// VBA-Vergleich: UserForm.Zoom setzen und Width/Height im selben Verhältnis ändern.
    /// </summary>
    public static void GanzSkalieren(Window fenster, double faktor)
    {
        if (fenster.Content is not FrameworkElement inhalt) return;
        double alt = FaktorVon(fenster);
        fenster.Resources[FaktorSchluessel] = faktor;
        inhalt.LayoutTransform = Math.Abs(faktor - 1) < 0.001 ? Transform.Identity : new ScaleTransform(faktor, faktor);
        if (Math.Abs(alt - faktor) < 0.001 || fenster.WindowState != WindowState.Normal) return;
        Rect b = SystemParameters.WorkArea;
        // 1.703 (Anwender 26.12.2026: Materialfenster groß gezoomt und zurück -> Fenster zu klein, Inhalt gequetscht):
        // Grundgröße (bei Faktor 1) merken und immer von ihr ausrechnen. Vorher wurde von der schon auf 95 % des
        // Bildschirms begrenzten Größe zurückgerechnet, dabei ging Größe verloren.
        if (fenster.Resources[GrundSchluessel] is not Size grund)
        {
            double breite = double.IsNaN(fenster.Width) ? fenster.ActualWidth : fenster.Width;
            double hoehe = double.IsNaN(fenster.Height) ? fenster.ActualHeight : fenster.Height;
            grund = new Size(breite / alt, hoehe / alt);
            fenster.Resources[GrundSchluessel] = grund;
            // zieht der Benutzer das Fenster selbst größer/kleiner, gilt das als neue Grundgröße
            fenster.SizeChanged += (_, e) =>
            {
                if (fenster.Resources[SetztSchluessel] is true || fenster.WindowState != WindowState.Normal) return;
                Rect w = SystemParameters.WorkArea;
                if (e.NewSize.Width < w.Width * 0.95 - 2 && e.NewSize.Height < w.Height * 0.95 - 2)
                    fenster.Resources[GrundSchluessel] = new Size(e.NewSize.Width / FaktorVon(fenster), e.NewSize.Height / FaktorVon(fenster));
            };
        }
        fenster.Resources[SetztSchluessel] = true;
        if (grund.Width > 0) fenster.Width = Math.Min(grund.Width * faktor, b.Width * 0.95);
        if (grund.Height > 0) fenster.Height = Math.Min(grund.Height * faktor, b.Height * 0.95);
        fenster.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => fenster.Resources[SetztSchluessel] = false);
        fenster.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => ImBildschirmHalten(fenster));
    }

    /// <summary>Schiebt das Fenster zurück, falls es rechts oder unten aus dem Bildschirm ragt.</summary>
    public static void ImBildschirmHalten(Window fenster)
    {
        if (!fenster.IsLoaded || fenster.WindowState != WindowState.Normal) return;
        Rect b = SystemParameters.WorkArea;
        if (fenster.Left + fenster.ActualWidth > b.Right) fenster.Left = Math.Max(b.Left, b.Right - fenster.ActualWidth);
        if (fenster.Top + fenster.ActualHeight > b.Bottom) fenster.Top = Math.Max(b.Top, b.Bottom - fenster.ActualHeight);
        if (fenster.Left < b.Left) fenster.Left = b.Left;
        if (fenster.Top < b.Top) fenster.Top = b.Top;
    }

    // -----------------------------------------------------------------
    //  Mausrad: Listen im Fenster (z. B. Namensliste, Tagesliste) scrollen
    //  zuerst selbst. Sind sie am Ende angekommen oder steht die Maus nicht
    //  über einer Liste, scrollt das ganze Fenster.
    // -----------------------------------------------------------------
    private static void MausradWeitergeben(ScrollViewer aussen)
    {
        aussen.PreviewMouseWheel += (_, e) =>
        {
            if (aussen.ScrollableHeight <= 0) return;   // alles passt: nichts zu tun
            bool runter = e.Delta < 0;

            // Vom Element unter der Maus nach außen gehen
            DependencyObject? teil = e.OriginalSource as DependencyObject;
            while (teil != null && !ReferenceEquals(teil, aussen))
            {
                if (teil is ComboBox { IsDropDownOpen: true }) return;   // offene Auswahlliste scrollt selbst
                if (teil is ScrollViewer innen && innen.ScrollableHeight > 0)
                {
                    bool kannNoch = runter ? innen.VerticalOffset < innen.ScrollableHeight - 0.5
                                           : innen.VerticalOffset > 0.5;
                    if (kannNoch) return;                 // die innere Liste scrollt selbst
                }
                teil = teil is Visual or System.Windows.Media.Media3D.Visual3D
                    ? VisualTreeHelper.GetParent(teil)
                    : LogicalTreeHelper.GetParent(teil);
            }
            if (teil == null) return;                     // z. B. Klappliste (eigenes Fenster)

            aussen.ScrollToVerticalOffset(aussen.VerticalOffset - e.Delta / 3.0);
            e.Handled = true;
        };
    }
}
