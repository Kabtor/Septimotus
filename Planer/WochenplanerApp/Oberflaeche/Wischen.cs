// =====================================================================
//  Wischen.cs – Bildlauf mit dem Finger in Fenstern mit vielen Karten
// =====================================================================
//  Wunsch (Anwender 09.12.2026, Test am Touch-Display): Im Design-Fenster
//  ließ sich mit dem Finger nicht hoch und runter schieben, auch nicht in
//  der Auswahl der Rahmen und Komplett-Designs.
//
//  So geht's: Ein ScrollViewer schiebt nur mit dem Finger, wenn PanningMode
//  gesetzt ist (ab Werk "None"). Wischen.Einschalten(fenster) legt dafür einen
//  Stil für alle ScrollViewer im Fenster an, auch für die, die später neu
//  gebaut werden (z. B. wenn die Karten neu aufgebaut werden).
//  Liegt ein kleiner Bereich mit eigenem Bildlauf in einem großen und ist
//  er am Ende angekommen, schiebt der Finger den großen Bereich weiter.
//  Ohne das würde Windows das ganze Fenster "wackeln" lassen.
//
//  VBA-Vergleich: wie eine Einstellung, die man einmal für alle Steuerelemente
//  einer UserForm setzt, statt bei jedem einzeln.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public static class Wischen
{
    public static void Einschalten(Window fenster)
    {
        // Vorhandenen Stil für ScrollViewer (falls die App einen hat) als Grundlage behalten
        var stil = new Style(typeof(ScrollViewer), fenster.TryFindResource(typeof(ScrollViewer)) as Style);
        stil.Setters.Add(new Setter(ScrollViewer.PanningModeProperty, PanningMode.VerticalOnly));
        fenster.Resources[typeof(ScrollViewer)] = stil;

        // Am Ende eines inneren Bereichs: den äußeren Bereich weiterschieben statt das Fenster wackeln lassen
        fenster.AddHandler(UIElement.ManipulationBoundaryFeedbackEvent,
            new EventHandler<ManipulationBoundaryFeedbackEventArgs>((_, e) =>
            {
                e.Handled = true;
                var innen = e.OriginalSource as DependencyObject;
                while (innen != null && innen is not ScrollViewer) innen = Eltern(innen);
                var aussen = innen == null ? null : Eltern(innen);
                while (aussen != null && aussen is not ScrollViewer) aussen = Eltern(aussen);
                if (aussen is ScrollViewer sv)
                    sv.ScrollToVerticalOffset(sv.VerticalOffset - e.BoundaryFeedback.Translation.Y);
            }), true);
    }

    private static DependencyObject? Eltern(DependencyObject d) =>
        d is Visual or System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) ?? LogicalTreeHelper.GetParent(d)
                                                             : LogicalTreeHelper.GetParent(d);
}
