// =====================================================================
//  HauptFenster.Tastatur.cs – Bedienen ohne Maus
// =====================================================================
//  1.723 (Bericht Bedienbarkeit, Punkt 17): Im Rechtsklickmenü stehen die
//  Zeilen „Hervorheben“ (F, K, U, Farben) und „Größe / Kontrast“ als Reihe
//  kleiner Knöpfe. Bisher übersprangen die Pfeiltasten diese Zeilen. Jetzt:
//    Pfeil hoch/runter  hält auch auf diesen Zeilen,
//    Pfeil links/rechts geht von Knopf zu Knopf,
//    Enter/Leertaste    drückt den Knopf.
//  VBA-Vergleich: wie TabStop = True für Steuerelemente, die vorher nur
//  mit der Maus erreichbar waren.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Einmal beim Aufbau des Fensters: Knopfzeilen im Rechtsklickmenü für die Tastatur freigeben.</summary>
    private void MenueTastaturEinrichten()
    {
        if (Plan.ContextMenu is not { } menue) return;
        foreach (var zeile in menue.Items.OfType<MenuItem>().Where(m => m.StaysOpenOnClick && !m.Focusable && m.Header is DependencyObject))
        {
            zeile.Focusable = true;
            zeile.PreviewKeyDown += (_, e) => KnopfzeileTaste(zeile, e);
        }
    }

    private static void KnopfzeileTaste(MenuItem zeile, KeyEventArgs e)
    {
        var knoepfe = KnoepfeIn(zeile.Header as DependencyObject).Where(b => b.IsVisible && b.IsEnabled).ToList();
        if (knoepfe.Count == 0) return;
        int jetzt = knoepfe.FindIndex(b => b.IsKeyboardFocused);
        switch (e.Key)
        {
            case Key.Right or Key.Left:
                int neu = jetzt < 0 ? (e.Key == Key.Right ? 0 : knoepfe.Count - 1)
                                    : (jetzt + (e.Key == Key.Right ? 1 : -1) + knoepfe.Count) % knoepfe.Count;
                knoepfe[neu].Focusable = true;
                knoepfe[neu].Focus();
                e.Handled = true;
                break;
            case Key.Enter or Key.Space when jetzt >= 0:
                knoepfe[jetzt].RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                e.Handled = true;
                break;
            case Key.Up or Key.Down when jetzt >= 0:
                // zurück in die Menüzeilen: erst die Zeile selbst, dann eine weiter
                zeile.Focus();
                zeile.MoveFocus(new TraversalRequest(e.Key == Key.Up ? FocusNavigationDirection.Up : FocusNavigationDirection.Down));
                e.Handled = true;
                break;
        }
    }

    private static IEnumerable<Button> KnoepfeIn(DependencyObject? wurzel)
    {
        if (wurzel == null) yield break;
        int n = wurzel is Visual ? VisualTreeHelper.GetChildrenCount(wurzel) : 0;
        if (n == 0)
            foreach (var kind in LogicalTreeHelper.GetChildren(wurzel).OfType<DependencyObject>())
            {
                if (kind is Button b) yield return b;
                else foreach (var t in KnoepfeIn(kind)) yield return t;
            }
        else
            for (int i = 0; i < n; i++)
            {
                var kind = VisualTreeHelper.GetChild(wurzel, i);
                if (kind is Button b) yield return b;
                else foreach (var t in KnoepfeIn(kind)) yield return t;
            }
    }
}
