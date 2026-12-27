// =====================================================================
//  FokusRahmen.cs – deutlicher Tastatur-Rahmen (Barrierefreiheit)
// =====================================================================
//  Wer mit Tab von Knopf zu Knopf springt, muss sehen, wo er ist.
//  Windows zeigt dafür nur eine dünne gepunktete Linie, die in vielen
//  Designs untergeht. Hier bekommen Knöpfe, Haken, Auswahllisten,
//  Listen und Reiter einmal zentral einen Rahmen in der Akzentfarbe
//  (Stil "FokusRahmen" in App.xaml, Farbe "FokusFarbe" aus
//  Rahmenfarben.Schreiben). Die markierte Zelle im Plan bekommt ihn
//  bewusst nicht (Anwender 27.12.2026).
//  Wer den Rahmen ausdrücklich abgeschaltet hat (FocusVisualStyle =
//  null, z. B. My-Planer-Fläche), behält das.
//  VBA-Vergleich: wie ein Klassenmodul, das sich an alle Steuerelemente
//  hängt und beim Erscheinen dieselbe Formatierung setzt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;

namespace Wochenplaner.Oberflaeche;

public static class FokusRahmen
{
    private static bool _angemeldet;

    /// <summary>Einmal beim Start: jedes passende Steuerelement bekommt beim Erscheinen den Rahmen.</summary>
    public static void Anmelden()
    {
        if (_angemeldet) return;
        _angemeldet = true;
        foreach (var typ in new[] { typeof(ButtonBase), typeof(ListBox), typeof(ListBoxItem), typeof(ComboBox), typeof(TabItem) })
            EventManager.RegisterClassHandler(typ, FrameworkElement.LoadedEvent, new RoutedEventHandler(Setzen));
    }

    private static void Setzen(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement fe || fe.FocusVisualStyle == null) return;
        if (Application.Current?.TryFindResource("FokusRahmen") is Style stil && !ReferenceEquals(fe.FocusVisualStyle, stil))
            fe.FocusVisualStyle = stil;
    }
}
