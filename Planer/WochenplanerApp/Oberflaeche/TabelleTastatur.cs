// =====================================================================
//  TabelleTastatur.cs – Tastatur in Tabellen (Nachttest 28.12.2026, Punkte 55 und 57)
// =====================================================================
//  * Pfeil runter in einem Suchfeld: in die erste Zeile der Tabelle, und zwar
//    in eine Zelle (nur Tabelle.Focus() setzt keine aktuelle Zelle, der
//    nächste Pfeil sprang dann aus der Tabelle heraus).
//  * Tab in der Tabelle: einmal hinein, beim nächsten Tab heraus zum nächsten
//    Bedienelement (die Tabelle selbst schiebt Tab sonst Zelle für Zelle
//    weiter, KeyboardNavigation.TabNavigation = Once hilft dagegen nicht).
//  VBA-Vergleich: wie TabStop in einer UserForm, bei der ein Listenfeld nur
//  einen Tab-Halt hat.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

internal static class TabelleTastatur
{
    /// <summary>Tab/Umschalt+Tab verlassen die Tabelle, Pfeil runter im Suchfeld (falls angegeben) geht in die erste Zeile.</summary>
    public static void Einrichten(DataGrid tabelle, TextBox? suche = null)
    {
        // Mit Tab hinein: die Tabelle selbst bekommt den Fokus, dann gleich in die markierte (sonst erste) Zeile,
        // damit die Pfeiltasten sofort gehen.
        KeyboardNavigation.SetTabNavigation(tabelle, KeyboardNavigationMode.Once);
        tabelle.IsTabStop = true;
        tabelle.GotKeyboardFocus += (_, e) =>
        {
            if (!ReferenceEquals(e.NewFocus, tabelle) || tabelle.Items.Count == 0) return;
            tabelle.Dispatcher.BeginInvoke(() => InZelle(tabelle, Math.Max(0, tabelle.SelectedIndex)), System.Windows.Threading.DispatcherPriority.Input);
        };
        tabelle.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Tab || (Keyboard.Modifiers & ModifierKeys.Control) != 0) return;
            if (Keyboard.FocusedElement is DependencyObject f && f is TextBox && SucheEltern<DataGridCell>(f) is { IsEditing: true }) return;   // Text in einer Zelle bearbeiten
            if (Nachbar(tabelle, (Keyboard.Modifiers & ModifierKeys.Shift) != 0) is { } ziel) { ziel.Focus(); e.Handled = true; }
        };
        if (suche != null)
            suche.PreviewKeyDown += (_, e) =>
            {
                if (e.Key != Key.Down || tabelle.Items.Count == 0) return;
                e.Handled = true;
                InZelle(tabelle, Math.Max(0, tabelle.SelectedIndex));
            };
    }

    /// <summary>Zeile wählen und den Tastaturfokus in ihre erste sichtbare Zelle setzen.</summary>
    public static void InZelle(DataGrid tabelle, int zeile)
    {
        if (zeile < 0 || zeile >= tabelle.Items.Count) return;
        var item = tabelle.Items[zeile];
        tabelle.SelectedItem = item;
        tabelle.ScrollIntoView(item);
        tabelle.UpdateLayout();
        var spalte = tabelle.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).FirstOrDefault();
        if (spalte == null) { tabelle.Focus(); return; }
        tabelle.CurrentCell = new DataGridCellInfo(item, spalte);
        if (tabelle.ItemContainerGenerator.ContainerFromIndex(zeile) is DataGridRow reihe
            && spalte.GetCellContent(reihe)?.Parent is DataGridCell zelle) zelle.Focus();
        else tabelle.Focus();
    }

    /// <summary>Das nächste (bzw. vorige) bedienbare Element im Fenster außerhalb der Tabelle, in der Reihenfolge der Oberfläche.</summary>
    private static UIElement? Nachbar(DataGrid tabelle, bool zurueck)
    {
        if (Window.GetWindow(tabelle) is not { } fenster) return null;
        var alle = new List<UIElement>();
        bool tabelleGesehen = false;
        int stelle = -1;
        void Laufen(DependencyObject d)
        {
            if (ReferenceEquals(d, tabelle)) { tabelleGesehen = true; stelle = alle.Count; return; }   // Inhalt der Tabelle überspringen
            if (d is UIElement u && (!u.IsVisible || !u.IsEnabled)) return;
            if (d is Control c && c.Focusable && c.IsTabStop && KeyboardNavigation.GetIsTabStop(c)) alle.Add(c);
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++) Laufen(VisualTreeHelper.GetChild(d, i));
        }
        Laufen(fenster);
        if (!tabelleGesehen || alle.Count == 0) return null;
        // Kopfzeilen-Knöpfe der Tabelle u. Ä. sind schon übersprungen; ScrollViewer/Rahmen ohne eigene Bedienung auslassen
        static bool Echt(UIElement u) => u is not ScrollViewer and not ContentControl { Content: null } || u is Button or CheckBox;
        if (zurueck)
        {
            for (int i = stelle - 1; i >= 0; i--) if (Echt(alle[i])) return alle[i];
            for (int i = alle.Count - 1; i >= stelle; i--) if (Echt(alle[i])) return alle[i];
        }
        else
        {
            for (int i = stelle; i < alle.Count; i++) if (Echt(alle[i])) return alle[i];
            for (int i = 0; i < stelle; i++) if (Echt(alle[i])) return alle[i];
        }
        return null;
    }

    private static T? SucheEltern<T>(DependencyObject? d) where T : DependencyObject
    {
        while (d != null && d is not T) d = d is Visual or System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d);
        return d as T;
    }
}
