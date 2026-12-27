// =====================================================================
//  Vorlesen.cs – Namen für Bildschirmleser (Windows-Sprachausgabe)
//
//  Ein Bildschirmleser liest bei einem Knopf oder Feld seinen "Namen"
//  vor (AutomationProperties.Name). Ohne Namen hört man nur "Schaltfläche"
//  oder "Bearbeiten". Statt jeden Knopf einzeln zu benennen, setzt der
//  Planer die Namen zentral beim Laden:
//    * Knöpfe: ihr Text, bei Symbolen (📂, ✕ …) der Tooltip
//    * Eingabefelder und Auswahllisten: die Beschriftung links daneben
//      oder darüber, sonst der Tooltip
//  Zellen im Plan bekommen bewusst keine Namen (das würde das Blättern
//  bremsen).
//  Dazu die Statuszeile als "bitte vorlesen"-Bereich: ändert sich ihr
//  Text, sagt der Bildschirmleser ihn an, ohne dass man hinspringt.
//
//  VBA-Vergleich: wie ein Makro, das beim Öffnen jedes UserForms allen
//  Steuerelementen ohne ControlTipText einen aus der Beschriftung gibt.
// =====================================================================

using System.ComponentModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;

namespace Wochenplaner.Oberflaeche;

public static class Vorlesen
{
    private static bool _eingerichtet;

    /// <summary>Einmal beim Start (App): für alle Knöpfe und Felder, die geladen werden.</summary>
    public static void Einrichten()
    {
        if (_eingerichtet) return;
        _eingerichtet = true;
        // Loaded kommt nur bei Elementen an, an denen schon jemand zuhört (Live-Test 27.12.2026: Kalender, Suchen,
        // Zahnrad ohne Namen). Darum: beim Laden jedes Fensters einmal den ganzen Baum durchgehen, und zusätzlich
        // jedes Element benennen, kurz bevor es die Tastatur bekommt (später dazugekommene Knöpfe).
        EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent, new RoutedEventHandler((s, _) =>
        {
            if (s is Window w)
                w.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, () => { try { Durchgehen(w); } catch (Exception) { } });
        }));
        EventManager.RegisterClassHandler(typeof(UIElement), Keyboard.PreviewGotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, e) =>
        {
            if (e.NewFocus is ButtonBase or TextBox or ComboBox)
                try { NameSetzen(e.NewFocus as FrameworkElement); } catch (Exception) { /* nur eine Hilfe */ }
        }));
    }

    /// <summary>Alle Knöpfe und Felder im Fenster benennen. Den Inhalt von Tabellen (Plan-Zellen) lassen wir aus: Tempo.</summary>
    private static void Durchgehen(DependencyObject wurzel)
    {
        var offen = new Stack<DependencyObject>();
        offen.Push(wurzel);
        int n = 0;
        while (offen.Count > 0 && n++ < 20000)
        {
            var d = offen.Pop();
            if (d is DataGridRow or DataGridCell) continue;
            if (d is ButtonBase or TextBox or ComboBox) NameSetzen(d as FrameworkElement);
            int k = System.Windows.Media.VisualTreeHelper.GetChildrenCount(d);
            for (int i = 0; i < k; i++) offen.Push(System.Windows.Media.VisualTreeHelper.GetChild(d, i));
        }
    }

    /// <summary>Namen setzen, wenn noch keiner da ist (ein von Hand gesetzter Name bleibt).</summary>
    private static void NameSetzen(FrameworkElement? element)
    {
        if (element == null || !string.IsNullOrEmpty(AutomationProperties.GetName(element))) return;
        if (element.TemplatedParent != null) return;   // Teile eines Steuerelements (z. B. Pfeil in der Auswahlliste)
        if (element.Parent == null && System.Windows.Media.VisualTreeHelper.GetParent(element) is DataGridCell) return;   // Plan-Zellen nicht
        string? name = element switch
        {
            ButtonBase k => KnopfName(k),
            _ => Beschriftung(element) ?? Text(element.ToolTip),
        };
        if (!string.IsNullOrWhiteSpace(name)) AutomationProperties.SetName(element, name.Trim());
    }

    private static string? KnopfName(ButtonBase k)
    {
        string? text = k.Content switch
        {
            string s => s,
            TextBlock t => t.Text,
            AccessText a => a.Text,
            _ => null,
        };
        // Nur ein Symbol (📂, ✕, ◀ …)? Dann sagt der Tooltip mehr.
        if (text == null || !text.Any(char.IsLetterOrDigit)) return Text(k.ToolTip) ?? text;
        return text.Replace("_", "");
    }

    /// <summary>Beschriftung neben dem Feld: der Text links davon in derselben Grid-Zeile, sonst der davor im Stapel.</summary>
    private static string? Beschriftung(FrameworkElement feld)
    {
        // Feld steckt in einem kleinen Behälter (z. B. Grid mit Platzhalter)? Dann von dort aus suchen.
        FrameworkElement ich = feld;
        for (int i = 0; i < 2 && ich.Parent is Panel { Children.Count: <= 2 } p && p.Parent is Panel; i++) ich = p;
        if (ich.Parent is not Panel eltern) return null;
        var kinder = eltern.Children.OfType<UIElement>().ToList();
        int pos = kinder.IndexOf(ich);
        if (eltern is Grid)
        {
            int zeile = Grid.GetRow(ich), spalte = Grid.GetColumn(ich);
            var links = kinder.OfType<FrameworkElement>()
                              .Where(k => Grid.GetRow(k) == zeile && Grid.GetColumn(k) < spalte)
                              .OrderByDescending(Grid.GetColumn).Select(Text).FirstOrDefault(t => t != null);
            if (links != null) return links;
        }
        for (int i = pos - 1; i >= 0 && i >= pos - 2; i--)
            if (Text(kinder[i]) is { } t) return t;
        return null;
    }

    /// <summary>Lesbarer Text eines Elements (Beschriftung, Tooltip als Text).</summary>
    private static string? Text(object? o) => o switch
    {
        string s when !string.IsNullOrWhiteSpace(s) => s.TrimEnd(':', ' ', '*'),
        TextBlock t when !string.IsNullOrWhiteSpace(t.Text) => t.Text.TrimEnd(':', ' ', '*'),
        Label { Content: string s } when !string.IsNullOrWhiteSpace(s) => s.TrimEnd(':', ' ', '*'),
        ToolTip { Content: var c } => Text(c),
        _ => null,
    };

    /// <summary>
    /// Statuszeile als „bitte vorlesen“-Bereich (Bericht Bedienbarkeit Punkt 21): bei jeder Änderung des Texts
    /// meldet sie sich beim Bildschirmleser. „Polite“ = er wartet, bis er mit dem Satz davor fertig ist.
    /// </summary>
    public static void Ansagen(TextBlock zeile)
    {
        AutomationProperties.SetLiveSetting(zeile, AutomationLiveSetting.Polite);
        DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock))?.AddValueChanged(zeile, (_, _) =>
        {
            try
            {
                if (!AutomationPeer.ListenerExists(AutomationEvents.LiveRegionChanged)) return;   // kein Bildschirmleser an: nichts tun
                (UIElementAutomationPeer.FromElement(zeile) ?? UIElementAutomationPeer.CreatePeerForElement(zeile))
                    ?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
            }
            catch (Exception) { /* nur eine Hilfe */ }
        });
    }

    /// <summary>
    /// Ein Element, das keine Tastatur bekommt (z. B. per Tastatur markierter Termin im My-Planer), einmal ansagen:
    /// Name setzen und dem Bildschirmleser „hat sich geändert“ melden.
    /// </summary>
    public static void Sagen(FrameworkElement element, string text)
    {
        try
        {
            AutomationProperties.SetName(element, text);
            AutomationProperties.SetLiveSetting(element, AutomationLiveSetting.Assertive);
            if (!AutomationPeer.ListenerExists(AutomationEvents.LiveRegionChanged)) return;
            (UIElementAutomationPeer.FromElement(element) ?? UIElementAutomationPeer.CreatePeerForElement(element))
                ?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
        }
        catch (Exception) { /* nur eine Hilfe */ }
    }
}
