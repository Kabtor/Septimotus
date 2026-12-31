// =====================================================================
//  KalenderFeld.cs – Datumsfeld mit Kalenderknopf 📅 daneben
// =====================================================================
//  Für die kleinen Fenster (Urlaub, Urlaubssperre, Abwesenheitsplaner):
//  links das Textfeld (Tippen geht weiter, auch kurz 5.10.26 oder 0510),
//  rechts der Knopf, der denselben Monatskalender aufklappt wie oben im
//  Hauptfenster. Ein Klick auf einen Tag trägt ihn ins Feld ein.
//  VBA-Vergleich: Textfeld + kleiner Knopf, der ein Kalender-UserForm zeigt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class KalenderFeld
{
    // Esc bei offenem Kalender soll nur den Kalender schließen, nicht das ganze Fenster.
    // Viele Fenster fangen Esc selbst in PreviewKeyDown ab (= Schließen). Ein Klassen-Handler für alle
    // Fenster läuft VOR diesen Fenster-Handlern und kann die Taste vorher abfangen.
    // VBA-Vergleich: wie ein KeyPreview-Ereignis, das vor allen anderen Tastenprüfungen drankommt.
    private static Popup? _offen;

    static KalenderFeld()
    {
        EventManager.RegisterClassHandler(typeof(Window), UIElement.PreviewKeyDownEvent,
            new System.Windows.Input.KeyEventHandler((_, e) =>
            {
                if (e.Key == System.Windows.Input.Key.Escape && _offen is { IsOpen: true } p)
                {
                    p.IsOpen = false;
                    e.Handled = true;
                }
            }));
    }

    /// <param name="feld">das Datumsfeld</param>
    /// <param name="feiertage">lädt die Feiertage für den Kalender (darf null sein)</param>
    /// <param name="ersatz">mit diesem Tag öffnen, wenn im Feld noch kein Datum steht</param>
    /// <param name="gewaehlt">wird nach dem Klick auf einen Tag aufgerufen (darf null sein)</param>
    public static FrameworkElement Bauen(TextBox feld, Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>>? feiertage,
                                         Func<DateOnly> ersatz, Action<DateOnly>? gewaehlt = null)
    {
        var knopf = new Button
        {
            Content = "📅", Padding = new Thickness(6, 2, 6, 2), Margin = new Thickness(4, 0, 0, 0),
            Style = (Style)Application.Current.FindResource("DunklerKnopf"), ToolTip = "Kalender: Tag auswählen",
            Focusable = false
        };
        var kalender = new Monatskalender
        {
            Margin = new Thickness(0, 2, 6, 6), FeiertageLaden = feiertage,
            Effect = new System.Windows.Media.Effects.DropShadowEffect { BlurRadius = 8, ShadowDepth = 2, Opacity = 0.35 }
        };
        var popup = new Popup
        {
            PlacementTarget = feld, Placement = PlacementMode.Bottom,
            StaysOpen = false, AllowsTransparency = true, Child = kalender
        };
        popup.Opened += (_, _) => _offen = popup;
        popup.Closed += (_, _) => { if (_offen == popup) _offen = null; };
        // Hat der Kalender selbst den Fokus (nach einem Klick hinein), kommt Esc dort an
        kalender.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != System.Windows.Input.Key.Escape) return;
            popup.IsOpen = false;
            feld.Focus();
            e.Handled = true;
        };
        kalender.TagGewaehlt += tag =>
        {
            popup.IsOpen = false;
            feld.Text = Datumshilfe.Anzeige(tag);
            feld.Focus();
            feld.SelectAll();
            gewaehlt?.Invoke(tag);
        };
        knopf.Click += (_, _) =>
        {
            var heute = Datumshilfe.Heute;
            DateOnly tag = Datumshilfe.VersucheEingabe(feld.Text, heute, out var d) ? d : ersatz();
            kalender.Zeigen(tag, Datumshilfe.Montag(tag));
            // Ist das Eingabefeld ausgeblendet (schmales Fenster), hängt der Kalender am Knopf
            popup.PlacementTarget = feld.IsVisible ? feld : knopf;
            popup.IsOpen = true;
        };

        var reihe = new DockPanel();
        DockPanel.SetDock(knopf, Dock.Right);
        reihe.Children.Add(knopf);
        reihe.Children.Add(popup);
        reihe.Children.Add(feld);
        return reihe;
    }
}
