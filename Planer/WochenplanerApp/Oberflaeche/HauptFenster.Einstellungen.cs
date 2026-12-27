// =====================================================================
//  HauptFenster.Einstellungen.cs – das Zahnrad ⚙ unten rechts
// =====================================================================
//  Ein Klick auf das Zahnrad (ganz rechts neben den Haken WES, NOR … Team)
//  klappt ein kleines Menü auf:
//    * Grunddaten …         (Mitarbeiter, Fahrzeuge, Anhänger/Geräte, Org,
//                            Rollen, Standorte, Einstellungen; Recht 'stammdaten')
//    * Designs              (Aussehen der Tabelle, HauptFenster.Design.cs)
//                            ganz unten: eigene Plugins und Designs (nur für mich)
//    * Abwesenheitsplaner … (alle Mitarbeiter, je Tag eine Spalte)
//    * Urlaubssperren …     (nur Steuerer, Recht 'urlaub')
//    * Zoom auf 100 %
//  Der Ordner mit den Einstellungsdateien steht jetzt in den Grunddaten,
//  Reiter Einstellungen; Spaltenbreiten zurücksetzen per Rechtsklick auf
//  einen Spaltenkopf (Wunsch 27.11.2026).
//  VBA-Vergleich: ein Kontextmenü (CommandBar Popup) an einem Knopf.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private void Einstellungen_Click(object sender, RoutedEventArgs e)
    {
        var menue = new ContextMenu
        {
            PlacementTarget = KnopfEinstellungen,
            Placement = PlacementMode.Top   // nach oben aufklappen, unten ist ja der Fensterrand
        };
        MenueGroesse(menue);   // Blindfischmodus (HauptFenster.Modus.cs)

        MenuItem Punkt(string text, Action aktion, bool an = true)
        {
            var punkt = new MenuItem { Header = text, IsEnabled = an };
            punkt.Click += (_, _) => aktion();
            menue.Items.Add(punkt);
            return punkt;
        }

        var stamm = Punkt("Grunddaten …", () => StammdatenOeffnen(_darfStammdaten ? 0 : 1), _db != null && _darfDatenpflege);
        stamm.FontWeight = FontWeights.SemiBold;
        stamm.ToolTip = _darfStammdaten ? "Mitarbeiter, Fahrzeuge, Anhänger/Geräte, Org, Rollen, Standorte und Einstellungen pflegen"
                      : _darfDatenpflege ? "Fahrzeuge und Anhänger/Geräte pflegen (Rolle Datenerfasser)"
                                         : "Nur mit dem Recht „Grunddaten“ (z. B. Steuerer, Ausbilder)";
        ToolTipService.SetShowOnDisabled(stamm, true);
        // 1.87 (Wunsch): kein Untermenü mehr, gleich das Fenster mit allen Designs
        Punkt("Designs …", EigenesDesignOeffnen);
        menue.Items.Add(new Separator());
        Punkt("Abwesenheitsplaner …", () => AbwesenheitsPlanerOeffnen(_angezeigterMontag), _db != null);
        if (_darfUrlaub) Punkt("Urlaubssperren …", UrlaubssperrenZeigen);
        // 1.527 (Wunsch 13.12.2026): faire Verteilung jetzt in Grunddaten › Einstellungen, nicht mehr im Zahnrad
        // 1.128 (Wunsch): Report (Team-Tage, Fahrzeugtage), nur für Steuerer
        if (_darfUrlaub) Punkt("Report …", ReportZeigen);
        // 1.199 (Wunsch): Auftragspool (Ordner Ablagen, Auftragsliste, Bestell-Zips aus dem Download-Ordner)
        Punkt("Auftragspool …", AuftragspoolZeigen, _db != null);
        PluginPunkteAnhaengen(menue, _pluginPoolPunkte, _db != null);   // 1.567: z. B. „Aufmaße …“ direkt darunter
        menue.Items.Add(new Separator());
        Punkt("Zoom auf 100 %", () => SetzeZoom(100));
        menue.Items.Add(GroesseKontrastMenue());   // Bericht Bedienbarkeit Punkt 6: auch hier, nicht nur im Rechtsklick
        UpdatePunktAnhaengen(menue);   // 1.284: Haken „nach neuen Versionen suchen“ (HauptFenster.Aktualisierung.cs)
        PluginPunkteAnhaengen(menue);   // 1.256: Punkte aus Plugins (HauptFenster.Erweiterungen.cs)
        menue.Items.Add(new Separator());
        Punkt("Hilfe (F1)", HilfeZeigen);   // HauptFenster.Hilfe.cs

        menue.IsOpen = true;
    }
}
