// =====================================================================
//  HauptFenster.Design.cs – Zahnrad › Designs (Aussehen der Tabelle)
// =====================================================================
//  Ein paar fertige "Looks" für die Tabelle: Linienfarbe, Farbe der
//  Spaltenköpfe, Schriftart und -größe. Jedes Fenster merkt sich sein
//  Design in planer.ansicht.json. Die Farben der Zeilen (Plangruppen,
//  Org, Wochentage) bleiben, die kommen aus den Grunddaten.
//
//  Die Namen und Werte hier sind ein erster Vorschlag (Wunsch
//  27.11.2026: "wie die aussehen und heißen legen wir nachher fest").
//  Ein neues Design = eine Zeile in der Liste "Designs" unten.
//  VBA-Vergleich: wie Excel › Seitenlayout › Designs, nur für den Plan.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Ein Design: Name, Linien, Spaltenkopf (Hintergrund, Schrift), Schriftart und -größe.</summary>
    private sealed record Design(string Name, string Linie, string Kopf, string KopfSchrift, string Schrift, double Groesse,
                                 string Beschreibung);

    private static readonly Design[] Designs =
    {
        new("Standard",        "#D8D8D8", "#3E3E42", "#F0F0F0", "Segoe UI", 12, "So wie bisher: dunkle Köpfe, feine graue Linien"),
        new("Tabelle klassisch", "#BFBFBF", "#E7E6E6", "#000000", "Calibri",  13, "Helle Köpfe und Linien wie in einer klassischen Tabelle"),
        new("Kontrast",        "#7F7F7F", "#000000", "#FFFFFF", "Segoe UI", 12, "Kräftige Linien, schwarze Köpfe: gut für Beamer und helle Räume"),
        new("Ruhig",           "#ECECEC", "#5A6270", "#FFFFFF", "Segoe UI", 12, "Kaum Linien, blaugraue Köpfe"),
        new("Kompakt",         "#D8D8D8", "#3E3E42", "#F0F0F0", "Segoe UI", 11, "Kleinere Schrift: mehr Zeilen auf dem Bildschirm"),
    };

    /// <summary>Name des gewählten Designs (null = Standard).</summary>
    private string? _design;

    /// <summary>Design auf dieses Fenster anwenden.</summary>
    private void DesignAnwenden(string? name)
    {
        if (name == EigenName && _eigen != null)
        {
            _design = EigenName;   // eigene Werte über dem gewählten Grunddesign (HauptFenster.EigenesDesign.cs)
        }
        else if (KomplettDesigns.Finde(name) != null)
        {
            _design = KomplettDesigns.Finde(name)!.Name;        // 1.84: Komplett-Design (KomplettDesigns.cs), wirkt wie fest eingebaute eigene Werte
        }
        else
        {
            var fest = Designs.FirstOrDefault(x => x.Name == EigenesDesign.NeuerGrundName(name)) ?? Designs[0];
            _design = fest.Name == Designs[0].Name ? null : fest.Name;
        }
        var d = AktuellesDesign;
        LinienSetzen();   // Linienfarbe und -dicke: Design plus Kontraststufe (HauptFenster.Kontrast.cs)
        Resources["KopfHintergrund"] = Farbumwandler.Pinsel(d.Kopf);
        Resources["KopfSchrift"] = Farbumwandler.Pinsel(d.KopfSchrift);
        Plan.FontFamily = new FontFamily(d.Schrift + ", Segoe UI");
        Plan.FontSize = d.Groesse;
        // 1.188: Spaltenköpfe in der Design-Größe, außer das Design sagt etwas anderes (Old Robert 13,3 = 10 pt wie Zeile 1
        // im Excel); mit eigener Größe auch wenig Polster links/rechts, damit "Gruppe" in die schmale Spalte passt
        Resources["KopfGroesse"] = Wirksam?.KopfGroesse ?? d.Groesse;
        Resources["KopfPolster"] = Wirksam?.KopfGroesse != null ? new Thickness(1, 5, 1, 5) : new Thickness(4, 5, 4, 5);
        TagOben.FontFamily = Plan.FontFamily;
    }

    /// <summary>
    /// Das Design, das gerade gilt. Bei "Eigene Einstellungen": das gewählte Grunddesign,
    /// darin die eigenen Werte (Schrift, Größe, Spaltenkopf, Linien), soweit gesetzt.
    /// </summary>
    private Design AktuellesDesign
    {
        get
        {
            if (Wirksam is { } e)
            {
                var g = Designs.FirstOrDefault(x => x.Name == e.Grunddesign) ?? Designs[0];
                return g with
                {
                    Linie = e.Linie ?? g.Linie, Kopf = e.Kopf ?? g.Kopf, KopfSchrift = e.KopfSchrift ?? g.KopfSchrift,
                    Schrift = e.Schrift ?? g.Schrift, Groesse = e.Groesse ?? g.Groesse
                };
            }
            return Designs.FirstOrDefault(x => x.Name == _design) ?? Designs[0];
        }
    }

    /// <summary>Untermenü "Designs" im Zahnrad.</summary>
    private MenuItem DesignMenue()
    {
        var oben = new MenuItem { Header = "Designs" };
        string aktuell = _design ?? Designs[0].Name;
        foreach (var d in Designs)
        {
            var punkt = new MenuItem { Header = d.Name, IsCheckable = true, IsChecked = d.Name == aktuell, ToolTip = d.Beschreibung };
            punkt.Click += (_, _) =>
            {
                bool hatteFarben = EigeneFarben != null;   // vorher eigene/Komplett-Farben: Plan neu laden
                DesignAnwenden(d.Name);
                KontrastSetzen(_kontrast);                 // Markierungen wieder wie im festen Design
                if (hatteFarben) NeuLaden(weitersagen: false);
                AnsichtSpeichern();
                Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
            };
            oben.Items.Add(punkt);
        }
        // 1.83: eigene Farben, Markierungen, Vorlagen (HauptFenster.EigenesDesign.cs)
        oben.Items.Add(new Separator());
        var eigen = new MenuItem { Header = EigenName + " …", IsCheckable = true, IsChecked = _design == EigenName,
                                   ToolTip = "Alle Farben, Markierungen, Gitternetz und Rahmen selbst einstellen, als Vorlage speichern und laden" };
        eigen.Click += (_, _) => EigenesDesignOeffnen();
        oben.Items.Add(eigen);
        oben.Items.Add(RahmenMenue());
        oben.Items.Add(KomplettMenue());
        return oben;
    }

    /// <summary>
    /// 1.84: Untermenü "Komplett-Designs": Rahmen, Plan, Wochentage und Markierungen auf einmal.
    /// Der Rahmen gilt (wie immer) für alle Fenster, der Rest für dieses Fenster.
    /// Die eigenen Einstellungen bleiben dabei erhalten (wieder wählbar über "Eigene Einstellungen …").
    /// </summary>
    private MenuItem KomplettMenue()
    {
        var oben = new MenuItem { Header = "Komplett-Designs", ToolTip = "Rahmen, Menüs, Wochenanzeige und Markierungen auf einmal" };
        var schemata = new MenuItem { Header = "Farbschemata" };   // 1.122: die 25 Schemas im Untermenü
        foreach (var k in KomplettDesigns.Alle)
        {
            var punkt = new MenuItem { Header = k.Name, IsCheckable = true, IsChecked = _design == k.Name, ToolTip = k.Beschreibung };
            punkt.Click += (_, _) =>
            {
                RahmenSetzen(k.Werte.Rahmen, speichern: true);
                DesignAnwenden(k.Name);
                KontrastSetzen(_kontrast);
                NeuLaden(weitersagen: false);
                AnsichtSpeichern();
                Statuszeile.Text = $"Komplett-Design „{k.Name}“. Feinschliff: Zahnrad › Designs › Eigene Einstellungen.";
                Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
            };
            (k.Gruppe == Farbschemata.Gruppe ? schemata : oben).Items.Add(punkt);
        }
        if (schemata.Items.Count > 0) oben.Items.Add(schemata);
        return oben;
    }
}
