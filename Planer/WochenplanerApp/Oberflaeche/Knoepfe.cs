// =====================================================================
//  Knoepfe.cs – einheitliche Knöpfe in allen Fenstern
// =====================================================================
//  Alle Fenster benutzen den Stil "DunklerKnopf" (Farben, Rand und
//  Rundung aus dem Design). Hier kommen Größe und Innenabstand dazu,
//  damit ein Knopf überall gleich groß ist:
//    Normal   – jeder Knopf in einem Fenster
//    Haupt    – der eine Knopf, der ein Fenster abschließt (Speichern, OK)
//    Gefahr   – etwas, das sich nicht zurücknehmen lässt (Endgültig löschen)
//    Klein    – Knöpfe in einer Zeile, z. B. "Anhänger/Geräte ▾"
//  Die Werte selbst stehen als Ressourcen in Rahmenfarben.Schreiben,
//  ein Design kann sie also ändern.
//  VBA-Vergleich: wie eine eigene Prozedur "KnopfFormatieren", die man
//  nach jedem Controls.Add aufruft, statt jedes Mal Höhe und Schrift
//  von Hand zu setzen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;

namespace Wochenplaner.Oberflaeche;

public static class Knoepfe
{
    /// <summary>Normaler Knopf: Innenabstand und Schriftgröße aus dem Design.</summary>
    public static T Normal<T>(T knopf) where T : Control
    {
        knopf.SetResourceReference(Control.PaddingProperty, "FensterKnopfPolster");
        knopf.SetResourceReference(Control.FontSizeProperty, "FensterKnopfGroesse");
        return knopf;
    }

    /// <summary>Kleiner Knopf in einer Zeile (weniger Innenabstand).</summary>
    public static T Klein<T>(T knopf) where T : Control
    {
        knopf.SetResourceReference(Control.PaddingProperty, "FensterKnopfKleinPolster");
        knopf.SetResourceReference(Control.FontSizeProperty, "FensterKnopfGroesse");
        return knopf;
    }

    /// <summary>Hauptaktion: gefüllt in der Hauptknopf-Farbe des Designs.</summary>
    public static T Haupt<T>(T knopf) where T : Control
    {
        Normal(knopf);
        knopf.SetResourceReference(Control.BackgroundProperty, "HauptKnopfHintergrund");
        knopf.SetResourceReference(Control.BorderBrushProperty, "HauptKnopfHintergrund");
        knopf.SetResourceReference(Control.ForegroundProperty, "HauptKnopfSchrift");
        knopf.FontWeight = FontWeights.SemiBold;
        return knopf;
    }

    /// <summary>Gefahr: rot, für Schritte, die sich nicht zurücknehmen lassen.</summary>
    public static T Gefahr<T>(T knopf) where T : Control
    {
        Normal(knopf);
        knopf.SetResourceReference(Control.BackgroundProperty, "GefahrHintergrund");
        knopf.SetResourceReference(Control.BorderBrushProperty, "GefahrHintergrund");
        knopf.SetResourceReference(Control.ForegroundProperty, "GefahrSchrift");
        return knopf;
    }
}
