// =====================================================================
//  EigeneFarbe.cs – Schlüssel für eigene Farben (Eigene Einstellungen, 1.83)
// =====================================================================
//  Eigene Farben stehen nicht in der Datenbank, sondern je Fenster in
//  planer.ansicht.json (bzw. in einer Vorlage). Jede Farbe hat einen
//  Schlüssel:
//    farbe_montag ... farbe_sonntag, farbe_bereitschaft_name, farbe_doppelbelegung
//        (gleiche Namen wie in der Tabelle einstellung, die eigene gewinnt)
//    plangruppe:Nordhafen   (Hintergrund der Zeilen dieser Plangruppe)
//    org:AV                 (Hintergrund der Org-Zelle)
//  VBA-Vergleich: wie eine Collection mit Schlüssel -> Farbe.
// =====================================================================

namespace Wochenplaner.Plan;

public static class EigeneFarbe
{
    public static string Plangruppe(string name) => "plangruppe:" + name;
    public static string Org(string kuerzel) => "org:" + kuerzel;
}
