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
//    orgfest:AV, orgfett:AV (1.541, nur aus Designs: feste Farbe, fett ja/nein)
//  VBA-Vergleich: wie eine Collection mit Schlüssel -> Farbe.
// =====================================================================

namespace Wochenplaner.Plan;

public static class EigeneFarbe
{
    public static string Plangruppe(string name) => "plangruppe:" + name;
    public static string Org(string kuerzel) => "org:" + kuerzel;
    /// <summary>1.541: feste Org-Farbe aus dem Design (wird nicht umgefärbt).</summary>
    public static string OrgFest(string kuerzel) => "orgfest:" + kuerzel;
    /// <summary>1.541: Org fett ("ja") oder normal ("nein") aus dem Design.</summary>
    public static string OrgFett(string kuerzel) => "orgfett:" + kuerzel;
}
