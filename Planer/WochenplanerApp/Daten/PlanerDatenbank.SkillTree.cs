// =====================================================================
//  PlanerDatenbank.SkillTree.cs – Daten für den Skill Tree einer Person
// =====================================================================
//  Doppelklick auf die ID (oder Rechtsklick auf den Namen) zeigt wie im
//  alten Planer alles zu einer Person: Qualifikationen, Führerschein,
//  primäre Fahrzeuge und die Zähler (je Zähler-Art der Orgs, dazu die Dienste).
//  VBA-Vergleich: DoppelklickSkilltreeMitarbeiter + UserForm SkillTree.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Zähler aus der Historie (Ansicht v_zaehler): Art -> Tage. Arten: org.zaehler_art (z. B. Sonderdienst) und "Bereitschaft" (Dienste).</summary>
    public Dictionary<string, int> LadeZaehler(int mitarbeiterId)
    {
        var d = new Dictionary<string, int>();
        Abfrage("SELECT zaehler_art, tage FROM v_zaehler WHERE mitarbeiter_id = @m",
                r => d[Text(r, "zaehler_art") ?? ""] = Zahl(r, "tage") ?? 0, ("@m", mitarbeiterId));
        return d;
    }

    /// <summary>1.261: alle Zähler-Arten, die bei einer aktiven Org eingetragen sind (Grunddaten › Org › „Zählt für den Zähler“).</summary>
    public List<string> LadeZaehlerArten()
    {
        var liste = new List<string>();
        Abfrage("SELECT DISTINCT zaehler_art FROM org WHERE aktiv = 1 AND zaehler_art IS NOT NULL AND zaehler_art <> '' ORDER BY zaehler_art",
                r => { if (Text(r, "zaehler_art") is { } a) liste.Add(a); });
        return liste;
    }

    /// <summary>Aktive Fahrzeuge, bei denen die Person primärer Fahrer ist.</summary>
    public List<Stammwahl> LadePrimaereFahrzeuge(int mitarbeiterId)
    {
        var liste = new List<Stammwahl>();
        Abfrage("SELECT id, bezeichnung FROM fahrzeug WHERE aktiv = 1 AND primaerer_fahrer_id = @m ORDER BY bezeichnung",
                r => liste.Add(new Stammwahl(Zahl(r, "id")!.Value, Text(r, "bezeichnung") ?? "")), ("@m", mitarbeiterId));
        return liste;
    }

    /// <summary>Primären Fahrer eines Fahrzeugs setzen (null = keiner).</summary>
    public void PrimaererFahrerSetzen(int fahrzeugId, int? mitarbeiterId) => Schreiben(s =>
        s.Ausfuehren("UPDATE fahrzeug SET primaerer_fahrer_id = @m WHERE id = @f", ("@m", mitarbeiterId), ("@f", fahrzeugId)));
}
