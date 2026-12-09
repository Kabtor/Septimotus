// =====================================================================
//  PlanerDatenbank.Uebernahme.cs – viele Daten auf einmal übernehmen (1.475)
// =====================================================================
//  Für Plugins, die einen Plan aus einer anderen Quelle übernehmen (z. B.
//  aus einem früheren Excel-Planer). Neutral gehalten: Diese Datei weiß
//  nichts über die Quelle, sie bekommt fertige Zeilen.
//    * LadeUebernahmeStand: was es schon gibt (Standorte, Rollen,
//      Personen, Orgs, Fahrzeuge ...), damit das Plugin Namen zuordnen kann.
//    * StammdatenUebernehmen: Mitarbeiter, Fahrzeuge und Orgs anlegen oder
//      angleichen. Vorhandenes wird nur geändert, wo es anders ist; nichts
//      wird gelöscht. Zweimal dasselbe = beim zweiten Mal keine Änderung.
//    * TageErsetzen: alle Einträge und Bereitschaften der Abteilung an den
//      genannten Tagen löschen und die neuen anlegen, in EINER Transaktion.
//      Zweimal dasselbe = dasselbe Ergebnis (keine doppelten Einträge).
//  Geschrieben wird gebündelt (bis zu 90 Einträge je Befehl), damit auch
//  20 000 Einträge auf Azure (~35 ms je Befehl) nur Sekunden dauern.
//  VBA-Vergleich: statt Zeile für Zeile .AddNew/.Update ein großes
//  INSERT ... VALUES (...), (...), (...) je Block.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

public record UebernahmeStandort(int Id, string Name, string? Kurzname, string? Lagernummer);
public record UebernahmeRolle(int Id, string Name, int? PlangruppeId, string? Plangruppe, int Prioritaet, bool ImPlan);
/// <summary>Eine Person. StandortHier = Stammstandort in der Abteilung der Übernahme (null = keiner dort).</summary>
public record UebernahmePerson(int Id, string Anzeigename, string? QsNummer, string? WindowsUser, int? StandortHier);
public record UebernahmeFahrzeugInfo(int Id, string Bezeichnung, bool Aktiv, int? StandortId);

/// <summary>Was es in der Datenbank schon gibt (für das Zuordnen von Namen).</summary>
public sealed class UebernahmeStand
{
    public int AbteilungId { get; init; }
    public List<UebernahmeStandort> Standorte { get; } = new();
    public List<UebernahmeRolle> Rollen { get; } = new();
    public List<UebernahmePerson> Personen { get; } = new();
    /// <summary>Org-Kürzel (für alle oder diese Abteilung) -> id, Groß/klein egal.</summary>
    public Dictionary<string, int> Orgs { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Erledigt-Symbol -> id (genau).</summary>
    public Dictionary<string, int> Status { get; } = new();
    public List<UebernahmeFahrzeugInfo> Fahrzeuge { get; } = new();
    /// <summary>Fahrzeuggruppe: Kürzel ("BIE") -> (id, Name).</summary>
    public Dictionary<string, (int Id, string? Name)> Fahrzeuggruppen { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, int> Qualifikationen { get; } = new(StringComparer.OrdinalIgnoreCase);
    public HashSet<string> Fuehrerscheine { get; } = new(StringComparer.OrdinalIgnoreCase);
    public HashSet<string> Betriebsstellen { get; } = new(StringComparer.OrdinalIgnoreCase);
}

/// <summary>Ein Mitarbeiter zum Anlegen/Angleichen. Leere Werte (null) ändern nichts.</summary>
public sealed record UebernahmeMitarbeiter(string Anzeigename)
{
    public string? QsNummer { get; init; }
    public string? Vorname { get; init; }
    public string? Nachname { get; init; }
    public string? WindowsUser { get; init; }
    public string? Fuehrerschein { get; init; }
    public int Sortierung { get; init; }
    public int? StandortId { get; init; }
    public IReadOnlyList<int> RollenIds { get; init; } = Array.Empty<int>();
    public IReadOnlyList<(int QualifikationId, string? Stufe)> Qualifikationen { get; init; } = Array.Empty<(int, string?)>();
}

/// <summary>Ein Fahrzeug zum Anlegen/Angleichen. Aktiv = false: nur anlegen, wenn es fehlt (früheres Fahrzeug).</summary>
public sealed record UebernahmeFahrzeug(string Bezeichnung)
{
    public string? Kennzeichen { get; init; }
    public int? StandortId { get; init; }
    public int? GruppeId { get; init; }
    public string? Fuehrerschein { get; init; }
    public int? QualifikationId { get; init; }
    public string? Bemerkung { get; init; }
    public bool Verfuegbar { get; init; } = true;
    public bool Aktiv { get; init; } = true;
    public int Sortierung { get; init; }
    public string? PrimaererFahrer { get; init; }
}

/// <summary>Eine Org, die es noch nicht gibt.</summary>
public sealed record UebernahmeOrg(string Kuerzel, string? Beschreibung, bool Aktiv);

public sealed record StammdatenErgebnis(int MitarbeiterNeu, int MitarbeiterGeaendert, int FahrzeugeNeu, int FahrzeugeGeaendert,
                                        int OrgsNeu, IReadOnlyList<string> Hinweise);

/// <summary>Ein Eintrag (Person ODER Standort-Info) an einem Tag. Reihenfolge ab 1 je Person/Standort und Tag.</summary>
public sealed record UebernahmeEintrag(DateOnly Datum, int? MitarbeiterId, int? StandortId, int Reihenfolge)
{
    public int? OrgId { get; init; }
    public int? AvId { get; init; }
    public int? FahrzeugId { get; init; }
    public string? Taetigkeit { get; init; }
    public string? Ort { get; init; }
    public string? OrtLink { get; init; }
    public string? Hinweis { get; init; }
    public string? Zeit { get; init; }
    public string? AuftragNr { get; init; }
    public string? AuftragLink { get; init; }
    public string? Produkt { get; init; }
    public string? Betriebsstelle { get; init; }
    public int? EingetragenVonId { get; init; }
    public DateTime? EingetragenAm { get; init; }
    public int? StatusId { get; init; }
    public string? Gruende { get; init; }
}

public sealed record TageErgebnis(int Geloescht, int Neu, int Bereitschaften, int Befehle);

public partial class PlanerDatenbank
{
    // =================================================================
    //  Was gibt es schon?
    // =================================================================
    public UebernahmeStand LadeUebernahmeStand(int abteilungId)
    {
        var st = new UebernahmeStand { AbteilungId = abteilungId };
        string heute = Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today));
        Abfrage("SELECT id, name, kurzname, lagernummer FROM standort WHERE abteilung_id = @a AND aktiv = 1 ORDER BY id",
                r => st.Standorte.Add(new(Zahl(r, "id")!.Value, Text(r, "name") ?? "", Text(r, "kurzname"), Text(r, "lagernummer"))), ("@a", abteilungId));
        Abfrage("""
            SELECT r.id, r.name, r.plangruppe_id, g.name AS gruppe, r.prioritaet, r.erscheint_im_plan
            FROM rolle r LEFT JOIN plangruppe g ON g.id = r.plangruppe_id
            ORDER BY r.prioritaet, r.sortierung, r.id
            """, r => st.Rollen.Add(new(Zahl(r, "id")!.Value, Text(r, "name") ?? "", Zahl(r, "plangruppe_id"), Text(r, "gruppe"),
                                        Zahl(r, "prioritaet") ?? 100, Zahl(r, "erscheint_im_plan") == 1)));
        Abfrage("""
            SELECT m.id, m.anzeigename, m.qs_nummer, m.windows_user,
                   (SELECT MIN(ms.standort_id) FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
                    WHERE ms.mitarbeiter_id = m.id AND s.abteilung_id = @a
                      AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @heute)) AS hier
            FROM mitarbeiter m ORDER BY m.id
            """, r => st.Personen.Add(new(Zahl(r, "id")!.Value, Text(r, "anzeigename") ?? "", Text(r, "qs_nummer"), Text(r, "windows_user"), Zahl(r, "hier"))),
            ("@a", abteilungId), ("@heute", heute));
        // Orgs: erst die für alle, dann die der Abteilung (gleiches Kürzel: die der Abteilung gilt)
        Abfrage("SELECT id, kuerzel FROM org WHERE abteilung_id IS NULL OR abteilung_id = @a ORDER BY CASE WHEN abteilung_id IS NULL THEN 0 ELSE 1 END, id",
                r => st.Orgs[Text(r, "kuerzel") ?? ""] = Zahl(r, "id")!.Value, ("@a", abteilungId));
        Abfrage("SELECT id, symbol FROM erledigt_status", r => st.Status[Text(r, "symbol") ?? ""] = Zahl(r, "id")!.Value);
        Abfrage("SELECT id, bezeichnung, aktiv, standort_id FROM fahrzeug ORDER BY aktiv DESC, id",
                r => st.Fahrzeuge.Add(new(Zahl(r, "id")!.Value, Text(r, "bezeichnung") ?? "", Zahl(r, "aktiv") == 1, Zahl(r, "standort_id"))));
        Abfrage("SELECT id, kuerzel, name FROM fahrzeuggruppe", r => st.Fahrzeuggruppen[Text(r, "kuerzel") ?? ""] = (Zahl(r, "id")!.Value, Text(r, "name")));
        Abfrage("SELECT id, name FROM qualifikation", r => st.Qualifikationen[Text(r, "name") ?? ""] = Zahl(r, "id")!.Value);
        Abfrage("SELECT klasse FROM fuehrerscheinklasse", r => st.Fuehrerscheine.Add(Text(r, "klasse") ?? ""));
        Abfrage("SELECT kuerzel FROM betriebsstelle", r => st.Betriebsstellen.Add(Text(r, "kuerzel") ?? ""));
        return st;
    }

    // =================================================================
    //  Stammdaten anlegen oder angleichen
    // =================================================================
    public StammdatenErgebnis StammdatenUebernehmen(int abteilungId, IReadOnlyList<UebernahmeMitarbeiter> leute,
                                                    IReadOnlyList<UebernahmeFahrzeug> fahrzeuge, IReadOnlyList<UebernahmeOrg> orgs) =>
        StammdatenUebernehmen(abteilungId, leute, fahrzeuge, orgs, null);

    /// <summary>Wie oben; sicherung (1.477) bekommt jede Zeile, die geändert wird, im Zustand VORHER.</summary>
    public StammdatenErgebnis StammdatenUebernehmen(int abteilungId, IReadOnlyList<UebernahmeMitarbeiter> leute,
                                                    IReadOnlyList<UebernahmeFahrzeug> fahrzeuge, IReadOnlyList<UebernahmeOrg> orgs,
                                                    UebernahmeSicherung? sicherung)
    {
        var hinweise = new List<string>();
        int maNeu = 0, maGeaendert = 0, fzNeu = 0, fzGeaendert = 0, orgNeu = 0;
        string heute = Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today));
        MitDeadlockWiederholung(() => Schreiben(s =>
        {
            s.Zeitlimit = 300;
            hinweise.Clear(); maNeu = maGeaendert = fzNeu = fzGeaendert = orgNeu = 0;
            var vorher = sicherung?.Schritt("stammdaten");   // bei Wiederholung (Deadlock) wieder leer
            var gleich = StringComparer.OrdinalIgnoreCase;

            // ---- Orgs: nur fehlende anlegen -----------------------------------
            var vorhandeneOrgs = s.Zeilen("SELECT kuerzel FROM org WHERE abteilung_id IS NULL OR abteilung_id = @a", ("@a", abteilungId))
                                  .Select(z => Convert.ToString(z["kuerzel"]) ?? "").ToHashSet(gleich);
            var neueOrgs = orgs.Where(o => !string.IsNullOrWhiteSpace(o.Kuerzel) && vorhandeneOrgs.Add(o.Kuerzel.Trim()))
                               .Select(o => new Dictionary<string, object?>
                               {
                                   ["abteilung_id"] = abteilungId, ["kuerzel"] = Kuerzen(o.Kuerzel.Trim(), 20),
                                   ["beschreibung"] = Kuerzen(o.Beschreibung, 200), ["sortierung"] = 900, ["aktiv"] = o.Aktiv ? 1 : 0
                               }).ToList();
            ZeilenEinfuegen(s, "org", neueOrgs);
            orgNeu = neueOrgs.Count;

            // ---- Mitarbeiter ---------------------------------------------------
            var da = s.Zeilen("SELECT id, anzeigename, qs_nummer, vorname, nachname, windows_user, fuehrerscheinklasse, sortierung, gueltig_bis FROM mitarbeiter")
                      .GroupBy(z => Convert.ToString(z["anzeigename"]) ?? "", gleich).ToDictionary(g => g.Key, g => g.First(), gleich);
            var benutzerVergeben = da.Values.Where(z => z["windows_user"] is string w && w.Length > 0)
                                     .ToDictionary(z => (string)z["windows_user"]!, z => Convert.ToInt32(z["id"]), gleich);
            var klassen = s.Zeilen("SELECT klasse FROM fuehrerscheinklasse").Select(z => Convert.ToString(z["klasse"]) ?? "").ToHashSet(gleich);
            string? Klasse(string? k) => k != null && klassen.Contains(k.Trim()) ? klassen.First(x => gleich.Equals(x, k.Trim())) : null;

            var neu = new List<Dictionary<string, object?>>();
            foreach (var m in leute.Where(m => !string.IsNullOrWhiteSpace(m.Anzeigename)).DistinctBy(m => m.Anzeigename.Trim(), gleich))
            {
                string name = Kuerzen(m.Anzeigename.Trim(), 50)!;
                string? benutzer = string.IsNullOrWhiteSpace(m.WindowsUser) ? null : Kuerzen(m.WindowsUser.Trim(), 20);
                if (!da.TryGetValue(name, out var alt))
                {
                    if (benutzer != null && benutzerVergeben.ContainsKey(benutzer))
                    {
                        hinweise.Add($"{name}: Anmeldename schon bei einer anderen Person, nicht übernommen.");
                        benutzer = null;
                    }
                    if (benutzer != null) benutzerVergeben[benutzer] = -1;
                    neu.Add(new()
                    {
                        ["anzeigename"] = name, ["qs_nummer"] = Kuerzen(m.QsNummer, 20), ["vorname"] = Kuerzen(m.Vorname, 50),
                        ["nachname"] = Kuerzen(m.Nachname, 50), ["windows_user"] = benutzer, ["fuehrerscheinklasse"] = Klasse(m.Fuehrerschein),
                        ["sortierung"] = m.Sortierung, ["bemerkung"] = "Aus Excel übernommen"
                    });
                    continue;
                }
                // Vorhanden: nur ändern, was anders ist (leere Werte aus Excel ändern nichts)
                var setzen = new List<(string Spalte, object? Wert)>();
                void Wenn(string spalte, object? wert)
                {
                    if (wert == null || (wert is string t && t.Length == 0)) return;
                    if (VergleichsText(alt[spalte]) != VergleichsText(wert))
                        setzen.Add((spalte, wert));
                }
                Wenn("qs_nummer", Kuerzen(m.QsNummer, 20));
                Wenn("vorname", Kuerzen(m.Vorname, 50));
                Wenn("nachname", Kuerzen(m.Nachname, 50));
                Wenn("fuehrerscheinklasse", Klasse(m.Fuehrerschein));
                Wenn("sortierung", m.Sortierung);
                if (benutzer != null && alt["windows_user"] is null)
                {
                    if (benutzerVergeben.ContainsKey(benutzer)) hinweise.Add($"{name}: Anmeldename schon bei einer anderen Person, nicht übernommen.");
                    else { setzen.Add(("windows_user", benutzer)); benutzerVergeben[benutzer] = Convert.ToInt32(alt["id"]); }
                }
                // In Excel geführt = beschäftigt: einen Austritt in der Vergangenheit wieder aufheben (z. B. nach "Abteilung leeren")
                if (alt["gueltig_bis"] is { } bis && string.CompareOrdinal(Datumshilfe.FuerDatenbank(Datumshilfe.AusDatenbank(bis)), heute) < 0)
                    setzen.Add(("gueltig_bis", null));
                if (setzen.Count == 0) continue;
                var p = setzen.Select((x, i) => ($"@w{i}", x.Wert)).Append(("@id", (object?)Convert.ToInt32(alt["id"]))).ToArray();
                UebernahmeSicherung.Merken(s, vorher, "mitarbeiter", "id = @id", ("@id", Convert.ToInt32(alt["id"])));
                s.Ausfuehren($"UPDATE mitarbeiter SET {string.Join(", ", setzen.Select((x, i) => $"{x.Spalte} = @w{i}"))} WHERE id = @id", p);
                maGeaendert++;
            }
            ZeilenEinfuegen(s, "mitarbeiter", neu);
            maNeu = neu.Count;
            var idVon = s.Zeilen("SELECT id, anzeigename FROM mitarbeiter")
                         .GroupBy(z => Convert.ToString(z["anzeigename"]) ?? "", gleich).ToDictionary(g => g.Key, g => Convert.ToInt32(g.First()["id"]), gleich);

            // Standort (Stammstandort, Priorität 9) und Rollen in dieser Abteilung, Fähigkeiten
            var standorte = s.Zeilen("""
                SELECT ms.id, ms.mitarbeiter_id, ms.standort_id, s.abteilung_id FROM mitarbeiter_standort ms JOIN standort s ON s.id = ms.standort_id
                WHERE ms.prioritaet = 9 AND (ms.gueltig_bis IS NULL OR ms.gueltig_bis >= @heute)
                """, ("@heute", heute));
            var rollen = s.Zeilen("SELECT mitarbeiter_id, rolle_id FROM mitarbeiter_rolle WHERE abteilung_id = @a AND (gueltig_bis IS NULL OR gueltig_bis >= @heute)",
                                  ("@a", abteilungId), ("@heute", heute))
                          .Select(z => (Convert.ToInt32(z["mitarbeiter_id"]), Convert.ToInt32(z["rolle_id"]))).ToHashSet();
            var quali = s.Zeilen("SELECT mitarbeiter_id, qualifikation_id, stufe FROM mitarbeiter_qualifikation")
                         .ToDictionary(z => (Convert.ToInt32(z["mitarbeiter_id"]), Convert.ToInt32(z["qualifikation_id"])), z => Convert.ToString(z["stufe"]));
            var neueStandorte = new List<Dictionary<string, object?>>();
            var neueRollen = new List<Dictionary<string, object?>>();
            var neueQuali = new List<Dictionary<string, object?>>();
            foreach (var m in leute.Where(m => !string.IsNullOrWhiteSpace(m.Anzeigename)).DistinctBy(m => m.Anzeigename.Trim(), gleich))
            {
                if (!idVon.TryGetValue(m.Anzeigename.Trim(), out int id)) continue;
                if (m.StandortId is int sid)
                {
                    var meine = standorte.Where(z => Convert.ToInt32(z["mitarbeiter_id"]) == id).ToList();
                    var hier = meine.FirstOrDefault(z => Convert.ToInt32(z["abteilung_id"]) == abteilungId);
                    if (hier == null)
                    {
                        neueStandorte.Add(new() { ["mitarbeiter_id"] = id, ["standort_id"] = sid, ["prioritaet"] = 9 });
                        if (meine.Count > 0) hinweise.Add($"{m.Anzeigename}: hat schon einen Standort in einer anderen Abteilung, steht jetzt in beiden.");
                    }
                    else if (Convert.ToInt32(hier["standort_id"]) != sid)
                    {
                        UebernahmeSicherung.Merken(s, vorher, "mitarbeiter_standort", "id = @id", ("@id", Convert.ToInt32(hier["id"])));
                        s.Ausfuehren("UPDATE mitarbeiter_standort SET standort_id = @s WHERE id = @id", ("@s", sid), ("@id", Convert.ToInt32(hier["id"])));
                        maGeaendert++;
                    }
                }
                foreach (int r in m.RollenIds.Distinct())
                    if (rollen.Add((id, r)))
                        neueRollen.Add(new() { ["mitarbeiter_id"] = id, ["rolle_id"] = r, ["abteilung_id"] = abteilungId });
                foreach (var (q, stufe) in m.Qualifikationen.DistinctBy(q => q.QualifikationId))
                {
                    string? st = Kuerzen(stufe, 100);
                    if (!quali.TryGetValue((id, q), out var alt))
                        neueQuali.Add(new() { ["mitarbeiter_id"] = id, ["qualifikation_id"] = q, ["stufe"] = st });
                    else if (alt != st)
                    {
                        UebernahmeSicherung.Merken(s, vorher, "mitarbeiter_qualifikation", "mitarbeiter_id = @m AND qualifikation_id = @q", ("@m", id), ("@q", q));
                        s.Ausfuehren("UPDATE mitarbeiter_qualifikation SET stufe = @s WHERE mitarbeiter_id = @m AND qualifikation_id = @q",
                                     ("@s", st), ("@m", id), ("@q", q));
                    }
                    quali[(id, q)] = st;
                }
            }
            ZeilenEinfuegen(s, "mitarbeiter_standort", neueStandorte);
            ZeilenEinfuegen(s, "mitarbeiter_rolle", neueRollen);
            ZeilenEinfuegen(s, "mitarbeiter_qualifikation", neueQuali);

            // ---- Fahrzeuge -----------------------------------------------------
            var fzDa = s.Zeilen("SELECT * FROM fahrzeug ORDER BY aktiv DESC, id")
                        .GroupBy(z => Convert.ToString(z["bezeichnung"]) ?? "", gleich).ToDictionary(g => g.Key, g => g.First(), gleich);
            var neueFz = new List<Dictionary<string, object?>>();
            foreach (var f in fahrzeuge.Where(f => !string.IsNullOrWhiteSpace(f.Bezeichnung)).DistinctBy(f => f.Bezeichnung.Trim(), gleich))
            {
                string bez = Kuerzen(f.Bezeichnung.Trim(), 100)!;
                int? fahrer = f.PrimaererFahrer != null && idVon.TryGetValue(f.PrimaererFahrer, out int fid) ? fid : null;
                if (!fzDa.TryGetValue(bez, out var alt))
                {
                    neueFz.Add(new()
                    {
                        ["bezeichnung"] = bez, ["kennzeichen"] = Kuerzen(f.Kennzeichen, 20), ["standort_id"] = f.StandortId,
                        ["fahrzeuggruppe_id"] = f.GruppeId, ["primaerer_fahrer_id"] = fahrer, ["fuehrerschein_erforderlich"] = Klasse(f.Fuehrerschein),
                        ["benoetigte_qualifikation_id"] = f.QualifikationId, ["bemerkung"] = Kuerzen(f.Bemerkung, 400),
                        ["verfuegbar"] = f.Verfuegbar ? 1 : 0, ["sortierung"] = f.Sortierung, ["aktiv"] = f.Aktiv ? 1 : 0
                    });
                    continue;
                }
                if (!f.Aktiv) continue;   // früheres Fahrzeug: vorhandenes so lassen
                var setzen = new List<(string Spalte, object? Wert)>();
                void Wenn(string spalte, object? wert, bool auchLeer = false)
                {
                    if (!auchLeer && (wert == null || (wert is string t && t.Length == 0))) return;
                    if (VergleichsText(alt[spalte]) != VergleichsText(wert))
                        setzen.Add((spalte, wert));
                }
                Wenn("kennzeichen", Kuerzen(f.Kennzeichen, 20));
                Wenn("standort_id", f.StandortId);
                Wenn("fahrzeuggruppe_id", f.GruppeId);
                Wenn("primaerer_fahrer_id", fahrer);
                Wenn("fuehrerschein_erforderlich", Klasse(f.Fuehrerschein));
                Wenn("benoetigte_qualifikation_id", f.QualifikationId);
                Wenn("verfuegbar", f.Verfuegbar ? 1 : 0, true);
                Wenn("sortierung", f.Sortierung);
                if (Convert.ToInt32(alt["aktiv"]) == 0) setzen.Add(("aktiv", 1));
                if (setzen.Count == 0) continue;
                var p = setzen.Select((x, i) => ($"@w{i}", x.Wert)).Append(("@id", (object?)Convert.ToInt32(alt["id"]))).ToArray();
                UebernahmeSicherung.Merken(s, vorher, "fahrzeug", "id = @id", ("@id", Convert.ToInt32(alt["id"])));
                s.Ausfuehren($"UPDATE fahrzeug SET {string.Join(", ", setzen.Select((x, i) => $"{x.Spalte} = @w{i}"))} WHERE id = @id", p);
                fzGeaendert++;
            }
            ZeilenEinfuegen(s, "fahrzeug", neueFz);
            fzNeu = neueFz.Count;
            sicherung?.Schreiben();   // vor dem Bestätigen: geht das nicht, bleibt alles, wie es war
            return 0;
        }, abteilungId: abteilungId));
        return new StammdatenErgebnis(maNeu, maGeaendert, fzNeu, fzGeaendert, orgNeu, hinweise.ToList());
    }

    /// <summary>Text auf die Länge der Spalte kürzen (SQL Server lehnt längere ab). null/leer bleibt null.</summary>
    private static string? Kuerzen(string? text, int laenge) =>
        string.IsNullOrWhiteSpace(text) ? null : text.Length <= laenge ? text : text[..laenge];

    // =================================================================
    //  Tage ersetzen
    // =================================================================
    /// <summary>
    /// Alle Einträge der Abteilung an diesen Tagen (samt Hervorhebungen und Geräten) und die Bereitschaften
    /// ihrer Mitarbeiter an diesen Tagen löschen, dann die neuen Einträge und Bereitschaften anlegen.
    /// Eine Transaktion: geht etwas schief, bleibt alles, wie es war. fortschritt bekommt kurze Texte.
    /// </summary>
    public TageErgebnis TageErsetzen(int abteilungId, IReadOnlyCollection<DateOnly> tage, IReadOnlyList<UebernahmeEintrag> eintraege,
                                     IReadOnlyCollection<(DateOnly Tag, int MitarbeiterId)> bereitschaft, int? benutzerId,
                                     Action<string>? fortschritt = null) =>
        TageErsetzen(abteilungId, tage, eintraege, bereitschaft, benutzerId, null, fortschritt);

    /// <summary>Wie oben; sicherung (1.477) bekommt alle gelöschten Zeilen im Zustand VORHER.</summary>
    public TageErgebnis TageErsetzen(int abteilungId, IReadOnlyCollection<DateOnly> tage, IReadOnlyList<UebernahmeEintrag> eintraege,
                                     IReadOnlyCollection<(DateOnly Tag, int MitarbeiterId)> bereitschaft, int? benutzerId,
                                     UebernahmeSicherung? sicherung, Action<string>? fortschritt = null) =>
        TageErsetzen(abteilungId, tage, eintraege, bereitschaft, benutzerId, sicherung, null, fortschritt);

    /// <summary>
    /// Wie oben; zuordnungQuelle (1.478) = Name der Quelle für den laufenden Abgleich: Das Gedächtnis dieser Tage
    /// (uebernahme_zuordnung) wird in derselben Transaktion neu geschrieben.
    /// </summary>
    public TageErgebnis TageErsetzen(int abteilungId, IReadOnlyCollection<DateOnly> tage, IReadOnlyList<UebernahmeEintrag> eintraege,
                                     IReadOnlyCollection<(DateOnly Tag, int MitarbeiterId)> bereitschaft, int? benutzerId,
                                     UebernahmeSicherung? sicherung, string? zuordnungQuelle, Action<string>? fortschritt = null)
    {
        foreach (var e in eintraege)
        {
            if ((e.MitarbeiterId == null) == (e.StandortId == null))
                throw new ArgumentException($"Eintrag am {e.Datum:dd.MM.yyyy}: genau eine Person ODER ein Standort.");
            if (!tage.Contains(e.Datum))
                throw new ArgumentException($"Eintrag am {e.Datum:dd.MM.yyyy} liegt nicht in den Tagen, die ersetzt werden.");
        }
        long befehleVorher = SchreibBefehle;
        int geloescht = 0;
        const string ST = "(SELECT id FROM standort WHERE abteilung_id = @a)";
        const string EIGENE = "(abteilung_id = @a OR standort_id IN " + ST + ")";
        MitDeadlockWiederholung(() => Schreiben(s =>
        {
            long stand = s.Stand;   // Schreibsperre zuerst (wie Handlung, gegen Deadlocks)
            s.Zeitlimit = 900;      // 1.478: Archiv mit zehntausenden Einträgen auf Azure Basic
            geloescht = 0;
            var vorher = sicherung?.Schritt("tage");   // bei Wiederholung (Deadlock) wieder leer
            string jetzt = Jetzt();
            var sortiert = tage.Distinct().OrderBy(t => t).ToList();
            int n = 0;
            foreach (var teil in sortiert.Chunk(Stueck))
            {
                var p = new List<(string, object?)> { ("@a", abteilungId) };
                string liste = string.Join(", ", teil.Select((t, i) => { p.Add(($"@d{i}", Datumshilfe.FuerDatenbank(t))); return $"@d{i}"; }));
                string wo = $"{EIGENE} AND datum IN ({liste})";
                if (vorher != null)
                {
                    var pa = p.ToArray();
                    UebernahmeSicherung.Merken(s, vorher, "einsatz", wo, pa);
                    UebernahmeSicherung.Merken(s, vorher, "einsatz_format", $"einsatz_id IN (SELECT id FROM einsatz WHERE {wo})", pa);
                    UebernahmeSicherung.Merken(s, vorher, "einsatz_ausruestung", $"einsatz_id IN (SELECT id FROM einsatz WHERE {wo})", pa);
                    UebernahmeSicherung.Merken(s, vorher, "bereitschaft",
                        $"datum IN ({liste}) AND mitarbeiter_id IN (SELECT ms.mitarbeiter_id FROM mitarbeiter_standort ms WHERE ms.standort_id IN {ST})", pa);
                    // Einträge an anderen Tagen, deren Verweis auf einen gelöschten Vorgänger gleich geleert wird
                    UebernahmeSicherung.MerkenAls(s, vorher, "einsatz_vorgaenger_geleert", "einsatz",
                        $"vorgaenger_id IN (SELECT id FROM einsatz WHERE {wo}) AND NOT ({wo})", pa);
                }
                s.Ausfuehren($"""
                    DELETE FROM einsatz_format WHERE einsatz_id IN (SELECT id FROM einsatz WHERE {wo});
                    DELETE FROM einsatz_ausruestung WHERE einsatz_id IN (SELECT id FROM einsatz WHERE {wo});
                    UPDATE einsatz SET vorgaenger_id = NULL WHERE vorgaenger_id IN (SELECT id FROM einsatz WHERE {wo});
                    DELETE FROM bereitschaft WHERE datum IN ({liste}) AND mitarbeiter_id IN
                        (SELECT ms.mitarbeiter_id FROM mitarbeiter_standort ms WHERE ms.standort_id IN {ST});
                    """, p.ToArray());
                geloescht += s.Ausfuehren($"DELETE FROM einsatz WHERE {wo}", p.ToArray());
                n += teil.Length;
                fortschritt?.Invoke($"Alte Einträge entfernt: {n} von {sortiert.Count} Tagen");
            }

            // Neue Einträge: je Befehl bis zu 90 Zeilen (20 Werte je Zeile, SQL Server erlaubt 2100)
            const int jeBefehl = 90;
            int fertig = 0;
            foreach (var teil in eintraege.Chunk(jeBefehl))
            {
                var p = new List<(string, object?)> { ("@abt", abteilungId), ("@jetzt", jetzt), ("@ich", benutzerId), ("@v", stand) };
                var zeilen = teil.Select((e, r) =>
                {
                    object?[] werte =
                    {
                        Datumshilfe.FuerDatenbank(e.Datum), e.MitarbeiterId, e.StandortId, e.Reihenfolge, e.OrgId, e.AvId, e.FahrzeugId,
                        Kuerzen(e.Taetigkeit, 1000), Kuerzen(e.Ort, 200), Kuerzen(e.OrtLink, 1000), Kuerzen(e.Hinweis, 1000), Kuerzen(e.Zeit, 50),
                        Kuerzen(e.AuftragNr?.Trim(), 50), Kuerzen(e.AuftragLink, 1000), Kuerzen(e.Produkt, 50), Kuerzen(e.Betriebsstelle, 10),
                        e.EingetragenVonId, e.EingetragenAm?.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture), e.StatusId,
                        Kuerzen(e.Gruende, 1000)
                    };
                    var namen = werte.Select((w, i) => { string name = $"@p{r}_{i}"; p.Add((name, w)); return name; });
                    return $"(@abt, {string.Join(", ", namen)}, @jetzt, @jetzt, @ich, @v)";
                });
                s.Ausfuehren($"""
                    INSERT INTO einsatz (abteilung_id, datum, mitarbeiter_id, standort_id, reihenfolge, org_id, av_mitarbeiter_id, fahrzeug_id,
                                         taetigkeit, ort, ort_link, hinweis, zeit, auftrag_nr, auftrag_link, produkt, betriebsstelle,
                                         eingetragen_von_id, eingetragen_am, status_id, gruende, erstellt_am, geaendert_am, geaendert_von_id, version)
                    VALUES {string.Join(",\n", zeilen)}
                    """, p.ToArray());
                fertig += teil.Length;
                fortschritt?.Invoke($"Einträge geschrieben: {fertig:N0} von {eintraege.Count:N0}");
            }

            // Bereitschaften (je Tag und Person nur einmal). Nur wo noch keine steht: Personen aus einer
            // anderen Abteilung hat das Löschen oben nicht erfasst, ihre Bereitschaft bleibt dann einfach.
            foreach (var teil in bereitschaft.Distinct().Chunk(Stueck))
            {
                var p = new List<(string, object?)> { ("@jetzt", jetzt), ("@ich", benutzerId) };
                string werte = string.Join("\n UNION ALL ", teil.Select((b, i) =>
                {
                    p.Add(($"@d{i}", Datumshilfe.FuerDatenbank(b.Tag)));
                    p.Add(($"@m{i}", b.MitarbeiterId));
                    return $"SELECT @d{i} AS d, @m{i} AS m";
                }));
                s.Ausfuehren($"""
                    INSERT INTO bereitschaft (datum, mitarbeiter_id, automatisch, eingetragen_von_id, eingetragen_am)
                    SELECT v.d, v.m, 0, @ich, @jetzt FROM ({werte}) AS v
                    WHERE NOT EXISTS (SELECT 1 FROM bereitschaft b WHERE b.datum = v.d AND b.mitarbeiter_id = v.m)
                    """, p.ToArray());
            }
            if (zuordnungQuelle != null && TabelleDa(ZuordnungTabelle))
            {
                fortschritt?.Invoke("Zuordnung für den laufenden Abgleich merken …");
                ZuordnungNachErsetzen(s, abteilungId, zuordnungQuelle, tage, eintraege, bereitschaft);
            }
            sicherung?.Schreiben();   // vor dem Bestätigen: geht das nicht, bleibt alles, wie es war
            return 0;
        }, abteilungId: abteilungId));
        return new TageErgebnis(geloescht, eintraege.Count, bereitschaft.Distinct().Count(), (int)(SchreibBefehle - befehleVorher));
    }

    /// <summary>
    /// Wert als Text zum Vergleichen: SQL Server liefert BIT als true/false, SQLite als 1/0.
    /// Ohne das hielte der Abgleich jedes Ja/Nein-Feld auf SQL Server für geändert.
    /// </summary>
    private static string? VergleichsText(object? wert) => wert switch
    {
        null or DBNull => null,
        bool b => b ? "1" : "0",
        _ => Convert.ToString(wert, CultureInfo.InvariantCulture)
    };
}
