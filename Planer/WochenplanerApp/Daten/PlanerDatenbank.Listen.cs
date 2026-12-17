// =====================================================================
//  PlanerDatenbank.Listen.cs – kleine Stammdaten-Listen pflegen
// =====================================================================
//  Org-Werte, Erledigt-Status, Rollen (mit Rechten), Standorte,
//  Plangruppen (Abschnitte im Plan mit Farbe) und Fahrzeuggruppen haben
//  alle denselben Aufbau: eine Tabelle mit ein paar Spalten. Statt für
//  jede eigenen Code zu schreiben, beschreibt "Listen" unten jede Tabelle
//  einmal (welche Spalten, welche Spalte eindeutig sein muss, was beim
//  Löschen noch darauf zeigen darf). Die Methoden darunter arbeiten für
//  alle gleich.
//
//  Sicherheit: Es werden NUR die hier eingetragenen Tabellen und Spalten
//  verwendet (Whitelist), die Werte immer als Parameter.
//  VBA-Vergleich: wie eine Prozedur, die für jedes Grunddaten-Blatt
//  dieselbe "Zeile speichern"-Logik benutzt.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Beschreibung einer kleinen Stammdaten-Tabelle.</summary>
/// <param name="Eindeutig">Spalte, deren Wert nur einmal vorkommen darf (z. B. kuerzel)</param>
/// <param name="Referenzen">Abfragen "zeigt noch etwas auf @id?"; ist eine größer 0, wird nicht gelöscht</param>
public record ListenTabelle(string Tabelle, string[] Spalten, string Sortierung, bool HatAktiv, bool MitAbteilung,
                            string? Eindeutig, string[] Referenzen);

public partial class PlanerDatenbank
{
    public static readonly IReadOnlyDictionary<string, ListenTabelle> Listen = new Dictionary<string, ListenTabelle>
    {
        ["org"] = new("org",
            new[] { "kuerzel", "beschreibung", "farbe_hintergrund", "farbe_schrift", "fett", "name_farbe_schrift",
                    "name_farbe_hintergrund", "name_fett", "ist_abwesend", "ist_av", "ist_team", "zaehler_art", "nur_steuerer", "sortierung" },
            "aktiv DESC, sortierung, kuerzel", true, false, "kuerzel",
            new[] { "SELECT COUNT(*) FROM einsatz WHERE org_id = @id", "SELECT COUNT(*) FROM serientermin WHERE org_id = @id" }),
        ["erledigt_status"] = new("erledigt_status",
            new[] { "symbol", "beschreibung", "farbe_hintergrund", "farbe_schrift", "fett", "ist_neu_planen", "sortierung" },
            "aktiv DESC, sortierung, symbol", true, false, "symbol",
            new[] { "SELECT COUNT(*) FROM einsatz WHERE status_id = @id" }),
        ["rolle"] = new("rolle",
            new[] { "name", "plangruppe_id", "prioritaet", "farbe_hintergrund", "erscheint_im_plan", "sortierung" },
            "sortierung, name", false, false, "name",
            new[] { "SELECT COUNT(*) FROM mitarbeiter_rolle WHERE rolle_id = @id" }),
        ["standort"] = new("standort",
            new[] { "name", "kurzname", "lagernummer" },
            "aktiv DESC, name", true, true, "name",
            new[] { "SELECT COUNT(*) FROM mitarbeiter_standort WHERE standort_id = @id", "SELECT COUNT(*) FROM fahrzeug WHERE standort_id = @id",
                    "SELECT COUNT(*) FROM plangruppe WHERE standort_id = @id", "SELECT COUNT(*) FROM einsatz WHERE standort_id = @id",
                    "SELECT COUNT(*) FROM ausruestung WHERE standort_id = @id" }),
        ["plangruppe"] = new("plangruppe",
            new[] { "name", "standort_id", "farbe_hintergrund", "nach_standort_unterteilen", "infozeile", "sortierung" },
            "aktiv DESC, sortierung, name", true, true, "name",
            new[] { "SELECT COUNT(*) FROM rolle WHERE plangruppe_id = @id" }),
        ["fahrzeuggruppe"] = new("fahrzeuggruppe",
            new[] { "kuerzel", "name", "farbe_hintergrund", "sortierung" },
            "sortierung, kuerzel", false, false, "kuerzel",
            new[] { "SELECT COUNT(*) FROM fahrzeug WHERE fahrzeuggruppe_id = @id" }),
    };

    private static ListenTabelle Liste(string tabelle) =>
        Listen.TryGetValue(tabelle, out var t) ? t : throw new ArgumentException("Unbekannte Liste: " + tabelle);

    /// <summary>Alle Zeilen einer Liste (id, aktiv und die beschriebenen Spalten).</summary>
    public List<Dictionary<string, object?>> LadeListe(string tabelle)
    {
        var t = Liste(tabelle);
        string wo = t.MitAbteilung ? "WHERE abteilung_id = @a" : "";
        // 1.535: versteckte Info-Standorte der Rollen-Gruppen (PlanerDatenbank.InfoGruppen.cs) nicht in der Standort-Liste
        if (tabelle == "standort" && SpaltenVon("standort").Contains("nur_info"))
            wo += (wo == "" ? "WHERE " : " AND ") + "nur_info = 0";
        string sql = $"SELECT id, {(t.HatAktiv ? "aktiv" : "1 AS aktiv")}, {string.Join(", ", t.Spalten)} FROM {t.Tabelle} {wo} ORDER BY {t.Sortierung}";
        var liste = new List<Dictionary<string, object?>>();
        Abfrage(sql, r =>
        {
            var zeile = new Dictionary<string, object?>();
            for (int i = 0; i < r.FieldCount; i++) zeile[r.GetName(i)] = r.IsDBNull(i) ? null : r.GetValue(i);
            liste.Add(zeile);
        }, ("@a", _einstellungen.AbteilungId));
        // 1.285: Rollen gelten für alle Abteilungen, ihre Plangruppe aber je Abteilung (rolle_plangruppe)
        if (tabelle == "rolle" && TabelleDa("rolle_plangruppe"))
            foreach (var zeile in liste)
                zeile["plangruppe_id"] = RollenGruppeHier(Convert.ToInt32(zeile["id"]));
        return liste;
    }

    /// <summary>Neue Zeile (id = 0) oder vorhandene ändern. Nur Spalten aus der Beschreibung. Ergebnis: die Id.</summary>
    public int ListenZeileSpeichern(string tabelle, int id, IReadOnlyDictionary<string, object?> werte)
    {
        var t = Liste(tabelle);
        foreach (var spalte in werte.Keys)
            if (!t.Spalten.Contains(spalte)) throw new ArgumentException($"Spalte {spalte} gehört nicht zu {tabelle}.");
        int neueId = Schreiben(s =>
        {
            if (t.Eindeutig != null && werte.TryGetValue(t.Eindeutig, out var wert))
            {
                if (wert is not string text || string.IsNullOrWhiteSpace(text))
                    throw new InvalidOperationException("Bitte das erste Feld ausfüllen (Name bzw. Kürzel).");
                string wo = t.MitAbteilung ? " AND abteilung_id = @a" : "";
                if (Convert.ToInt32(s.Wert($"SELECT COUNT(*) FROM {t.Tabelle} WHERE {t.Eindeutig} = @w AND id <> @id{wo}",
                                           ("@w", text.Trim()), ("@id", id), ("@a", _einstellungen.AbteilungId))) > 0)
                    throw new InvalidOperationException($"„{text.Trim()}“ gibt es schon.");
            }
            var namen = werte.Keys.ToList();
            // 1.285: Plangruppe einer gemeinsamen Rolle gehört evtl. in rolle_plangruppe (andere Abteilung)
            if (tabelle == "rolle" && id > 0 && werte.TryGetValue("plangruppe_id", out var gruppe)
                && RollenGruppeSpeichern(s, id, gruppe))
                namen.Remove("plangruppe_id");
            if (namen.Count == 0) return id;   // nur die Plangruppe geändert, schon erledigt
            var parameter = namen.Select((n, i) => ("@p" + i, Leer(werte[n] is string x ? x.Trim() : werte[n])))
                                 .Append(("@id", (object?)id)).Append(("@a", _einstellungen.AbteilungId)).ToArray();
            if (id > 0)
            {
                s.Ausfuehren($"UPDATE {t.Tabelle} SET {string.Join(", ", namen.Select((n, i) => $"{n} = @p{i}"))} WHERE id = @id", parameter);
                return id;
            }
            var spalten = namen.ToList();
            var platzhalter = namen.Select((_, i) => "@p" + i).ToList();
            if (t.MitAbteilung) { spalten.Add("abteilung_id"); platzhalter.Add("@a"); }
            return Convert.ToInt32(s.Wert($"INSERT INTO {t.Tabelle} ({string.Join(", ", spalten)}) VALUES ({string.Join(", ", platzhalter)}); {NeueIdSql}",
                                          parameter));
        });
        // 1.534: neue/geänderte Gruppe ohne Standort bekommt gleich ihren Info-Standort (für Serien und Infos)
        if (tabelle == "plangruppe")
            try { InfoStandorteSicherstellen(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return neueId;
    }

    /// <summary>Ausblenden (aktiv = 0) oder wieder aufnehmen. Nur bei Listen mit Spalte aktiv.</summary>
    public void ListenZeileAktiv(string tabelle, int id, bool aktiv)
    {
        var t = Liste(tabelle);
        if (!t.HatAktiv) return;
        // 1.183 (Prüfbericht M1): Eine Plangruppe, unter der heute noch jemand im Plan steht, nicht
        // ausblenden (sonst verschwinden diese Personen aus dem Plan).
        if (tabelle == "plangruppe" && !aktiv)
        {
            var namen = LadePersonen(DateOnly.FromDateTime(DateTime.Today))
                        .Where(p => p.PlangruppeId == id).Select(p => p.Name).Distinct().ToList();
            if (namen.Count > 0)
                throw new InvalidOperationException(
                    $"Unter dieser Plangruppe stehen noch {namen.Count} Personen im Plan ({string.Join(", ", namen.Take(5))}" +
                    $"{(namen.Count > 5 ? ", …" : "")}).\n\nErst ihre Rolle oder ihren Standort einer anderen Plangruppe zuordnen, dann ausblenden.");
        }
        Schreiben(s => s.Ausfuehren($"UPDATE {t.Tabelle} SET aktiv = @a WHERE id = @id", ("@a", aktiv ? 1 : 0), ("@id", id)));
    }

    /// <summary>Löschen, wenn nichts mehr darauf zeigt. Ergebnis: false = wird noch verwendet.</summary>
    public bool ListenZeileLoeschen(string tabelle, int id)
    {
        var t = Liste(tabelle);
        return Schreiben(s =>
        {
            foreach (var pruefung in t.Referenzen)
                if (Convert.ToInt32(s.Wert(pruefung, ("@id", id))) > 0) return false;
            bool rp = TabelleDa("rolle_plangruppe");   // 1.285
            if (tabelle == "plangruppe" && rp
                && Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM rolle_plangruppe WHERE plangruppe_id = @id", ("@id", id))) > 0) return false;
            if (tabelle == "plangruppe" && TabelleDa("infozeile"))
                s.Ausfuehren("DELETE FROM infozeile WHERE plangruppe_id = @id", ("@id", id));
            if (tabelle == "rolle" && rp) s.Ausfuehren("DELETE FROM rolle_plangruppe WHERE rolle_id = @id", ("@id", id));
            if (tabelle == "rolle") s.Ausfuehren("DELETE FROM rolle_recht WHERE rolle_id = @id", ("@id", id));
            s.Ausfuehren($"DELETE FROM {t.Tabelle} WHERE id = @id", ("@id", id));
            return true;
        });
    }

    // ---- Rechte einer Rolle -------------------------------------------

    public List<(string Code, string? Beschreibung)> LadeRechte()
    {
        var liste = new List<(string, string?)>();
        Abfrage("SELECT code, beschreibung FROM recht ORDER BY code", r => liste.Add((Text(r, "code") ?? "", Text(r, "beschreibung"))));
        return liste;
    }

    public HashSet<string> LadeRollenRechte(int rolleId)
    {
        var menge = new HashSet<string>();
        Abfrage("SELECT recht_code FROM rolle_recht WHERE rolle_id = @r", r => menge.Add(Text(r, "recht_code") ?? ""), ("@r", rolleId));
        return menge;
    }

    public void RollenRechteSetzen(int rolleId, IEnumerable<string> rechte) => Schreiben(s =>
    {
        s.Ausfuehren("DELETE FROM rolle_recht WHERE rolle_id = @r", ("@r", rolleId));
        foreach (var code in rechte.Distinct())
            s.Ausfuehren("INSERT INTO rolle_recht (rolle_id, recht_code) VALUES (@r, @c)", ("@r", rolleId), ("@c", code));
        return 0;
    });

    // ---- Merkmale eines Fahrzeugs (Name = Wert) -------------------------

    public List<(string Name, string? Wert)> LadeMerkmale(int fahrzeugId)
    {
        var liste = new List<(string, string?)>();
        Abfrage("SELECT name, wert FROM fahrzeug_merkmal WHERE fahrzeug_id = @f ORDER BY name",
                r => liste.Add((Text(r, "name") ?? "", Text(r, "wert"))), ("@f", fahrzeugId));
        return liste;
    }

    public void MerkmaleSetzen(int fahrzeugId, IEnumerable<(string Name, string? Wert)> merkmale) => Schreiben(s =>
    {
        s.Ausfuehren("DELETE FROM fahrzeug_merkmal WHERE fahrzeug_id = @f", ("@f", fahrzeugId));
        foreach (var (name, wert) in merkmale.GroupBy(m => m.Name.Trim(), StringComparer.OrdinalIgnoreCase).Select(g => g.Last()))
            if (name.Trim().Length > 0)
                s.Ausfuehren("INSERT INTO fahrzeug_merkmal (fahrzeug_id, name, wert) VALUES (@f, @n, @w)",
                             ("@f", fahrzeugId), ("@n", name.Trim()), ("@w", Leer(wert?.Trim())));
        return 0;
    });
}
