// =====================================================================
//  PlanerDatenbank.Verlauf.cs – wer hat was in einer Zeile geändert (1.289)
// =====================================================================
//  Wunsch 04.12.2026: Maus über "Eingetragen von" zeigt alle Änderungen
//  der Zeile mit Name und Datum, Doppelklick öffnet ein Fenster damit.
//
//  So funktioniert es: Jede Bedienhandlung (Handeln) und jedes Strg + Z
//  (ZustaendeSetzen) kennt den Stand eines Eintrags vorher und nachher
//  (für Rückgängig, siehe PlanerDatenbank.Handlung.cs). Den Unterschied
//  schreibt der Planer in derselben Transaktion in die Tabelle
//  einsatz_verlauf: eine Zeile je geändertem Feld, mit Zeitpunkt, Person,
//  altem und neuem Wert (als lesbarer Text, z. B. Fahrzeugname statt Nummer).
//  Der Verlauf beginnt mit dieser Version; ältere Änderungen kennt er nicht.
//
//  VBA-Vergleich: wie ein Worksheet_Change, das jede Änderung mit
//  Application.UserName und Now in ein verstecktes Protokollblatt schreibt.
// =====================================================================

using System.Globalization;

namespace Wochenplaner.Daten;

/// <summary>Eine Zeile im Verlauf: wann, wer, welches Feld, vorher, nachher.</summary>
public record VerlaufEintrag(DateTime Zeitpunkt, string Wer, string Feld, string? Alt, string? Neu);

public partial class PlanerDatenbank
{
    /// <summary>Diese Spalten eines Eintrags kommen in den Verlauf, mit ihrem Namen im Planer.</summary>
    private static readonly (string Spalte, string Name)[] VerlaufSpalten =
    {
        ("datum", "Tag"), ("mitarbeiter_id", "Person"), ("standort_id", "Infozeile (Standort)"),
        ("org_id", "Org"), ("av_mitarbeiter_id", "Gruppe"), ("fahrzeug_id", "Fahrzeug"),
        ("taetigkeit", "Tätigkeit"), ("ort", "Ort"), ("ort_link", "Ort-Link"), ("hinweis", "Hinweis"),
        ("zeit", "Zeit"), ("auftrag_nr", "Auftrag"), ("auftrag_link", "Auftrag-Link"), ("produkt", "Produkt"),
        ("eingetragen_von_id", "Eingetragen von"), ("status_id", "Erledigt"), ("neu_planen_grund", "Grund neu planen"),
        ("gruende", "Gründe"), ("info_titel", "Name der Infozeile"),
    };

    /// <summary>Gibt es die Tabelle schon? (ältere Datenbank ohne Verlauf: nichts schreiben)</summary>
    private bool? _verlaufDa;
    private bool VerlaufDa => _verlaufDa ??= TabelleDa("einsatz_verlauf");

    /// <summary>Tabelle einsatz_verlauf anlegen (SchemaErgaenzen).</summary>
    private List<string> VerlaufSchemaBefehle()
    {
        var neu = new List<string>();
        if (TabelleDa("einsatz_verlauf")) return neu;
        _verlaufDa = null;
        // Kein Fremdschlüssel auf einsatz: Der Verlauf soll auch nach dem Löschen eines Eintrags bleiben.
        neu.Add(IstSqlite
            ? """
              CREATE TABLE einsatz_verlauf (
                  id             INTEGER PRIMARY KEY,
                  einsatz_id     INT NOT NULL,
                  zeitpunkt      DATETIME NOT NULL,
                  mitarbeiter_id INT NULL,
                  feld           NVARCHAR(60) NOT NULL,
                  alt            NVARCHAR(1000) NULL,
                  neu            NVARCHAR(1000) NULL)
              """
            : """
              CREATE TABLE einsatz_verlauf (
                  id             INT IDENTITY(1,1) PRIMARY KEY,
                  einsatz_id     INT NOT NULL,
                  zeitpunkt      DATETIME2(3) NOT NULL,
                  mitarbeiter_id INT NULL,
                  feld           NVARCHAR(60) NOT NULL,
                  alt            NVARCHAR(1000) NULL,
                  neu            NVARCHAR(1000) NULL)
              """);
        neu.Add("CREATE INDEX ix_einsatz_verlauf ON einsatz_verlauf (einsatz_id, zeitpunkt)");
        return neu;
    }

    /// <summary>
    /// Unterschied zwischen vorher und nachher in den Verlauf schreiben (innerhalb der laufenden Transaktion).
    /// vorher null = neu angelegt, nachher null = gelöscht.
    /// </summary>
    private void VerlaufSchreibenIn(Schreiber s, int einsatzId, EinsatzSicherung? vorher, EinsatzSicherung? nachher, int? ich)
    {
        if (!VerlaufDa || (vorher == null && nachher == null)) return;
        string jetzt = Jetzt();
        void Zeile(string feld, string? alt, string? neu) =>
            s.Ausfuehren("INSERT INTO einsatz_verlauf (einsatz_id, zeitpunkt, mitarbeiter_id, feld, alt, neu) VALUES (@e, @z, @m, @f, @a, @n)",
                         ("@e", einsatzId), ("@z", jetzt), ("@m", ich), ("@f", feld),
                         ("@a", Kuerzen(alt)), ("@n", Kuerzen(neu)));

        if (nachher == null) { Zeile("Eintrag gelöscht", Kurzfassung(s, vorher!), null); return; }
        if (vorher == null) Zeile("Eintrag angelegt", null, null);

        // Felder des Eintrags
        foreach (var (spalte, name) in VerlaufSpalten)
        {
            object? alt = vorher?.Einsatz.GetValueOrDefault(spalte), neu = nachher.Einsatz.GetValueOrDefault(spalte);
            string? altText = WertAlsText(s, spalte, alt), neuText = WertAlsText(s, spalte, neu);
            if (altText != neuText) Zeile(name, altText, neuText);
        }
        // Hervorhebungen (fett, Farbe ...): je Feld nur "geändert"
        string Formate(EinsatzSicherung? e, string feld) =>
            e == null ? "" : string.Join("|", e.Formate.Where(f => Convert.ToString(f.GetValueOrDefault("feld")) == feld)
                                                         .SelectMany(f => f.OrderBy(p => p.Key).Where(p => p.Key is not ("einsatz_id" or "feld"))
                                                                           .Select(p => p.Key + "=" + Convert.ToString(p.Value, CultureInfo.InvariantCulture))));
        var formatFelder = (vorher?.Formate ?? new()).Concat(nachher.Formate)
                           .Select(f => Convert.ToString(f.GetValueOrDefault("feld")) ?? "").Distinct();
        foreach (var feld in formatFelder.Where(f => f.Length > 0))
            if (Formate(vorher, feld) != Formate(nachher, feld))
                Zeile("Hervorhebung " + FormatFeldName(feld), null, Formate(nachher, feld).Length == 0 ? "entfernt" : "geändert");
        // Anhänger und Geräte
        string Geraete(EinsatzSicherung? e) => e == null ? "" : string.Join(", ",
            e.Ausruestung.Select(a => WertAlsText(s, "ausruestung_id", a.GetValueOrDefault("ausruestung_id")) ?? "").OrderBy(x => x));
        string gAlt = Geraete(vorher), gNeu = Geraete(nachher);
        if (gAlt != gNeu) Zeile("Anhänger/Geräte", gAlt.Length == 0 ? null : gAlt, gNeu.Length == 0 ? null : gNeu);
    }

    private static string? Kuerzen(string? text) => text is { Length: > 1000 } ? text[..997] + "…" : text;

    private static string FormatFeldName(string feld) => feld switch
    {
        "org" => "Org", "gruppe" => "Gruppe", "fahrzeug" => "Fahrzeug", "taetigkeit" => "Tätigkeit", "ort" => "Ort",
        "hinweis" => "Hinweis", "zeit" => "Zeit", "auftrag" => "Auftrag", "produkt" => "Produkt", _ => feld
    };

    /// <summary>Ein gelöschter Eintrag in einer Zeile: Tätigkeit, sonst Ort/Hinweis/Auftrag.</summary>
    private string Kurzfassung(Schreiber s, EinsatzSicherung e)
    {
        var teile = new[] { "org_id", "fahrzeug_id", "taetigkeit", "ort", "hinweis", "auftrag_nr" }
            .Select(sp => WertAlsText(s, sp, e.Einsatz.GetValueOrDefault(sp))).Where(t => !string.IsNullOrWhiteSpace(t));
        return string.Join(" · ", teile);
    }

    /// <summary>Wert lesbar machen: Nummern in Namen übersetzen, Datum als TT.MM.JJJJ. Leer = null.</summary>
    private static string? WertAlsText(Schreiber s, string spalte, object? wert)
    {
        if (wert == null || wert is DBNull) return null;
        if (wert is DateTime dt) wert = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        string text = Convert.ToString(wert, CultureInfo.InvariantCulture) ?? "";
        if (text.Trim().Length == 0) return null;
        if (spalte == "datum" && DateOnly.TryParse(text.Length >= 10 ? text[..10] : text, CultureInfo.InvariantCulture, out var tag))
            return tag.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        if (!spalte.EndsWith("_id") || !int.TryParse(text, out int id)) return text;
        string? sql = spalte switch
        {
            "mitarbeiter_id" or "av_mitarbeiter_id" or "eingetragen_von_id" => "SELECT anzeigename FROM mitarbeiter WHERE id = @id",
            "fahrzeug_id" => "SELECT bezeichnung FROM fahrzeug WHERE id = @id",
            "org_id" => "SELECT kuerzel FROM org WHERE id = @id",
            "standort_id" => "SELECT name FROM standort WHERE id = @id",
            "status_id" => "SELECT symbol FROM erledigt_status WHERE id = @id",
            "ausruestung_id" => "SELECT bezeichnung FROM ausruestung WHERE id = @id",
            _ => null
        };
        if (sql == null) return text;
        try { return Convert.ToString(s.Wert(sql, ("@id", id))) is { Length: > 0 } name ? name : text; }
        catch { return text; /* Tabelle/Spalte anders: dann eben die Nummer */ }
    }

    /// <summary>
    /// Verlauf eines Eintrags, älteste Änderung zuerst. Steht noch nichts im Verlauf (Eintrag älter als
    /// 1.289), kommt eine Zeile aus "eingetragen am/von" und "zuletzt geändert am/von", soweit bekannt.
    /// </summary>
    public List<VerlaufEintrag> LadeVerlauf(int einsatzId)
    {
        var liste = new List<VerlaufEintrag>();
        if (VerlaufDa)
            Abfrage("""
                SELECT v.zeitpunkt, v.feld, v.alt, v.neu, m.anzeigename
                FROM einsatz_verlauf v LEFT JOIN mitarbeiter m ON m.id = v.mitarbeiter_id
                WHERE v.einsatz_id = @id
                ORDER BY v.zeitpunkt, v.id
                """, r => liste.Add(new VerlaufEintrag(
                    Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(0)) ?? DateTime.MinValue,
                    Text(r, "anzeigename") ?? "unbekannt", Text(r, "feld") ?? "", Text(r, "alt"), Text(r, "neu"))),
                ("@id", einsatzId));
        if (liste.Count > 0) return liste;
        // Noch kein Verlauf: was der Eintrag selbst weiß
        Abfrage("""
            SELECT e.eingetragen_am, ev.anzeigename AS von, e.geaendert_am, gv.anzeigename AS geaendert
            FROM einsatz e
            LEFT JOIN mitarbeiter ev ON ev.id = e.eingetragen_von_id
            LEFT JOIN mitarbeiter gv ON gv.id = e.geaendert_von_id
            WHERE e.id = @id
            """, r =>
            {
                if (Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(0)) is DateTime am && Text(r, "von") is { } von)
                    liste.Add(new VerlaufEintrag(am, von, "Eingetragen", null, null));
                if (Datumshilfe.ZeitpunktAusDatenbank(r.GetValue(2)) is DateTime g && Text(r, "geaendert") is { } wer)
                    liste.Add(new VerlaufEintrag(g, wer, "Zuletzt geändert (Einzelheiten erst ab Version 1.289)", null, null));
            }, ("@id", einsatzId));
        return liste;
    }
}
