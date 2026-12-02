// =====================================================================
//  PlanerDatenbank.Mail.cs – kleine Helfer für Version 1.63
// =====================================================================
//  * E-Mail-Adresse eines Mitarbeiters (Mail nach der Urlaubsentscheidung)
//  * offene Urlaubsanträge mit Datum und Person (Hinweis im Abwesenheitsplaner)
//  * der Ordner für Bilder von Fahrzeugen, Anhängern und Geräten
// =====================================================================

using System.IO;

namespace Wochenplaner.Daten;

/// <summary>Ein offener Antrag, kurz: wer, ab wann (für die Pfeile im Abwesenheitsplaner).</summary>
public record OffenerAntrag(int Id, int MitarbeiterId, string Name, DateOnly Von, DateOnly Bis);

public partial class PlanerDatenbank
{
    /// <summary>Vorname und E-Mail-Adresse aus den Grunddaten (für die Mail nach der Urlaubsentscheidung).</summary>
    public (string? Vorname, string? Email) MailDaten(int mitarbeiterId)
    {
        bool mailDa = SpaltenVon("mitarbeiter").Contains("email");
        string? vorname = null, mail = null;
        Abfrage($"SELECT vorname, {(mailDa ? "email" : "NULL AS email")} FROM mitarbeiter WHERE id = @id",
                r => { vorname = Text(r, "vorname"); mail = Text(r, "email"); }, ("@id", mitarbeiterId));
        return (string.IsNullOrWhiteSpace(vorname) ? null : vorname.Trim(),
                string.IsNullOrWhiteSpace(mail) ? null : mail.Trim());
    }

    /// <summary>Windows-Kennung (KID) der Person, damit das Programm die Adresse im Firmenverzeichnis suchen kann.</summary>
    public string? WindowsKennung(int mitarbeiterId)
    {
        string? kid = null;
        Abfrage("SELECT windows_user FROM mitarbeiter WHERE id = @id", r => kid = Text(r, "windows_user"), ("@id", mitarbeiterId));
        return string.IsNullOrWhiteSpace(kid) ? null : kid.Trim();
    }

    /// <summary>Aktuelle Mitarbeiter mit Windows-Kennung, aber ohne E-Mail-Adresse (Knopf „E-Mail-Adressen holen“).</summary>
    public List<(int Id, string Name, string Kid)> MitarbeiterOhneEmail()
    {
        var liste = new List<(int, string, string)>();
        if (!SpaltenVon("mitarbeiter").Contains("email")) return liste;
        Abfrage("""
            SELECT id, anzeigename, windows_user FROM mitarbeiter
            WHERE (email IS NULL OR TRIM(email) = '') AND windows_user IS NOT NULL AND TRIM(windows_user) <> ''
              AND (gueltig_bis IS NULL OR gueltig_bis >= @heute)
            ORDER BY anzeigename
            """, r => liste.Add((Zahl(r, "id")!.Value, Text(r, "anzeigename") ?? "", Text(r, "windows_user")!.Trim())),
            ("@heute", Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today))));
        return liste;
    }

    /// <summary>
    /// Gefundene Adresse eintragen – aber nur, wenn das Feld noch leer ist
    /// (eine von Hand eingetragene Adresse gilt immer vor der gefundenen).
    /// </summary>
    public bool EmailEintragenWennLeer(int mitarbeiterId, string email)
    {
        if (!SpaltenVon("mitarbeiter").Contains("email") || !email.Contains('@')) return false;
        return Schreiben(s => s.Ausfuehren(
            "UPDATE mitarbeiter SET email = @e WHERE id = @id AND (email IS NULL OR TRIM(email) = '')",
            ("@e", email.Trim()), ("@id", mitarbeiterId))) > 0;
    }

    /// <summary>Hat die Person noch Anträge, über die nicht entschieden ist?</summary>
    public bool HatOffeneAntraege(int mitarbeiterId)
    {
        if (!HatUrlaub) return false;
        int n = 0;
        Abfrage("SELECT COUNT(*) FROM urlaubsantrag WHERE mitarbeiter_id = @m AND status = 'beantragt'",
                r => n = Convert.ToInt32(r.GetValue(0)), ("@m", mitarbeiterId));
        return n > 0;
    }

    /// <summary>Alle offenen Anträge der Abteilung, nach Beginn sortiert.</summary>
    public List<OffenerAntrag> LadeOffeneAntraegeKurz()
    {
        var liste = new List<OffenerAntrag>();
        if (!HatUrlaub) return liste;
        Abfrage("""
            SELECT a.id, a.mitarbeiter_id, m.anzeigename, a.von, a.bis
            FROM urlaubsantrag a JOIN mitarbeiter m ON m.id = a.mitarbeiter_id
            WHERE a.abteilung_id = @abteilung AND a.status = 'beantragt'
              AND EXISTS (SELECT 1 FROM einsatz e WHERE e.urlaubsantrag_id = a.id)   -- nur Anträge mit Tagen
            ORDER BY a.von, m.anzeigename
            """, r => liste.Add(new OffenerAntrag(Zahl(r, "id")!.Value, Zahl(r, "mitarbeiter_id")!.Value,
                                                  Text(r, "anzeigename") ?? "", Datum(r, "von"), Datum(r, "bis"))),
            ("@abteilung", _einstellungen.AbteilungId));
        return liste;
    }

    /// <summary>
    /// Ordner für Bilder (Einstellung bilder_ordner). Ohne Laufwerk/vollständigen Pfad gilt er
    /// neben der Datenbank (bei SQLite) bzw. neben planer.einstellungen.json (SQL Server).
    /// {USERPROFILE} wird ersetzt, wie bei der Auftragsliste.
    /// </summary>
    public string BilderOrdner()
    {
        string? wert = null;
        try
        {
            Abfrage("SELECT wert FROM einstellung WHERE schluessel = 'bilder_ordner'",
                    r => wert = r.IsDBNull(0) ? null : Convert.ToString(r.GetValue(0)));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ältere Datenbank: Standard nehmen */ }
        if (string.IsNullOrWhiteSpace(wert)) wert = "Bilder";
        wert = wert.Trim().Replace("{USERPROFILE}", Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                                   StringComparison.OrdinalIgnoreCase);
        if (Path.IsPathRooted(wert)) return wert;
        string basis = IstSqlite ? Path.GetDirectoryName(_einstellungen.SqliteDateiVollstaendig()) ?? _einstellungen.Ordner
                                 : _einstellungen.Ordner;
        return Path.GetFullPath(Path.Combine(basis, wert));
    }
}
