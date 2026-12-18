// =====================================================================
//  PlanerDatenbank.OutlookKalender.cs – wer will seine Planer-Termine im
//  eigenen Outlook-Kalender haben, und wer gleicht gerade ab (1.303)
// =====================================================================
//  Wunsch 04.12.2026: Jeder Mitarbeiter entscheidet SELBST, ob der Planer
//  seine Termine in seinen Outlook-Kalender schreibt (nicht in den
//  Grunddaten). Gemerkt in der kleinen Tabelle outlook_kalender:
//    mitarbeiter_id  wer
//    an              1 = ja, 0 = nein
//    wer, seit       "Ticket": welcher Rechner gleicht diesen Kalender
//                    gerade ab (seit = UTC-Ticks). So schreiben nie zwei
//                    Rechner gleichzeitig in denselben Kalender.
//  Die Tabelle zählt NICHT als Grunddaten (das Ticket wird alle paar
//  Minuten erneuert, sonst würden alle Planer ständig neu laden).
//  VBA-Vergleich: ein eigenes kleines Blatt "Outlook" mit einer Zeile je
//  Mitarbeiter und einer Spalte "in Arbeit bei".
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    private const string OutlookKalenderTabelle = "outlook_kalender";

    /// <summary>Tabelle anlegen, falls es sie noch nicht gibt (beim ersten Gebrauch).</summary>
    private void OutlookKalenderTabelleSicherstellen()
    {
        if (TabelleDa(OutlookKalenderTabelle) || NurLesen) return;
        Schreiben(s => s.Ausfuehren("""
            CREATE TABLE outlook_kalender (
                mitarbeiter_id INT NOT NULL PRIMARY KEY,
                an             INT NOT NULL DEFAULT 0,
                wer            NVARCHAR(200) NULL,
                seit           BIGINT NULL)
            """), ohneVersion: true);
        SpaltenVergessen();   // 1.423: Tabelle ist neu, beim nächsten Nachsehen kennen
    }

    /// <summary>Will diese Person ihre Termine im Outlook-Kalender haben?</summary>
    public bool OutlookKalenderAn(int mitarbeiterId) => OutlookKalenderStufe(mitarbeiterId) >= 1;

    /// <summary>
    /// 1.608/1.609: Spalte "an": 0 = aus, 1 = an ohne Erinnerung, 2 = an mit Erinnerung 18 Stunden vorher
    /// (so hat 1.608 gespeichert), ab 100 = an mit Erinnerung (an - 100) Minuten vorher.
    /// Rechnen: OutlookKalender.StufeAusErinnerung / ErinnerungAusStufe.
    /// (Kein neues Feld nötig: das dürfte der Kollegen-Zugang auf dem SQL Server gar nicht anlegen.)
    /// </summary>
    public int OutlookKalenderStufe(int mitarbeiterId)
    {
        if (!TabelleDa(OutlookKalenderTabelle)) return 0;
        int an = 0;
        Abfrage("SELECT an FROM outlook_kalender WHERE mitarbeiter_id = @id",
                r => an = Convert.ToInt32(r.GetValue(0)), ("@id", mitarbeiterId));
        return an;
    }

    /// <summary>Selbst ein- oder ausschalten (macht jeder Mitarbeiter für sich, Wunsch 04.12.2026).
    /// 1.609: erinnerung = Minuten vorher, null = ohne Erinnerung (Standard).</summary>
    public void OutlookKalenderSetzen(int mitarbeiterId, bool an, int? erinnerung = null)
    {
        OutlookKalenderTabelleSicherstellen();
        int wert = !an ? 0 : Wochenplaner.Plan.OutlookKalender.StufeAusErinnerung(erinnerung);
        Schreiben(s =>
        {
            int n = s.Ausfuehren("UPDATE outlook_kalender SET an = @an WHERE mitarbeiter_id = @id", ("@an", wert), ("@id", mitarbeiterId));
            if (n == 0) s.Ausfuehren("INSERT INTO outlook_kalender (mitarbeiter_id, an) VALUES (@id, @an)", ("@id", mitarbeiterId), ("@an", wert));
            return 0;
        }, ohneVersion: true);
    }

    /// <summary>Alle, die es eingeschaltet haben, mit ihrer Mailadresse (für fremde Kalender nötig, sonst null)
    /// und ihre Erinnerung in Minuten vorher (null = ohne, 1.609).</summary>
    public List<(int Id, string? Mail, int? Erinnerung)> OutlookKalenderPersonen()
    {
        var liste = new List<(int, string?, int?)>();
        if (!TabelleDa(OutlookKalenderTabelle)) return liste;
        bool mailDa = SpaltenVon("mitarbeiter").Contains("email");
        Abfrage($"""
            SELECT o.mitarbeiter_id, {(mailDa ? "m.email" : "NULL AS email")}, o.an
            FROM outlook_kalender o LEFT JOIN mitarbeiter m ON m.id = o.mitarbeiter_id
            WHERE o.an >= 1
            """, r => liste.Add((Convert.ToInt32(r.GetValue(0)), r.IsDBNull(1) ? null : Convert.ToString(r.GetValue(1)),
                                 Wochenplaner.Plan.OutlookKalender.ErinnerungAusStufe(Convert.ToInt32(r.GetValue(2))))));
        return liste;
    }

    /// <summary>
    /// Ticket für den Kalender einer Person nehmen. true = dieser Rechner darf jetzt abgleichen.
    /// Hat ein ANDERER Rechner es vor weniger als "frist" genommen, false. Sonst wird es (neu) gesetzt.
    /// vorrang = der eigene Rechner der Person: nimmt das Ticket immer (sein Planer schreibt ohne
    /// fremde Rechte, Steuerer-Rechner springen nur ein, wenn er länger nicht abgeglichen hat).
    /// VBA-Vergleich: "If Zelle leer Or älter als 10 Minuten Or meine Then Zelle = ich & Jetzt".
    /// </summary>
    public bool OutlookKalenderTicket(int mitarbeiterId, string ich, TimeSpan frist, bool vorrang = false)
    {
        if (NurLesen) return false;
        OutlookKalenderTabelleSicherstellen();
        long jetzt = DateTime.UtcNow.Ticks;
        return Schreiben(s =>
        {
            string? wer = null; long? seit = null; bool da = false;
            s.Einzeln("SELECT wer, seit FROM outlook_kalender WHERE mitarbeiter_id = @id", r =>
            {
                da = true;
                wer = r.IsDBNull(0) ? null : Convert.ToString(r.GetValue(0));
                seit = r.IsDBNull(1) ? null : Convert.ToInt64(r.GetValue(1));
                return "";
            }, ("@id", mitarbeiterId));
            if (!da) return false;   // Person hat es nie eingeschaltet
            bool frei = vorrang || wer == null || wer == ich || seit == null || TimeSpan.FromTicks(Math.Max(0, jetzt - seit.Value)) > frist;
            if (!frei) return false;
            s.Ausfuehren("UPDATE outlook_kalender SET wer = @wer, seit = @seit WHERE mitarbeiter_id = @id",
                         ("@wer", ich), ("@seit", jetzt), ("@id", mitarbeiterId));
            return true;
        }, ohneVersion: true);
    }

    /// <summary>Wie viele Tage ab heute in die Kalender geschrieben werden (Einstellung outlook_kalender_tage, Standard 21).</summary>
    public int OutlookKalenderTage()
    {
        try
        {
            if (LadeEinstellungswerte().TryGetValue("outlook_kalender_tage", out var w) && int.TryParse(w, out var t)) return Math.Clamp(t, 1, 120);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return 21;
    }
}
