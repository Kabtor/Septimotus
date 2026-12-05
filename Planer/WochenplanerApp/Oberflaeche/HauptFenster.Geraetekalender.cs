// =====================================================================
//  HauptFenster.Geraetekalender.cs – freigegebene Outlook-Kalender von
//  Geräten (z. B. Hebebühne) in die Infozeile übernehmen (1.165)
// =====================================================================
//  Vor jedem Laden der Woche (höchstens alle 5 Minuten je Woche) liest das
//  Programm die Kalender aus der Einstellung "geraetekalender" und gleicht
//  die Infozeilen ab (Regeln: Daten/PlanerDatenbank.Geraetekalender.cs).
//  Das macht nur, wer planen darf und Outlook-Termine eingeschaltet hat.
//  Die Einträge stehen danach in der Datenbank, also sehen sie alle.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private string _geraeteStand = "";

    /// <summary>Ein Gerätekalender, der gelesen werden soll.</summary>
    private sealed record GeraetZiel(string Adresse, string Fahrzeug, int FahrzeugId);

    /// <summary>
    /// 1.167: Welche Gerätekalender sollen gelesen werden? (nur Datenbank)
    /// Jeder Grund, warum nichts passiert, steht danach in der Meldung von "Outlook-Termine neu lesen".
    /// 1.250: läuft im Hintergrund (Netzlaufwerk), darum kommt "Plan gesperrt" als Wert mit
    /// (die Tabelle selbst darf nur der Fenster-Thread fragen).
    /// </summary>
    private List<GeraetZiel> GeraeteVorbereiten(bool planGesperrt)
    {
        var ziele = new List<GeraetZiel>();
        _geraeteStand = "";
        if (_db == null) return ziele;
        string warum = !_outlookTermine ? "Outlook-Termine sind aus."
                     : _benutzer == null ? "Das Programm weiß nicht, wer du bist."
                     : planGesperrt ? "Du hast hier kein Recht zu planen (oder „nur lesen“ ist an)."
                     : !_db.HatOutlookId ? "Der Datenbank fehlt die Spalte einsatz.outlook_id (Programm einmal neu starten)."
                     : "";
        if (warum != "") { _geraeteStand = "Gerätekalender: nicht abgeglichen. " + warum; return ziele; }
        List<(string Kalender, string Fahrzeug)> kalender;
        try
        {
            kalender = PlanerDatenbank.GeraeteKalenderAus(
                _db.LadeEinstellungswerte().TryGetValue("geraetekalender", out var w) ? w : null);
        }
        catch (Exception f) { _geraeteStand = "Gerätekalender: Einstellung nicht lesbar: " + Fehlerprotokoll.VerstaendlichKurz(f); return ziele; }
        if (kalender.Count == 0) { _geraeteStand = "Gerätekalender: Einstellung „geraetekalender“ ist leer."; return ziele; }
        var fehlt = new List<string>();
        foreach (var (adresse, fahrzeug) in kalender)
        {
            int? id = null;
            try { id = _db.AktivesFahrzeug(fahrzeug); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            if (id == null) fehlt.Add($"Fahrzeug „{fahrzeug}“ gibt es nicht (Einstellung „geraetekalender“).");
            else ziele.Add(new GeraetZiel(adresse, fahrzeug, id.Value));
        }
        if (fehlt.Count > 0) _geraeteStand = "Gerätekalender:\n" + string.Join("\n", fehlt);
        return ziele;
    }

    /// <summary>
    /// 1.167: Gelesene Gerätetermine in die Datenbank einarbeiten (1.250: im Hintergrund, schreibt).
    /// true = in der Datenbank hat sich etwas geändert.
    /// </summary>
    private bool GeraeteEinarbeiten(DateOnly montag,
        List<(GeraetZiel Ziel, List<OutlookTermin>? Termine, List<string> Protokoll, string? Fehler)> gelesen)
    {
        if (_db == null || _benutzer is not { } ich || gelesen.Count == 0) return false;
        bool geaendert = false;
        var meldungen = new List<string>();
        foreach (var (ziel, termine, protokoll, fehler) in gelesen)
        {
            if (termine == null)
            {
                meldungen.Add($"Kalender {ziel.Adresse} ging nicht: {fehler}");
                meldungen.AddRange(protokoll.Select(p => "   " + p));
                continue;
            }
            try
            {
                var jeTag = JeTag(termine, montag, PlanerDatenbank.GeraeteSchluesselAnfang(ziel.Adresse));
                var e = _db.GeraeteKalenderAbgleichen(ziel.Adresse, ziel.FahrzeugId, montag, montag.AddDays(7), jeTag, ich.Id);
                if (e.Neu + e.Geaendert + e.Entfernt > 0) geaendert = true;
                int ohneId = termine.Count(t => t.Id == "");
                var ab = _db.GeraeteAbTag();
                int vorHeute = jeTag.Count(t => t.Tag < ab);
                meldungen.Add($"{ziel.Fahrzeug}: {termine.Count} Termin(e) in dieser Woche" +
                              (e.Neu + e.Geaendert + e.Entfernt == 0 ? ", im Plan nichts zu ändern."
                                  : $", {e.Neu} neu, {e.Geaendert} geändert, {e.Entfernt} entfernt.") +
                              (e.Belegt > 0 ? $" {e.Belegt} nicht übernommen, weil das Gerät an dem Tag bei jemandem eingeplant ist." : "") +
                              (vorHeute > 0 ? $" {vorHeute} vor dem {Datumshilfe.Anzeige(ab)} (so weit zurück wird nicht abgeglichen)." : "") +
                              (ohneId > 0 ? $" {ohneId} ohne Outlook-ID übersprungen." : ""));
            }
            catch (Exception f) { meldungen.Add($"{ziel.Fahrzeug}: Eintragen ging nicht: {InnersteMeldung(f)}"); }
            meldungen.AddRange(protokoll.Select(p => "   " + p));
        }
        _geraeteStand = (_geraeteStand == "" ? "Gerätekalender:" : _geraeteStand) + "\n" + string.Join("\n", meldungen);
        return geaendert;
    }

    /// <summary>
    /// Termine auf Tage aufteilen (ein Termin über mehrere Tage gibt je Tag einen Eintrag).
    /// Schlüssel je Tag: Kalender + Outlook-Termin + Datum. Bei Serien ist die Outlook-ID
    /// für alle Termine gleich, das Datum macht sie eindeutig.
    /// </summary>
    private static List<GeraeteTermin> JeTag(List<OutlookTermin> termine, DateOnly montag, string anfang)
    {
        var liste = new List<GeraeteTermin>();
        foreach (var t in termine)
        {
            if (t.Id == "") continue;   // ohne ID kein sicheres Wiedererkennen
            for (var tag = montag; tag < montag.AddDays(7); tag = tag.AddDays(1))
            {
                var beginn = tag.ToDateTime(TimeOnly.MinValue);
                var ende = beginn.AddDays(1);
                bool amTag = t.Start < ende && (t.Ende > beginn || (t.Ende == t.Start && t.Start >= beginn));
                if (!amTag) continue;
                string zeit = t.Ganztag ? "ganztägig"
                    : t.Start >= beginn && t.Ende <= ende ? $"{t.Start:HH:mm}–{t.Ende:HH:mm}"
                    : t.Start >= beginn ? $"ab {t.Start:HH:mm}"
                    : t.Ende <= ende ? $"bis {t.Ende:HH:mm}"
                    : "ganztägig";
                liste.Add(new GeraeteTermin($"{anfang}{t.Id}|{Datumshilfe.FuerDatenbank(tag)}", tag, t.Betreff, zeit,
                                            t.Ort == "" ? null : t.Ort));
            }
        }
        return liste;
    }
}
