// =====================================================================
//  HauptFenster.Wochenspeicher.cs – schon angezeigte Wochen sofort zeigen (1.181)
// =====================================================================
//  Wunsch 30.11.2026: "beim Umblättern quasi sofort der alte Stand, der
//  Rest lädt fast unbemerkt im Hintergrund und wird dann geändert."
//  * Jede geladene Woche wird gemerkt (die letzten 12, nur in diesem Fenster).
//  * Blättert man zu einer gemerkten Woche, erscheint sie sofort so wie beim
//    letzten Mal. Gleichzeitig lädt der Planer sie im Hintergrund neu und
//    tauscht danach nur die Zeilen aus, die sich geändert haben.
//  * Während man in einer Zelle tippt, wird nicht getauscht, sondern gewartet.
//  * Gemerkt wird je Benutzer/Recht und eigenen Farben: Wer per Strg+X
//    wechselt, sieht nie einen gemerkten Stand eines anderen (Urlaub/Krank!).
//  Speichern mit einem alten Stand ist sicher (seit 1.185 bei allen Bedienhandlungen): Jeder Eintrag prüft beim
//  Speichern, ob er inzwischen geändert wurde (wie bisher).
//  VBA-Vergleich: wie ein verstecktes Blatt mit der letzten Kopie der Woche,
//  das sofort eingeblendet wird, während ein Makro die echten Daten nachholt.
// =====================================================================

using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using Wochenplaner.Plan;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private readonly Dictionary<DateOnly, (string Schluessel, WochenplanErgebnis Ergebnis)> _wochenSpeicher = new();
    private readonly List<DateOnly> _speicherReihenfolge = new();
    private int _auffrischNummer;   // nur das letzte Auffrischen zählt

    /// <summary>Für wen gilt ein gemerkter Stand? (Benutzer, Urlaubsrecht, eigene Farben)</summary>
    private string SpeicherSchluessel()
    {
        var s = UrlaubSichtJetzt;
        string farben = EigeneFarben is { } f ? string.Join(";", f.OrderBy(x => x.Key).Select(x => x.Key + "=" + x.Value)) : "";
        return $"{_db?.AbteilungId}|{s.BenutzerId}|{s.DarfUrlaub}|{farben}";   // 1.285: auch je Abteilung
    }

    /// <summary>Nach jedem Laden: Woche merken (höchstens 12).</summary>
    private void WocheMerken(WochenplanErgebnis e)
    {
        _wochenSpeicher[e.Montag] = (SpeicherSchluessel(), e);
        _speicherReihenfolge.Remove(e.Montag);
        _speicherReihenfolge.Add(e.Montag);
        while (_speicherReihenfolge.Count > 12)
        {
            _wochenSpeicher.Remove(_speicherReihenfolge[0]);
            _speicherReihenfolge.RemoveAt(0);
        }
    }

    /// <summary>Gemerkte Woche, wenn sie für den jetzigen Benutzer gilt und keine Zusatzzeilen offen sind.</summary>
    private WochenplanErgebnis? GemerkteWoche(DateOnly montag) =>
        _extraZeilen.Count == 0 && _wochenSpeicher.TryGetValue(montag, out var g) && g.Schluessel == SpeicherSchluessel()
            ? g.Ergebnis : null;

    /// <summary>Die gemerkte Woche ist angezeigt: jetzt im Hintergrund frisch laden und austauschen.</summary>
    private async void WocheImHintergrundAuffrischen(DateOnly montag)
    {
        if (_db == null || Verbindungslage.Weg) return;
        int nummer = ++_auffrischNummer;
        var db = _db;
        var extra = _extraZeilen.ToList();
        var sicht = UrlaubSichtJetzt;
        var farben = EigeneFarben;
        string schluessel = SpeicherSchluessel();
        WochenplanErgebnis neu;
        string? stand = null;
        LadenAn();
        try
        {
            (neu, stand) = await Task.Run(() =>
            {
                // 1.185: Stand VOR dem Laden lesen (Prüfbericht M5)
                string? s = null;
                using var lesen = db.Lesevorgang();   // 1.250: Stand und Woche in einem Lesevorgang
                try { s = db.WochenStand(montag, montag.AddDays(7)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
                var e = Wochenplan.Laden(db, montag, extra, sicht, farben);
                return (e, s);
            });
        }
        catch (Exception f)
        {
            LadenAus();
            _auffrischStand = null;   // 1.254: nächster Takt versucht es noch einmal
            if (Verbindungslage.Melden(f))
            {
                // 1.547: Netz kurz weg: der nächste Takt mit Verbindung lädt die Woche neu
                _wochenStand = "";
                if (nummer == _auffrischNummer && _angezeigterMontag == montag)
                    Statuszeile.Text = $"Keine Verbindung zur Datenbank ({DateTime.Now:HH:mm:ss}). Gemerkter Stand angezeigt, wird neu geladen, sobald das Netz wieder da ist.";
                return;
            }
            if (nummer == _auffrischNummer && _angezeigterMontag == montag)
                Statuszeile.Text = "Gemerkter Stand angezeigt, Auffrischen ging nicht: " + Fehlerprotokoll.VerstaendlichKurz(f);
            return;
        }
        LadenAus();
        // Inzwischen andere Woche, anderer Benutzer oder schon neuer aufgefrischt: verwerfen
        if (nummer != _auffrischNummer || _db != db || _angezeigterMontag != montag || schluessel != SpeicherSchluessel())
        {
            if (nummer == _auffrischNummer) _auffrischStand = null;   // 1.254: nicht still liegen lassen
            return;
        }
        WocheMerken(neu);
        AuffrischenAnwenden(neu, stand, nummer);
    }

    /// <summary>Frische Zeilen eintauschen, aber nicht, solange jemand in einer Zelle tippt.</summary>
    private void AuffrischenAnwenden(WochenplanErgebnis neu, string? stand, int nummer)
    {
        if (nummer != _auffrischNummer || _angezeigterMontag != neu.Montag)
        {
            if (nummer == _auffrischNummer) _auffrischStand = null;   // 1.254
            return;
        }
        if (TipptGerade)
        {
            // in einer halben Sekunde noch einmal versuchen
            var warte = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
            warte.Tick += (_, _) => { warte.Stop(); AuffrischenAnwenden(neu, stand, nummer); };
            warte.Start();
            return;
        }
        try
        {
            _alleZeilen = MitOutlook(DesignZeilen(InfoZeilenWieExcel(neu.Zeilen)));
            if (stand != null) _wochenStand = stand;
            _auffrischStand = null;   // 1.254: eingetauscht
            ZeilenAustauschen(Anzeigezeilen(_alleZeilen));   // nur geänderte Zeilen, Cursor bleibt
            SichtAktualisieren();
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, ZeilenRahmenSetzen);
            if (Statuszeile.Text.Contains("aufgefrischt …"))
                Statuszeile.Text = Statuszeile.Text.Replace("gemerkter Stand, wird aufgefrischt …", "aufgefrischt");
        }
        catch (Exception stillerFehler) { _auffrischStand = null; Fehlerprotokoll.Schreiben(stillerFehler); /* beim nächsten Laden wieder */ }
    }

    // -----------------------------------------------------------------
    //  1.253: neue Woche beim Blättern im Hintergrund laden
    // -----------------------------------------------------------------
    //  Wunsch 02.12.2026 (Netzlaufwerk, Entscheidung "Beides"): Ist eine
    //  Woche noch nicht gemerkt, dauert sie 1–3 s. Bisher stand die Oberfläche
    //  so lange. Jetzt bleibt die alte Woche stehen, unten steht "Lade KW …",
    //  und sobald die neue da ist, wird sie gezeigt. Blättert man inzwischen
    //  weiter, wird die geladene Woche nur gemerkt (_ladeNummer).
    //  VBA-Vergleich: wie Application.OnTime statt einer Schleife, die Excel
    //  blockiert.
    // -----------------------------------------------------------------
    private int _ladeNummer;

    private async void WocheImHintergrundLaden(DateOnly tag, bool zumTag)
    {
        if (_db == null) return;
        int nummer = _ladeNummer;   // ZeigeWoche hat schon hochgezählt
        var db = _db;
        var montag = Datumshilfe.Montag(tag);
        var sicht = UrlaubSichtJetzt;
        var farben = EigeneFarben;
        string schluessel = SpeicherSchluessel();
        var (kw, jahr) = Datumshilfe.Kalenderwoche(montag);
        Statuszeile.Text = $"Lade KW {kw} / {jahr} …";
        Mouse.OverrideCursor = Cursors.AppStarting;   // Pfeil mit Sanduhr: man kann weiterarbeiten
        try
        {
            using var messung = Leistungsprotokoll.Messen($"Woche {Datumshilfe.Anzeige(montag)} im Hintergrund laden");
            var (e, stand) = await Task.Run(() =>
            {
                using var lesen = db.Lesevorgang();   // Stand und Woche in einem Lesevorgang
                string? s = null;
                try { s = db.WochenStand(montag, montag.AddDays(7)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
                return (Wochenplan.Laden(db, montag, null, sicht, farben), s);
            });
            if (_db != db || schluessel != SpeicherSchluessel()) return;   // anderer Benutzer/andere Datenbank
            if (nummer != _ladeNummer)
            {
                // inzwischen weitergeblättert: nicht zeigen, aber merken (vielleicht kommt man zurück)
                if (_extraZeilen.Count == 0 && GemerkteWoche(montag) == null) WocheMerken(e);
                return;
            }
            ZeigeWoche(tag, zumTag, vorab: (e, stand));
        }
        catch (Exception f)
        {
            // 1.592: Netz weg: still die Offline-Kopie zeigen (ZeigeWoche liest sie, solange Verbindungslage.Weg)
            if (Verbindungslage.Melden(f) && nummer == _ladeNummer && _db == db && OfflineDb() != null)
            {
                Fehlerprotokoll.Schreiben("Woche laden (Netz weg)", f);
                Mouse.OverrideCursor = null;
                ZeigeWoche(tag, zumTag);
                return;
            }
            if (nummer == _ladeNummer) Statuszeile.Text = "Die Woche konnte nicht geladen werden: " + Fehlerprotokoll.VerstaendlichKurz(f);
        }
        finally
        {
            if (nummer == _ladeNummer) Mouse.OverrideCursor = null;
        }
    }

    // -----------------------------------------------------------------
    //  1.246: Nachbarwochen vorab laden
    // -----------------------------------------------------------------
    //  Wunsch 02.12.2026 (Netzlaufwerk): eine neue KW dauert 3–4 s, eine
    //  schon gezeigte ist fast sofort da. Darum lädt der Planer, sobald eine
    //  Woche zu sehen ist, die nächste und die vorige im Hintergrund und merkt
    //  sie sich. Blättert man weiter, erscheint sie sofort (und wird wie jede
    //  gemerkte Woche noch kurz aufgefrischt, das kostet fast nichts).
    //  Nur im vorderen Fenster, nur ohne offene Zusatzzeilen.
    //  VBA-Vergleich: wie ein Makro, das beim Öffnen von KW 48 schon heimlich
    //  KW 47 und KW 49 in versteckte Blätter kopiert.
    // -----------------------------------------------------------------
    private int _vorladenNummer;

    private async void NachbarnVorladen(DateOnly montag)
    {
        if (_db == null || !IsActive || _extraZeilen.Count > 0 || Verbindungslage.Weg) return;
        int nummer = ++_vorladenNummer;
        var db = _db;
        var sicht = UrlaubSichtJetzt;
        var farben = EigeneFarben;
        string schluessel = SpeicherSchluessel();
        foreach (var nachbar in new[] { montag.AddDays(7), montag.AddDays(-7) })
        {
            if (GemerkteWoche(nachbar) != null) continue;
            WochenplanErgebnis e;
            try
            {
                using var messung = Leistungsprotokoll.Messen($"Woche {Datumshilfe.Anzeige(nachbar)} vorladen");
                // 1.250: jetzt doch in EINEM Lesevorgang. Das Protokoll vom Netzlaufwerk zeigte: ohne ihn holt
                // jede der rund 25 Abfragen ihre eigene Sperre, das Vorladen dauerte 8–21 s und bremste
                // dabei alle anderen. Mit Lesevorgang ist es in unter 1 s vorbei; ein Speichern wartet
                // höchstens so lange.
                e = await Task.Run(() => Wochenplan.Laden(db, nachbar, null, sicht, farben));
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return; }   // dann eben beim Blättern
            // Inzwischen weitergeblättert, anderer Benutzer oder andere Datenbank: nicht mehr gebraucht
            if (nummer != _vorladenNummer || _db != db || schluessel != SpeicherSchluessel()) return;
            if (GemerkteWoche(nachbar) == null) WocheMerken(e);
        }
    }
}
