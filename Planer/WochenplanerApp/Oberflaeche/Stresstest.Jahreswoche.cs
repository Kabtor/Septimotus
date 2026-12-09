// =====================================================================
//  Stresstest.Jahreswoche.cs – NUR ZUM TESTEN (1.464, Wunsch 06.12.2026)
// =====================================================================
//  Dritter Modus im Stresstest: "7 Steuerer, Woche in einem Jahr".
//  Vierter Modus (1.473): "7 Steuerer mit Wochenwechsel" = derselbe Test,
//  aber statt jedes zweiten "Woche lesen" blättert ein Steuerer in eine
//  echte Woche um heute (nur lesen) und wieder zurück, und etwa jede
//  100. Aktion ist eine große Serie Mo–Fr für alle Mitarbeiter.
//
//  * Arbeitet in der Woche (Mo–So), die ein Jahr nach heute liegt.
//    Die Woche muss am Anfang LEER sein, sonst startet der Test nicht.
//  * 7 Steuerer arbeiten gleichzeitig, jeder mit EIGENER Datenbank-
//    verbindung: neue Einträge, ändern, verschieben (anderer Tag/andere
//    Person), löschen, Woche lesen, Serie anlegen, Serie verschieben
//    (andere Wochentage, manchmal andere Person), Serie entfernen.
//    Alle greifen auf dieselben Einträge zu, also gibt es echte Konflikte;
//    die werden wie "Meine Eingabe speichern" überschrieben.
//  * Fehlerüberwachung:
//      - jeder Fehler kommt mit Uhrzeit, Steuerer und Aktion in die Fehlerliste,
//      - nach "neu" und "Serie neu" wird nachgelesen, ob alles angekommen ist,
//      - am Ende wird jeder Eintrag mit dem verglichen, was zuletzt
//        erfolgreich gespeichert wurde (nichts verloren, nichts vertauscht,
//        Gelöschtes bleibt weg),
//      - neue Einträge in fehler.log während des Tests werden aufgelistet.
//  * Stopp: Prüfung, dann wird die ganze Woche wieder geleert (alle Test-
//    einträge und die Serien-Vorlagen). Fremde Einträge, die jemand
//    während des Tests dort eingetragen hat, bleiben stehen und werden
//    gemeldet. Danach kommt ein Bericht (Statistik + Fehlerliste),
//    der auch als Datei im Ordner von fehler.log liegt.
//
//  VBA-Vergleich: 7 Makros, die gleichzeitig in dieselbe Tabelle schreiben,
//  und am Ende ein Prüfmakro, das jede Zeile mit seiner Liste vergleicht.
// =====================================================================
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class Stresstest
{
    private const int Steuerer = 7;
    private bool JahrModus => _modus.SelectedIndex is 2 or 3;
    /// <summary>1.473: vierter Modus = wie der dritte, aber die Steuerer blättern zwischendurch (Woche wechseln).</summary>
    private bool WechselModus => _modus.SelectedIndex == 3;
    private bool _jMitWechsel;
    private string JTitel => _jMitWechsel ? "7 Steuerer mit Wochenwechsel" : "7 Steuerer, Woche in einem Jahr";
    private DateOnly _jahrVon, _jahrBis;
    private bool _jahrLaeuft;

    /// <summary>Was zuletzt erfolgreich gespeichert wurde: Id -> (Version, Stand). Die höchste Version gewinnt.</summary>
    private readonly Dictionary<int, (long Version, Dictionary<string, object?> Stand)> _jErwartet = new();
    /// <summary>Vom Test gelöschte Einträge (dürfen nicht wieder auftauchen).</summary>
    private readonly HashSet<int> _jGeloescht = new();
    /// <summary>Vom Test angelegte Serien (Vorlagen werden am Ende gelöscht).</summary>
    private readonly List<int> _jSerien = new();
    /// <summary>Fehlerliste: Uhrzeit, Steuerer, Aktion, Text.</summary>
    private readonly List<string> _jFehlerListe = new();
    /// <summary>Hinweise, die keine Fehler sind (Eintrag war schon weg usw.), gezählt.</summary>
    private readonly Dictionary<string, int> _jHinweise = new();
    private readonly int[] _jJeSteuerer = new int[Steuerer + 1];
    private int _jPruefFehler;
    /// <summary>
    /// 1.467 (Anwender 07.12.2026): Einträge, die vor dem Start schon in der Woche standen ("Trotzdem starten").
    /// Der Test fasst sie nie an: nicht ändern, nicht verschieben, nicht löschen, auch nicht beim Leeren am Ende.
    /// </summary>
    private readonly HashSet<int> _jVorher = new();
    /// <summary>1.469: Stand des Deadlock-Zählers beim Start (Bericht: wie oft automatisch wiederholt).</summary>
    private int _jDeadlockStart;
    private long _jFehlerLogStart;
    private DateTime _jStart;

    /// <summary>Felder, die am Ende verglichen werden.</summary>
    private static readonly string[] PruefFelder = { "datum", "mitarbeiter_id", "taetigkeit", "ort", "hinweis", "zeit" };

    private void JahrVorbereiten()
    {
        _jahrVon = Datumshilfe.Montag(DateOnly.FromDateTime(DateTime.Today).AddYears(1));
        _jahrBis = _jahrVon.AddDays(6);
        _modus.Items.Add(JahrText());
        _modus.Items.Add(WechselText());
    }

    private string JahrText() => $"7 Steuerer, Woche in einem Jahr ({Datumshilfe.Anzeige(_jahrVon)} bis {Datumshilfe.Anzeige(_jahrBis)})";

    private string WechselText() => $"7 Steuerer mit Wochenwechsel ({Datumshilfe.Anzeige(_jahrVon)} bis {Datumshilfe.Anzeige(_jahrBis)})";

    /// <summary>1.467: Woche für den Test umstellen (auch der Text in der Auswahl).</summary>
    private void JahrWocheSetzen(DateOnly montag)
    {
        _jahrVon = montag;
        _jahrBis = montag.AddDays(6);
        int stelle = _modus.SelectedIndex;
        double tempo = _tempo.Value;   // Auswahl neu setzen stellt sonst das Tempo zurück
        _modus.Items[2] = JahrText();
        _modus.Items[3] = WechselText();
        _modus.SelectedIndex = stelle;
        _tempo.Value = tempo;
        TempoAnzeigen();
    }

    // =================================================================
    //  Start und Stopp
    // =================================================================

    private async void JahrStarten()
    {
        var db = new PlanerDatenbank(_einstellungen);
        List<StresstestEintrag> schon;
        List<int> mitarbeiter;
        try
        {
            (schon, mitarbeiter) = await Task.Run(() => (db.StresstestEintraege(_jahrVon, _jahrBis),
                                                         db.LadeAktiveMitarbeiterWahl().Select(m => m.Id).ToList()));
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Datenbank ist nicht erreichbar:\n" + Fehlerprotokoll.Verstaendlich(fehler), "Stresstest");
            return;
        }
        // 1.467 (Anwender 07.12.2026): Stehen schon Einträge in der Woche, nicht einfach abbrechen, sondern
        // wählen lassen: nächste leere Woche suchen oder trotzdem starten (vorhandene Einträge bleiben unberührt).
        // VBA-Vergleich: MsgBox mit drei Knöpfen statt nur "OK".
        var vorher = new HashSet<int>();
        if (schon.Count > 0)
        {
            var wahl = Meldung.Show(null,
                $"In der Woche {Datumshilfe.Anzeige(_jahrVon)} bis {Datumshilfe.Anzeige(_jahrBis)} stehen schon {schon.Count} Einträge.\n\n" +
                "Nächste freie Woche: Der Test sucht die nächste Woche ohne Einträge (bis ein Jahr weiter).\n" +
                "Trotzdem starten: Der Test arbeitet in dieser Woche. Die vorhandenen Einträge fasst er nicht an " +
                "und löscht am Ende nur seine eigenen.\n\n" +
                "Reste eines früheren Tests löscht der Knopf „Reste aufräumen“.",
                "Stresstest", MessageBoxButton.YesNoCancel, MessageBoxImage.Question,
                new[] { "Nächste freie Woche", "Trotzdem starten", "Abbrechen" });
            if (wahl == MessageBoxResult.Cancel || wahl == MessageBoxResult.None) return;
            if (wahl == MessageBoxResult.Yes)
            {
                DateOnly? frei;
                try
                {
                    var start = _jahrVon;
                    frei = await Task.Run(() =>
                    {
                        for (int w = 1; w <= 52; w++)
                        {
                            var montag = start.AddDays(7 * w);
                            if (db.StresstestEintraege(montag, montag.AddDays(6)).Count == 0) return (DateOnly?)montag;
                        }
                        return null;
                    });
                }
                catch (Exception fehler)
                {
                    Meldung.Show("Die Datenbank ist nicht erreichbar:\n" + Fehlerprotokoll.Verstaendlich(fehler), "Stresstest");
                    return;
                }
                if (frei is not DateOnly gefunden)
                {
                    Meldung.Show("Im ganzen Jahr danach gibt es keine leere Woche. Bitte „Trotzdem starten“ nehmen.", "Stresstest");
                    return;
                }
                JahrWocheSetzen(gefunden);
            }
            else vorher = schon.Select(e => e.Id).ToHashSet();
        }
        if (mitarbeiter.Count < 2) { Meldung.Show("Für den Test braucht es mindestens zwei aktive Mitarbeiter.", "Stresstest"); return; }

        lock (_sperre)
        {
            _proben.Clear(); _dateiProben.Clear(); _zeiten.Clear(); _fehlerArten.Clear(); _fehlerZeiten.Clear(); _deadlockZeiten.Clear();
            _konflikte = _fehler = _zurueck = 0;
            _jErwartet.Clear(); _jGeloescht.Clear(); _jSerien.Clear(); _jFehlerListe.Clear(); _jHinweise.Clear();
            Array.Clear(_jJeSteuerer);
            _jPruefFehler = 0;
            _jVorher.Clear();
            _jVorher.UnionWith(vorher);
        }
        try { _jFehlerLogStart = File.Exists(Fehlerprotokoll.Datei) ? new FileInfo(Fehlerprotokoll.Datei).Length : 0; }
        catch { _jFehlerLogStart = 0; }
        _jStart = DateTime.Now;
        _jDeadlockStart = PlanerDatenbank.DeadlockWiederholt;
        _sim = null;
        (_von, _bis) = (_jahrVon, _jahrBis);
        _modus.IsEnabled = _person.IsEnabled = false;
        _start.IsEnabled = false;
        _stop.IsEnabled = _pause.IsEnabled = true;
        _pausiert = false;
        _jahrLaeuft = true;
        _jMitWechsel = WechselModus;   // im Fenster-Thread lesen, die Steuerer laufen im Hintergrund
        _abbruch = new CancellationTokenSource();
        var token = _abbruch.Token;
        _laufzeit.Restart();
        lock (Laufende) Laufende.Add(this);
        Schreiben("START", 0, $"{Environment.MachineName}, 7 Steuerer, {Datumshilfe.Anzeige(_jahrVon)}-{Datumshilfe.Anzeige(_jahrBis)}, " +
                              $"{_tempo.Value:0}/min je Steuerer");
        _status.Text = "Läuft: 7 Steuerer …";
        // Jeder Steuerer mit eigener Verbindung und eigenem Zufall (Random ist nicht für mehrere Threads gedacht)
        var laeufe = Enumerable.Range(1, Steuerer).Select(n =>
        {
            var eigeneDb = new PlanerDatenbank(_einstellungen);
            var zufall = new Random(Environment.TickCount ^ (n * 7919));
            return Task.Run(() => JahrSteuerer(n, eigeneDb, mitarbeiter, zufall, token));
        }).ToArray();
        _lauf = Task.WhenAll(laeufe);
    }

    private async Task JahrStoppen()
    {
        _stop.IsEnabled = _pause.IsEnabled = false;
        _pausiert = false;
        _pause.Content = "⏸ Pause";
        _status.Text = "Stoppe, prüfe alle Einträge und leere die Woche …";
        _abbruch?.Cancel();
        if (_lauf != null) { try { await _lauf; } catch { /* Abbruch */ } }
        _lauf = null;
        _laufzeit.Stop();
        lock (Laufende) Laufende.Remove(this);
        var db = new PlanerDatenbank(_einstellungen);
        string bericht;
        // 1.468: Tempo hier im Fenster-Thread lesen. Der Regler gehört dem Fenster; im Hintergrund
        // gelesen gab es "Der aufrufende Thread kann nicht auf dieses Objekt zugreifen".
        double tempo = _tempo.Value;
        try { bericht = await Task.Run(() => JahrPruefenUndLeeren(db, tempo)); }
        catch (Exception fehler)
        {
            FehlerZaehlen(fehler);
            bericht = "Prüfen/Leeren ist abgebrochen: " + fehler.Message + "\nBitte „Reste aufräumen“ drücken.";
        }
        _jahrLaeuft = false;
        _start.IsEnabled = true;
        _modus.IsEnabled = _person.IsEnabled = true;
        WerteAnzeigen();

        // Bericht als Datei (bleibt auch nach dem Schließen)
        string datei = Path.Combine(Fehlerprotokoll.Ordner, $"stresstest_bericht_{DateTime.Now:yyyy-MM-dd_HH-mm}.txt");
        try { Directory.CreateDirectory(Fehlerprotokoll.Ordner); File.WriteAllText(datei, bericht); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); datei = ""; }
        int fehlerGesamt;
        lock (_sperre) fehlerGesamt = _fehler + _jPruefFehler;
        _status.Text = fehlerGesamt == 0 ? "Fertig: keine Fehler, Woche geleert." : $"Fertig: {fehlerGesamt} Fehler, siehe Bericht.";
        Schreiben("STOPP", 0, _status.Text);
        if (_schliessenNachStopp) return;

        BerichtZeigen(bericht, datei);
        if (_proben.Count > 0)
        {
            StresstestAuswertung.Daten daten;
            lock (_sperre)
                daten = new StresstestAuswertung.Daten(Title + " – " + JTitel, Environment.MachineName,
                    _laufzeit.Elapsed, _tempo.Value * Steuerer, false,
                    _proben.ToList(), _dateiProben.ToList(), new Dictionary<string, int>(_fehlerArten), 0);
            new StresstestAuswertung(daten).Show();
        }
    }

    // =================================================================
    //  Ein Steuerer (läuft im Hintergrund, 7-mal gleichzeitig)
    // =================================================================

    private void JahrSteuerer(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall, CancellationToken token)
    {
        while (!token.IsCancellationRequested)
        {
            if (_pausiert) { try { Task.Delay(300, token).Wait(); } catch { /* abgebrochen */ } continue; }
            if (n == 1) Nebenbei(db);   // Ping und Dateigröße nur einmal messen
            var aktionsUhr = Stopwatch.StartNew();
            double wurf = zufall.NextDouble();
            string aktion = wurf switch
            {
                < 0.28 => "neu",
                < 0.50 => "ändern",
                < 0.65 => "verschieben",
                < 0.71 => "löschen",
                < 0.76 => "Woche lesen",
                < 0.83 => _jMitWechsel ? "Woche wechseln" : "Woche lesen",   // alter Modus wie bisher
                < 0.91 => "Serie neu",
                < 0.97 => "Serie verschieben",
                >= 0.99 when _jMitWechsel => "Serie alle",   // 1.473: ab und an eine große Serie für alle
                _ => "Serie entfernen",
            };
            try
            {
                switch (aktion)
                {
                    case "neu": JNeu(n, db, mitarbeiter, zufall); break;
                    case "ändern": JAendern(n, db, zufall); break;
                    case "verschieben": JVerschieben(n, db, mitarbeiter, zufall); break;
                    case "löschen": JLoeschen(n, db, zufall); break;
                    case "Woche lesen": JWocheLesen(db, zufall); break;
                    case "Woche wechseln": JWocheWechseln(db, zufall); break;
                    case "Serie neu": JSerieNeu(n, db, mitarbeiter, zufall); break;
                    case "Serie verschieben": JSerieVerschieben(n, db, mitarbeiter, zufall); break;
                    case "Serie alle": JSerieAlle(n, db, mitarbeiter, zufall); break;
                    default: JSerieEntfernen(db, zufall); break;
                }
                lock (_sperre) _jJeSteuerer[n]++;
            }
            catch (Exception fehler)
            {
                FehlerZaehlen(fehler);
                JFehler(n, aktion, fehler.Message);
            }
            double proMinute = Dispatcher.Invoke(() => _tempo.Value);
            int pause = Math.Max(0, (int)(60000 / proMinute * (0.5 + zufall.NextDouble()) - aktionsUhr.ElapsedMilliseconds));
            try { Task.Delay(pause, token).Wait(); } catch { /* abgebrochen */ }
        }
    }

    private DateOnly JTag(Random zufall) => _jahrVon.AddDays(zufall.Next(7));
    private static int JPerson(List<int> mitarbeiter, Random zufall) => mitarbeiter[zufall.Next(mitarbeiter.Count)];

    /// <summary>Irgendeinen Personen-Eintrag der Woche wählen (wie ein Steuerer, der in eine Zeile klickt).</summary>
    private int? JEintragWaehlen(PlanerDatenbank db, Random zufall, bool nurOhneSerie = false)
    {
        var uhr = Stopwatch.StartNew();
        HashSet<int> vorher;
        lock (_sperre) vorher = _jVorher;   // wird während des Laufs nicht geändert
        var alle = db.StresstestEintraege(_jahrVon, _jahrBis)
                     .Where(e => e.MitarbeiterId != null && (!nurOhneSerie || e.SerienId == null) && !vorher.Contains(e.Id)).ToList();
        Messen("ids lesen", uhr.Elapsed.TotalMilliseconds, "", false);
        return alle.Count == 0 ? null : alle[zufall.Next(alle.Count)].Id;
    }

    private void JNeu(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall)
    {
        var tag = JTag(zufall);
        string text = $"Stresstest S{n} #{Interlocked.Increment(ref _nummer)}";
        int von = 6 + zufall.Next(9);
        var uhr = Stopwatch.StartNew();
        var e = db.Handeln(_ich, h => h.Neu(tag, JPerson(mitarbeiter, zufall), null, ("taetigkeit", text),
                                            ("ort", Orte[zufall.Next(Orte.Length)]), ("zeit", $"{von:00}:00 - {von + 2:00}:00")));
        SperreMessen(db);
        Messen("neu", uhr, $"S{n} {Datumshilfe.Anzeige(tag)} {e.Ergebnis}");
        if (!e.Gespeichert || e.NeueId is not int id) { JFehler(n, "neu", "nicht gespeichert: " + e.Ergebnis); return; }
        OffenAendern(id, true);
        JMerken(e, neu: true);
        // Prüfung: ist er wirklich da und steht das Richtige drin?
        var jetzt = db.Sichern(id);
        if (jetzt == null) JPruefung(n, "neu", $"#{id} ist direkt nach dem Speichern nicht da");
        else if (!Gleich(jetzt.Einsatz.GetValueOrDefault("taetigkeit"), text) && !JAndererWarSchneller(id, jetzt))
            JPruefung(n, "neu", $"#{id} hat Tätigkeit „{jetzt.Einsatz.GetValueOrDefault("taetigkeit")}“ statt „{text}“");
    }

    private void JAendern(int n, PlanerDatenbank db, Random zufall)
    {
        if (JEintragWaehlen(db, zufall) is not int id) { JNeuWeilLeer(); return; }
        (string Spalte, object? Wert) wert = zufall.Next(3) switch
        {
            0 => ("hinweis", $"S{n} {DateTime.Now:HH:mm:ss.fff}"),
            1 => ("ort", Orte[zufall.Next(Orte.Length)]),
            _ => ("zeit", $"{6 + zufall.Next(9):00}:30 - 16:00"),
        };
        JHandeln(n, "ändern", db, id, (h, version) => h.Aendern(id, version, wert));
    }

    private void JVerschieben(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall)
    {
        if (JEintragWaehlen(db, zufall) is not int id) { JNeuWeilLeer(); return; }
        var tag = JTag(zufall);
        int person = JPerson(mitarbeiter, zufall);
        JHandeln(n, "verschieben", db, id, (h, version) => h.Verschieben(id, version, tag, person, null));
    }

    private void JLoeschen(int n, PlanerDatenbank db, Random zufall)
    {
        if (JEintragWaehlen(db, zufall) is not int id) { JNeuWeilLeer(); return; }
        if (JHandeln(n, "löschen", db, id, (h, version) => h.Loeschen(id, version)))
            OffenAendern(id, false);
    }

    private void JNeuWeilLeer() { lock (_sperre) _jHinweise["Woche noch leer"] = _jHinweise.GetValueOrDefault("Woche noch leer") + 1; }

    /// <summary>
    /// Eine Handlung mit dem Stand von eben; hat ein anderer Steuerer dazwischen gespeichert (Konflikt),
    /// Stand neu lesen und noch einmal (wie "Meine Eingabe speichern"). true = gespeichert.
    /// </summary>
    private bool JHandeln(int n, string art, PlanerDatenbank db, int id, Action<PlanerDatenbank.Handlung, long?> arbeit)
    {
        var uhr = Stopwatch.StartNew();
        for (int versuch = 0; versuch < 3; versuch++)
        {
            var vorher = db.Sichern(id);
            if (vorher == null) { JHinweis("Eintrag schon weg (anderer Steuerer)"); Messen(art, uhr, $"S{n} #{id} schon weg"); return false; }
            long? version = PlanerDatenbank.VersionVon(vorher);
            var e = db.Handeln(_ich, h => arbeit(h, version));
            SperreMessen(db);
            if (e.Gespeichert)
            {
                JMerken(e, neu: false);
                Messen(art, uhr, $"S{n} #{id}" + (versuch > 0 ? " nach Konflikt überschrieben" : ""));
                return true;
            }
            if (e.Ergebnis == Speicherergebnis.Veraltet)
            {
                lock (_sperre) { _konflikte++; _fehlerArten["Konflikt"] = _fehlerArten.GetValueOrDefault("Konflikt") + 1; }
                continue;
            }
            if (e.Ergebnis == Speicherergebnis.Fehlt) { JHinweis("Eintrag schon weg (anderer Steuerer)"); Messen(art, uhr, $"S{n} #{id} schon weg"); return false; }
            JFehler(n, art, $"#{id} nicht gespeichert: {e.Ergebnis}");
            return false;
        }
        JHinweis("3 Konflikte hintereinander, aufgegeben");
        Messen(art, uhr, $"S{n} #{id} 3 Konflikte");
        return false;
    }

    private void JWocheLesen(PlanerDatenbank db, Random zufall)
    {
        var tag = JTag(zufall);
        var uhr = Stopwatch.StartNew();
        var woche = Wochenplan.Laden(db, tag);
        Messen("Woche lesen", uhr, $"{woche.Zeilen.Count} Zeilen");
    }

    /// <summary>
    /// 1.473 (Anwender 07.12.2026): Wie ein Steuerer, der zwischendurch blättert. Lädt eine echte Woche
    /// um heute (bis 8 Wochen vor oder zurück, mit echten Einträgen, nur lesen) und dann wieder die
    /// Testwoche. So sieht man, wie lange das Laden dauert, während die anderen schreiben.
    /// VBA-Vergleich: wie ein Blattwechsel mitten im Makrolauf der Kollegen.
    /// </summary>
    private void JWocheWechseln(PlanerDatenbank db, Random zufall)
    {
        var tag = DateOnly.FromDateTime(DateTime.Today).AddDays(7 * (zufall.Next(17) - 8));
        var uhr = Stopwatch.StartNew();
        var woche = Wochenplan.Laden(db, tag);
        Messen("Woche wechseln", uhr, $"KW um {Datumshilfe.Anzeige(tag)}, {woche.Zeilen.Count} Zeilen");
        uhr.Restart();
        var zurueck = Wochenplan.Laden(db, JTag(zufall));
        Messen("Woche zurück", uhr, $"{zurueck.Zeilen.Count} Zeilen");
    }

    private static bool[] JWochentage(Random zufall)
    {
        var wt = new bool[7];
        int anzahl = 2 + zufall.Next(3);
        while (wt.Count(x => x) < anzahl) wt[zufall.Next(5)] = true;   // Mo–Fr
        return wt;
    }

    private void JSerieNeu(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall)
    {
        var regel = new SerienRegel("woechentlich", _jahrVon, _jahrBis, 1, JWochentage(zufall));
        var tage = Serienmuster.Tage(regel, null, out _);
        if (tage.Count == 0) return;
        string text = $"Stresstest S{n} Serie #{Interlocked.Increment(ref _nummer)}";
        var uhr = Stopwatch.StartNew();
        var r = db.SerieAnlegen(regel, tage, JPerson(mitarbeiter, zufall), null, _ich,
                                ("taetigkeit", text), ("ort", Orte[zufall.Next(Orte.Length)]));
        Messen("Serie neu", uhr, $"S{n} Serie {r.SerienId}, {r.EinsatzIds.Count} Termine");
        lock (_sperre) _jSerien.Add(r.SerienId);
        JNeueSichern(db, r.EinsatzIds);
        // Prüfung: so viele Termine wie Tage?
        if (r.EinsatzIds.Count != tage.Count)
            JPruefung(n, "Serie neu", $"Serie {r.SerienId}: {r.EinsatzIds.Count} Termine statt {tage.Count}");
    }

    /// <summary>
    /// 1.473 (Anwender 07.12.2026, nur im Modus mit Wochenwechsel): eine große Serie für ALLE Mitarbeiter,
    /// Mo–Fr in der Testwoche (z. B. eine Schulung für alle). Wie im Planer je Person eine Serie,
    /// gemessen wird die ganze Aktion. VBA-Vergleich: eine Schleife über alle Zeilen der Mitarbeiterliste.
    /// </summary>
    private void JSerieAlle(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall)
    {
        var regel = new SerienRegel("woechentlich", _jahrVon, _jahrBis, 1, new[] { true, true, true, true, true, false, false });
        var tage = Serienmuster.Tage(regel, null, out _);
        if (tage.Count == 0) return;
        string text = $"Stresstest S{n} Serie für alle #{Interlocked.Increment(ref _nummer)}";
        string ort = Orte[zufall.Next(Orte.Length)];
        var uhr = Stopwatch.StartNew();
        int termine = 0;
        foreach (int person in mitarbeiter)
        {
            var r = db.SerieAnlegen(regel, tage, person, null, _ich, ("taetigkeit", text), ("ort", ort));
            lock (_sperre) _jSerien.Add(r.SerienId);
            JNeueSichern(db, r.EinsatzIds);
            termine += r.EinsatzIds.Count;
            if (r.EinsatzIds.Count != tage.Count)
                JPruefung(n, "Serie alle", $"Serie {r.SerienId}: {r.EinsatzIds.Count} Termine statt {tage.Count}");
        }
        Messen("Serie alle", uhr, $"S{n} {mitarbeiter.Count} Personen, {termine} Termine");
    }

    private void JSerieVerschieben(int n, PlanerDatenbank db, List<int> mitarbeiter, Random zufall)
    {
        int serie;
        lock (_sperre) { if (_jSerien.Count == 0) { JNeuWeilLeer(); return; } serie = _jSerien[zufall.Next(_jSerien.Count)]; }
        var vorlage = db.LadeSerienVorlage(serie);
        if (vorlage == null || vorlage.MitarbeiterId == null) return;
        var regel = vorlage.Regel with { Von = _jahrVon, Bis = _jahrBis, Wochentage = JWochentage(zufall) };
        var tage = Serienmuster.Tage(regel, null, out _);
        if (tage.Count == 0) return;
        int person = zufall.Next(2) == 0 ? vorlage.MitarbeiterId.Value : JPerson(mitarbeiter, zufall);
        var inhalt = vorlage.Inhalt.Where(w => w.Value != null).Select(w => (w.Key, w.Value)).ToArray();
        var uhr = Stopwatch.StartNew();
        SerienAenderung a;
        try { a = db.SerieAendern(serie, _jahrVon, regel, tage, person, null, _ich, inhalt); }
        catch (Exception f) when (f is ArgumentException || f.Message.Contains("gibt es nicht mehr"))
        {
            // Alle Tage schon von Hand geändert, oder ein anderer Steuerer war schneller: kein Fehler
            JHinweis("Serie verschieben ging nicht (schon geändert/weg)");
            Messen("Serie verschieben", uhr, $"S{n} Serie {serie}: {f.Message}");
            return;
        }
        Messen("Serie verschieben", uhr, $"S{n} Serie {serie} -> {a.NeuId}, {a.Neu.Count} neu, {a.Entfernt.Count} entfernt");
        lock (_sperre) _jSerien.Add(a.NeuId);
        JGeloeschtMerken(a.Entfernt);
        JNeueSichern(db, a.Neu.Select(s => Convert.ToInt32(s.Einsatz["id"])));
    }

    private void JSerieEntfernen(PlanerDatenbank db, Random zufall)
    {
        int serie;
        lock (_sperre) { if (_jSerien.Count == 0) { JNeuWeilLeer(); return; } serie = _jSerien[zufall.Next(_jSerien.Count)]; }
        bool auchGeaenderte = zufall.Next(2) == 0;
        var uhr = Stopwatch.StartNew();
        var weg = db.SerieEntfernen(serie, null, auchGeaenderte);
        Messen("Serie entfernen", uhr, $"Serie {serie}: {weg.Count} Termine" + (auchGeaenderte ? " (auch geänderte)" : ""));
        JGeloeschtMerken(weg);
    }

    // =================================================================
    //  Fehlerüberwachung: was zuletzt gespeichert wurde
    // =================================================================

    /// <summary>
    /// Nach einer Handlung: der Stand NACH dem Speichern steht in den Rückgängig-Schritten ("Erwartet").
    /// null = gelöscht. Gemerkt wird je Eintrag der Stand mit der höchsten Version.
    /// </summary>
    private void JMerken(Handlungsergebnis e, bool neu)
    {
        lock (_sperre)
            foreach (var schritt in e.Rueckgaengig)
            {
                if (schritt.Erwartet == null) { _jGeloescht.Add(schritt.Id); _jErwartet.Remove(schritt.Id); continue; }
                if (neu) _jGeloescht.Remove(schritt.Id);   // SQLite kann eine gelöschte Nummer neu vergeben
                else if (_jGeloescht.Contains(schritt.Id)) continue;
                long v = PlanerDatenbank.VersionVon(schritt.Erwartet) ?? 0;
                if (!_jErwartet.TryGetValue(schritt.Id, out var alt) || alt.Version < v)
                    _jErwartet[schritt.Id] = (v, schritt.Erwartet.Einsatz);
            }
    }

    /// <summary>Neue Serientermine: Stand nachlesen und merken (Serien laufen nicht über Handeln).</summary>
    private void JNeueSichern(PlanerDatenbank db, IEnumerable<int> ids)
    {
        foreach (int id in ids)
        {
            OffenAendern(id, true);
            var s = db.Sichern(id);
            lock (_sperre)
            {
                _jGeloescht.Remove(id);
                if (s == null) continue;   // schon wieder weg (anderer Steuerer)
                long v = PlanerDatenbank.VersionVon(s) ?? 0;
                if (!_jErwartet.TryGetValue(id, out var alt) || alt.Version < v) _jErwartet[id] = (v, s.Einsatz);
            }
        }
    }

    private void JGeloeschtMerken(IEnumerable<EinsatzSicherung> weg)
    {
        foreach (var s in weg)
        {
            int id = Convert.ToInt32(s.Einsatz["id"]);
            lock (_sperre) { _jGeloescht.Add(id); _jErwartet.Remove(id); }
            OffenAendern(id, false);
        }
    }

    /// <summary>Ist die Version in der Datenbank schon höher als gemerkt? Dann hat ein anderer Steuerer danach gespeichert.</summary>
    private bool JAndererWarSchneller(int id, EinsatzSicherung jetzt)
    {
        lock (_sperre)
            return _jErwartet.TryGetValue(id, out var m) && (PlanerDatenbank.VersionVon(jetzt) ?? 0) > m.Version;
    }

    private static bool Gleich(object? a, object? b) =>
        string.Equals(Convert.ToString(a, System.Globalization.CultureInfo.InvariantCulture) ?? "",
                      Convert.ToString(b, System.Globalization.CultureInfo.InvariantCulture) ?? "", StringComparison.Ordinal);

    private void JHinweis(string text) { lock (_sperre) _jHinweise[text] = _jHinweise.GetValueOrDefault(text) + 1; }

    private void JFehler(int n, string aktion, string text)
    {
        lock (_sperre) _jFehlerListe.Add($"{DateTime.Now:HH:mm:ss}  S{n}  {aktion,-17} {text}");
    }

    private void JPruefung(int n, string aktion, string text)
    {
        lock (_sperre) { _jPruefFehler++; _jFehlerListe.Add($"{DateTime.Now:HH:mm:ss}  {(n > 0 ? "S" + n : "  ")}  PRÜFUNG {aktion}: {text}"); }
        Schreiben("PRÜFUNG", 0, $"{aktion}: {text}");
    }

    // =================================================================
    //  Am Ende: prüfen, Woche leeren, Bericht
    // =================================================================

    private string JahrPruefenUndLeeren(PlanerDatenbank db, double tempo)
    {
        // 1. Jeder gemerkte Eintrag: steht noch genau das drin, was zuletzt gespeichert wurde?
        Dictionary<int, (long Version, Dictionary<string, object?> Stand)> erwartet;
        HashSet<int> geloescht;
        lock (_sperre) { erwartet = new(_jErwartet); geloescht = new(_jGeloescht); }
        int geprueft = 0;
        // 1.474: alle auf einmal lesen statt jeden einzeln (Aufräumen dauerte sonst Minuten)
        var gelesen = db.StresstestSichernViele(erwartet.Keys.Concat(geloescht).Distinct().ToList())
                        .ToDictionary(x => Convert.ToInt32(x.Einsatz["id"]));
        foreach (var (id, (_, stand)) in erwartet)
        {
            var jetzt = gelesen.GetValueOrDefault(id);
            geprueft++;
            if (jetzt == null) { JPruefung(0, "Ende", $"#{id} ist verschwunden (zuletzt gespeichert: „{stand.GetValueOrDefault("taetigkeit")}“)"); continue; }
            var anders = PruefFelder.Where(f => !Gleich(Normal(f, jetzt.Einsatz.GetValueOrDefault(f)), Normal(f, stand.GetValueOrDefault(f)))).ToList();
            if (anders.Count > 0)
                JPruefung(0, "Ende", $"#{id} weicht ab: " + string.Join(", ", anders.Select(f =>
                    $"{f} = „{jetzt.Einsatz.GetValueOrDefault(f)}“ statt „{stand.GetValueOrDefault(f)}“")));
        }
        // 2. Gelöschtes muss weg bleiben
        foreach (int id in geloescht)
            if (!erwartet.ContainsKey(id) && gelesen.GetValueOrDefault(id) is { } wieder
                && (wieder.Einsatz.GetValueOrDefault("taetigkeit")?.ToString() ?? "").StartsWith("Stresstest", StringComparison.Ordinal))
                JPruefung(0, "Ende", $"#{id} war gelöscht und ist wieder da");

        // 3. Woche leeren: alle Testeinträge (Tätigkeit „Stresstest …“, Serien des Tests, gemerkte Nummern)
        List<int> serien;
        lock (_sperre) serien = _jSerien.ToList();
        var serienSet = serien.ToHashSet();
        var woche = db.StresstestEintraege(_jahrVon, _jahrBis);
        HashSet<int> vorher;
        lock (_sperre) vorher = new(_jVorher);
        // 1.467: was vor dem Start schon da war, ist nie ein Testeintrag (bleibt stehen)
        bool IstTest(StresstestEintrag e) => !vorher.Contains(e.Id) &&
            ((e.Taetigkeit ?? "").StartsWith("Stresstest", StringComparison.Ordinal)
             || (e.SerienId is int s && serienSet.Contains(s)) || erwartet.ContainsKey(e.Id));
        int geleert = 0, leerFehler = 0;
        var zuLoeschen = woche.Where(IstTest).Select(e => e.Id).ToList();
        // 1.474: alle Testeinträge auf einmal löschen (je 200 ein Befehl); nur wenn das scheitert, einzeln
        try
        {
            db.StresstestLoeschenViele(zuLoeschen);
            geleert = zuLoeschen.Count;
            OffenEntfernen(zuLoeschen);
        }
        catch (Exception gesamt)
        {
            FehlerZaehlen(gesamt);
            foreach (int id in zuLoeschen)
            {
                try { db.Loeschen(id); geleert++; OffenAendern(id, false); }
                catch (Exception f) { leerFehler++; FehlerZaehlen(f); JFehler(0, "Woche leeren", $"#{id}: {f.Message}"); }
            }
        }
        int vorlagen = 0;
        try { vorlagen = db.StresstestSerienLoeschen(serien); }
        catch (Exception gesamt)
        {
            FehlerZaehlen(gesamt);
            foreach (int s in serien)
            {
                try { if (db.StresstestSerieLoeschen(s)) vorlagen++; }
                catch (Exception f) { FehlerZaehlen(f); JFehler(0, "Serie löschen", $"Vorlage {s}: {f.Message}"); }
            }
        }
        var rest = db.StresstestEintraege(_jahrVon, _jahrBis);
        int restTest = rest.Count(IstTest), restVorher = rest.Count(e => vorher.Contains(e.Id)),
            restFremd = rest.Count - restTest - restVorher;
        int vorherWeg = vorher.Count(id => rest.All(e => e.Id != id));
        if (vorherWeg > 0) JPruefung(0, "Ende", $"{vorherWeg} Einträge, die vor dem Start in der Woche standen, sind weg oder verschoben");
        if (restTest > 0) JPruefung(0, "Woche leeren", $"{restTest} Testeinträge stehen noch in der Woche");

        // 4. Neue Einträge in fehler.log (ohne die des Stresstests selbst)
        var logEintraege = new List<string>();
        try
        {
            if (File.Exists(Fehlerprotokoll.Datei))
            {
                string ganz = File.ReadAllText(Fehlerprotokoll.Datei);
                string neu = ganz.Length >= _jFehlerLogStart ? ganz[(int)Math.Min(_jFehlerLogStart, ganz.Length)..] : ganz;
                foreach (var block in neu.Split("===== ", StringSplitOptions.RemoveEmptyEntries))
                {
                    string kopf = block.Split('\n')[0].Trim();
                    if (kopf.Contains("Stresstest")) continue;
                    // 1.477: Startmarke zählt Bytes, der Text Zeichen (Umlaute!) -> ältere Einträge rutschten mit.
                    // Darum zusätzlich nach der Uhrzeit im Kopf filtern: nur, was nach dem Start geschrieben wurde.
                    if (kopf.Length >= 19 && DateTime.TryParseExact(kopf[..19], "dd.MM.yyyy HH:mm:ss",
                            System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var zeit)
                        && zeit < _jStart.AddSeconds(-1)) continue;
                    var zeilen = block.Split('\n').Select(z => z.TrimEnd()).Where(z => z.Length > 0).Take(2);
                    logEintraege.Add(string.Join("  |  ", zeilen));
                }
            }
        }
        catch (Exception stillerFehler) { logEintraege.Add("fehler.log nicht lesbar: " + stillerFehler.Message); }

        // 5. Bericht
        var b = new StringBuilder();
        lock (_sperre)
        {
            double minuten = Math.Max(1.0 / 60, _laufzeit.Elapsed.TotalMinutes);
            int aktionen = _proben.Count(p => StresstestAuswertung.IstAktion(p.Art));
            b.AppendLine("STRESSTEST: " + JTitel);
            b.AppendLine($"Rechner {Environment.MachineName}, Version {Programmversion.Nummer}, Start {_jStart:dd.MM.yyyy HH:mm}, Laufzeit {_laufzeit.Elapsed:hh\\:mm\\:ss}");
            b.AppendLine($"Datenbank: {(_einstellungen.Datenbanktyp.Equals("sqlserver", StringComparison.OrdinalIgnoreCase) ? "SQL Server" : _einstellungen.SqliteDateiImBetrieb())}");
            b.AppendLine($"Woche {Datumshilfe.Anzeige(_jahrVon)} bis {Datumshilfe.Anzeige(_jahrBis)}, eingestellt {tempo:0} Aktionen/min je Steuerer");
            b.AppendLine();
            b.AppendLine("ERGEBNIS");
            b.AppendLine($"  Fehler (Ausnahmen):      {_fehler}" + (_fehlerArten.Count > 0 ? "   " + string.Join(", ", _fehlerArten.Where(f => f.Key != "Konflikt").Select(f => $"{f.Key} {f.Value}")) : ""));
            b.AppendLine($"  Prüffehler (Daten):      {_jPruefFehler}");
            b.AppendLine($"  fehler.log, neu:         {logEintraege.Count}");
            b.AppendLine($"  Konflikte (überschrieben): {_konflikte}");
            b.AppendLine($"  Deadlocks, wiederholt:   {PlanerDatenbank.DeadlockWiederholt - _jDeadlockStart} (automatisch neu versucht, kein Fehler)");
            b.AppendLine($"  Am Ende geprüft:         {geprueft} Einträge");
            b.AppendLine($"  Woche geleert:           {geleert} Einträge gelöscht, {vorlagen} Serien-Vorlagen gelöscht" +
                         (leerFehler > 0 ? $", {leerFehler} ließen sich nicht löschen" : ""));
            if (vorher.Count > 0) b.AppendLine($"  Vorher schon da:         {vorher.Count} Einträge, nicht angefasst ({restVorher} stehen noch in der Woche)");
            if (restFremd > 0) b.AppendLine($"  ACHTUNG: {restFremd} fremde Einträge (nicht vom Test) stehen in der Woche und wurden NICHT gelöscht.");
            b.AppendLine();
            b.AppendLine("STATISTIK");
            b.AppendLine($"  Aktionen gesamt {aktionen}, Durchsatz {aktionen / minuten:0.0}/min (alle 7 zusammen)");
            b.AppendLine("  je Steuerer: " + string.Join(", ", Enumerable.Range(1, Steuerer).Select(i => $"S{i} {_jJeSteuerer[i]}")));
            b.AppendLine($"  {"Aktion",-18} {"Anzahl",7} {"Mittel",9} {"95 %",9} {"Max",9}");
            foreach (var (art, liste) in _zeiten.OrderBy(z => z.Key))
            {
                var sortiert = liste.OrderBy(x => x).ToList();
                double p95 = sortiert[Math.Min(sortiert.Count - 1, (int)(sortiert.Count * 0.95))];
                b.AppendLine($"  {art,-18} {liste.Count,7} {liste.Average(),6:0} ms {p95,6:0} ms {sortiert[^1],6:0} ms");
            }
            if (_jHinweise.Count > 0)
            {
                b.AppendLine();
                b.AppendLine("HINWEISE (keine Fehler, kommt bei 7 gleichzeitig vor)");
                foreach (var (text, anzahl) in _jHinweise.OrderByDescending(h => h.Value)) b.AppendLine($"  {anzahl,5}×  {text}");
            }
            b.AppendLine();
            b.AppendLine("FEHLERLISTE" + (_jFehlerListe.Count == 0 ? ": keine" : $" ({_jFehlerListe.Count})"));
            foreach (var z in _jFehlerListe.Take(500)) b.AppendLine("  " + z);
            if (_jFehlerListe.Count > 500) b.AppendLine($"  … und {_jFehlerListe.Count - 500} weitere (siehe stresstest.log)");
        }
        b.AppendLine();
        b.AppendLine("NEU IN FEHLER.LOG" + (logEintraege.Count == 0 ? ": nichts" : $" ({logEintraege.Count})"));
        foreach (var z in logEintraege.Take(100)) b.AppendLine("  " + z);
        return b.ToString();
    }

    /// <summary>Werte vergleichbar machen (Datum: SQL Server liefert DateTime, SQLite Text).</summary>
    private static object? Normal(string feld, object? wert) =>
        wert == null || wert is DBNull ? null
        : feld == "datum" ? Datumshilfe.FuerDatenbank(Datumshilfe.AusDatenbank(wert))
        : feld.EndsWith("_id") ? Convert.ToInt64(wert)
        : wert;

    /// <summary>Bericht in einem eigenen Fenster (zum Lesen und Kopieren).</summary>
    private void BerichtZeigen(string bericht, string datei)
    {
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var fenster = new Window
        {
            Title = "Stresstest – Bericht", Width = 760, Height = 640, Owner = this,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund"),
        };
        var rand = new DockPanel { Margin = new Thickness(12) };
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 8, 0, 0) };
        DockPanel.SetDock(knoepfe, Dock.Bottom);
        var kopieren = new Button { Content = "Kopieren", Style = knopfStil, MinWidth = 100 };
        kopieren.Click += (_, _) => { try { Clipboard.SetText(bericht); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); } };
        var oeffnen = new Button { Content = "Datei öffnen", Style = knopfStil, MinWidth = 100, Margin = new Thickness(6, 0, 0, 0), IsEnabled = datei != "" };
        oeffnen.Click += (_, _) => { try { Process.Start(new ProcessStartInfo(datei) { UseShellExecute = true }); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); } };
        var zu = new Button { Content = "Schließen", Style = knopfStil, MinWidth = 100, Margin = new Thickness(6, 0, 0, 0), IsCancel = true };
        zu.Click += (_, _) => fenster.Close();
        knoepfe.Children.Add(kopieren); knoepfe.Children.Add(oeffnen); knoepfe.Children.Add(zu);
        rand.Children.Add(knoepfe);
        rand.Children.Add(new TextBox
        {
            Text = bericht, IsReadOnly = true, FontFamily = new FontFamily("Consolas"), FontSize = 12,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
        });
        fenster.Content = rand;
        fenster.Show();
    }
}
