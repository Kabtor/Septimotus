// =====================================================================
//  PlanerDatenbank.Zwischenspeicher.cs – Woche schneller laden (1.245)
// =====================================================================
//  Bisher hat der Planer bei JEDEM Laden einer Woche alles neu geholt:
//  Plangruppen, Einstellungen, Personen (7 Tage), Feiertage, Einträge,
//  Anhänger, Hervorhebungen, Bereitschaft und die Warnungen. Das sind
//  über 20 Abfragen. Lokal merkt man das nicht, über das Netz schon.
//
//  Jetzt merkt sich der Planer, was er schon geladen hat, und fragt die
//  Datenbank zuerst nur: "Hat sich seitdem etwas geändert, und wo?"
//
//  Damit niemand vergessen kann, eine Änderung zu melden, zählt die
//  DATENBANK selbst mit (Trigger = kleines Programm in der Datenbank, das
//  bei jedem INSERT/UPDATE/DELETE von selbst läuft):
//
//    * grunddaten_stand (eine Zeile): steigt bei JEDER Änderung an einer
//      Tabelle, die nicht zu den Einträgen gehört (Mitarbeiter, Fahrzeuge,
//      Org, Farben, Rollen, Urlaubsanträge ...). Neue Tabellen bekommen
//      ihren Trigger beim nächsten Start automatisch (siehe unten).
//      Geändert -> alles neu laden.
//    * tag_stand (eine Zeile je Tag) mit vier Zählern:
//        zaehler  Eintrag neu, gelöscht, Person/Fahrzeug/Org/Datum ... geändert,
//                 Anhänger dazu oder weg -> diesen Tag ganz neu laden
//        text     nur Text geändert (Tätigkeit, Ort, Hinweis, Zeit ...)
//                 -> nur die Einträge des Tags neu, die Warnungen bleiben
//        format   Hervorhebung (fett, Farbe ...) -> nur die Hervorhebungen
//        bereit   Bereitschaft -> nur die Bereitschaften
//      Wird ein Eintrag auf einen anderen Tag gezogen, zählen beide Tage.
//
//  Sicherheitsnetz: Spätestens alle 5 Minuten wird eine Woche trotzdem
//  ganz neu geladen.
//
//  VBA-Vergleich: Wie ein Blatt "Zwischenablage", in das man die Daten
//  einmal kopiert. Statt jedes Mal alles neu zu holen, schaut man in eine
//  Zelle "Stand"; nur wenn die sich geändert hat, wird nachgeholt.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Alles, was Wochenplan.Laden für eine Woche braucht (Rohdaten, noch ohne Urlaub-Tarnung).</summary>
public sealed record WochenDaten(
    List<Plangruppe> Plangruppen,
    Dictionary<string, string?> Werte,
    List<PlanPerson>[] Personen,                      // [0] = Montag ... [6] = Sonntag
    Dictionary<DateOnly, Feiertag> Feiertage,
    List<Einsatz> Einsaetze,
    Dictionary<int, List<string>> Ausruestung,
    Dictionary<int, Dictionary<string, Hervorhebung>> Hervorhebungen,
    HashSet<(DateOnly Datum, int MitarbeiterId)> Bereitschaft,
    Dictionary<int, List<string>> Warnungen,
    string Art);                                      // "voll", "Tage Di–Mi", "gemerkt" (für Messungen und Tests)

public partial class PlanerDatenbank
{
    /// <summary>Spätestens nach dieser Zeit wird eine gemerkte Woche ganz neu geladen.</summary>
    public static TimeSpan VollLadenNach { get; set; } = TimeSpan.FromMinutes(5);

    /// <summary>
    /// Tabellen, deren Änderungen NICHT als Grunddaten zählen: die Einträge selbst (die zählt tag_stand),
    /// "wer steht wo", die Zähler und der Auftragspool (spielt für die Woche keine Rolle).
    /// Alle anderen Tabellen bekommen automatisch einen Trigger. Lieber eine Tabelle zu viel zählen
    /// (dann wird nur öfter neu geladen) als eine zu wenig (dann sähe man alte Daten).
    /// 1.757: Tabellen eines Plugins zählen nicht, wenn das Plugin sie in plugin_tabellen anmeldet
    /// (Daten/PlanerDatenbank.Merkwerte.cs).
    /// </summary>
    private static readonly HashSet<string> OhneGrunddatenZaehler = new(StringComparer.OrdinalIgnoreCase)
    {
        "einsatz", "einsatz_ausruestung", "einsatz_format", "bereitschaft",
        "sitzung", "aenderung", "grunddaten_stand", "tag_stand", "auftrag", "auftrag_verlauf",
        "outlook_kalender",   // 1.303: Ticket wird alle paar Minuten erneuert
        // 1.423 (Tempo-Prüfung T1): Der Verlauf bekommt bei JEDEM Speichern eine Zeile. Mit Trigger galt
        // danach bei allen "Grunddaten geändert", und jedes Fenster jedes Kollegen warf alle gemerkten
        // Wochen weg (Neuladen 29 statt 7 Abfragen). Der Verlauf wird in der Woche nie angezeigt.
        "einsatz_verlauf",
        // 1.478: Gedächtnis des laufenden Abgleichs (Übernahme aus einem anderen Plan), ändert sich mit den Einträgen
        "uebernahme_zuordnung",
        // 1.605 (zweite Tempo-Prüfung N1): Diese Tabellen liest die Woche nicht (nur eigene Fenster, die
        // jedes Mal frisch laden). Mit Trigger ließ jede Serie, jeder Urlaubsantrag und jede automatische
        // Verteilung alle Fenster aller Kollegen sämtliche Grunddaten neu laden.
        // Ausnahme urlaubsantrag: Die Woche zeigt den Status ("beantragt"). Den meldet ein eigener
        // Trigger über tag_stand, nur für die Tage dieses Antrags (siehe UrlaubTrigger).
        "serientermin", "urlaubsantrag", "wochen_automatik",
        "verteilung_konto", "verteilung_mitglied", "verteilung_regel",
    };

    /// <summary>
    /// 1.423: Tabellen, die früher einen Grunddaten-Trigger bekommen haben, jetzt aber in
    /// OhneGrunddatenZaehler stehen. Deren alte Trigger werden beim Start gelöscht.
    /// VBA-Vergleich: ein altes Worksheet_Change-Makro wieder ausbauen.
    /// </summary>
    private static readonly string[] GrunddatenTriggerEntfernen =
    {
        "einsatz_verlauf",
        "serientermin", "urlaubsantrag", "wochen_automatik", "verteilung_konto", "verteilung_mitglied", "verteilung_regel",   // 1.605
    };

    /// <summary>
    /// 1.605 (zweite Tempo-Prüfung N2): Einstellungen, die NICHT als Grunddaten zählen. Der Staffelstab
    /// der Excel-Lese-Kopie wird bei jeder neu geschriebenen Datei gesetzt (bis alle 5 Minuten) und
    /// immer frisch gelesen (LadeEinstellungen, nicht aus dem Gemerkten). Muster wie bei LIKE.
    /// VBA-Vergleich: im Worksheet_Change bestimmte Zellen überspringen (If Target.Address = ... Then Exit Sub).
    /// </summary>
    private static readonly string[] EinstellungOhneZaehler = { "excel_uebergang_%_lesekopie_sperre_%" };

    /// <summary>
    /// Spalten von einsatz, die nur angezeigt werden und in keine Warnung eingehen. Ändert sich nur so eine
    /// Spalte, zählt "text" (nur die Einträge neu laden). Jede andere Spalte, auch eine später neu
    /// dazugekommene, zählt als "zaehler" (den Tag ganz neu laden): im Zweifel lieber mehr laden.
    /// </summary>
    private static readonly HashSet<string> NurTextSpalten = new(StringComparer.OrdinalIgnoreCase)
    {
        "taetigkeit", "ort", "ort_link", "hinweis", "zeit", "auftrag_nr", "auftrag_link", "produkt", "betriebsstelle",
        "gruende", "info_titel", "neu_planen_grund", "reihenfolge", "geaendert_am", "geaendert_von_id", "version",
        "serie_geaendert", "outlook_id",
    };

    /// <summary>Die vier Zähler eines Tags (siehe oben).</summary>
    private readonly record struct TagZaehler(long Zaehler, long Text, long Format, long Bereit);

    // ---- gemerkte Daten -----------------------------------------------------------------
    // 1.423 (Tempo-Prüfung T2): vorher je Datenbank-Objekt, also je Fenster. Ein zweites Fenster
    // las darum alles noch einmal, und nach einer Änderung eines Kollegen lud jedes Fenster selbst
    // nach. Jetzt teilen sich alle Fenster des Programms das Gemerkte, getrennt nach Datenbank und
    // Abteilung. Sicher ist das, weil jedes Laden vorher die Zähler liest (StandLesen) und nur
    // Gemerktes nimmt, dessen Stand passt, egal welches Fenster es geladen hat.
    // VBA-Vergleich: statt einer Static-Variable je Formular eine öffentliche Variable im Modul,
    // die alle Formulare benutzen.
    private sealed class GemeinsamerSpeicher
    {
        public readonly object Sperre = new();
        public GemerkteGrunddaten? Grunddaten;
        public readonly Dictionary<DateOnly, GemerkteWoche> Wochen = new();
        public readonly Dictionary<string, (long Stand, object Wert)> GdMerk = new();
        /// <summary>1.444: Grunddaten-Stand nach dem eigenen Schreiben, solange noch keine Woche neu geladen ist.</summary>
        public long? StandOhneDaten;
        /// <summary>1.757: wann die Einstellungswerte zuletzt frisch gelesen wurden (LadeEinstellungswerte).</summary>
        public DateTime EinstellungUm;
    }
    private static readonly Dictionary<string, GemeinsamerSpeicher> AlleSpeicher = new();
    private GemeinsamerSpeicher? _speicher;

    /// <summary>Welche Datenbank (Typ und Ort, ohne Kennwort): gleich für alle Fenster, die dieselbe Datenbank zeigen.</summary>
    private string DatenbankZiel
    {
        get
        {
            string ziel = _einstellungen.Datenbanktyp.Equals("sqlserver", StringComparison.OrdinalIgnoreCase)
                ? SqlServer.OhneKennwort(_einstellungen.SqlServerVerbindung)
                : System.IO.Path.GetFullPath(_einstellungen.SqliteDateiImBetrieb());
            return $"{_einstellungen.Datenbanktyp.ToLowerInvariant()}|{ziel}";
        }
    }

    /// <summary>Das Gemerkte für diese Datenbank und Abteilung (für alle Fenster dasselbe).</summary>
    private GemeinsamerSpeicher Speicher
    {
        get
        {
            if (_speicher is { } sp) return sp;
            string schluessel = $"{DatenbankZiel}|{_einstellungen.AbteilungId}";
            lock (AlleSpeicher)
            {
                if (!AlleSpeicher.TryGetValue(schluessel, out sp)) AlleSpeicher[schluessel] = sp = new GemeinsamerSpeicher();
            }
            return _speicher = sp;
        }
    }

    private sealed class GemerkteGrunddaten
    {
        public long Stand;
        public List<Plangruppe>? Plangruppen;
        public Dictionary<string, string?>? Werte;
        public readonly Dictionary<DateOnly, List<PlanPerson>> Personen = new();
        public readonly Dictionary<DateOnly, Dictionary<DateOnly, Feiertag>> Feiertage = new();   // Schlüssel: Montag
    }

    private sealed record GemerkteWoche(
        long Grunddaten, Dictionary<DateOnly, TagZaehler> Tage, DateTime VollGeladen, DateTime Benutzt,
        List<Einsatz> Einsaetze, Dictionary<int, List<string>> Ausruestung,
        Dictionary<int, Dictionary<string, Hervorhebung>> Hervorhebungen,
        HashSet<(DateOnly Datum, int MitarbeiterId)> Bereitschaft, Dictionary<int, List<string>> Warnungen);

    private object _merkSperre => Speicher.Sperre;
    private GemerkteGrunddaten? _grunddaten { get => Speicher.Grunddaten; set => Speicher.Grunddaten = value; }
    private Dictionary<DateOnly, GemerkteWoche> _wochen => Speicher.Wochen;
    private const int HoechstensWochen = 24;   // 1.423: für alle Fenster zusammen (vorher 16 je Fenster)

    /// <summary>1.423: Nach einem Wechsel der Abteilung das Gemerkte der neuen Abteilung nehmen
    /// (das der alten bleibt für andere Fenster, die sie noch zeigen).</summary>
    private void SpeicherNeuWaehlen() => _speicher = null;

    // -----------------------------------------------------------------
    //  1.251: kleine Grunddaten-Abfragen merken (Einstellungen, Plangruppen,
    //  Org-Farben, Feiertage)
    // -----------------------------------------------------------------
    //  Das Messprotokoll vom Netzlaufwerk zeigte: Bei jedem Wochenwechsel
    //  fragte die Oberfläche diese Werte 2- bis 4-mal ab (Design-Farben,
    //  Kalender, Live mitlesen), jede Abfrage 300–700 ms. Sie ändern sich
    //  aber nur mit den Grunddaten. Darum: gemerkt, solange der Grunddaten-
    //  Stand (Zähler aus grunddaten_stand) derselbe ist. Den Stand liest
    //  jedes Laden einer Woche mit; ändert man selbst Grunddaten, merkt das
    //  Schreiben es sofort (GrunddatenGeschrieben).
    //  VBA-Vergleich: wie eine Static-Variable in einer Function, die nur
    //  neu befüllt wird, wenn sich eine Versionszelle geändert hat.
    // -----------------------------------------------------------------
    private Dictionary<string, (long Stand, object Wert)> _gdMerk => Speicher.GdMerk;

    /// <summary>Wert aus dem Speicher, wenn der Grunddaten-Stand bekannt und gleich ist; sonst lesen
    /// (und merken). "kopie" sorgt dafür, dass niemand die gemerkte Liste verändert.</summary>
    private T GrunddatenGemerkt<T>(string schluessel, Func<T> lesen, Func<T, T> kopie) where T : class
    {
        long? stand;
        lock (_merkSperre) stand = _grunddaten?.Stand ?? Speicher.StandOhneDaten;
        if (stand != null)
            lock (_gdMerk)
                if (_gdMerk.TryGetValue(schluessel, out var g) && g.Stand == stand) return kopie((T)g.Wert);
        int lauf = Volatile.Read(ref _einstellungLauf);
        var wert = lesen();
        // 1.757: Hat dieses Programm währenddessen Einstellungen geschrieben, ist das Gelesene vielleicht schon alt:
        // zurückgeben ja, merken nein.
        if (stand != null && lauf == Volatile.Read(ref _einstellungLauf))
            lock (_gdMerk)
            {
                if (_gdMerk.Count > 200) _gdMerk.Clear();   // z. B. viele Feiertags-Zeiträume aus Kalendern
                _gdMerk[schluessel] = (stand.Value, kopie(wert));
            }
        return wert;
    }

    /// <summary>1.757: zählt, wie oft dieses Programm Einstellungen geschrieben hat (siehe EinstellungswerteVergessen).</summary>
    private static int _einstellungLauf;

    /// <summary>
    /// 1.757 (E5): Nach dem eigenen Schreiben die gemerkten Einstellungswerte vergessen, in allen Abteilungen.
    /// Bisher erledigte das der Grunddaten-Zähler; bei stillen Merkwerten steigt er nicht, und das eigene
    /// Programm würde sonst weiter den alten Wert zeigen.
    /// </summary>
    private static void EinstellungswerteVergessen()
    {
        Interlocked.Increment(ref _einstellungLauf);
        List<GemeinsamerSpeicher> alle;
        lock (AlleSpeicher) alle = AlleSpeicher.Values.ToList();
        foreach (var sp in alle)
            lock (sp.GdMerk) sp.GdMerk.Remove(EinstellungMerk);
    }

    /// <summary>Unter diesem Namen merkt sich GrunddatenGemerkt die Einstellungswerte.</summary>
    private const string EinstellungMerk = "einstellung";

    // -----------------------------------------------------------------
    //  1.444: auch Rechte, Benutzer und Heimatabteilung merken
    // -----------------------------------------------------------------
    //  Das Messprotokoll zeigte: Jedes weitere Fenster fragte beim Öffnen
    //  rund 10 Rechte einzeln ab (je ~25 ms auf Azure), obwohl sich Rollen
    //  nur mit den Grunddaten ändern (mitarbeiter_rolle, rolle_recht haben
    //  den Grunddaten-Zähler). Der Schlüssel enthält das heutige Datum,
    //  weil befristete Rollen am nächsten Tag anders sein können.
    //  VBA-Vergleich: wie eine Collection als Static-Variable, Schlüssel =
    //  "Recht|Person|Datum".
    // -----------------------------------------------------------------
    private sealed record Gemerkt<T>(T Wert);

    /// <summary>Einzelwert (Ja/Nein, Zahl) gemerkt wie GrunddatenGemerkt.</summary>
    private T GrunddatenWert<T>(string schluessel, Func<T> lesen) =>
        GrunddatenGemerkt(schluessel, () => new Gemerkt<T>(lesen()), g => g).Wert;

    private static string HeuteText => Datumshilfe.FuerDatenbank(DateOnly.FromDateTime(DateTime.Today));

    /// <summary>Grunddaten-Zähler innerhalb einer Schreib-Transaktion (null = ältere Datenbank).</summary>
    private long? GrunddatenStandIn(Schreiber s)
    {
        if (_hatZwischenspeicher != true || _inSitzungsdatei.Value) return null;
        try { return s.Wert("SELECT zaehler FROM grunddaten_stand WHERE id = 1") is { } w and not DBNull ? Convert.ToInt64(w) : null; }
        catch (Exception) { return null; }
    }

    /// <summary>Nach dem eigenen Schreiben: Hat sich der Grunddaten-Zähler bewegt, ist alles Gemerkte alt.</summary>
    private void GrunddatenGeschrieben(long? stand)
    {
        if (stand == null) return;
        long? bekannt;
        lock (_merkSperre) bekannt = _grunddaten?.Stand;
        if (bekannt == stand) return;
        lock (_gdMerk) _gdMerk.Clear();
        // Namen/Farben in den Wochen können anders sein. Den neuen Stand kennen wir aber: damit
        // dürfen Listen (Planfarben, Rechte ...) bis zum nächsten Laden einer Woche wieder gemerkt werden.
        lock (_merkSperre) { _grunddaten = null; Speicher.StandOhneDaten = stand; _wochen.Clear(); }
    }

    /// <summary>Gibt es die Zählertabellen schon? (ältere Datenbank, nur lesen: nein, dann wie früher alles laden)</summary>
    /// <remarks>Einmal nachsehen und merken, sonst kostet jede Woche zwei vergebliche Abfragen.</remarks>
    public bool HatZwischenspeicher => _hatZwischenspeicher ??= TabelleDa("grunddaten_stand") && TabelleDa("tag_stand");
    private bool? _hatZwischenspeicher;

    private bool TabelleDa(string tabelle)
    {
        try { return SpaltenVon(tabelle).Count > 0; }
        catch { return false; /* Tabelle fehlt (ältere Datenbank) */ }
    }

    // =================================================================
    //  Stand lesen: EINE kleine Abfrage für Grunddaten und die 7 Tage
    // =================================================================
    private (long Grunddaten, Dictionary<DateOnly, TagZaehler> Tage) StandLesen(DateOnly montag) =>
        StandLesen(montag, montag.AddDays(6));

    private (long Grunddaten, Dictionary<DateOnly, TagZaehler> Tage) StandLesen(DateOnly von, DateOnly bis)
    {
        long grunddaten = 0;
        var tage = new Dictionary<DateOnly, TagZaehler>();
        Abfrage("""
                SELECT NULL AS datum, zaehler, 0 AS text, 0 AS format, 0 AS bereit FROM grunddaten_stand WHERE id = 1
                UNION ALL
                SELECT datum, zaehler, text, format, bereit FROM tag_stand WHERE datum BETWEEN @von AND @bis
                """,
            r =>
            {
                long Z(int i) => Convert.ToInt64(r.GetValue(i));
                if (r.IsDBNull(0)) grunddaten = Z(1);
                else tage[Datum(r, "datum")] = new TagZaehler(Z(1), Z(2), Z(3), Z(4));
            },
            ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)));
        return (grunddaten, tage);
    }

    // =================================================================
    //  1.423 (Tempo-Prüfung T5): mehrere Wochen auf einmal vorladen
    // =================================================================
    //  Der My-Planer braucht für eine Monatsansicht 5 bis 6 Wochen. Jede einzeln kostet ~14 Abfragen.
    //  Hier werden dieselben Abfragen EINMAL für den ganzen Zeitraum gestellt und das Ergebnis auf
    //  die Wochen verteilt, genau so, als wäre jede Woche einzeln geladen worden. Danach findet
    //  WochendatenLaden jede dieser Wochen im Gedächtnis ("gemerkt").
    //  VBA-Vergleich: ein Recordset für den ganzen Monat statt einem je Woche, danach in VBA aufteilen.
    public void WochenVorladen(IEnumerable<DateOnly> montage)
    {
        if (!HatZwischenspeicher) return;
        var liste = montage.Select(Datumshilfe.Montag).Distinct().OrderBy(m => m).ToList();
        if (liste.Count < 2) return;
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        using var lesen = Lesevorgang();
        var (gdStand, tage) = StandLesen(liste[0], liste[^1].AddDays(6));
        DateTime jetzt = DateTime.Now;
        GemerkteGrunddaten g;
        List<DateOnly> fehlend;
        lock (_merkSperre)
        {
            if (_grunddaten == null || _grunddaten.Stand != gdStand)
            {
                _grunddaten = new GemerkteGrunddaten { Stand = gdStand };
                _wochen.Clear();
            }
            g = _grunddaten;
            // nur Wochen, die noch nicht (gültig) gemerkt sind; geänderte Tage holt WochendatenLaden selbst nach
            fehlend = liste.Where(m => !_wochen.TryGetValue(m, out var alt)
                                       || alt.Grunddaten != gdStand || jetzt - alt.VollGeladen > VollLadenNach).ToList();
        }
        // Zusammenhängende Stücke (höchstens 6 Wochen), damit nicht ein riesiger Zeitraum geladen wird
        var stuecke = new List<List<DateOnly>>();
        foreach (var m in fehlend)
        {
            if (stuecke.Count > 0 && stuecke[^1][^1].AddDays(7) == m && stuecke[^1].Count < 6) stuecke[^1].Add(m);
            else stuecke.Add(new List<DateOnly> { m });
        }
        foreach (var stueck in stuecke.Where(x => x.Count >= 2))
            StueckVorladen(stueck, g, gdStand, tage, jetzt);
        Messprotokoll?.Invoke($"{fehlend.Count} von {liste.Count} Wochen auf einmal vorgeladen: {uhr.ElapsedMilliseconds} ms" +
                              (lesen == null ? "" : " (ein Lesevorgang)"));
    }

    private void StueckVorladen(List<DateOnly> montage, GemerkteGrunddaten g, long gdStand,
                                Dictionary<DateOnly, TagZaehler> tage, DateTime jetzt)
    {
        DateOnly von = montage[0], bis = montage[^1].AddDays(6);
        var alleTage = Enumerable.Range(0, bis.DayNumber - von.DayNumber + 1).Select(von.AddDays).ToList();
        List<Plangruppe>? plangruppen; Dictionary<string, string?>? werte;
        lock (_merkSperre) { plangruppen = g.Plangruppen; werte = g.Werte; }

        // Dieselben Abfragen wie WochendatenLaden, nur über den ganzen Zeitraum
        Dictionary<DateOnly, Feiertag>? feiertage = null; List<PlanPerson>[]? personen = null;
        List<Einsatz>? einsaetze = null; Dictionary<int, List<string>>? ausruestung = null, warnungen = null;
        Dictionary<int, Dictionary<string, Hervorhebung>>? hervor = null; HashSet<(DateOnly, int)>? bereitschaft = null;
        var tagVon = new Dictionary<int, DateOnly>();   // Eintrag -> Tag (alle Abteilungen), zum Verteilen auf die Wochen
        var arbeiten = new List<(string Name, Action Tun)>
        {
            ("Feiertage", () => feiertage = LadeFeiertage(von, bis)),
            ("Personen", () => personen = LadePersonenTage(alleTage)),
            ("Einsaetze", () => einsaetze = LadeEinsaetze(von, bis)),
            ("Ausruestung", () => ausruestung = LadeAusruestung(von, bis)),
            ("Berechtigungswarnungen", () => warnungen = LadeBerechtigungswarnungen(von, bis)),
            ("Hervorhebungen", () => hervor = LadeHervorhebungen(von, bis)),
            ("Bereitschaft", () => bereitschaft = LadeBereitschaft(von, bis)),
            ("Tage", () => Abfrage("SELECT id, datum FROM einsatz WHERE datum BETWEEN @von AND @bis",
                                   r => tagVon[Zahl(r, "id")!.Value] = Datum(r, "datum"),
                                   ("@von", Datumshilfe.FuerDatenbank(von)), ("@bis", Datumshilfe.FuerDatenbank(bis)))),
        };
        if (plangruppen == null) arbeiten.Add(("Plangruppen", () => plangruppen = LadePlangruppen()));
        if (werte == null) arbeiten.Add(("Einstellungswerte", () => werte = LadeEinstellungswerte()));
        AlleAusfuehren(arbeiten);

        foreach (var montag in montage)
        {
            DateOnly sonntag = montag.AddDays(6);
            bool Drin(DateOnly d) => d >= montag && d <= sonntag;
            bool IdDrin(int id) => tagVon.TryGetValue(id, out var d) && Drin(d);
            var woche = new GemerkteWoche(gdStand,
                tage.Where(x => Drin(x.Key)).ToDictionary(x => x.Key, x => x.Value), jetzt, jetzt,
                einsaetze!.Where(e => Drin(e.Datum)).ToList(),
                ausruestung!.Where(x => IdDrin(x.Key)).ToDictionary(x => x.Key, x => x.Value),
                hervor!.Where(x => IdDrin(x.Key)).ToDictionary(x => x.Key, x => x.Value),
                bereitschaft!.Where(x => Drin(x.Item1)).ToHashSet(),
                warnungen!.Where(x => IdDrin(x.Key)).ToDictionary(x => x.Key, x => x.Value));
            var feiertageWoche = feiertage!.Where(x => Drin(x.Key)).ToDictionary(x => x.Key, x => x.Value);
            lock (_merkSperre)
            {
                if (!ReferenceEquals(_grunddaten, g)) return;   // Grunddaten inzwischen geändert: nichts merken
                g.Plangruppen ??= plangruppen;
                g.Werte ??= werte;
                g.Feiertage[montag] = feiertageWoche;
                if (g.Feiertage.Count > 60) g.Feiertage.Clear();
                if (g.Personen.Count > 400) g.Personen.Clear();
                for (int i = 0; i < 7; i++) g.Personen[montag.AddDays(i)] = personen![montag.DayNumber - von.DayNumber + i];
                _wochen[montag] = woche;
                if (_wochen.Count > HoechstensWochen)
                    _wochen.Remove(_wochen.Where(w => !montage.Contains(w.Key)).MinBy(w => w.Value.Benutzt).Key);
            }
        }
    }

    // =================================================================
    //  Die Woche laden: Gemerktes nehmen, nur Geändertes nachholen
    // =================================================================
    public WochenDaten WochendatenLaden(DateOnly montag)
    {
        DateOnly sonntag = montag.AddDays(6);
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        // 1.246: alles in EINEM Lesevorgang (Netzlaufwerk: einmal sperren statt 25-mal)
        using var lesen = Lesevorgang();
        long msOeffnen = uhr.ElapsedMilliseconds;
        if (!HatZwischenspeicher) return AllesLaden(montag);   // ältere Datenbank: wie früher

        // 1. Stand VOR dem Laden lesen. Ändert jemand während des Ladens, ist der gemerkte Stand
        //    älter als die Daten, und beim nächsten Mal wird noch einmal nachgeholt (nie umgekehrt).
        var (gdStand, tage) = StandLesen(montag);
        long msStand = uhr.ElapsedMilliseconds - msOeffnen;
        DateTime jetzt = DateTime.Now;

        GemerkteGrunddaten g;
        GemerkteWoche? alt;
        lock (_merkSperre)
        {
            if (_grunddaten == null || _grunddaten.Stand != gdStand)
            {
                // Grunddaten geändert: Namen, Farben, Fahrzeuge in den Einträgen können anders sein -> alles neu
                _grunddaten = new GemerkteGrunddaten { Stand = gdStand };
                _wochen.Clear();
            }
            g = _grunddaten;
            _wochen.TryGetValue(montag, out alt);
            if (alt != null && (alt.Grunddaten != gdStand || jetzt - alt.VollGeladen > VollLadenNach)) alt = null;
        }

        // 2. Was fehlt bei den Grunddaten?
        List<Plangruppe>? plangruppen; Dictionary<string, string?>? werte; Dictionary<DateOnly, Feiertag>? feiertage;
        var personen = new List<PlanPerson>?[7];
        lock (_merkSperre)
        {
            plangruppen = g.Plangruppen;
            werte = g.Werte;
            g.Feiertage.TryGetValue(montag, out feiertage);
            for (int i = 0; i < 7; i++) personen[i] = g.Personen.GetValueOrDefault(montag.AddDays(i));
        }

        // 3. Was hat sich an welchen Tagen geändert? Je Teil der erste und letzte betroffene Tag.
        //    Ganz neu (alt == null): alles für die ganze Woche.
        (DateOnly Von, DateOnly Bis)? Spanne(Func<TagZaehler, TagZaehler, bool> geaendert)
        {
            if (alt == null) return (montag, sonntag);
            DateOnly? a = null, b = null;
            for (int i = 0; i < 7; i++)
            {
                var tag = montag.AddDays(i);
                if (geaendert(tage.GetValueOrDefault(tag), alt.Tage.GetValueOrDefault(tag))) { a ??= tag; b = tag; }
            }
            return a is DateOnly x && b is DateOnly y ? (x, y) : null;
        }
        var ganz    = Spanne((n, a) => n.Zaehler != a.Zaehler);                               // Tag ganz neu
        var eintrag = Spanne((n, a) => n.Zaehler != a.Zaehler || n.Text != a.Text);           // Einträge
        var format  = Spanne((n, a) => n.Zaehler != a.Zaehler || n.Format != a.Format);       // Hervorhebungen
        var bereit  = Spanne((n, a) => n.Zaehler != a.Zaehler || n.Bereit != a.Bereit);       // Bereitschaft

        // 4. Nur das Fehlende holen.
        var arbeiten = new List<(string Name, Action Tun)>();
        if (plangruppen == null) arbeiten.Add(("Plangruppen", () => plangruppen = LadePlangruppen()));
        if (werte == null) arbeiten.Add(("Einstellungswerte", () => werte = LadeEinstellungswerte()));
        if (feiertage == null) arbeiten.Add(("Feiertage", () => feiertage = LadeFeiertage(montag, sonntag)));
        // 1.423: fehlende Tage in EINER Abfrage holen statt einer je Tag
        var fehlendeTage = Enumerable.Range(0, 7).Where(i => personen[i] == null).ToList();
        if (fehlendeTage.Count > 0)
            arbeiten.Add(("Personen", () =>
            {
                var geladen = LadePersonenTage(fehlendeTage.Select(i => montag.AddDays(i)).ToList());
                for (int k = 0; k < fehlendeTage.Count; k++) personen[fehlendeTage[k]] = geladen[k];
            }));
        List<Einsatz>? nEinsaetze = null; Dictionary<int, List<string>>? nAusruestung = null, nWarnungen = null;
        Dictionary<int, Dictionary<string, Hervorhebung>>? nHervor = null; HashSet<(DateOnly, int)>? nBereitschaft = null;
        if (eintrag is var (ev, eb)) arbeiten.Add(("Einsaetze", () => nEinsaetze = LadeEinsaetze(ev, eb)));
        if (ganz is var (gv, gb))
        {
            arbeiten.Add(("Ausruestung", () => nAusruestung = LadeAusruestung(gv, gb)));
            arbeiten.Add(("Berechtigungswarnungen", () => nWarnungen = LadeBerechtigungswarnungen(gv, gb)));
        }
        if (format is var (fv, fb)) arbeiten.Add(("Hervorhebungen", () => nHervor = LadeHervorhebungen(fv, fb)));
        if (bereit is var (bv, bb)) arbeiten.Add(("Bereitschaft", () => nBereitschaft = LadeBereitschaft(bv, bb)));
        var zeiten = AlleAusfuehren(arbeiten);

        // 5. Zusammensetzen: Gemerktes für die übrigen Tage, Neues für die geänderten
        GemerkteWoche woche;
        string art;
        if (alt == null)
        {
            woche = new GemerkteWoche(gdStand, tage, jetzt, jetzt, nEinsaetze!, nAusruestung!, nHervor!, nBereitschaft!, nWarnungen!);
            art = "voll";
        }
        else if (eintrag != null || format != null || bereit != null)
        {
            static bool Drin((DateOnly Von, DateOnly Bis)? sp, DateOnly d) => sp is var (v, b) && d >= v && d <= b;
            var einsaetze = nEinsaetze == null ? alt.Einsaetze
                : alt.Einsaetze.Where(e => !Drin(eintrag, e.Datum)).Concat(nEinsaetze)
                     .OrderBy(e => e.Datum).ThenBy(e => e.Reihenfolge).ThenBy(e => e.Id).ToList();
            // Einträge, die vorher oder jetzt an den neu geladenen Tagen stehen: deren Anhänger,
            // Hervorhebungen und Warnungen werden durch das Neue ersetzt (fehlt dort einer, ist er weg)
            HashSet<int> Weg((DateOnly, DateOnly)? sp) =>
                alt.Einsaetze.Concat(einsaetze).Where(e => Drin(sp, e.Datum)).Select(e => e.Id).ToHashSet();
            woche = new GemerkteWoche(gdStand, tage, alt.VollGeladen, jetzt, einsaetze,
                nAusruestung == null ? alt.Ausruestung : Ersetzen(alt.Ausruestung, nAusruestung, Weg(ganz)),
                nHervor == null ? alt.Hervorhebungen : Ersetzen(alt.Hervorhebungen, nHervor, Weg(format)),
                nBereitschaft == null ? alt.Bereitschaft : alt.Bereitschaft.Where(x => !Drin(bereit, x.Datum)).Concat(nBereitschaft).ToHashSet(),
                nWarnungen == null ? alt.Warnungen : Ersetzen(alt.Warnungen, nWarnungen, Weg(ganz)));
            var teile = new List<string>();
            void Teil(string name, (DateOnly Von, DateOnly Bis)? sp)
            {
                if (sp is var (v, b))
                    teile.Add(name + " " + (v == b ? Datumshilfe.Anzeige(v)[..6] : $"{Datumshilfe.Anzeige(v)[..6]}–{Datumshilfe.Anzeige(b)[..6]}"));
            }
            if (ganz != null) Teil("Tag", ganz);
            else Teil("Text", eintrag);
            if (ganz == null) { Teil("Format", format); Teil("Bereitschaft", bereit); }
            art = string.Join(", ", teile);
        }
        else
        {
            woche = alt with { Tage = tage, Benutzt = jetzt };
            art = "gemerkt";
        }

        // 6. Merken (nur wenn die Grunddaten inzwischen nicht schon wieder anders sind)
        lock (_merkSperre)
        {
            if (ReferenceEquals(_grunddaten, g))
            {
                g.Plangruppen ??= plangruppen;
                g.Werte ??= werte;
                g.Feiertage.TryAdd(montag, feiertage!);
                if (g.Feiertage.Count > 60) g.Feiertage.Clear();
                if (g.Personen.Count > 400) g.Personen.Clear();
                for (int i = 0; i < 7; i++) g.Personen.TryAdd(montag.AddDays(i), personen[i]!);
                _wochen[montag] = woche;
                if (_wochen.Count > HoechstensWochen)
                    _wochen.Remove(_wochen.MinBy(w => w.Value.Benutzt).Key);
            }
        }

        // Messprotokoll (Strg+X › Messprotokoll): wo bleibt die Zeit?
        Messprotokoll?.Invoke($"Woche {Datumshilfe.Anzeige(montag)} laden ({art}): {uhr.ElapsedMilliseconds} ms gesamt, " +
                              $"öffnen {msOeffnen} ms, Stand {msStand} ms" +
                              (zeiten.Count == 0 ? "" : ", " + string.Join(", ", zeiten.Select(z => $"{z.Name} {z.Ms}"))) +
                              (lesen == null ? "" : " (ein Lesevorgang)"));

        // 7. Kopien herausgeben: wer damit arbeitet, kann nichts am Gemerkten verändern
        return new WochenDaten(
            new List<Plangruppe>(plangruppen!),
            new Dictionary<string, string?>(werte!, StringComparer.OrdinalIgnoreCase),
            personen.Select(p => new List<PlanPerson>(p!)).ToArray(),
            new Dictionary<DateOnly, Feiertag>(feiertage!),
            new List<Einsatz>(woche.Einsaetze),
            woche.Ausruestung.ToDictionary(x => x.Key, x => new List<string>(x.Value)),
            woche.Hervorhebungen.ToDictionary(x => x.Key, x => new Dictionary<string, Hervorhebung>(x.Value)),
            new HashSet<(DateOnly, int)>(woche.Bereitschaft),
            woche.Warnungen.ToDictionary(x => x.Key, x => new List<string>(x.Value)),
            art);
    }

    /// <summary>Nur für Tests: den SQL-Server-Weg (gleichzeitig laden) auch mit SQLite prüfen.</summary>
    public static bool ParallelAuchBeiSqlite { get; set; }

    /// <summary>
    /// Führt die Abfragen aus: SQLite nacheinander im Lesevorgang, SQL Server bis zu 4 gleichzeitig (1.423).
    /// Gibt je Teil die Zeit zurück (Personen zusammengezählt) fürs Messprotokoll.
    /// </summary>
    private List<(string Name, long Ms)> AlleAusfuehren(List<(string Name, Action Tun)> arbeiten)
    {
        var zeiten = new (string Name, long Ms)[arbeiten.Count];
        void Eins(int i)
        {
            var u = System.Diagnostics.Stopwatch.StartNew();
            arbeiten[i].Tun();
            zeiten[i] = (arbeiten[i].Name, u.ElapsedMilliseconds);
        }
        if ((IstSqlite && !ParallelAuchBeiSqlite) || arbeiten.Count < 3 || _inSitzungsdatei.Value)
        {
            for (int i = 0; i < arbeiten.Count; i++) Eins(i);
        }
        else
        {
            // 1.423 (Tempo-Prüfung T3c): Bei SQL Server/Azure kostet jede Abfrage vor allem den Weg
            // zum Server (~35 ms). Darum bis zu 4 Abfragen gleichzeitig, jede mit eigener Verbindung
            // aus dem Pool. Richtig bleibt es, weil der Stand (StandLesen) VOR dem Laden gelesen wurde:
            // ändert jemand während des Ladens, lädt das nächste Mal den Tag nach (wie bisher).
            // SQLite bleibt nacheinander in einem Lesevorgang (eine Datei, eine Lesesperre).
            // VBA-Vergleich: wie mehrere Abfragen asynchron starten (adAsyncExecute) und auf alle warten.
            // Task.Run: jede Aufgabe hat ihre eigene Kopie der "AsyncLocal"-Werte, das Ändern unten
            // wirkt also nur in der Aufgabe, nicht beim Aufrufer (der behält seinen Lesevorgang).
            using var tor = new SemaphoreSlim(4);
            var aufgaben = new Task[arbeiten.Count];
            for (int i = 0; i < arbeiten.Count; i++)
            {
                int nr = i;
                aufgaben[nr] = Task.Run(() =>
                {
                    tor.Wait();
                    try
                    {
                        _geteilt.Value = null;            // eigene Verbindung statt der gemeinsamen
                        _ohneLesevorgang.Value = true;    // und keinen eigenen Lesevorgang öffnen
                        Eins(nr);
                    }
                    finally { tor.Release(); }
                });
            }
            try { Task.WaitAll(aufgaben); }
            catch (AggregateException f) when (f.InnerExceptions.Count > 0)
            {
                // den ersten echten Fehler weitergeben (sonst stünde nur "One or more errors occurred" da)
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(f.InnerExceptions[0]).Throw();
            }
        }
        return zeiten.GroupBy(z => z.Name).Select(g => (g.Key, g.Sum(x => x.Ms))).ToList();
    }

    /// <summary>Alte Einträge (Ids in "weg") raus, neu geladene rein.</summary>
    private static Dictionary<int, T> Ersetzen<T>(Dictionary<int, T> alt, Dictionary<int, T> neu, HashSet<int> weg)
    {
        var d = alt.Where(x => !weg.Contains(x.Key)).ToDictionary(x => x.Key, x => x.Value);
        foreach (var (k, v) in neu) d[k] = v;
        return d;
    }

    /// <summary>Alles holen, nichts merken (ältere Datenbank ohne Zählertabellen, und zum Vergleichen in Tests).</summary>
    public WochenDaten AllesLaden(DateOnly montag)
    {
        DateOnly sonntag = montag.AddDays(6);
        List<Plangruppe>? plangruppen = null; Dictionary<string, string?>? werte = null; Dictionary<DateOnly, Feiertag>? feiertage = null;
        var personen = new List<PlanPerson>?[7];
        List<Einsatz>? einsaetze = null; Dictionary<int, List<string>>? ausruestung = null, warnungen = null;
        Dictionary<int, Dictionary<string, Hervorhebung>>? hervor = null; HashSet<(DateOnly, int)>? bereitschaft = null;
        var arbeiten = new List<(string Name, Action Tun)>
        {
            ("Plangruppen", () => plangruppen = LadePlangruppen()),
            ("Einstellungswerte", () => werte = LadeEinstellungswerte()),
            ("Feiertage", () => feiertage = LadeFeiertage(montag, sonntag)),
            ("Einsaetze", () => einsaetze = LadeEinsaetze(montag, sonntag)),
            ("Ausruestung", () => ausruestung = LadeAusruestung(montag, sonntag)),
            ("Hervorhebungen", () => hervor = LadeHervorhebungen(montag, sonntag)),
            ("Bereitschaft", () => bereitschaft = LadeBereitschaft(montag, sonntag)),
            ("Berechtigungswarnungen", () => warnungen = LadeBerechtigungswarnungen(montag, sonntag)),
        };
        arbeiten.Add(("Personen", () => LadePersonenTage(Enumerable.Range(0, 7).Select(i => montag.AddDays(i)).ToList()).CopyTo(personen, 0)));
        using (Lesevorgang()) AlleAusfuehren(arbeiten);
        return new WochenDaten(plangruppen!, werte!, personen.Select(p => p!).ToArray(), feiertage!, einsaetze!,
                               ausruestung!, hervor!, bereitschaft!, warnungen!, "voll");
    }

    // =================================================================
    //  Zählertabellen und Trigger anlegen (beim Start aus SchemaErgaenzen)
    // =================================================================
    //  Läuft bei jedem Start und legt an, was fehlt. Kommt später eine neue
    //  Tabelle dazu, bekommt sie beim nächsten Start ihren Trigger, ohne dass
    //  jemand daran denken muss.
    // =================================================================
    private void ZwischenspeicherSchemaErgaenzen()
    {
        if (_einstellungen.NurLesen) return;

        var befehle = new List<string>();
        if (!TabelleDa("grunddaten_stand"))
        {
            befehle.Add("""
                CREATE TABLE grunddaten_stand (
                    id      INT NOT NULL PRIMARY KEY,           -- immer 1
                    zaehler BIGINT NOT NULL DEFAULT 0)          -- steigt bei jeder Änderung an Grunddaten
                """);
            befehle.Add("INSERT INTO grunddaten_stand (id, zaehler) VALUES (1, 0)");
        }
        else
        {
            // Tabelle kam aus dem Skript 01_schema.sql: die eine Zeile muss da sein, sonst zählt nichts
            long zeilen = 0;
            Abfrage("SELECT COUNT(*) FROM grunddaten_stand WHERE id = 1", r => zeilen = Convert.ToInt64(r.GetValue(0)));
            if (zeilen == 0) befehle.Add("INSERT INTO grunddaten_stand (id, zaehler) VALUES (1, 0)");
        }
        if (!TabelleDa("tag_stand"))
            befehle.Add("""
                CREATE TABLE tag_stand (
                    datum   DATE NOT NULL PRIMARY KEY,
                    zaehler BIGINT NOT NULL DEFAULT 0,          -- Eintrag neu/weg/umgeplant, Anhänger: Tag ganz neu laden
                    text    BIGINT NOT NULL DEFAULT 0,          -- nur Text geändert: nur die Einträge neu laden
                    format  BIGINT NOT NULL DEFAULT 0,          -- Hervorhebung geändert
                    bereit  BIGINT NOT NULL DEFAULT 0)          -- Bereitschaft geändert
                """);

        // Welche Tabellen und Trigger gibt es schon?
        var tabellen = new List<string>();
        var trigger = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Abfrage(IstSqlite ? "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'" : "SELECT name FROM sys.tables",
                r => tabellen.Add(Convert.ToString(r.GetValue(0)) ?? ""));
        Abfrage(IstSqlite ? "SELECT name FROM sqlite_master WHERE type = 'trigger'" : "SELECT name FROM sys.triggers",
                r => trigger.Add(Convert.ToString(r.GetValue(0)) ?? ""));

        // 1.757 (E1, E5): Was Plugins speichern, soll keine Woche neu laden (Daten/PlanerDatenbank.Merkwerte.cs)
        var (pluginTabellen, stilleMerkwerte) = PluginZaehlerAusnahmen(EinstellungswerteLesen());
        bool IstPluginTabelle(string t) => pluginTabellen.Any(a => t.StartsWith(a, StringComparison.OrdinalIgnoreCase));

        foreach (var t in tabellen.Where(t => t.Length > 0 && !OhneGrunddatenZaehler.Contains(t) && !IstPluginTabelle(t)))
            befehle.AddRange(t.Equals("einstellung", StringComparison.OrdinalIgnoreCase)
                ? EinstellungTrigger(trigger, stilleMerkwerte) : GrunddatenTrigger(t, trigger));
        // 1.423: alte Trigger auf Tabellen, die nicht mehr zählen sollen, wieder entfernen
        // (SQLite: trg_gd_<tabelle>_ins/_upd/_del, SQL Server: trg_gd_<tabelle>)
        foreach (var t in GrunddatenTriggerEntfernen.Concat(tabellen.Where(t => SichererName(t) && IstPluginTabelle(t))))
            foreach (var name in new[] { $"trg_gd_{t}_ins", $"trg_gd_{t}_upd", $"trg_gd_{t}_del", $"trg_gd_{t}" })
                if (trigger.Contains(name)) befehle.Add($"DROP TRIGGER {name}");
        if (tabellen.Contains("einsatz", StringComparer.OrdinalIgnoreCase))
            befehle.AddRange(TagTrigger(trigger));
        if (tabellen.Contains("urlaubsantrag", StringComparer.OrdinalIgnoreCase) && SpaltenVon("einsatz").Contains("urlaubsantrag_id"))
            befehle.AddRange(UrlaubTrigger(trigger));

        if (befehle.Count == 0) return;
        Schreiben(s => { foreach (var sql in befehle) s.Ausfuehren(sql); return 0; });
        SpaltenVergessen();   // 1.423: neue Tabellen beim nächsten Nachsehen kennen
        _hatZwischenspeicher = null;
    }

    /// <summary>Nur Buchstaben, Ziffern und _ (Tabellennamen kommen aus der Datenbank, landen aber im SQL-Text).</summary>
    private static bool SichererName(string name) => name.All(c => char.IsAsciiLetterOrDigit(c) || c == '_');

    private IEnumerable<string> GrunddatenTrigger(string t, HashSet<string> vorhanden)
    {
        if (!SichererName(t)) yield break;
        const string hoch = "UPDATE grunddaten_stand SET zaehler = zaehler + 1 WHERE id = 1";
        if (IstSqlite)
        {
            foreach (var (art, kurz) in new[] { ("INSERT", "ins"), ("UPDATE", "upd"), ("DELETE", "del") })
            {
                string name = $"trg_gd_{t}_{kurz}";
                if (!vorhanden.Contains(name))
                    yield return $"CREATE TRIGGER {name} AFTER {art} ON {t} BEGIN {hoch}; END";
            }
        }
        else if (!vorhanden.Contains($"trg_gd_{t}"))
        {
            // SQL Server: ein Trigger je Tabelle für alle drei Arten, läuft einmal je Befehl (nicht je Zeile)
            yield return $"""
                CREATE TRIGGER trg_gd_{t} ON {t} AFTER INSERT, UPDATE, DELETE AS
                BEGIN
                    SET NOCOUNT ON;
                    IF NOT EXISTS (SELECT 1 FROM inserted) AND NOT EXISTS (SELECT 1 FROM deleted) RETURN;
                    {hoch};
                END
                """;
        }
    }

    /// <summary>
    /// Trigger für tag_stand. Beim Eintrag hängt ein Kürzel der Spaltenliste am Namen: kommt eine Spalte
    /// dazu, passt der Name nicht mehr, und der Trigger wird beim nächsten Start neu gebaut.
    /// </summary>
    private IEnumerable<string> TagTrigger(HashSet<string> vorhanden)
    {
        var spalten = SpaltenVon("einsatz").Where(c => !NurTextSpalten.Contains(c) && SichererName(c))
                                           .OrderBy(c => c, StringComparer.OrdinalIgnoreCase).ToList();
        string kennung = Kuerzel(string.Join(",", spalten));

        // Alte Fassungen (andere Spaltenliste) entfernen
        foreach (var alt in vorhanden.Where(n => n.StartsWith("trg_tag_eintrag_", StringComparison.OrdinalIgnoreCase)
                                                 && !n.EndsWith("_" + kennung, StringComparison.OrdinalIgnoreCase)).ToList())
            yield return $"DROP TRIGGER {alt}";

        if (IstSqlite)
        {
            // Datum der Zeile: direkt (einsatz, bereitschaft) oder über den Eintrag (einsatz_ausruestung, einsatz_format)
            static string Datum(string zeile, bool direkt) => direkt ? $"{zeile}.datum" : $"(SELECT datum FROM einsatz WHERE id = {zeile}.einsatz_id)";
            static string Hoch(string zeile, bool direkt, string spalte) =>
                $"INSERT OR IGNORE INTO tag_stand (datum) SELECT {Datum(zeile, direkt)} WHERE {Datum(zeile, direkt)} IS NOT NULL; " +
                $"UPDATE tag_stand SET {spalte} = {spalte} + 1 WHERE datum = {Datum(zeile, direkt)};";
            string gleich = string.Join(" AND ", spalten.Select(c => $"NEW.{c} IS OLD.{c}"));

            var liste = new List<(string Name, string Kopf, string Koerper)>
            {
                ($"trg_tag_eintrag_ins_{kennung}", "AFTER INSERT ON einsatz", Hoch("NEW", true, "zaehler")),
                ($"trg_tag_eintrag_del_{kennung}", "AFTER DELETE ON einsatz", Hoch("OLD", true, "zaehler")),
                // Nur Text geändert -> "text", sonst beide Tage (alter und neuer) ganz
                ($"trg_tag_eintrag_txt_{kennung}", $"AFTER UPDATE ON einsatz WHEN {gleich}", Hoch("NEW", true, "text")),
                ($"trg_tag_eintrag_upd_{kennung}", $"AFTER UPDATE ON einsatz WHEN NOT ({gleich})",
                    Hoch("NEW", true, "zaehler") + " " + Hoch("OLD", true, "zaehler")),
            };
            foreach (var (t, direkt, spalte) in new[] { ("einsatz_ausruestung", false, "zaehler"), ("einsatz_format", false, "format"), ("bereitschaft", true, "bereit") })
            {
                liste.Add(($"trg_tag_{t}_ins", $"AFTER INSERT ON {t}", Hoch("NEW", direkt, spalte)));
                liste.Add(($"trg_tag_{t}_upd", $"AFTER UPDATE ON {t}", Hoch("NEW", direkt, spalte) + " " + Hoch("OLD", direkt, spalte)));
                liste.Add(($"trg_tag_{t}_del", $"AFTER DELETE ON {t}", Hoch("OLD", direkt, spalte)));
            }
            foreach (var (name, kopf, koerper) in liste)
                if (!vorhanden.Contains(name))
                    yield return $"CREATE TRIGGER {name} {kopf} BEGIN {koerper} END";
        }
        else
        {
            // SQL Server: ein Trigger je Tabelle, läuft einmal je Befehl; inserted/deleted = neue/alte Zeilen
            static string Merge(string quelle, string spalte) => $"""
                    MERGE tag_stand AS z
                    USING ({quelle}) AS q ON z.datum = q.datum
                    WHEN MATCHED THEN UPDATE SET {spalte} = z.{spalte} + 1
                    WHEN NOT MATCHED THEN INSERT (datum, {spalte}) VALUES (q.datum, 1);
                """;
            string iListe = string.Join(", ", spalten.Select(c => "i." + c));
            string dListe = string.Join(", ", spalten.Select(c => "d." + c));
            string gleich = $"EXISTS (SELECT {iListe} INTERSECT SELECT {dListe})";   // NULL-sicher vergleichen
            string ganz = $"SELECT i.datum FROM inserted i WHERE i.datum IS NOT NULL AND NOT EXISTS (SELECT 1 FROM deleted d WHERE d.id = i.id AND {gleich}) " +
                          $"UNION SELECT d.datum FROM deleted d WHERE d.datum IS NOT NULL AND NOT EXISTS (SELECT 1 FROM inserted i WHERE i.id = d.id AND {gleich})";
            string text = $"SELECT i.datum FROM inserted i JOIN deleted d ON d.id = i.id WHERE i.datum IS NOT NULL AND {gleich}";
            if (!vorhanden.Contains($"trg_tag_eintrag_{kennung}"))
                yield return $"""
                    CREATE TRIGGER trg_tag_eintrag_{kennung} ON einsatz AFTER INSERT, UPDATE, DELETE AS
                    BEGIN
                        SET NOCOUNT ON;
                    {Merge(ganz, "zaehler")}
                    {Merge(text, "text")}
                    END
                    """;
            foreach (var (t, direkt, spalte) in new[] { ("einsatz_ausruestung", false, "zaehler"), ("einsatz_format", false, "format"), ("bereitschaft", true, "bereit") })
            {
                string quelle = direkt
                    ? "SELECT datum FROM inserted WHERE datum IS NOT NULL UNION SELECT datum FROM deleted WHERE datum IS NOT NULL"
                    : "SELECT e.datum FROM inserted i JOIN einsatz e ON e.id = i.einsatz_id WHERE e.datum IS NOT NULL " +
                      "UNION SELECT e.datum FROM deleted d JOIN einsatz e ON e.id = d.einsatz_id WHERE e.datum IS NOT NULL";
                if (!vorhanden.Contains($"trg_tag_{t}"))
                    yield return $"""
                        CREATE TRIGGER trg_tag_{t} ON {t} AFTER INSERT, UPDATE, DELETE AS
                        BEGIN
                            SET NOCOUNT ON;
                        {Merge(quelle, spalte)}
                        END
                        """;
            }
        }
    }

    /// <summary>
    /// 1.605: Grunddaten-Trigger für einstellung, der die Schlüssel aus EinstellungOhneZaehler überspringt.
    /// Das Kürzel der Muster hängt am Namen: Ändert sich die Liste, wird der Trigger beim Start neu gebaut
    /// und der alte (auch der allgemeine trg_gd_einstellung aus GrunddatenTrigger) gelöscht.
    /// 1.757 (E5): dazu die stillen Merkwerte der Plugins. Bei ihnen ist "_" ein echter Unterstrich
    /// (ESCAPE), sonst stünde er bei LIKE für irgendein Zeichen.
    /// </summary>
    private IEnumerable<string> EinstellungTrigger(HashSet<string> vorhanden, IReadOnlyList<string> still)
    {
        var muster = EinstellungOhneZaehler.Select(m => $"'{m.Replace("'", "''")}'")
                     .Concat(still.Select(a => $"'{a.Replace("_", "!_")}%' ESCAPE '!'")).ToList();
        string kennung = Kuerzel(string.Join("|", EinstellungOhneZaehler.Concat(still.Select(a => a.ToLowerInvariant()))));
        string Zaehlt(string zeile) => string.Join(" AND ", muster.Select(m => $"{zeile}.schluessel NOT LIKE {m}"));
        const string hoch = "UPDATE grunddaten_stand SET zaehler = zaehler + 1 WHERE id = 1";

        foreach (var alt in vorhanden.Where(n => n.StartsWith("trg_gd_einstellung", StringComparison.OrdinalIgnoreCase)
                                                 && !n.EndsWith("_" + kennung, StringComparison.OrdinalIgnoreCase)).ToList())
            yield return $"DROP TRIGGER {alt}";

        if (IstSqlite)
        {
            foreach (var (art, kurz, wann) in new[]
                     {
                         ("INSERT", "ins", Zaehlt("NEW")),
                         ("UPDATE", "upd", $"({Zaehlt("NEW")}) OR ({Zaehlt("OLD")})"),
                         ("DELETE", "del", Zaehlt("OLD")),
                     })
            {
                string name = $"trg_gd_einstellung_{kurz}_{kennung}";
                if (!vorhanden.Contains(name))
                    yield return $"CREATE TRIGGER {name} AFTER {art} ON einstellung WHEN {wann} BEGIN {hoch}; END";
            }
        }
        else if (!vorhanden.Contains($"trg_gd_einstellung_{kennung}"))
        {
            yield return $"""
                CREATE TRIGGER trg_gd_einstellung_{kennung} ON einstellung AFTER INSERT, UPDATE, DELETE AS
                BEGIN
                    SET NOCOUNT ON;
                    IF NOT EXISTS (SELECT 1 FROM inserted i WHERE {Zaehlt("i")})
                       AND NOT EXISTS (SELECT 1 FROM deleted d WHERE {Zaehlt("d")}) RETURN;
                    {hoch};
                END
                """;
        }
    }

    /// <summary>
    /// 1.605 (zweite Tempo-Prüfung N1): Ändert sich ein Urlaubsantrag (Status genehmigt/abgelehnt, Datum
    /// beantragt) oder wird er gelöscht, zählen die Tage seiner Einträge "zaehler" hoch. Dann laden alle
    /// Fenster genau diese Tage neu und zeigen den neuen Status. Ein Trigger in der Datenbank greift bei
    /// jedem Weg, der die Tabelle schreibt, auch bei künftigen.
    /// VBA-Vergleich: Worksheet_Change auf dem Blatt "Urlaub" statt in jedem Makro an das Plan-Blatt denken.
    /// </summary>
    private IEnumerable<string> UrlaubTrigger(HashSet<string> vorhanden)
    {
        if (IstSqlite)
        {
            static string Hoch(string zeile) =>
                $"INSERT OR IGNORE INTO tag_stand (datum) SELECT DISTINCT datum FROM einsatz WHERE urlaubsantrag_id = {zeile}.id AND datum IS NOT NULL; " +
                $"UPDATE tag_stand SET zaehler = zaehler + 1 WHERE datum IN (SELECT datum FROM einsatz WHERE urlaubsantrag_id = {zeile}.id);";
            if (!vorhanden.Contains("trg_tag_urlaubsantrag_upd"))
                yield return $"CREATE TRIGGER trg_tag_urlaubsantrag_upd AFTER UPDATE ON urlaubsantrag BEGIN {Hoch("NEW")} END";
            if (!vorhanden.Contains("trg_tag_urlaubsantrag_del"))
                yield return $"CREATE TRIGGER trg_tag_urlaubsantrag_del AFTER DELETE ON urlaubsantrag BEGIN {Hoch("OLD")} END";
        }
        else if (!vorhanden.Contains("trg_tag_urlaubsantrag"))
        {
            yield return """
                CREATE TRIGGER trg_tag_urlaubsantrag ON urlaubsantrag AFTER UPDATE, DELETE AS
                BEGIN
                    SET NOCOUNT ON;
                    MERGE tag_stand AS z
                    USING (SELECT DISTINCT e.datum FROM einsatz e
                           WHERE e.datum IS NOT NULL
                             AND e.urlaubsantrag_id IN (SELECT id FROM inserted UNION SELECT id FROM deleted)) AS q ON z.datum = q.datum
                    WHEN MATCHED THEN UPDATE SET zaehler = z.zaehler + 1
                    WHEN NOT MATCHED THEN INSERT (datum, zaehler) VALUES (q.datum, 1);
                END
                """;
        }
    }

    /// <summary>Kurzes, immer gleiches Kürzel eines Texts (8 Zeichen, nur Ziffern und a–f).</summary>
    private static string Kuerzel(string text)
    {
        var hash = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(text));
        return Convert.ToHexString(hash, 0, 4).ToLowerInvariant();
    }

}
