// =====================================================================
//  HauptFenster.xaml.cs – was im Hauptfenster passiert
// =====================================================================
//  VBA-Vergleich: Das ist der Code hinter einem UserForm. Jede Funktion
//  mit "_Click" entspricht einer Ereignisprozedur wie
//      Private Sub CommandButton1_Click()
//  Welche Funktion zu welchem Knopf gehört, steht in HauptFenster.xaml
//  (Click="Heute_Click").
// =====================================================================

using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster : Window
{
    // Felder: gelten, solange das Fenster offen ist.
    // VBA-Vergleich: Variablen ganz oben im UserForm-Modul (Dim auf Modulebene).
    private PlanerDatenbank? _db;
    private DateOnly _angezeigterMontag;
    // Die Zeilen der angezeigten Woche. ObservableCollection = eine Liste, die der
    // Tabelle meldet, wenn eine Zeile ausgetauscht wird (nach dem Speichern).
    private ObservableCollection<PlanZeile> _zeilen = new();
    private DataGridColumnHeadersPresenter? _spaltenkoepfe;   // wird beim ersten Scrollen gesucht

    /// <summary>
    /// Baut das Fenster auf (aufgerufen von den Konstruktoren in HauptFenster.Fenster.cs).
    /// startTag: welche Woche zuerst angezeigt wird.
    /// </summary>
    private void Aufbauen(DateOnly startTag)
    {
        // Einstellungen ZUERST lesen: Die Tabelle muss schon beim Aufbau des
        // Fensters wissen, wie sie sich gegenüber Bedienungshilfen verhält.
        Einstellungen? einstellungen = null;
        Exception? startfehler = null;
        try
        {
            einstellungen = Einstellungen.Laden();
            if (OfflineKopie.Modus) OfflineKopie.Umstellen(einstellungen);   // 1.327: Netz weg, nur lesen (HauptFenster.Offline.cs)
            if (Uebungsmodus.Aktiv) Uebungsmodus.Umstellen(einstellungen);   // 1.475: Beispieldatenbank nur für diesen Lauf
            if (Testmodus.Aktiv) Testmodus.Umstellen(einstellungen);         // 1.671: Kopie der echten DB, gespieltes Datum
            PlanTabelle.Modus = PlanTabelle.ModusAusText(einstellungen.Bedienungshilfen);
            Leistungsprotokoll.Schalten(einstellungen.Leistungsprotokoll);   // 1.210, schaltet nur beim ersten Fenster
        }
        catch (Exception fehler)
        {
            startfehler = fehler;   // merken und zeigen, sobald das Fenster steht
        }

        // 1.291: Jeder Schritt beim Öffnen wird gemessen (Messprotokoll, ab 50 ms), damit man sieht,
        // wo die etwa 6 Sekunden beim Öffnen eines weiteren Fensters hängen.
        // Baut das Fenster aus HauptFenster.xaml auf
        using (Leistungsprotokoll.Messen("Fenster öffnen: Aufbau aus XAML")) InitializeComponent();
        // Vorgaben für die Tageszeile, SchmalAnpassen (HauptFenster.Schmal.cs) rechnet sie später nach
        Resources["TagNameBreite"] = 154.0;   // Rand 16 + B 20 + Name 124 - 6
        Resources["TagKopfKante"] = new Thickness(14, 0, 0, 0);
        VersionAnzeige.Text = Programmversion.Text;   // unten rechts, z. B. "Version 1.18 vom 27.11.2026"
        MeldungenMitschreiben();   // 1.247: jede Meldung der Statuszeile merken (HauptFenster.Statusliste.cs)

        // Obere Leiste: bei schmalem Fenster stufenweise zusammenrücken (HauptFenster.Leiste.cs).
        // Auch wenn rechts das Namensfeld erscheint oder ein Text sich ändert.
        Loaded += (_, _) => LeisteAnpassen();
        Loaded += (_, _) => OutlookKalenderStarten();   // 1.303: Termine in Outlook-Kalender (nur wer es eingeschaltet hat)
        // 1.107: Nach dem Start alle Knöpfe noch einmal mit dem Rahmen dieses Fensters setzen
        // (Zahnrad saß bei manchen Stilen beim Start nicht mittig, nach einem Rahmenwechsel schon)
        Loaded += (_, _) => Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () =>
        {
            Symbole.FensterNeu(this);
            LeisteAnpassen();
        });
        LeisteRechts.SizeChanged += (_, _) => LeisteAnpassen();

        if (einstellungen == null)
        {
            // Typische Ursache: Einstellungsdatei nicht gefunden
            Meldung.Show(startfehler?.Message ?? "Unbekannter Fehler", "Wochenplaner – Start nicht möglich",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
            Statuszeile.Text = "Keine Einstellungen: " + startfehler?.Message;
            return;
        }

        bool testdatenbankNeu;
        using (Leistungsprotokoll.Messen("Fenster öffnen: Testdatenbank prüfen"))
            testdatenbankNeu = TestdatenbankVorbereiten(einstellungen);   // 1.232: Netzlaufwerk
        using (Leistungsprotokoll.Messen("Fenster öffnen: Datenbank verbinden"))
            _db = new PlanerDatenbank(einstellungen);
        if (testdatenbankNeu)
            Meldung.Show("Die gemeinsame Testdatenbank wurde auf dem Netzlaufwerk angelegt (Kopie der Testdatenbank):\n\n" +
                         einstellungen.SqliteDateiVollstaendig() + "\n\n" +
                         "Alle Kollegen mit diesem Planer arbeiten ab jetzt in dieser Datei.",
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
        using (Leistungsprotokoll.Messen("Fenster öffnen: Bearbeiten einrichten (Listen, Rechte)"))
            BearbeitenEinrichten(einstellungen);   // HauptFenster.Bearbeiten.cs
        using (Leistungsprotokoll.Messen("Fenster öffnen: Ansicht einrichten (Haken, Design)"))
            AnsichtEinrichten(einstellungen);      // HauptFenster.Ansicht.cs (Haken WES, NOR ...)

        // Beim Scrollen den Tagesbalken oben nachführen.
        // AddHandler, weil das Ereignis aus dem Inneren der Tabelle kommt.
        Plan.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler(Plan_ScrollChanged));
        Plan.SizeChanged += (_, _) => { ZeilenRahmenSetzen(); FuellerAnpassen(); RandSchattenSetzen(); };   // 1.127: Rand-Schatten
        // 1.98: Maskottchen wächst und schrumpft mit dem Fenster (etwa 15 % der Höhe),
        // rechts neben der Bildlaufleiste, Füße auf dem unteren Rand
        SizeChanged += (_, _) => MaskottchenSetzen();
        Activated += (_, _) => RahmenBeiAktivierung();   // 1.106: Dialoge und Menüs im Rahmen dieses Fensters
        Plan.SelectedCellsChanged += (_, _) => ExcelRahmenSetzen();   // 1.101 Excel-Markierung
        Loaded += (_, _) => PoolVorratEinrichten();   // 1.480: Auftragspool im Hintergrund vorladen (HauptFenster.PoolVorrat.cs)
        Loaded += (_, _) => WachhundEinrichten();   // 1.522: hängenden Fensteraufbau erkennen (HauptFenster.Wachhund.cs)
        Loaded += (_, _) => UrlaubSignalPruefen(sofort: true);
        Loaded += (_, _) => UrlaubKnopfMenue();   // 1.810: Rechtsklick „Eigenen Urlaub beantragen“
        Blinker.Instanz.Starten();   // 1.741: gemeinsamer Takt fürs Blinken in Erledigt (Oberflaeche/Blinker.cs)
        Loaded += (_, _) => OffeneAuftraegeZaehlen(sofort: true);   // 1.671 (HauptFenster.Rueckmeldung.cs)   // 1.499: Knopf "Urlaub !" (HauptFenster.UrlaubSignal.cs)
        Loaded += (_, _) => VerteilungAutomatikStarten();   // 1.525: faire Verteilung, nur wenn eingeschaltet (HauptFenster.Verteilung.cs)
        // 1.723 (Punkt 14): Windows-Kontrastmodus an? Einmal „Maulwurf dunkel“ anbieten (HauptFenster.Kontrast.cs)
        Loaded += (_, _) => Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, KontrastmodusAnbieten);
        Loaded += (_, _) => NetzLageEinrichten();   // 1.592: Netz weg -> Offline-Kopie (HauptFenster.NetzWeg.cs)
        Loaded += (_, _) => OfflineEinrichten();   // 1.327: Offline-Kopie schreiben bzw. rote Warnung (HauptFenster.Offline.cs)
        Loaded += (_, _) =>
        {
            if (OfflineKopie.Modus || Uebungsmodus.Aktiv || Testmodus.Aktiv) return;   // Offline-Kopie/Übung: keine anderen Nutzer, nichts nachladen
            using var m = Leistungsprotokoll.Messen("Fenster öffnen: Mehrnutzer starten");
            MehrnutzerStarten();   // 1.174: andere Nutzer sehen, Änderungen nachladen
        };
        using (Leistungsprotokoll.Messen("Fenster öffnen: Bildschirm, Maus, Touch"))
        {
            BildschirmBeobachten();   // Bildschirm gedreht/umgesteckt: Fenster neu einpassen (HauptFenster.Bildschirm.cs)
            MausZoomEinrichten();   // Strg + Mausrad über Leisten = Blindfisch, Strg + Radklick = 100 %
            SeitenTastenEinrichten();   // 1.365: seitliche Maustasten = Rückgängig/Wiederholen (HauptFenster.Touch.cs)
            AutoRollenEinrichten(); // 1.195: Rad-Klick = Steuerkreuz, rollen in alle Richtungen (HauptFenster.AutoRollen.cs)
            LeistenTouchEinrichten();   // zwei Finger über Knöpfen/Leisten = Blindfisch (HauptFenster.Touch.cs)
            TouchEinrichten();   // Finger: zwei Finger zoomen, lange drücken = Menü (HauptFenster.Touch.cs)
        }

        // Der Kalender holt sich die Feiertage selbst aus der Datenbank
        Kalender.FeiertageLaden = (von, bis) => _db.LadeFeiertage(von, bis);
        // Rückmeldung zählt Arbeitstage ohne freie Feiertage. Je Jahr einmal geladen und gemerkt (Tempo: die
        // Prüfung läuft für jede Zeile im Plan). VBA-Vergleich: Feiertagsliste einmal in ein Dictionary lesen.
        var freiJeJahr = new Dictionary<int, HashSet<DateOnly>>();
        Rueckmeldung.FreierFeiertag = t =>
        {
            if (_db == null) return false;
            if (!freiJeJahr.TryGetValue(t.Year, out var frei))
            {
                frei = _db.LadeFeiertage(new DateOnly(t.Year, 1, 1), new DateOnly(t.Year, 12, 31)).Values
                          .Where(f => f.IstFrei).Select(f => f.Datum).ToHashSet();
                freiJeJahr[t.Year] = frei;
            }
            return frei.Contains(t);
        };
        Kalender.TagGewaehlt += tag =>
        {
            KalenderPopup.IsOpen = false;
            ZeigeWoche(tag, zumTag: true, imHintergrund: true);
        };

        // Beim Start die gewünschte Woche zeigen (Hauptfenster: heute, beim heutigen Tag)
        using (Leistungsprotokoll.Messen("Fenster öffnen: erste Woche zeigen"))
            ZeigeWoche(startTag, zumTag: true);
    }

    /// <summary>Das heutige Datum (ohne Uhrzeit).</summary>
    private static DateOnly Heute() => Datumshilfe.Heute;

    /// <summary>
    /// Lädt die Woche, in der "tag" liegt, und zeigt sie an.
    /// Das ist die zentrale Funktion des Fensters.
    /// zumTag = true: zur Überschrift von "tag" scrollen (Heute, Datum, Kalender);
    /// sonst beginnt die Anzeige beim Montag (Woche vor/zurück, KW-Leiste).
    /// </summary>
    /// <param name="imHintergrund">1.253: Blättern (Knöpfe, Bild auf/ab, Kalender ...): Ist die Woche noch nicht
    /// gemerkt, wird sie im Hintergrund geladen; die Oberfläche bleibt bedienbar und zeigt sie, sobald sie da ist.</param>
    /// <param name="vorab">1.253: schon im Hintergrund geladene Woche (mit Stand), nur noch anzeigen.</param>
    private void ZeigeWoche(DateOnly tag, bool zumTag = false, bool imHintergrund = false,
                            (WochenplanErgebnis Ergebnis, string? Stand)? vorab = null)
    {
        if (_db == null) return;
        if (Verbindungslage.Weg) imHintergrund = false;   // 1.592: Offline-Kopie ist lokal und schnell
        if (vorab == null) _ladeNummer++;   // 1.253: ein noch laufendes Laden im Hintergrund ist damit überholt
        using var messung = Leistungsprotokoll.Messen("Woche zeigen");   // 1.210

        // Sanduhr anzeigen, solange geladen wird (wie Application.Cursor = xlWait)
        Mouse.OverrideCursor = Cursors.Wait;
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        try
        {
            // Wird gerade eine Zelle bearbeitet? Erst speichern, dann wechseln.
            Plan.CommitEdit(DataGridEditingUnit.Row, true);

            // Andere Woche: angeforderte leere Zusatzzeilen gelten nicht mehr
            if (Datumshilfe.Montag(tag) != _angezeigterMontag) _extraZeilen.Clear();

            // 1.181: Woche schon einmal gezeigt? Dann sofort den gemerkten Stand, frisch kommt im Hintergrund
            var gemerkt = GemerkteWoche(Datumshilfe.Montag(tag));
            // 1.253: neue Woche beim Blättern im Hintergrund laden (Netzlaufwerk: 1–3 s, die Oberfläche
            // stand so lange). Danach kommt der Planer mit "vorab" wieder hierher.
            if (gemerkt == null && vorab == null && imHintergrund && _extraZeilen.Count == 0)
            {
                WocheImHintergrundLaden(tag, zumTag);
                return;
            }
            string? standVorher = null;
            WochenplanErgebnis ergebnis;
            bool ausOffline = false;   // 1.592
            if (gemerkt != null) ergebnis = gemerkt;
            else if (vorab is { } v) { ergebnis = v.Ergebnis; standVorher = v.Stand; }
            else if (Verbindungslage.Weg && OfflineDb() is { } offline1)
            {
                // 1.592: Netz weg: gar nicht erst den Server fragen (das hängt bis zum Zeitlimit)
                ergebnis = Wochenplan.Laden(offline1, tag, _extraZeilen, UrlaubSichtJetzt, EigeneFarben);
                ausOffline = true;
            }
            else
            {
                try
                {
                    // 1.250: Stand und Woche in EINEM Lesevorgang (Netzlaufwerk: einmal sperren statt zweimal)
                    using (_db.Lesevorgang())
                    {
                        standVorher = WochenStandLesen(Datumshilfe.Montag(tag));   // 1.185: VOR dem Laden (M5)
                        ergebnis = Wochenplan.Laden(_db, tag, _extraZeilen, UrlaubSichtJetzt, EigeneFarben);
                    }
                }
                catch (Exception netz) when (Verbindungslage.Melden(netz) && OfflineDb() is not null)
                {
                    // 1.592 (Anwender 17.12.2026): Netz weg -> still die Offline-Kopie, roter Hinweis statt Meldungsfenster
                    Fehlerprotokoll.Schreiben("Woche laden (Netz weg)", netz);
                    ergebnis = Wochenplan.Laden(OfflineDb()!, tag, _extraZeilen, UrlaubSichtJetzt, EigeneFarben);
                    ausOffline = true;
                }
            }
            if (gemerkt == null && !ausOffline) WocheMerken(ergebnis);   // Offline-Stand nicht merken (später frisch aus der DB)
            _angezeigterMontag = ergebnis.Montag;
            long msDaten = uhr.ElapsedMilliseconds;   // Datenbank lesen + Zeilen zusammenstellen

            // Die Zeilen an die Tabelle geben. Jede Zeile ist eine PlanZeile;
            // die Spalten holen sich ihre Werte selbst ({Binding ...} in XAML).
            _alleZeilen = MitOutlook(DesignZeilen(InfoZeilenWieExcel(ergebnis.Zeilen)));   // 1.116, 1.161 Outlook, 1.173 Design
            if (gemerkt == null) _wochenStand = standVorher;   // 1.174 (gemerkt: kommt mit dem Auffrischen)
            else { _auffrischNummer++; _auffrischStand = null; }   // ein älteres Auffrischen gilt nicht mehr
            _zeilen = new ObservableCollection<PlanZeile>(Anzeigezeilen(_alleZeilen));   // ohne abgehakte Gruppen, im gewählten Modus
            Plan.ItemsSource = _zeilen;
            SichtAktualisieren();   // 1.146 (HauptFenster.Sichten.cs)
            // 1.249: Messprotokoll an? Dann Tabelle hier gleich aufbauen und die Zeit dafür messen
            if (Leistungsprotokoll.An)
                using (Leistungsprotokoll.Messen($"Woche zeigen: Tabelle aufbauen (Layout, {_zeilen.Count} Zeilen)")) Plan.UpdateLayout();

            // Kopfzeile und Fenstertitel aktualisieren
            var (kw, jahr) = Datumshilfe.Kalenderwoche(ergebnis.Montag);
            (_kwNummer, _kwJahr) = (kw, jahr);
            KwAnzeigeSetzen();   // je nach Leistenstufe kurz oder lang (HauptFenster.Leiste.cs)
            AnzeigeZeitraum.Text = $"{Datumshilfe.Anzeige(ergebnis.Montag)} – {Datumshilfe.Anzeige(ergebnis.Montag.AddDays(6))}";
            _kwTitel = $"KW {kw} / {jahr}";
            TitelSetzen();   // "Wochenplaner – KW 48 / 2026", bei Zusatzfenstern mit Namen (HauptFenster.Fenster.cs)
            EingabeDatum.Text = Datumshilfe.Anzeige(tag);
            KwLeisteAufbauen(ergebnis.Montag);
            TagOben.Visibility = Visibility.Collapsed;   // erscheint wieder beim Scrollen

            // Zum gewünschten Tag scrollen (oder nach oben zum Montag).
            // Erst wenn die Tabelle die neuen Zeilen aufgebaut hat (Priorität "Loaded"),
            // sonst gibt es noch nichts zum Hinscrollen (z. B. beim Programmstart).
            DateOnly ziel = zumTag ? tag : ergebnis.Montag;
            _ankerTag = null;   // 1.601: neuer Sprung, auch zum selben Tag: Anker frisch für 2 Minuten
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => ScrolleZuTag(ziel));
            if (gemerkt != null)
            {
                // erst nach dem Zeichnen losschicken, damit die Woche wirklich sofort da ist
                var montag = ergebnis.Montag;
                Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () => WocheImHintergrundAuffrischen(montag));
            }
            long msTabelle = uhr.ElapsedMilliseconds;   // bis hier: Zeilen an die Tabelle übergeben

            // Statuszeile erst füllen, wenn WPF fertig gezeichnet hat.
            // BeginInvoke mit ContextIdle läuft erst danach (wie DoEvents,
            // nur gezielt "wenn du fertig bist"). So ist die Zeit ehrlich.
            Statuszeile.Text = "Lade …";
            // 1.246: danach die Nachbarwochen schon im Hintergrund laden (HauptFenster.Wochenspeicher.cs)
            var gezeigt = ergebnis.Montag;
            Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, () => NachbarnVorladen(gezeigt));
            Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () =>
            {
                uhr.Stop();
                Statuszeile.Text =
                    BenutzerText() +
                    $"{ergebnis.AnzahlEinsaetze} Einträge   ·   " +
                    (gemerkt != null ? "gemerkter Stand, wird aufgefrischt …   ·   " : "") +
                    // Aufgeteilt, damit man sieht, wo die Zeit bleibt:
                    //   Daten    = Datenbank lesen und Zeilen zusammenstellen (Wochenplan.Laden)
                    //   Tabelle  = Zeilen übergeben, Kopf und KW-Leiste
                    //   Zeichnen = WPF baut die Zellen und zeichnet sie (meist der größte Teil)
                    $"geladen in {uhr.ElapsedMilliseconds} ms (Daten {msDaten} · Tabelle {msTabelle - msDaten} · " +
                    $"Zeichnen {uhr.ElapsedMilliseconds - msTabelle})   ·   " +
                    $"Bedienungshilfen: {PlanTabelle.ModusBeschreibung()}   ·   " +
                    _db.Beschreibung;
            });
        }
        catch (Exception fehler) when (Verbindungslage.Melden(fehler))
        {
            // 1.592: Netz weg und keine Offline-Kopie: kein Meldungsfenster, Hinweis unten
            Fehlerprotokoll.Schreiben("Woche laden (Netz weg, keine Offline-Kopie)", fehler);
            Statuszeile.Text = $"Keine Verbindung zur Datenbank ({DateTime.Now:HH:mm:ss}). Die Woche wird geladen, sobald das Netz wieder da ist.";
        }
        catch (Exception fehler)
        {
            Meldung.Show("Die Woche konnte nicht geladen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        finally
        {
            // "finally" läuft immer, auch nach einem Fehler: Sanduhr wieder weg
            Mouse.OverrideCursor = null;
        }
    }

    /// <summary>
    /// Scrollt so, dass die Überschrift von "tag" ganz oben steht.
    ///
    /// Warum so umständlich? Die Tabelle baut nur die sichtbaren Zeilen auf
    /// (Virtualisierung) und kennt deshalb die Höhe der anderen Zeilen nicht;
    /// sie schätzt sie. Springt man weit, landet man darum oft etwas daneben
    /// (z. B. beim Samstag statt beim Dienstag). Deshalb:
    ///   1. grob hinscrollen (ScrollIntoView),
    ///   2. nachmessen, wo die Überschrift wirklich steht,
    ///   3. um genau diesen Unterschied nachschieben, bis sie oben steht.
    /// VBA-Vergleich: wie ActiveWindow.ScrollRow, nur dass man die Zeilenhöhen
    /// erst beim Hinsehen erfährt und darum ein paarmal nachkorrigiert.
    /// </summary>
    // 1.333 (Meldung 05.12.2026: "startet beim heutigen Datum, aber weit runtergescrollt"):
    // Nach dem Hinscrollen kommen oft noch Zeilen dazu oder fallen weg (Outlook-Termine, frisch geladene
    // Woche statt der gemerkten). Dann stand der Tag nicht mehr oben. Darum den Tag merken, bis die Person
    // selbst scrollt, klickt oder tippt, und nach jedem Austausch der Zeilen wieder hin.
    // VBA-Vergleich: nach dem Nachladen noch einmal Application.Goto auf die Tageszeile.
    private DateOnly? _ankerTag;
    private DateTime _ankerBis;
    private bool _ankerEingerichtet;

    private void AnkerEinrichten()
    {
        if (_ankerEingerichtet) return;
        _ankerEingerichtet = true;
        void Los(object? _, EventArgs __) => _ankerTag = null;
        Plan.PreviewMouseDown += Los;
        Plan.PreviewMouseWheel += Los;
        Plan.PreviewKeyDown += Los;
        Plan.PreviewTouchDown += Los;
        // Beim Programmstart bekommt das Fenster erst NACH dem Hinscrollen seine endgültige Größe
        // (Vollbild/gemerkte Größe, Leisten bauen sich auf). Dann stimmt die Stelle nicht mehr:
        // bei Größenänderung, beim ersten Zeichnen und kurz danach noch einmal hin.
        Plan.SizeChanged += (_, _) => AnkerNachholen(immer: true);
        ContentRendered += (_, _) => AnkerNachholen(immer: true);
        var nachher = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1.5) };
        int runden = 0;
        nachher.Tick += (_, _) => { AnkerNachholen(immer: true); if (++runden >= 3) nachher.Stop(); };
        nachher.Start();
        // 1.600 (Anwender 17.12.2026: "öffnet am richtigen Tag und verrutscht dann noch mal"):
        // Zeilen ändern auch OHNE Austausch noch ihre Höhe (Outlook-Termine, Nachladen; Laden dauerte
        // über Azure 20 s). Darum jede Sekunde nachmessen und, wenn der Tag nicht mehr oben steht,
        // still nachschieben, solange niemand selbst scrollt, klickt oder tippt (höchstens 2 Minuten).
        var waechter = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1) };
        waechter.Tick += (_, _) =>
        {
            if (_ankerTag is not DateOnly tag || DateTime.Now > _ankerBis) return;
            if (Plan.CurrentCell.Item != null) return;
            var kopf = _zeilen.FirstOrDefault(z => z.Art == Zeilenart.Tageskopf && z.Datum == tag);
            if (kopf == null || PlanScroller() is not { } roller) return;
            if (kopf == _zeilen[0]) { if (roller.VerticalOffset > 0.5) roller.ScrollToVerticalOffset(0); return; }
            if (Plan.ItemContainerGenerator.ContainerFromItem(kopf) is not DataGridRow zeile) { ScrolleZuTag(tag); return; }
            if (Math.Abs(AbstandUnterKoepfen(zeile)) >= 1) ScrolleZuTag(tag);
        };
        waechter.Start();
    }

    /// <summary>Nach einem Austausch der Zeilen: steht noch ein gemerkter Tag an, wieder dorthin.</summary>
    private void AnkerNachholen(bool immer = false)
    {
        if (_ankerTag is not DateOnly tag || DateTime.Now > _ankerBis || (!immer && Plan.CurrentCell.Item != null)) return;
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => { if (_ankerTag == tag) ScrolleZuTag(tag); });
    }

    private void ScrolleZuTag(DateOnly tag)
    {
        AnkerEinrichten();
        if (_ankerTag != tag) _ankerBis = DateTime.Now.AddSeconds(120);   // 1.600: 30 s reichten bei langsamem Laden nicht
        _ankerTag = tag;
        if (_zeilen.Count == 0) return;
        var kopf = _zeilen.FirstOrDefault(z => z.Art == Zeilenart.Tageskopf && z.Datum == tag) ?? _zeilen[0];

        PlanScroller();
        if (kopf == _zeilen[0] || _planScroller == null)
        {
            if (_planScroller != null) { _planScroller.ScrollToVerticalOffset(0); return; }   // 1.602: ganz oben = fertig
            Plan.ScrollIntoView(kopf);
            return;
        }

        // 1. grob: erst ans Ende, dann zum Tag (so landet er eher oben als unten)
        Plan.ScrollIntoView(_zeilen[^1]);   // [^1] = letztes Element
        Plan.UpdateLayout();                 // erst fertig scrollen lassen
        Plan.ScrollIntoView(kopf);
        Plan.UpdateLayout();

        // 2. + 3. nachmessen und nachschieben (höchstens 6 Mal)
        for (int versuch = 0; versuch < 6; versuch++)
        {
            if (Plan.ItemContainerGenerator.ContainerFromItem(kopf) is not DataGridRow zeile)
            {
                Plan.ScrollIntoView(kopf);   // noch nicht gebaut: nochmal grob hin
                Plan.UpdateLayout();
                continue;
            }
            // Wo steht die Überschrift gerade, gemessen an der Unterkante der Spaltenköpfe?
            double abweichung = AbstandUnterKoepfen(zeile);
            if (Math.Abs(abweichung) < 1) break;      // steht oben: fertig
            _planScroller.ScrollToVerticalOffset(_planScroller.VerticalOffset + abweichung);
            Plan.UpdateLayout();
        }
    }

    /// <summary>Höhe der Spaltenköpfe ("Name", "Org" ...); darunter beginnen die Zeilen.</summary>
    private double Spaltenkopfhoehe()
    {
        // 1.602: nach einem Designwechsel baut WPF die Tabelle neu auf, die gemerkten Teile hängen dann
        // nicht mehr drin (falsche Höhe) -> neu suchen
        if (_spaltenkoepfe != null && !_spaltenkoepfe.IsDescendantOf(Plan)) _spaltenkoepfe = null;
        _spaltenkoepfe ??= SucheKind<DataGridColumnHeadersPresenter>(Plan);   // "??=" = nur suchen, wenn noch leer
        return _spaltenkoepfe?.ActualHeight ?? 24;
    }

    /// <summary>1.602: Bildlauf der Tabelle, frisch gesucht, falls nach einem Designwechsel nicht mehr drin.</summary>
    private ScrollViewer? PlanScroller()
    {
        if (_planScroller != null && !_planScroller.IsDescendantOf(Plan)) _planScroller = null;
        return _planScroller ??= SucheKind<ScrollViewer>(Plan);
    }

    /// <summary>
    /// 1.602: Wie weit steht die Zeile unter (+) bzw. über (−) der Unterkante der Spaltenköpfe?
    /// Beides in Koordinaten der Tabelle gemessen (vorher: Zeile im Bildlauf minus Kopfhöhe; stimmte nicht,
    /// wenn ein Design oben Rand/Abstand hat).
    /// </summary>
    private double AbstandUnterKoepfen(DataGridRow zeile)
    {
        double zeileOben = zeile.TranslatePoint(new Point(0, 0), Plan).Y;
        Spaltenkopfhoehe();
        double koepfeUnten = _spaltenkoepfe is { } k && k.ActualHeight > 0
            ? k.TranslatePoint(new Point(0, k.ActualHeight), Plan).Y
            : (PlanScroller()?.TranslatePoint(new Point(0, 0), Plan).Y ?? 0) + 24;
        return zeileOben - koepfeUnten;
    }

    // -----------------------------------------------------------------
    //  KW-Leiste unten: Knöpfe von 4 Wochen vor bis 10 Wochen nach der
    //  angezeigten Woche. Die angezeigte Woche ist dunkelblau, die
    //  heutige hat einen orangen Rahmen.
    //  VBA-Vergleich: wie Blattregister, nur immer passend zur Woche.
    // -----------------------------------------------------------------
    private void KwLeisteAufbauen(DateOnly angezeigterMontag)
    {
        KwLeiste.Children.Clear();
        DateOnly heuteMontag = Datumshilfe.Montag(Heute());

        for (int i = -4; i <= 10; i++)
        {
            DateOnly montag = angezeigterMontag.AddDays(7 * i);
            var (kw, jahr) = Datumshilfe.Kalenderwoche(montag);

            var knopf = new Button
            {
                Content = _kwNurZahl ? $"{kw}" : $"KW {kw}",   // schmales Fenster: nur die Zahl
                ToolTip = $"KW {kw} / {jahr}:  {Datumshilfe.Anzeige(montag)} – {Datumshilfe.Anzeige(montag.AddDays(6))}",
                Style = (Style)FindResource("KwKnopf"),
                Tag = montag          // Tag = "Ablage": welcher Montag gehört zum Knopf
            };

            if (i == 0)
            {
                knopf.SetResourceReference(BackgroundProperty, "KwAktivFarbe");   // 1.88: Farbe aus dem Rahmenstil
                knopf.Foreground = Brushes.White;
                knopf.FontWeight = FontWeights.Bold;
            }
            if (montag == heuteMontag)
            {
                knopf.SetResourceReference(BorderBrushProperty, "KwHeuteFarbe");
                knopf.BorderThickness = new Thickness(2);
                knopf.ToolTip += "  (diese Woche)";
            }
            // Neues Jahr: kleiner Abstand vor KW 1, damit man den Wechsel sieht
            if (kw == 1 && i > -4)
                knopf.Margin = new Thickness(10, 0, 3, 0);

            if (_kwNurZahl) knopf.MinWidth = 30;
            knopf.Click += (sender, e) => ZeigeWoche((DateOnly)((Button)sender).Tag, imHintergrund: true);
            KwLeiste.Children.Add(knopf);
        }
        KwKnoepfeKuerzen();
    }

    private void KwBereich_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        if (e.WidthChanged) KwKnoepfeKuerzen();
    }

    /// <summary>
    /// Ursprünglich gedacht: kein Bildlauf in der KW-Leiste, bei wenig Platz einfach weniger KWs.
    /// Ausgehend von der angezeigten Woche kommen abwechselnd Wochen danach (bevorzugt) und davor
    /// dazu, solange sie in die Breite passen; der Rest wird ausgeblendet.
    /// VBA-Vergleich: wie Spalten ausblenden, bis die Tabelle auf die Seite passt.
    /// </summary>
    private void KwKnoepfeKuerzen()
    {
        var knoepfe = KwLeiste.Children.OfType<Button>().ToList();
        double frei = KwBereich.ActualWidth;
        if (knoepfe.Count == 0 || frei <= 0) return;
        int aktiv = Math.Max(0, knoepfe.FindIndex(k => k.Tag is DateOnly m && m == _angezeigterMontag));
        if (aktiv >= knoepfe.Count) aktiv = 0;
        var breite = new double[knoepfe.Count];
        for (int i = 0; i < knoepfe.Count; i++)
        {
            knoepfe[i].Visibility = Visibility.Visible;
            knoepfe[i].Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            breite[i] = knoepfe[i].DesiredSize.Width;   // mit Rand (Margin)
        }
        int von = aktiv, bis = aktiv;
        double summe = breite[aktiv];
        // Reihenfolge: zwei Wochen nach vorn, eine zurück, ...
        int schritt = 0;
        while (von > 0 || bis < knoepfe.Count - 1)
        {
            bool vor = bis < knoepfe.Count - 1 && (schritt % 3 != 2 || von == 0);
            int neu = vor ? bis + 1 : von - 1;
            if (summe + breite[neu] > frei) break;
            summe += breite[neu];
            if (vor) bis = neu; else von = neu;
            schritt++;
        }
        for (int i = 0; i < knoepfe.Count; i++)
            knoepfe[i].Visibility = i >= von && i <= bis ? Visibility.Visible : Visibility.Collapsed;
    }

    // -----------------------------------------------------------------
    //  Tagesbalken oben: Beim Scrollen zeigt er den Tag der obersten
    //  sichtbaren Zeile. So weiß man immer, wo man ist.
    // -----------------------------------------------------------------
    private void Plan_ScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        if (_andere.Count > 0) Dispatcher.BeginInvoke(DispatcherPriority.Loaded, AndereZeichnen);   // 1.174
        ZeilenRahmenSetzen();   // Rahmen um die aktuelle Zeile mitscrollen (HauptFenster.Extras.cs)
        EintragLeuchtenSetzen();   // 1.371 (Wunsch 05.12.2026): Leuchten nach "Im Plan zeigen" mitscrollen (HauptFenster.EintragZeigen.cs)
        TagRandPlanen();        // senkrechtes Datum am Rand (Old Robert, HauptFenster.TagRand.cs)
        if (e.ViewportHeightChange != 0 || e.ViewportWidthChange != 0 || e.ExtentWidthChange != 0) MaskottchenSetzen();
        if (e.ViewportWidthChange != 0) FuellerAnpassen();   // Füllspalte bis zum Rand (HauptFenster.Ansicht.cs)

        // Seitlich gescrollt: Text der Tagesüberschriften um genau so viel zurückschieben,
        // dann bleibt er stehen wie der Balken oben (sonst wanderte nur der heutige mit)
        // Jedes Mal ein neues Objekt: WPF "friert" das alte ein, sobald es in der Vorlage benutzt wird
        // (dann wäre es schreibgeschützt). DynamicResource gibt das neue an alle Überschriften weiter.
        if (e.HorizontalChange != 0)
            Resources["TagKopfVerschiebung"] = new TranslateTransform(e.HorizontalOffset, 0);

        // Nur senkrechtes Scrollen und Größenänderungen interessieren
        if (e.VerticalChange == 0 && e.ViewportHeightChange == 0 && e.ExtentHeightChange == 0)
            return;

        // Ganz oben braucht es keinen Balken: da steht die echte Überschrift.
        // Old Robert (Datum senkrecht am Rand): nie, im Excel bleibt auch nichts stehen (1.94)
        if (e.VerticalOffset < 1 || Wirksam?.TagSenkrecht == true)
        {
            TagOben.Visibility = Visibility.Collapsed;
            return;
        }

        // Höhe der Spaltenköpfe ("Name", "Org" ...): darunter beginnt der Balken
        double kopfHoehe = Spaltenkopfhoehe();

        // Welche Zeile liegt direkt unter den Spaltenköpfen?
        // InputHitTest = "was liegt an diesem Punkt?" Der Balken selbst
        // ist durchlässig (IsHitTestVisible=False), also trifft es die Tabelle.
        var getroffen = Plan.InputHitTest(new Point(5, kopfHoehe + 2)) as DependencyObject;
        var zeile = SucheEltern<DataGridRow>(getroffen);
        if (zeile?.Item is not PlanZeile planZeile)
            return;

        // 1.661 (Anwender 23.12.2026): Beginnt der nächste Tag schon unter dem Balken, würde der Balken
        // (noch mit dem Vortag) dessen echte Überschrift verdecken. Dann Balken weg; sobald die Überschrift
        // oben angekommen ist, zeigt er den neuen Tag. Prüfpunkt = Unterkante des Balkens.
        // VBA-Vergleich: fixierte Zeile ausblenden, wenn die nächste Überschrift schon darunter steht.
        double balken = TagOben.ActualHeight > 0 ? TagOben.ActualHeight : 28;
        var darunter = SucheEltern<DataGridRow>(Plan.InputHitTest(new Point(5, kopfHoehe + balken - 1)) as DependencyObject);
        if (darunter?.Item is PlanZeile naechste && naechste.Datum != planZeile.Datum)
        {
            TagOben.Visibility = Visibility.Collapsed;
            return;
        }

        TagOben.Content = planZeile;
        // Rechts genau so viel frei lassen, wie die Bildlaufleiste wirklich breit ist
        // (unsere ist schmaler als die von Windows, sonst entsteht ein Spalt)
        TagOben.Margin = new Thickness(0, kopfHoehe, BreiteSenkrechteLeiste(), 0);
        TagOben.Visibility = Visibility.Visible;
    }

    /// <summary>1.98/1.99: Maskottchen etwa 15 % der Fensterhöhe, rechts neben der senkrechten Bildlaufleiste.
    /// Ist unten eine waagrechte Bildlaufleiste zu sehen, steht es auf ihr, sonst auf dem Rand.</summary>
    private void MaskottchenSetzen()
    {
        // 1.112: Das Bild liegt im gezoomten Bereich. Durch den Zoom teilen, dann bleibt es
        // beim Zoomen gleich groß und hängt nur an der Fenstergröße (Wunsch 29.11.2026)
        double zoom = PlanZoom.ScaleY > 0 ? PlanZoom.ScaleY : 1;
        // Ein Design kann sein Eckbild größer oder kleiner wünschen (EckbildGroesse, 1 = normal)
        double faktor = Wirksam?.EckbildGroesse is > 0 and var g ? g : 1;
        Maskottchen.Height = Math.Max(40, ActualHeight * 0.15 * faktor) / zoom;
        // 1.154: In einer Sicht (Horizontal ...) liegt das Bild über der Sicht-Ebene, neben deren Bildlaufleisten
        Panel.SetZIndex(Maskottchen, _sicht != null ? 1001 : 0);
        if (_sicht != null)
        {
            // 1.157: wie im Plan auf der waagrechten Bildlaufleiste der Sicht stehen (sonst auf dem Boden),
            // rechts neben der senkrechten. Die Sicht wird mitgezoomt, darum zählt die echte Größe.
            double rechts = 4, boden = 0;
            // 1.297: im My-Planer hat jede Ansicht ihren eigenen Bildlauf
            var sichtRoller = _sicht == "MyPlaner" ? _myPlaner?.Roller : _sichtRoller;
            if (sichtRoller != null)
            {
                if (SucheLeiste(sichtRoller, Orientation.Vertical) is { IsVisible: true } s) rechts += s.ActualWidth;
                if (SucheLeiste(sichtRoller, Orientation.Horizontal) is { IsVisible: true } w) boden = w.ActualHeight;
            }
            Maskottchen.Margin = new Thickness(0, 0, rechts, boden);
            return;
        }
        _waagrechteLeiste ??= SucheLeiste(Plan, Orientation.Horizontal);
        double unten = _waagrechteLeiste is { IsVisible: true } l
            ? l.TransformToAncestor(Plan).TransformBounds(new Rect(l.RenderSize)).Height   // wie gezeichnet (Zoom)
            : 0;
        Maskottchen.Margin = new Thickness(0, 0, BreiteSenkrechteLeiste() + 4, unten);
    }

    /// <summary>Wie breit ist die senkrechte Bildlaufleiste gerade? 0, wenn sie nicht zu sehen ist.</summary>
    private double BreiteSenkrechteLeiste()
    {
        _senkrechteLeiste ??= SucheLeiste(Plan, Orientation.Vertical);
        if (_senkrechteLeiste is not { IsVisible: true } leiste) return 0;
        // Die Leiste wird beim Zoomen nicht mit vergrößert (siehe SetzeZoom).
        // Deshalb ihre Breite so messen, wie sie in der Tabelle wirklich Platz braucht.
        return leiste.TransformToAncestor(Plan).TransformBounds(new Rect(leiste.RenderSize)).Width;
    }

    private ScrollBar? _senkrechteLeiste, _waagrechteLeiste;

    /// <summary>Sucht in der Tabelle die Bildlaufleiste mit der gewünschten Richtung.</summary>
    private static ScrollBar? SucheLeiste(DependencyObject element, Orientation richtung)
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
        {
            var kind = VisualTreeHelper.GetChild(element, i);
            if (kind is ScrollBar leiste && leiste.Orientation == richtung) return leiste;
            var tiefer = SucheLeiste(kind, richtung);
            if (tiefer != null) return tiefer;
        }
        return null;
    }

    /// <summary>Geht im Aufbau des Fensters nach oben, bis ein Element vom Typ T kommt.</summary>
    private static T? SucheEltern<T>(DependencyObject? element) where T : DependencyObject
    {
        while (element != null && element is not T)
            element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element);
        return element as T;
    }

    /// <summary>Sucht im Inneren eines Elements das erste Element vom Typ T.</summary>
    private static T? SucheKind<T>(DependencyObject element) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
        {
            var kind = VisualTreeHelper.GetChild(element, i);
            if (kind is T gefunden) return gefunden;
            var tiefer = SucheKind<T>(kind);
            if (tiefer != null) return tiefer;
        }
        return null;
    }

    // -----------------------------------------------------------------
    //  Knöpfe der Navigationsleiste
    // -----------------------------------------------------------------
    private void WocheZurueck_Click(object sender, RoutedEventArgs e) => ZeigeWoche(_angezeigterMontag.AddDays(-7), imHintergrund: true);
    private void WocheVor_Click(object sender, RoutedEventArgs e)     => ZeigeWoche(_angezeigterMontag.AddDays(7), imHintergrund: true);
    private void Heute_Click(object sender, RoutedEventArgs e)        => ZeigeWoche(Heute(), zumTag: true, imHintergrund: true);

    /// <summary>Enter im Datumsfeld springt in die Woche.</summary>
    private void EingabeDatum_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            DatumAusEingabeZeigen();
            e.Handled = true;
        }
    }

    /// <summary>Liest das Datumsfeld (auch Kurzeingaben wie 0510) und zeigt die Woche.</summary>
    private void DatumAusEingabeZeigen()
    {
        if (Datumshilfe.VersucheEingabe(EingabeDatum.Text, Heute(), out DateOnly datum))
        {
            ZeigeWoche(datum, zumTag: true, imHintergrund: true);
        }
        else
        {
            Meldung.Show("Das Datum wurde nicht erkannt.\n\nBeispiele: 05.10.2026, 5.10.26, 5.10., 0510",
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            EingabeDatum.SelectAll();
            EingabeDatum.Focus();
        }
    }

    // -----------------------------------------------------------------
    //  Kalender aufklappen (Knopf 📅 neben dem Datumsfeld)
    // -----------------------------------------------------------------
    private void Kalender_Click(object sender, RoutedEventArgs e)
    {
        // Mit dem Monat des eingetippten Datums öffnen, sonst mit der angezeigten Woche
        DateOnly start = Datumshilfe.VersucheEingabe(EingabeDatum.Text, Heute(), out var d) ? d : _angezeigterMontag;
        Kalender.Zeigen(start, _angezeigterMontag);
        // Ist das Datumsfeld wegen Platzmangel ausgeblendet, hängt der Kalender am Knopf
        KalenderPopup.PlacementTarget = EingabeDatum.IsVisible ? EingabeDatum : KnopfKalender;
        KalenderPopup.IsOpen = true;
    }

    // -----------------------------------------------------------------
    //  Einfacher Klick auf den farbigen Rand links oder auf eine
    //  Tagesüberschrift -> KW-Übersicht (in Excel war es ein Doppelklick)
    // -----------------------------------------------------------------
    private void Plan_MausLosgelassen(object sender, MouseButtonEventArgs e)
    {
        if (_formatPinsel != null) Dispatcher.BeginInvoke(FormatPinselAnwenden);   // 1.191: Format übertragen (Menüband)
        var element = e.OriginalSource as DependencyObject;
        var zelle = SucheEltern<DataGridCell>(element);
        var zeile = SucheEltern<DataGridRow>(element);

        if (zelle?.Column == SpalteRand || zelle?.Column == SpalteRandRechts || zeile?.Item is PlanZeile { Art: Zeilenart.Tageskopf })
        {
            e.Handled = true;
            KwUebersichtZeigen();
            return;
        }
        LinkNachKlickOeffnen(zelle);    // 1.805: Link erst beim Loslassen (HauptFenster.Extras.cs)
        ListeNachKlickOeffnen(zelle);   // HauptFenster.Extras.cs
    }

    // -----------------------------------------------------------------
    //  Doppelklick in der Tabelle (wie Workbook_SheetBeforeDoubleClick):
    //    * Produkt         -> Auftragsordner im lokalen OneDrive öffnen
    //    * Name            -> weitere Zeile für diese Person
    //    * B               -> Bereitschaft an/aus
    //    * Eingetragen von -> eigener Name und Uhrzeit
    //    * Auftrag/Tätigkeit mit Nummer -> Auftrag nachschlagen (HauptFenster.Auftrag.cs)
    //    * Ort/Auftrag leer -> Fenster "Link bearbeiten"
    //  (die letzten drei stehen in HauptFenster.Bearbeiten.cs)
    // -----------------------------------------------------------------
    /// <summary>1.489: Zeitpunkt des letzten Doppelklicks (verzögerte Auswahlliste in HauptFenster.Extras.cs).</summary>
    private long _letzterDoppelklick;

    private void Plan_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        _letzterDoppelklick = Environment.TickCount64;
        // 1.231: Doppeltippen mit Finger oder Stift erkennt HauptFenster.Touch.cs selbst (großzügiger als
        // Windows). Den Doppelklick, den Windows daraus zusätzlich macht, hier nur noch schlucken.
        if (e.StylusDevice != null && Environment.TickCount64 - _doppelGetipptUm < 1000) { e.Handled = true; return; }
        if (Doppelklick(e.OriginalSource as DependencyObject)) e.Handled = true;
    }

    /// <summary>Was ein Doppelklick (Maus) oder Doppeltippen (Finger, Stift) auf diese Stelle im Plan tut. true = erledigt.</summary>
    private bool Doppelklick(DependencyObject? element)
    {
        bool erledigt = false;
        var zelle = SucheEltern<DataGridCell>(element);
        var zeile = SucheEltern<DataGridRow>(element);
        if (zelle?.Column is not PlanSpalte spalte || zeile?.Item is not PlanZeile planZeile) return false;
        // 1.164: Outlook-Zeile: Termin für alle sichtbar in den Plan eintragen (HauptFenster.Outlook.cs)
        if (planZeile.IstOutlook)
        {
            erledigt = true;
            Dispatcher.BeginInvoke(() => OutlookUebernehmen(planZeile));
            return true;
        }

        // Der Doppelklick wird jetzt "vorab" (Preview) abgefangen, also bevor die Zelle den
        // zweiten Klick bekommt. Vorher hat bei einer noch nicht markierten Zelle der zweite
        // Klick das Bearbeiten gestartet und den Doppelklick verschluckt (darum ging z. B.
        // Produkt erst nach einem Klick vorher). Wird gerade getippt, gehört der Doppelklick
        // aber dem Eingabefeld (Wort markieren).
        //
        // Ausnahme: War die Zelle schon markiert, hat der ERSTE Klick des Doppelklicks das
        // Bearbeiten gestartet. Dann gilt der Doppelklick trotzdem, aber nur, wenn wir ihn
        // auch verwenden (Aktion unten); das Bearbeiten wird dafür zurückgenommen.
        if (zelle.IsEditing)
        {
            bool geradeErstPerKlick = _bearbeitenPerKlick != 0
                && Environment.TickCount64 - _bearbeitenPerKlick <= GetDoubleClickTime() + 100;
            if (!geradeErstPerKlick || !DoppelklickHatAktion(spalte, planZeile)) return false;
            Plan.CancelEdit(DataGridEditingUnit.Row);
        }

        // 1.489: Doppelklick-Aktion eines Plugins (Firma: "Erledigt" öffnet die Bestellung in Bestellportal)
        if (planZeile.Art != Zeilenart.Tageskopf && Erweiterungen.Auftraege.Doppelklick(spalte.Feld, planZeile) is { } pluginAktion)
        {
            Dispatcher.BeginInvoke(pluginAktion);
            return true;
        }

        switch (spalte.Feld)
        {
            case "Produkt":        erledigt = true; AuftragsordnerOeffnen(planZeile); break;
            // 1.448 (Wunsch 06.12.2026): Zeit mit einem Balken 6 bis 17 Uhr einstellen (Oberflaeche/ZeitBalken.cs)
            case "Zeit" when !Plan.IsReadOnly && Aenderbar(planZeile, spalte):
                erledigt = true;
                Dispatcher.BeginInvoke(() => ZeitBalkenOeffnen(planZeile, spalte, zelle));
                break;
            case "Org" when planZeile.UrlaubBeantragt: erledigt = true; UrlaubDoppelklick(planZeile); break;
            // Doppelklick auf die ID: Skill Tree (HauptFenster.Ausruestung.cs)
            case "IdNummer" when planZeile.MitarbeiterId != null:
                erledigt = true; SkillTreeZeigen(planZeile); break;
            case "Name":           erledigt = true; WeitereZeile(planZeile); break;
            case "Bereitschaft":   erledigt = true; DienstUmschalten(planZeile); break;
            // 1.289: Steht schon jemand drin: Fenster mit allen Änderungen der Zeile (HauptFenster.Verlauf.cs)
            case "EingetragenVon" when planZeile.EinsatzId is int verlaufId && !string.IsNullOrWhiteSpace(planZeile.EingetragenVon):
                erledigt = true; VerlaufZeigen(verlaufId, planZeile); break;
            case "EingetragenVon": erledigt = true; MichEintragen(planZeile); break;
            // Ort/Auftrag leer: Fenster "Link bearbeiten" (Text, Link, bei Ort Koordinaten)
            case "Ort" or "Auftrag" when string.IsNullOrWhiteSpace(spalte.Feld == "Ort" ? planZeile.Ort : planZeile.Auftrag)
                                         && !Plan.IsReadOnly && planZeile.Art != Zeilenart.Tageskopf:
                erledigt = true;
                ZelleAuswaehlen(planZeile, spalte);
                LinkBearbeiten();
                break;
            // 1.805 (Anwender 01.01.2027): Mit Link = bearbeiten wie jede andere Zelle (der Link vom ersten Klick
            // wartet auf die Doppelklick-Zeit und bleibt dann zu). Vorher ging der Link auf und Bearbeiten nur mit F2.
            case "Ort" or "Auftrag" when !string.IsNullOrWhiteSpace(spalte.Feld == "Ort" ? planZeile.OrtLink : planZeile.AuftragLink):
                erledigt = true;
                _linkDruck = null;
                if (Plan.IsReadOnly || !Aenderbar(planZeile, spalte)) break;
                ZelleAuswaehlen(planZeile, spalte);
                Dispatcher.BeginInvoke(() => Plan.BeginEdit());
                break;
            // Nummer in Auftrag/Tätigkeit: nachschlagen (wie DoppelklickAuSTätigkeit); sonst normal bearbeiten
            case "Auftrag" or "Taetigkeit":
                string? nr = spalte.Feld == "Auftrag" ? ErsteZeile(planZeile.Auftrag) : planZeile.Taetigkeit?.Trim();
                if (IstNachschlagbar(nr)) { erledigt = true; AuftragNachschlagen(planZeile, nr!, automatisch: false); }
                break;
        }
        return erledigt;
    }

    /// <summary>
    /// Wunsch 06.12.2026: Was die Person an dem Tag schon mit Uhrzeit hat (andere Einträge, auch Outlook-Termine),
    /// für den Zeit-Balken. Der Eintrag selbst zählt nicht mit.
    /// </summary>
    internal static List<(TimeSpan Von, TimeSpan Bis, string Text)> BelegteZeiten(IEnumerable<PlanZeile> zeilen, PlanZeile zeile) =>
        zeile.MitarbeiterId is not int person ? new() : BelegteZeiten(zeilen, person, zeile.Datum, zeile);

    /// <summary>Beginnt der Text so, ist der Eintrag ohne Uhrzeit (ganzer Tag); die Balken zeichnen ihn gestreift.</summary>
    internal const string GanztaegigVorsatz = "ganztägig: ";

    /// <summary>
    /// 1.629 (Anwender 21.12.2026: „ganztägige Termine sehe ich im Zeitbalken nicht“): Einträge ohne Uhrzeit, aber
    /// mit Tätigkeit, Ort oder Auftrag (oder abwesend) zählen als ganzer Tag 6–17 Uhr, Text mit GanztaegigVorsatz.
    /// "ausser" = der Eintrag, dessen Zeit gerade eingestellt wird (zählt nicht mit), null = keiner.
    /// VBA-Vergleich: ZÄHLENWENNS über die Zeilen desselben Tages und derselben Person.
    /// </summary>
    internal static List<(TimeSpan Von, TimeSpan Bis, string Text)> BelegteZeiten(IEnumerable<PlanZeile> zeilen, int person, DateOnly tag, PlanZeile? ausser)
    {
        var liste = new List<(TimeSpan Von, TimeSpan Bis, string Text)>();
        foreach (var z in zeilen)
        {
            if (z.Datum != tag || z.MitarbeiterId != person || ReferenceEquals(z, ausser)) continue;
            if (ausser?.EinsatzId is int eigene && z.EinsatzId == eigene) continue;
            string text = Texte.ErsteZeile(z.Taetigkeit) ?? "";
            // 1.782 (Anwender 29.12.2026: Outlook-Zeile mit „ganztägig“ und „13:00–14:00“ zeigte nur einen Block, beschriftet
            // mit dem ersten Termin): Steht in Zeit mehr als eine Zeile, gehört jede Zeile zur gleichen Zeile in Tätigkeit
            // (so schreibt der Planer mehrere Outlook-Termine in eine Planzeile). VBA-Vergleich: Split(Zeit, vbLf)(i) mit Split(Tätigkeit, vbLf)(i).
            var zeitZeilen = (z.Zeit ?? "").Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            if (zeitZeilen.Length > 1)
            {
                var texte = (z.Taetigkeit ?? "").Split('\n', StringSplitOptions.TrimEntries);
                for (int i = 0; i < zeitZeilen.Length; i++)
                {
                    string t = i < texte.Length && texte[i].Length > 0 ? texte[i] : text;
                    if (Zeittext.Erkennen(zeitZeilen[i]) is { } zz) liste.Add((zz.Von, zz.Bis, t));
                    else liste.Add((TimeSpan.FromHours(6), TimeSpan.FromHours(17), GanztaegigVorsatz + t));
                }
                continue;
            }
            if (Zeittext.Erkennen(z.Zeit) is { } zeit) { liste.Add((zeit.Von, zeit.Bis, text)); continue; }
            // 1.782: auch eine Zeile nur mit Org (z. B. ein Sonderdienst den ganzen Tag) belegt den Tag
            bool hatWas = z.Abwesend || new[] { z.Taetigkeit, z.Ort, z.Auftrag, z.Org }.Any(t => !string.IsNullOrWhiteSpace(t));
            if (!hatWas) continue;
            if (text.Length == 0) text = z.Abwesend ? "abwesend" : Texte.ErsteZeile(z.Ort) ?? Texte.ErsteZeile(z.Auftrag) ?? Texte.ErsteZeile(z.Org) ?? "";
            liste.Add((TimeSpan.FromHours(6), TimeSpan.FromHours(17), GanztaegigVorsatz + text));
        }
        return liste;
    }

    /// <summary>
    /// 1.448: Balken 6 bis 17 Uhr neben der Zelle öffnen; "Übernehmen" schreibt die Uhrzeit in "Zeit"
    /// (übriger Text bleibt). Tippt ein Kollege gerade in dieser Zelle, geht es nicht (wie beim Tippen).
    /// VBA-Vergleich: UserForm.Show, danach Range("Zeit").Value = UserForm.Ergebnis.
    /// </summary>
    private void ZeitBalkenOeffnen(PlanZeile zeile, PlanSpalte spalte, DataGridCell zelle)
    {
        if (WerSchreibtInZelle(zeile, spalte.Feld) is { } wer)
        {
            Meldung.Show(this, $"{wer} tippt gerade in dieser Zelle.", "Gerade in Arbeit", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        var balken = new ZeitBalken(zeile.Zeit, $"Zeit – {zeile.Name}", BelegteZeiten(_alleZeilen, zeile)) { Owner = this };
        FensterGroesse.Anpassen(balken, BlindFaktor);
        balken.NebenSetzen(zelle);
        // nicht modal: ein Klick daneben (z. B. in eine andere Zelle) übernimmt und schließt den Balken
        balken.Closed += (_, _) =>
        {
            if (balken.Ergebnis is not { } neu || neu == (zeile.Zeit ?? "")) return;
            Speichern(zeile, new (string, object?)[] { ("zeit", neu.Length == 0 ? null : neu) },
                      $"Zeit bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)}): {(neu.Length == 0 ? "leer" : neu)}");
        };
        balken.Show();
    }

    /// <summary>Doppelklick-Zeit aus den Windows-Einstellungen (ms), wie lange zwei Klicks auseinander sein dürfen.</summary>
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern uint GetDoubleClickTime();

    /// <summary>Macht ein Doppelklick auf diese Zelle etwas Eigenes (statt Bearbeiten)? Wie der switch oben.</summary>
    private bool DoppelklickHatAktion(PlanSpalte spalte, PlanZeile z) => spalte.Feld switch
    {
        "Produkt" or "Name" or "Bereitschaft" or "EingetragenVon" => true,
        "Zeit" => !Plan.IsReadOnly && Aenderbar(z, spalte),
        "IdNummer" => z.MitarbeiterId != null,
        "Org" => z.UrlaubBeantragt,
        "Ort" => string.IsNullOrWhiteSpace(z.Ort) || !string.IsNullOrWhiteSpace(z.OrtLink),
        "Auftrag" => string.IsNullOrWhiteSpace(z.Auftrag) || !string.IsNullOrWhiteSpace(z.AuftragLink)
                     || IstNachschlagbar(ErsteZeile(z.Auftrag)),
        "Taetigkeit" => IstNachschlagbar(z.Taetigkeit?.Trim()),
        _ => Erweiterungen.Auftraege.Doppelklick(spalte.Feld, z) != null   // 1.489: Plugin-Doppelklick
    };

    /// <summary>Öffnet die Liste aller Wochen; die gewählte wird angezeigt.</summary>
    /// <summary>1.317: KW-Übersicht für den My-Planer (Klick auf Datum/KW oben): gewählte Woche zurückgeben statt selbst springen.</summary>
    internal void MyKwAuswahl(DateOnly aktuell, Action<DateOnly> gewaehlt)
    {
        if (_db == null) return;
        var zeitraum = _db.LadeZeitraum() ?? (Heute(), Heute());
        DateOnly bis = zeitraum.Bis > Heute().AddYears(1) ? zeitraum.Bis : Heute().AddYears(1);
        var fenster = new KwUebersicht(zeitraum.Von, bis, Datumshilfe.Montag(aktuell), Heute()) { Owner = this };
        NebenDieMaus(fenster);
        fenster.Closed += (_, _) => { if (fenster.GewaehlterMontag is DateOnly montag) gewaehlt(montag); };
        fenster.Show();
    }

    private void KwUebersichtZeigen()
    {
        if (_db == null) return;
        var zeitraum = _db.LadeZeitraum() ?? (Heute(), Heute());
        // Mindestens bis ein Jahr nach heute, damit man auch in leere Wochen kommt
        DateOnly bis = zeitraum.Bis > Heute().AddYears(1) ? zeitraum.Bis : Heute().AddYears(1);

        var fenster = new KwUebersicht(zeitraum.Von, bis, _angezeigterMontag, Heute()) { Owner = this };
        NebenDieMaus(fenster);
        // Nicht modal (Show statt ShowDialog), damit ein Klick daneben das Fenster schließt.
        // Wurde eine Woche gewählt, springt der Plan beim Schließen dorthin.
        fenster.Closed += (_, _) =>
        {
            if (fenster.GewaehlterMontag is DateOnly montag)
                ZeigeWoche(montag, imHintergrund: true);
        };
        fenster.Show();
    }

    /// <summary>
    /// Stellt ein Fenster neben die Maus statt in die Mitte: links knapp neben
    /// dem Mauszeiger, senkrecht so, dass die Maus etwa auf Höhe der Listenmitte
    /// steht. Das Fenster bleibt immer ganz auf dem Bildschirm, auf dem die Maus
    /// ist (ohne Taskleiste); unten und oben ragt es nie hinaus. Ist der
    /// Bildschirm niedriger als das Fenster, wird das Fenster kürzer.
    /// VBA-Vergleich: UserForm.StartUpPosition = 0 (Manuell) und dann .Left/.Top setzen.
    /// </summary>
    private void NebenDieMaus(Window fenster)
    {
        // Mausposition und Arbeitsbereich des Bildschirms, beides in Bildschirm-Pixeln
        Point mausPixel = PointToScreen(Mouse.GetPosition(this));
        Rect bereich = ArbeitsbereichAn(mausPixel);

        // In WPF-Maße umrechnen (bei 125 % Windows-Skalierung sind das andere Zahlen)
        Point maus = mausPixel;
        if (PresentationSource.FromVisual(this)?.CompositionTarget is { } ziel)
        {
            maus = ziel.TransformFromDevice.Transform(mausPixel);
            bereich = new Rect(ziel.TransformFromDevice.Transform(bereich.TopLeft),
                               ziel.TransformFromDevice.Transform(bereich.BottomRight));
        }

        // Nie höher als der Bildschirm
        if (fenster.Height > bereich.Height) fenster.Height = bereich.Height;

        double links = maus.X + 12;                    // knapp rechts neben der Maus
        double oben  = maus.Y - fenster.Height / 2;    // Maus auf halber Höhe

        // Hineinschieben: unten nicht unter den Rand, oben nicht darüber, rechts genauso
        links = Math.Min(links, bereich.Right  - fenster.Width);
        oben  = Math.Min(oben,  bereich.Bottom - fenster.Height);
        links = Math.Max(links, bereich.Left);
        oben  = Math.Max(oben,  bereich.Top);

        fenster.WindowStartupLocation = WindowStartupLocation.Manual;
        fenster.Left = links;
        fenster.Top  = oben;
    }

    // ---- Windows fragen: Wo ist der Bildschirm unter diesem Punkt? -------
    // MonitorFromPoint liefert den Bildschirm, GetMonitorInfo seinen
    // Arbeitsbereich (rcWork = Bildschirm ohne Taskleiste).
    [StructLayout(LayoutKind.Sequential)]
    private struct Rechteck { public int Links, Oben, Rechts, Unten; }

    [StructLayout(LayoutKind.Sequential)]
    private struct MonitorInfo
    {
        public int Groesse;
        public Rechteck Bildschirm, Arbeitsbereich;
        public int Kennzeichen;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Punkt { public int X, Y; }

    [DllImport("user32.dll")]
    private static extern IntPtr MonitorFromPoint(Punkt punkt, uint kennzeichen);

    [DllImport("user32.dll")]
    private static extern bool GetMonitorInfo(IntPtr monitor, ref MonitorInfo info);

    /// <summary>Arbeitsbereich (ohne Taskleiste) des Bildschirms an dieser Stelle, in Pixeln.</summary>
    internal static Rect ArbeitsbereichAn(Point pixel)
    {
        const uint NaechsterBildschirm = 2;   // MONITOR_DEFAULTTONEAREST
        var monitor = MonitorFromPoint(new Punkt { X = (int)pixel.X, Y = (int)pixel.Y }, NaechsterBildschirm);
        var info = new MonitorInfo { Groesse = Marshal.SizeOf<MonitorInfo>() };
        if (monitor != IntPtr.Zero && GetMonitorInfo(monitor, ref info))
        {
            var a = info.Arbeitsbereich;
            return new Rect(a.Links, a.Oben, a.Rechts - a.Links, a.Unten - a.Oben);
        }
        // Notfall: Hauptbildschirm ohne Taskleiste
        return SystemParameters.WorkArea;
    }

    /// <summary>
    /// Doppelklick auf "Produkt": den Auftragsordner (Link in "Auftrag") im lokalen
    /// OneDrive öffnen, wie DoppelklickAuftragLink im alten Planer. Ist der Ordner
    /// nicht da (auch nicht bei den fertigen Aufträgen), wird angeboten, den Link
    /// im Browser zu öffnen.
    /// </summary>
    /// <summary>
    /// Die möglichen Auftragsordner zum Link, der erste, den es wirklich gibt (wie FSO.FolderExists),
    /// und die Zuordnungen SharePoint/lokal (1.636 auch für den Rückweg zum QR-Code gebraucht).
    /// </summary>
    private (List<string> Ordner, string? Gefunden, List<(string SharePoint, string Lokal)> Zuordnungen) AuftragsordnerSuchen(string auftragLink)
    {
        string benutzerordner = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        var zuordnungen = OneDriveSuche.VorOrt(OneDrivePfad.Zuordnungen(_db!.LadeEinstellungswerte(), benutzerordner), benutzerordner);   // 1.182
        var ordner = OneDrivePfad.MoeglicheOrdner(auftragLink, zuordnungen);
        return (ordner, ordner.FirstOrDefault(Directory.Exists), zuordnungen);
    }

    /// <summary>
    /// 1.636 (Anwender 22.12.2026): Web-Adresse des Auftragsordners für den QR-Code fürs Handy
    /// (Tooltip und Rechtsklick auf „Produkt“). Liegt der Ordner noch am Ursprungsort, ist das der
    /// Auftragslink selbst. Ist er umgezogen (z. B. zu den fertigen Aufträgen), wird der lokale
    /// OneDrive-Ordner über die Zuordnungen in seine SharePoint-Adresse zurückübersetzt.
    /// null = kein Link oder kein Web-Weg bekannt.
    /// </summary>
    private string? AuftragsordnerWebLink(PlanZeile zeile)
    {
        if (_db == null || string.IsNullOrWhiteSpace(zeile.AuftragLink)) return null;
        string link = zeile.AuftragLink.Trim();
        bool istWeb = QrCode.FuersHandy(link) && link.StartsWith("http", StringComparison.OrdinalIgnoreCase);
        var (ordner, gefunden, zuordnungen) = AuftragsordnerSuchen(link);
        if (gefunden != null && ordner.Count > 0 && !gefunden.Equals(ordner[0], StringComparison.OrdinalIgnoreCase))
            return OneDrivePfad.WebAdresse(gefunden, zuordnungen) ?? (istWeb ? link : null);
        return istWeb ? link : null;
    }

    private void AuftragsordnerOeffnen(PlanZeile zeile)
    {
        if (_db == null) return;
        if (string.IsNullOrWhiteSpace(zeile.AuftragLink))
        {
            Meldung.Show("Zu diesem Eintrag gibt es keinen Auftragslink.", "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var (ordner, gefunden, _) = AuftragsordnerSuchen(zeile.AuftragLink);
        if (gefunden != null)
        {
            try
            {
                // Einen Ordner "mit dem Standardprogramm öffnen" = im Explorer anzeigen
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(gefunden) { UseShellExecute = true });
            }
            catch (Exception fehler)
            {
                Meldung.Show("Der Ordner konnte nicht geöffnet werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                                MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            return;
        }

        string text = ordner.Count == 0
            ? "Der Link passt zu keinem OneDrive-Ordner (Tabelle einstellung, onedrive_sharepoint_…)."
            : "Der Ordner wurde weder am Ursprungsort noch bei den fertigen Aufträgen gefunden:\n\n" + string.Join("\n", ordner);
        var antwort = Meldung.Show(null, text + "\n\nStattdessen den Link im Browser öffnen?", "Wochenplaner",
                                      MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Im Browser öffnen", "Abbrechen" });
        if (antwort == MessageBoxResult.Yes
            && Uri.TryCreate(zeile.AuftragLink.Trim(), UriKind.Absolute, out var uri)
            && (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp))
        {
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
        }
    }

    // -----------------------------------------------------------------
    //  Seitlich scrollen mit der Maus
    //    * Mausrad seitlich kippen (Windows-Nachricht WM_MOUSEHWHEEL).
    //      WPF kennt diese Nachricht nicht von sich aus, deshalb hören wir
    //      sie hier direkt beim Fenster ab ("Hook").
    //    * Umschalt + Mausrad drehen geht zusätzlich.
    //  VBA-Vergleich: Im alten Planer gab es dafür das Modul
    //  "Mausradscrolling" mit einem Windows-Hook, das ist dasselbe Prinzip.
    // -----------------------------------------------------------------
    private const int WM_MOUSEHWHEEL = 0x020E;

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        // Titelleiste dunkel wie die Leisten. Zusatzfenster etwas heller (auch der Rand),
        // so erkennt man das Hauptfenster auf einen Blick.
        Rahmenfarben.Titelleiste(this, anders: !IstHauptfenster);   // Farbe aus dem Rahmenstil (1.83)
        // HwndSource = das eigentliche Windows-Fenster hinter dem WPF-Fenster
        if (PresentationSource.FromVisual(this) is HwndSource quelle)
            quelle.AddHook(FensterNachricht);
    }

    private IntPtr FensterNachricht(IntPtr hwnd, int nachricht, IntPtr wParam, IntPtr lParam, ref bool erledigt)
    {
        if (nachricht == WM_MOUSEHWHEEL)
        {
            // Die oberen 16 Bit von wParam sagen, wie weit gekippt wurde (120 = eine Raste)
            int weite = (short)((wParam.ToInt64() >> 16) & 0xFFFF);
            if (!MyGekippt(weite)) SeitlichScrollen(weite);   // 1.294: im My-Planer Strg + kippen = strecken
            erledigt = true;
            return (IntPtr)1;
        }
        return IntPtr.Zero;
    }

    private void Plan_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        // Strg + Mausrad = größer/kleiner wie in Excel
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
        {
            Zoomen(e.Delta > 0 ? +10 : -10);
            e.Handled = true;
            return;
        }
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            SeitlichScrollen(-e.Delta);
            e.Handled = true;
        }
    }

    private ScrollViewer? _planScroller;

    // -----------------------------------------------------------------
    //  Zoom (Strg + Mausrad, Strg + Plus/Minus, Strg + 0 = 100 %)
    //  Eine "LayoutTransform" vergrößert alles darin, Schrift wie Spalten-
    //  breiten, und WPF ordnet danach neu an. VBA-Vergleich: ActiveWindow.Zoom
    // -----------------------------------------------------------------
    private int _zoomProzent = 100;
    private const int ZoomMin = 50, ZoomMax = 200;

    private void Zoomen(int schritt) => SetzeZoom(_zoomProzent + schritt);

    private void SetzeZoom(int prozent)
    {
        _zoomProzent = Math.Clamp(prozent, ZoomMin, ZoomMax);
        double faktor = _zoomProzent / 100.0;
        PlanZoom.ScaleX = faktor;
        PlanZoom.ScaleY = faktor;
        ZoomAnzeige.Text = _zoomProzent + " %";

        // Die Bildlaufleisten sollen nicht mitwachsen: Sie bekommen den
        // umgekehrten Zoom (bei 150 % also 1/1,5), das hebt sich auf.
        _senkrechteLeiste ??= SucheLeiste(Plan, Orientation.Vertical);
        _waagrechteLeiste ??= SucheLeiste(Plan, Orientation.Horizontal);
        // Im Blindfischmodus dürfen sie dafür etwas größer sein (HauptFenster.Modus.cs)
        var gegenZoom = new ScaleTransform(BlindFaktor / faktor, BlindFaktor / faktor);
        if (_senkrechteLeiste != null) _senkrechteLeiste.LayoutTransform = gegenZoom;
        if (_waagrechteLeiste != null) _waagrechteLeiste.LayoutTransform = gegenZoom;
        _myPlaner?.LeisteZoomen();   // 1.294: Knopfleiste im My-Planer zoomt nicht mit
        MaskottchenSetzen();   // 1.112: Eckbild bleibt beim Zoomen gleich groß
        TippGroesseSetzen();   // 1.289: Tooltips im Plan wachsen mit (HauptFenster.Verlauf.cs)
    }

    // Klick auf die Zoomanzeige: Menü mit Stufen (HauptFenster.Touch.cs)

    private int _kippSumme;
    private DateTime _kippZuletzt;

    private void SeitlichScrollen(int weite)
    {
        // 1.546 (Wunsch 14.12.2026): in Horizontal, Personen- und Fahrzeug-Woche rollt Kippen die Sicht,
        // Strg + Kippen macht die Tage breiter/schmaler (wie im My-Planer)
        if (_sicht is "Horizontal" or "Personen" or "Fahrzeuge" && _sichtRoller != null)
        {
            if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) SichtStrecken(weite);
            else _sichtRoller.ScrollToHorizontalOffset(_sichtRoller.HorizontalOffset + weite * 100.0 / 120.0);
            return;
        }
        // 1.606 (Anwender 18.12.2026): im Listenplan Strg + Kippen = KW zurück/vor (wie Alt/Strg + Pfeil).
        // Ein Kippen schickt mehrere Rasten hintereinander: erst ab einer ganzen Raste blättern und danach
        // 0,4 Sekunden Pause, sonst springt es gleich mehrere Wochen.
        // VBA-Vergleich: wie ein "Static letzterKlick" gegen Doppelauslösen.
        if (_sicht == null && Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
        {
            _kippSumme += weite;
            if (Math.Abs(_kippSumme) >= 120 && DateTime.Now - _kippZuletzt > TimeSpan.FromMilliseconds(400))
            {
                ZeigeWoche(_angezeigterMontag.AddDays(_kippSumme < 0 ? -7 : 7), imHintergrund: true);
                _kippZuletzt = DateTime.Now;
                _kippSumme = 0;
            }
            else if (DateTime.Now - _kippZuletzt <= TimeSpan.FromMilliseconds(400)) _kippSumme = 0;
            return;
        }
        _planScroller ??= SucheKind<ScrollViewer>(Plan);
        if (_planScroller == null) return;
        // Eine Raste (120) = etwa 100 Bildpunkte
        _planScroller.ScrollToHorizontalOffset(_planScroller.HorizontalOffset + weite * 100.0 / 120.0);
    }

    // -----------------------------------------------------------------
    //  Tastenkürzel für das ganze Fenster
    //  "Preview" heißt: Das Fenster sieht die Taste, BEVOR die Tabelle sie
    //  bekommt. So funktioniert Strg+Bild auch, wenn die Tabelle aktiv ist.
    //  VBA-Vergleich: Application.OnKey "^{PGUP}", "WocheZurueck"
    // -----------------------------------------------------------------
    private void Fenster_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        // Entf, obwohl die Tastatur gerade nicht in der Tabelle ist (z. B. nach einem Klick
        // auf einen Link: Der Klick wird abgefangen, und der Browser holt sich den Fokus)?
        // Ist im Plan eine Zelle markiert und steht der Cursor in keinem Eingabefeld,
        // dann gilt Entf trotzdem für die markierte Zelle.
        if (e.Key == Key.Delete && Keyboard.Modifiers == ModifierKeys.None
            && _sicht == null   // 1.294: in einer Sicht (z. B. My-Planer) ist der Plan nicht zu sehen
            && Plan.SelectedCells.Count > 0
            && Keyboard.FocusedElement is not System.Windows.Controls.Primitives.TextBoxBase and not ComboBox
            && !(Keyboard.FocusedElement is DependencyObject fokus && SucheEltern<DataGrid>(fokus) == Plan))
        {
            Plan_PreviewKeyDown(Plan, e);   // HauptFenster.Bearbeiten.cs: leert die markierten Zellen
            Plan.Focus();
            return;
        }

        // 1.606 (Anwender 18.12.2026): im Listenplan auch Strg + Pfeil links/rechts = eine KW zurück/vor.
        // Nicht beim Tippen in einer Zelle oder einem Eingabefeld (dort springt Strg + Pfeil wortweise).
        if (e.Key is Key.Left or Key.Right && Keyboard.Modifiers == ModifierKeys.Control && _sicht == null
            && Keyboard.FocusedElement is not (System.Windows.Controls.Primitives.TextBoxBase or ComboBox or PasswordBox))
        {
            ZeigeWoche(_angezeigterMontag.AddDays(e.Key == Key.Left ? -7 : 7), imHintergrund: true);
            e.Handled = true;
            return;
        }

        // 1.336 (Anwender 05.12.2026): Alt + Pfeil links/rechts = eine KW zurück/vor (wie Zurück/Vor im Browser).
        // Die Pfeile allein bleiben für das Wandern von Zelle zu Zelle. WPF meldet Tasten mit Alt als
        // Key.System, die eigentliche Taste steht in SystemKey (VBA-Vergleich: Shift-Argument in KeyDown).
        if (e.Key == Key.System && e.SystemKey is Key.Left or Key.Right && Keyboard.Modifiers == ModifierKeys.Alt
            && _sicht == null && !_bearbeitetGerade && Keyboard.FocusedElement is not System.Windows.Controls.Primitives.TextBoxBase)
        {
            ZeigeWoche(_angezeigterMontag.AddDays(e.SystemKey == Key.Left ? -7 : 7), imHintergrund: true);
            e.Handled = true;
            return;
        }

        // 1.484 (Anwender 08.12.2026): Esc hebt die Markierung im Listenplan auf (danach blättern die Pfeile die KW).
        // Nicht beim Bearbeiten einer Zelle (da nimmt Esc die Eingabe zurück) und nicht direkt nach dem
        // Hineinziehen aus dem Auftragspool (da schließt Esc den Pool, HauptFenster.Ziehen.cs).
        if (e.Key == Key.Escape && Keyboard.Modifiers == ModifierKeys.None
            && _sicht == null && !_bearbeitetGerade && !RolltGerade && _poolAbgelegtUm == DateTime.MinValue
            && Plan.SelectedCells.Count > 0
            && Keyboard.FocusedElement is DependencyObject escFokus && SucheEltern<DataGrid>(escFokus) == Plan
            && SucheEltern<DataGridCell>(escFokus) is not { IsEditing: true })
        {
            Plan.UnselectAllCells();
            e.Handled = true;
            return;
        }

        // 1.482 (Anwender 08.12.2026): Ist im Listenplan KEINE Zelle markiert, blättern Pfeil links/rechts
        // ohne Alt die KW (es gibt dann keine Zelle, von der aus man wandern könnte).
        // VBA-Vergleich: If Selection Is Nothing Then WocheZurueck
        if (e.Key is Key.Left or Key.Right && Keyboard.Modifiers == ModifierKeys.None
            && _sicht == null && !_bearbeitetGerade && Plan.SelectedCells.Count == 0
            && Keyboard.FocusedElement is null or Window or Button
                                        or DependencyObject and not System.Windows.Controls.Primitives.TextBoxBase and not ComboBox
            && (Keyboard.FocusedElement is not DependencyObject f || f is Window or Button || SucheEltern<DataGrid>(f) == Plan))
        {
            ZeigeWoche(_angezeigterMontag.AddDays(e.Key == Key.Left ? -7 : 7), imHintergrund: true);
            e.Handled = true;
            return;
        }

        // 1.546 (Wunsch 14.12.2026): Strg + Pfeil links/rechts = Tage schmaler/breiter wie Strg + Mausrad kippen
        if (e.Key is Key.Left or Key.Right && Keyboard.Modifiers == ModifierKeys.Control
            && _sicht is "Horizontal" or "Personen" or "Fahrzeuge"
            && Keyboard.FocusedElement is not (System.Windows.Controls.Primitives.TextBoxBase or ComboBox))
        {
            SichtStrecken(e.Key == Key.Left ? -120 : 120);
            e.Handled = true;
            return;
        }

        // 1.545 (Wunsch 13.12.2026): in Horizontal, Personen- und Fahrzeug-Woche blättern Pfeil links/rechts die Woche
        if (e.Key is Key.Left or Key.Right && Keyboard.Modifiers == ModifierKeys.None
            && _sicht is "Horizontal" or "Personen" or "Fahrzeuge"
            && Keyboard.FocusedElement is not (System.Windows.Controls.Primitives.TextBoxBase or ComboBox))
        {
            ZeigeWoche(_angezeigterMontag.AddDays(e.Key == Key.Left ? -7 : 7), imHintergrund: true);
            e.Handled = true;
            return;
        }

        // F1 = Hilfe-Fenster (HauptFenster.Hilfe.cs), auch beim Tippen in einer Zelle
        if (e.Key == Key.F1 && Keyboard.Modifiers == ModifierKeys.None)
        {
            HilfeZeigen();
            e.Handled = true;
            return;
        }

        // F5 = Woche neu laden (z. B. wenn jemand anderes etwas geändert hat)
        if (e.Key == Key.F5)
        {
            Erweiterungen.NeuLaden.Ausfuehren();   // 1.495: Plugins dürfen mitmachen (z. B. sofort abgleichen)
            ZeigeWoche(_angezeigterMontag);
            e.Handled = true;
            return;
        }

        // F3 / Umschalt + F3 = weitersuchen / zurück (wie in Excel), HauptFenster.Suchen.cs
        if (e.Key == Key.F3 && !Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
        {
            if (_letzteSuche != null) WeiterSuchen(_letzteSuche, !Keyboard.Modifiers.HasFlag(ModifierKeys.Shift));
            else SuchenOeffnen();
            e.Handled = true;
            return;
        }

        // 1.475: Tastenkürzel der Plugins (Schnittstelle 6, HauptFenster.Erweiterungen.cs). Die Kürzel des
        // Planers können sie nicht belegen (werden beim Anmelden abgelehnt), darum ist die Stelle hier egal.
        if (PluginKuerzelAusfuehren(e)) return;

        bool strg = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        if (!strg) return;

        // NUR ZUM TESTEN: Strg + X = als jemand anderes angemeldet sein (Oberflaeche/BenutzerWechsel.cs).
        // Nicht, während eine Zelle bearbeitet wird: dort bleibt Strg + X "Ausschneiden".
        if (BenutzerWechselErlaubt && e.Key == Key.X && Keyboard.Modifiers == ModifierKeys.Control
            && !_bearbeitetGerade && Keyboard.FocusedElement is not TextBox)
        {
            BenutzerWechseln();
            e.Handled = true;
            return;
        }

        // Strg + F = Suchen (Strg + Umschalt + F bleibt "fett")
        if (e.Key == Key.F && !Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            SuchenOeffnen();
            e.Handled = true;
            return;
        }

        switch (e.Key)
        {
            case Key.PageUp:   ZeigeWoche(_angezeigterMontag.AddDays(-7), imHintergrund: true); e.Handled = true; break;
            case Key.PageDown: ZeigeWoche(_angezeigterMontag.AddDays(7), imHintergrund: true);  e.Handled = true; break;
            case Key.Home:
            case Key.H:        ZeigeWoche(Heute(), zumTag: true, imHintergrund: true); e.Handled = true; break;
            case Key.OemPlus:
            case Key.Add:      Zoomen(+10);                                 e.Handled = true; break;
            case Key.OemMinus:
            case Key.Subtract: Zoomen(-10);                                 e.Handled = true; break;
            case Key.D0:
            case Key.NumPad0:  SetzeZoom(100);                              e.Handled = true; break;
            case Key.N:        NeuesFensterOeffnen();                       e.Handled = true; break;   // HauptFenster.Fenster.cs
            case Key.Q:        NaechstesDesign();                           e.Handled = true; break;   // 1.472, HauptFenster.Fenster.cs
        }
    }

    /// <summary>
    /// 1.232: Vor dem Öffnen der Datenbank: gemeinsame Testdatenbank auf dem Netzlaufwerk
    /// anlegen, falls es sie noch nicht gibt. Ist das Laufwerk nicht erreichbar, fragen:
    /// lokal weiterarbeiten (nur bis zum Schließen) oder trotzdem versuchen.
    /// Rückgabe true = Datei wurde gerade angelegt.
    /// </summary>
    private static bool TestdatenbankVorbereiten(Einstellungen einstellungen)
    {
        if (!einstellungen.MitTestdatenbank) return false;
        string? quelle = null;
        while (true)
        {
            try
            {
                return einstellungen.TestdatenbankAnlegen(quelle);
            }
            catch (FileNotFoundException fehler)
            {
                // 1.234: Lokale Testdatenbank fehlt (z. B. bei Kollegen): selbst eine .db auswählen lassen
                Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Testdatenbank anlegen", fehler);
                var antwort = Meldung.Show(null, 
                    "Auf dem Netzlaufwerk gibt es die gemeinsame Testdatenbank noch nicht:\n\n" +
                    einstellungen.SqliteDateiVollstaendig() + "\n\n" +
                    "Zum Hineinkopieren wurde hier keine Testdatenbank gefunden:\n" + einstellungen.LokaleSqliteDatei() + "\n\n" +
                    "Eine Datenbankdatei (.db) zum Kopieren auswählen oder diesmal mit der lokalen Datenbank arbeiten?",
                    "Wochenplaner", MessageBoxButton.YesNo, MessageBoxImage.Warning, new[] { "Datei auswählen …", "Lokal arbeiten" });
                if (antwort == MessageBoxResult.Yes)
                {
                    var dialog = new Microsoft.Win32.OpenFileDialog
                    {
                        Title = "Testdatenbank zum Kopieren auswählen",
                        Filter = "SQLite-Datenbank (*.db)|*.db|Alle Dateien (*.*)|*.*"
                    };
                    if (dialog.ShowDialog() == true) { quelle = dialog.FileName; continue; }
                }
                einstellungen.TestdatenbankAusgesetzt = true;
                return false;
            }
            catch (Exception fehler)
            {
                Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Testdatenbank anlegen", fehler);
                var antwort = Meldung.Show(
                    "Die gemeinsame Testdatenbank auf dem Netzlaufwerk ist nicht erreichbar:\n\n" +
                    einstellungen.SqliteDateiVollstaendig() + "\n\n" + Fehlerprotokoll.Verstaendlich(fehler) + "\n\n" +
                    "OK = noch einmal versuchen\nAbbrechen = diesmal mit der lokalen Datenbank arbeiten",
                    "Wochenplaner", MessageBoxButton.OKCancel, MessageBoxImage.Warning);
                if (antwort == MessageBoxResult.OK) continue;
                einstellungen.TestdatenbankAusgesetzt = true;
                return false;
            }
        }
    }
}
