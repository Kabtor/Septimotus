// =====================================================================
//  Stresstest.cs – NUR ZUM TESTEN (Wunsch 02.12.2026): viele Planer
//  gleichzeitig nachspielen, z. B. auf mehreren Rechnern mit der
//  gemeinsamen Testdatenbank.
// =====================================================================
//  Start im Strg + X-Fenster, Knopf "Stresstest …". Es öffnet sich ein
//  eigenes Fenster; im normalen Planer kann man daneben weiter planen.
//
//  Was der Test macht (im Hintergrund, mit EIGENER Datenbankverbindung):
//    * Er arbeitet nur im Monat, der 6 Monate nach heute liegt.
//    * Zufällig: neue Einträge anlegen, eigene Testeinträge ändern,
//      fremde Einträge ändern (Hinweis), eine Woche lesen.
//    * Hat jemand anderes einen Eintrag inzwischen geändert, überschreibt
//      er (wie der Knopf "Meine Eingabe speichern" im Konfliktfenster).
//    * Hat er zu viele Einträge angefasst, nimmt er zwischendurch wieder
//      einzelne zurück. Beim Stoppen (oder Schließen) nimmt er ALLES
//      zurück: eigene Einträge werden gelöscht, fremde bekommen ihren
//      alten Stand.
//    * Jede Aktion wird gemessen (Millisekunden) und in
//      %LOCALAPPDATA%\Wochenplaner\stresstest.log geschrieben.
//
//  1.242 (Wunsch): Pause-Knopf. Zweiter Modus "Kollegen simulieren":
//    schreibt im Namen einer gewählten Person nur in der ersten Woche in
//    6 Monaten, wie ein Mensch: Zelle anklicken, Buchstabe für Buchstabe
//    tippen (sichtbar beim Live mitlesen), speichern, kurz Pause. Man kann
//    mehrere Stresstest-Fenster gleichzeitig laufen lassen (Strg + X öffnet
//    jedes Mal ein neues), z. B. eins zufällig und eins als Kollege.
//
//  VBA-Vergleich: wie ein Makro mit Application.OnTime, das immer wieder
//  zufällig Zellen füllt, die Zeit misst und am Ende alles zurückstellt.
//
//  ABSCHALTEN vor der Verteilung: hängt am Strg + X-Fenster (Recht benutzer_wechseln oder seit 1.274 stresstest).
// =====================================================================
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class Stresstest : Window
{
    private readonly Einstellungen _einstellungen;
    private readonly int? _ich;
    private DateOnly _von, _bis;
    private readonly DateOnly _monatVon, _monatBis, _wocheVon, _wocheBis;
    private readonly Random _zufall = new();

    // Bedienelemente
    private readonly Slider _tempo;
    private readonly TextBlock _tempoText, _werte, _status;
    private readonly CheckBox _fremde;
    private readonly TextBox _hoechstens;
    private readonly Button _start, _stop, _pause;
    private readonly ComboBox _modus, _person;
    private volatile bool _pausiert;
    private bool SimModus => _modus.SelectedIndex == 1;
    // 1.242 Kollegen simulieren: wer und unter welcher Kennung in der Tabelle sitzung
    private (int Id, string Name)? _sim;
    private readonly string _simSchluessel = $"SIM|{Environment.MachineName}|{Guid.NewGuid():N}";
    private readonly ListBox _verlauf;
    // 1.473: Echtzeitgrafik (StresstestLive.cs), Zeitpunkte von Fehlern und Deadlocks
    private readonly StresstestLive _live = new() { MinHeight = 260, Margin = new Thickness(12, 0, 0, 8) };
    private readonly List<double> _fehlerZeiten = new(), _deadlockZeiten = new();
    private int _deadlocksGesehen = PlanerDatenbank.DeadlockWiederholt;

    // Laufender Test
    private CancellationTokenSource? _abbruch;
    private Task? _lauf;
    private bool _schliessenNachStopp;

    /// <summary>Angefasste Einträge: Id -> Stand VOR dem ersten Anfassen (null = vom Test neu angelegt).</summary>
    private readonly Dictionary<int, EinsatzSicherung?> _ursprung = new();
    /// <summary>Vom Test neu angelegte Einträge (die darf er beliebig ändern).</summary>
    private readonly List<int> _eigene = new();
    private int _nummer;

    // Messwerte je Aktion (nur im Hintergrund-Thread geändert, Anzeige liest eine Kopie unter lock)
    private readonly object _sperre = new();
    private readonly Dictionary<string, List<double>> _zeiten = new();
    private int _konflikte, _fehler, _zurueck;
    private readonly Stopwatch _laufzeit = new();

    private static string Logdatei => Path.Combine(Fehlerprotokoll.Ordner, "stresstest.log");

    // ---- 1.243: weitere Messwerte für die Auswertung mit Diagrammen ----------------
    /// <summary>Jede Messung mit Zeitpunkt (Sekunden seit Start, ohne Pausen).</summary>
    private readonly List<StresstestAuswertung.Probe> _proben = new();
    /// <summary>Dateigröße der Datenbank und der Journal-Datei (KB) im Verlauf.</summary>
    private readonly List<(double T, double DbKb, double JournalKb)> _dateiProben = new();
    /// <summary>Fehler nach Art: gesperrt, Zeitüberschreitung, Netz/Datei, Konflikt, sonstige.</summary>
    private readonly Dictionary<string, int> _fehlerArten = new();
    private DateTime _naechsterPing = DateTime.MinValue, _naechsteDatei = DateTime.MinValue;

    /// <summary>Laufende Stresstests in diesem Programm (das Hauptfenster meldet ihnen "sichtbar nach").</summary>
    private static readonly List<Stresstest> Laufende = new();

    /// <summary>
    /// 1.243: Vom Hauptfenster (HauptFenster.Mehrnutzer.cs): eine fremde Änderung ist nach ms Millisekunden
    /// im Plan angekommen (Zeit seit dem Speichern beim anderen bis zum Anzeigen hier).
    /// </summary>
    public static void SichtbarMelden(double ms)
    {
        Stresstest[] alle;
        lock (Laufende) alle = Laufende.ToArray();
        foreach (var t in alle) t.Messen("sichtbar nach", ms, "fremde Änderung im Plan angezeigt");
    }
    public static bool LaeuftEiner { get { lock (Laufende) return Laufende.Count > 0; } }

    // ---- 1.244: vom Test angelegte Einträge auch auf der Platte merken -----------------
    // Stürzt das Programm ab oder wird es hart beendet, weiß der nächste Stresstest noch,
    // welche Einträge er löschen muss (Knopf "Reste aufräumen").
    private static string OffenDatei => Path.Combine(Fehlerprotokoll.Ordner, "stresstest_offen.txt");
    private static readonly HashSet<int> Offen = OffenLesen();

    private static HashSet<int> OffenLesen()
    {
        try
        {
            return File.Exists(OffenDatei)
                ? File.ReadAllLines(OffenDatei).Select(z => int.TryParse(z, out int i) ? i : 0).Where(i => i > 0).ToHashSet()
                : new HashSet<int>();
        }
        catch { return new HashSet<int>(); }
    }

    private static void OffenAendern(int id, bool dazu)
    {
        lock (Offen)
        {
            if (dazu ? !Offen.Add(id) : !Offen.Remove(id)) return;
            try { Directory.CreateDirectory(Fehlerprotokoll.Ordner); File.WriteAllLines(OffenDatei, Offen.Select(i => i.ToString())); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
    }

    /// <summary>1.474: Viele auf einmal austragen (die Datei nur einmal schreiben).</summary>
    private static void OffenEntfernen(IEnumerable<int> ids)
    {
        lock (Offen)
        {
            int vorher = Offen.Count;
            Offen.ExceptWith(ids);
            if (Offen.Count == vorher) return;
            try { Directory.CreateDirectory(Fehlerprotokoll.Ordner); File.WriteAllLines(OffenDatei, Offen.Select(i => i.ToString())); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
    }

    /// <summary>Gehört der Eintrag einem Stresstest (in diesem Programm oder von früher)?</summary>
    private static bool IstTesteintrag(int id) { lock (Offen) return Offen.Contains(id); }

    public Stresstest(Einstellungen einstellungen, int? benutzerId)
    {
        _einstellungen = einstellungen;
        _ich = benutzerId;
        var heute = DateOnly.FromDateTime(DateTime.Today).AddMonths(6);
        _monatVon = new DateOnly(heute.Year, heute.Month, 1);
        _monatBis = _monatVon.AddMonths(1).AddDays(-1);
        // Erste Woche (Montag bis Sonntag) im Monat in 6 Monaten
        _wocheVon = _monatVon.AddDays(((int)DayOfWeek.Monday - (int)_monatVon.DayOfWeek + 7) % 7);
        _wocheBis = _wocheVon.AddDays(6);
        (_von, _bis) = (_monatVon, _monatBis);

        Title = "Stresstest (nur zum Testen)";
        Width = 1180; Height = 860;   // 1.473: breiter, rechts die Echtzeitgrafik
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var raster = new DockPanel { Margin = new Thickness(14) };
        var oben = new StackPanel();
        DockPanel.SetDock(oben, Dock.Top);
        oben.Children.Add(new TextBlock
        {
            Text = "Misst, wie lange jede Aktion dauert. Konflikte werden automatisch überschrieben. " +
                   "Stopp oder Schließen nimmt alle Änderungen des Tests wieder zurück. " +
                   "Für beide Modi gleichzeitig: im Strg + X-Fenster ein zweites Mal „Stresstest …“ drücken.",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 6)
        });
        oben.Children.Add(new TextBlock
        {
            Text = "Datenbank: " + einstellungen.SqliteDateiImBetrieb(), Foreground = leise,
            TextWrapping = TextWrapping.Wrap, FontSize = 11, Margin = new Thickness(0, 0, 0, 8)
        });

        // 1.242: Modus und (beim Simulieren) die Person
        var modusZeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6) };
        modusZeile.Children.Add(new TextBlock { Text = "Modus:", Foreground = schrift, Width = 60, VerticalAlignment = VerticalAlignment.Center });
        _modus = new ComboBox { Width = 330 };
        _modus.Items.Add($"Zufällig schreiben ({_monatVon:MMMM yyyy})");
        _modus.Items.Add($"Kollegen simulieren ({Datumshilfe.Anzeige(_wocheVon)} bis {Datumshilfe.Anzeige(_wocheBis)})");
        JahrVorbereiten();   // 1.464: dritter Modus (Stresstest.Jahreswoche.cs)
        _modus.SelectedIndex = 0;
        modusZeile.Children.Add(_modus);
        oben.Children.Add(modusZeile);
        var personZeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 6), Visibility = Visibility.Collapsed };
        personZeile.Children.Add(new TextBlock { Text = "Als:", Foreground = schrift, Width = 60, VerticalAlignment = VerticalAlignment.Center });
        _person = new ComboBox { Width = 330, IsEditable = false };
        try
        {
            var leute = new PlanerDatenbank(einstellungen).LadeAktiveMitarbeiterWahl().Where(m => m.Id != benutzerId).ToList();
            foreach (var m in leute) _person.Items.Add(m);
            if (leute.Count > 0) _person.SelectedIndex = _zufall.Next(leute.Count);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        personZeile.Children.Add(_person);
        oben.Children.Add(personZeile);

        // Tempo: Aktionen pro Minute (Simulieren: Anschläge pro Minute)
        var tempoZeile = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
        _tempoText = new TextBlock { Foreground = schrift, Width = 170, VerticalAlignment = VerticalAlignment.Center };
        _tempo = new Slider { Minimum = 10, Maximum = 600, Value = 60, TickFrequency = 10, IsSnapToTickEnabled = true,
                              VerticalAlignment = VerticalAlignment.Center };
        _tempo.ValueChanged += (_, _) => TempoAnzeigen();
        DockPanel.SetDock(_tempoText, Dock.Left);
        tempoZeile.Children.Add(_tempoText);
        tempoZeile.Children.Add(_tempo);
        oben.Children.Add(tempoZeile);
        TempoAnzeigen();
        _modus.SelectionChanged += (_, _) =>
        {
            personZeile.Visibility = SimModus ? Visibility.Visible : Visibility.Collapsed;
            _tempo.Value = SimModus ? 300 : JahrModus ? 20 : 60;   // schneller Mensch: etwa 300 Anschläge pro Minute
            TempoAnzeigen();
        };

        var optionen = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        _fremde = new CheckBox { Content = "Auch fremde Einträge ändern", IsChecked = true, Foreground = schrift,
                                 VerticalAlignment = VerticalAlignment.Center };
        optionen.Children.Add(_fremde);
        optionen.Children.Add(new TextBlock { Text = "   Höchstens gleichzeitig angefasst:", Foreground = schrift,
                                              VerticalAlignment = VerticalAlignment.Center });
        _hoechstens = new TextBox { Text = "30", Width = 50, Margin = new Thickness(6, 0, 0, 0), Padding = new Thickness(3, 1, 3, 1) };
        optionen.Children.Add(_hoechstens);
        oben.Children.Add(optionen);

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 8) };
        _start = new Button { Content = "▶ Start", Style = knopfStil, MinWidth = 100 };
        _pause = new Button { Content = "⏸ Pause", Style = knopfStil, MinWidth = 90, IsEnabled = false,
                              Margin = new Thickness(6, 0, 0, 0) };
        _pause.Click += (_, _) =>
        {
            _pausiert = !_pausiert;
            _pause.Content = _pausiert ? "▶ Weiter" : "⏸ Pause";
            _status!.Text = _pausiert ? "Pause (die Änderungen bleiben, bis Stopp)." : "Läuft …";
            if (_pausiert) _laufzeit.Stop(); else _laufzeit.Start();
            Schreiben(_pausiert ? "PAUSE" : "WEITER", 0, "");
        };
        _stop = new Button { Content = "■ Stopp und zurücknehmen", Style = knopfStil, MinWidth = 180, IsEnabled = false,
                             Margin = new Thickness(6, 0, 0, 0) };
        var log = new Button { Content = "Protokoll öffnen", Style = knopfStil, MinWidth = 110, Margin = new Thickness(6, 0, 0, 0) };
        _start.Click += (_, _) => Starten();
        _stop.Click += async (_, _) => await Stoppen();
        log.Click += (_, _) =>
        {
            try { if (File.Exists(Logdatei)) Process.Start(new ProcessStartInfo(Logdatei) { UseShellExecute = true }); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        };
        // 1.244: Reste früherer Tests löschen (abgestürzt, hart beendet, oder vor 1.244)
        var aufraeumen = new Button { Content = "Reste aufräumen", Style = knopfStil, MinWidth = 110, Margin = new Thickness(6, 0, 0, 0),
                                      ToolTip = "Löscht ab heute alle Einträge mit der Tätigkeit „Stresstest …“ und die Einträge,\n" +
                                                "die ein abgebrochener Kollegen-Test angelegt hat." };
        aufraeumen.Click += async (_, _) => await ResteAufraeumen(aufraeumen);
        knoepfe.Children.Add(_start); knoepfe.Children.Add(_pause); knoepfe.Children.Add(_stop); knoepfe.Children.Add(aufraeumen); knoepfe.Children.Add(log);
        oben.Children.Add(knoepfe);

        _status = new TextBlock { Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 4), Text = "Bereit." };
        oben.Children.Add(_status);
        _werte = new TextBlock { Foreground = schrift, FontFamily = new FontFamily("Consolas"), FontSize = 12,
                                 Margin = new Thickness(0, 0, 0, 8) };
        raster.Children.Add(oben);
        // 1.473: links die Tabelle, rechts die Echtzeitgrafik
        var mitte = new Grid { Height = 340 };
        _werte.MaxWidth = 540; _werte.TextWrapping = TextWrapping.Wrap;
        mitte.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        mitte.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        Grid.SetColumn(_live, 1);
        mitte.Children.Add(_werte);
        mitte.Children.Add(_live);
        DockPanel.SetDock(mitte, Dock.Top);
        raster.Children.Add(mitte);

        _verlauf = new ListBox { FontFamily = new FontFamily("Consolas"), FontSize = 11 };
        raster.Children.Add(_verlauf);
        Content = raster;

        // Anzeige jede Sekunde auffrischen
        var uhr = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(1) };
        uhr.Tick += (_, _) => WerteAnzeigen();
        uhr.Start();

        // Schließen während des Tests: erst alles zurücknehmen
        Closing += async (_, e) =>
        {
            if (_lauf == null && _ursprung.Count == 0) { uhr.Stop(); return; }
            e.Cancel = true;
            if (_schliessenNachStopp) return;   // läuft schon
            _schliessenNachStopp = true;
            await Stoppen();
            uhr.Stop();
            Close();
        };
    }

    private void TempoAnzeigen() => _tempoText.Text = SimModus ? $"{_tempo.Value:0} Anschläge pro Minute"
                                                    : JahrModus ? $"{_tempo.Value:0} Aktionen/min je Steuerer"
                                                    : $"{_tempo.Value:0} Aktionen pro Minute";

    // =================================================================
    //  Starten / Stoppen
    // =================================================================

    private void Starten()
    {
        if (JahrModus) { JahrStarten(); return; }   // 1.464
        if (SimModus && _person.SelectedItem is not Stammwahl)
        {
            Meldung.Show("Bitte zuerst auswählen, wen der Test simulieren soll.", "Stresstest");
            return;
        }
        _sim = SimModus && _person.SelectedItem is Stammwahl w ? (w.Id, w.Text) : null;
        (_von, _bis) = SimModus ? (_wocheVon, _wocheBis) : (_monatVon, _monatBis);
        _modus.IsEnabled = _person.IsEnabled = false;
        _start.IsEnabled = false;
        _stop.IsEnabled = true;
        _pause.IsEnabled = true;
        _pausiert = false;
        _abbruch = new CancellationTokenSource();
        var token = _abbruch.Token;
        _laufzeit.Restart();
        lock (_sperre)
        {
            _proben.Clear(); _dateiProben.Clear(); _zeiten.Clear(); _fehlerArten.Clear(); _fehlerZeiten.Clear(); _deadlockZeiten.Clear();
            _konflikte = _fehler = _zurueck = 0;
        }
        lock (Laufende) Laufende.Add(this);
        Schreiben("START", 0, $"{Environment.MachineName}, {(_sim is { } p ? "als " + p.Name + ", " : "")}" +
                              $"{Datumshilfe.Anzeige(_von)}-{Datumshilfe.Anzeige(_bis)}, {_tempo.Value:0}/min");
        _status.Text = "Läuft …";
        // Eigene Verbindung, damit der normale Planer unabhängig weiterläuft
        var db = new PlanerDatenbank(_einstellungen);
        var mitarbeiter = db.LadeAktiveMitarbeiterWahl().Select(m => m.Id).ToList();
        _lauf = Task.Run(() => Schleife(db, mitarbeiter, token));
    }

    private async Task Stoppen()
    {
        if (_jahrLaeuft) { await JahrStoppen(); return; }   // 1.464
        _stop.IsEnabled = false;
        _pause.IsEnabled = false;
        _pausiert = false;
        _pause.Content = "⏸ Pause";
        _status.Text = "Stoppe und nehme alle Änderungen zurück …";
        _abbruch?.Cancel();
        if (_lauf != null) { try { await _lauf; } catch { /* Abbruch */ } }
        _lauf = null;
        _laufzeit.Stop();
        lock (Laufende) Laufende.Remove(this);
        var db = new PlanerDatenbank(_einstellungen);
        int anzahl = _ursprung.Count;
        await Task.Run(() =>
        {
            // 1.244: jeden Eintrag einzeln absichern (vorher brach ein Fehler alles ab) und bis zu 3 Runden
            for (int runde = 0; runde < 3 && _ursprung.Count > 0; runde++)
            {
                foreach (int id in _ursprung.Keys.ToList())
                {
                    try { Zuruecknehmen(db, id); }
                    catch (Exception fehler) { FehlerZaehlen(fehler); }
                }
                if (_ursprung.Count > 0) Thread.Sleep(1000);
            }
            // simulierter Kollege verschwindet aus der Anzeige der anderen
            if (_sim != null) try { db.SitzungAbmelden(_simSchluessel); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
        });
        Schreiben("STOPP", 0, $"{anzahl} Einträge zurückgenommen, noch offen: {_ursprung.Count}");
        _status.Text = _ursprung.Count == 0
            ? $"Gestoppt. Alle {anzahl} angefassten Einträge sind zurückgenommen."
            : $"Gestoppt. {_ursprung.Count} Einträge ließen sich nicht zurücknehmen (siehe Protokoll).";
        _start.IsEnabled = true;
        _modus.IsEnabled = _person.IsEnabled = true;
        WerteAnzeigen();

        // 1.243: Auswertung mit Diagrammen (nicht beim Schließen des Fensters)
        if (!_schliessenNachStopp && _proben.Count > 0)
        {
            StresstestAuswertung.Daten daten;
            lock (_sperre)
                daten = new StresstestAuswertung.Daten(
                    Title + (_sim is { } p ? $" – als {p.Name}" : " – zufällig"), Environment.MachineName,
                    _laufzeit.Elapsed, _tempo.Value, _sim != null,
                    _proben.ToList(), _dateiProben.ToList(), new Dictionary<string, int>(_fehlerArten), _zurueck);
            var auswertung = new StresstestAuswertung(daten);
            auswertung.Show();
        }
    }

    // =================================================================
    //  Die Schleife im Hintergrund
    // =================================================================

    private void Schleife(PlanerDatenbank db, List<int> mitarbeiter, CancellationToken token)
    {
        var anwesend = Stopwatch.StartNew();
        while (!token.IsCancellationRequested)
        {
            // 1.242: Pause. Der simulierte Kollege meldet sich weiter als anwesend (sonst verschwindet er nach 20 s).
            if (_pausiert)
            {
                if (_sim != null && anwesend.Elapsed.TotalSeconds > 9)
                {
                    try { SimMelden(db, null, null, null, null, false, null); } catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
                    anwesend.Restart();
                }
                try { Task.Delay(300, token).Wait(); } catch { /* abgebrochen */ }
                continue;
            }
            Nebenbei(db);
            if (_sim != null)
            {
                try { SimSchritt(db, mitarbeiter, token); }
                catch (Exception fehler)
                {
                    FehlerZaehlen(fehler);
                    try { Task.Delay(1000, token).Wait(); } catch { /* abgebrochen */ }
                }
                anwesend.Restart();
                continue;
            }
            var aktionsUhr = Stopwatch.StartNew();   // 04.12.2026: Dauer der Aktion von der Pause abziehen
            try
            {
                int hoechstens = 30;
                Dispatcher.Invoke(() => { if (int.TryParse(_hoechstens.Text, out int h) && h > 0) hoechstens = h; });
                bool fremde = Dispatcher.Invoke(() => _fremde.IsChecked == true);

                double wurf = _zufall.NextDouble();
                if (_ursprung.Count >= hoechstens) Zuruecknehmen(db, _ursprung.Keys.ElementAt(_zufall.Next(_ursprung.Count)));
                else if (wurf < 0.40 || _eigene.Count == 0) NeuAnlegen(db, mitarbeiter);
                else if (wurf < 0.65) Aendern(db, _eigene[_zufall.Next(_eigene.Count)], "eigen ändern");
                else if (wurf < 0.85 && fremde) FremdAendern(db);
                else WocheLesen(db);
            }
            catch (Exception fehler)
            {
                FehlerZaehlen(fehler);
            }

            // Pause bis zur nächsten Aktion (etwas zufällig, damit mehrere Rechner nicht im Gleichschritt laufen).
            // 04.12.2026: Die Zeit, die die Aktion selbst gebraucht hat, wird abgezogen. Vorher kam bei
            // "100 pro Minute" auf Azure nur ~48 heraus (600 ms Pause + 700 ms Aktion). Jetzt wird das
            // eingestellte Tempo erreicht, bis die Leitung nicht mehr hergibt (dann ohne Pause weiter).
            double proMinute = Dispatcher.Invoke(() => _tempo.Value);
            int pause = Math.Max(0, (int)(60000 / proMinute * (0.5 + _zufall.NextDouble()) - aktionsUhr.ElapsedMilliseconds));
            try { Task.Delay(pause, token).Wait(); } catch { /* abgebrochen */ }
        }
    }

    private DateOnly ZufallsTag() => _von.AddDays(_zufall.Next(_bis.DayNumber - _von.DayNumber + 1));

    private static readonly string[] Orte = { "Lindenau", "Ahornfeld", "Erlenbach", "Kieselberg", "Moosdorf", "Tannheide" };

    private void NeuAnlegen(PlanerDatenbank db, List<int> mitarbeiter)
    {
        if (mitarbeiter.Count == 0) return;
        var tag = ZufallsTag();
        int ma = mitarbeiter[_zufall.Next(mitarbeiter.Count)];
        string text = $"Stresstest {Environment.MachineName} #{Interlocked.Increment(ref _nummer)}";
        var uhr = Stopwatch.StartNew();
        var e = db.Handeln(_ich, h => h.Neu(tag, ma, null, ("taetigkeit", text), ("ort", Orte[_zufall.Next(Orte.Length)])));
        SperreMessen(db);
        Messen("neu", uhr, e.Gespeichert ? $"{Datumshilfe.Anzeige(tag)} {text}" : e.Ergebnis.ToString());
        if (e.Gespeichert && e.NeueId is int id)
        {
            lock (_sperre) { _ursprung[id] = null; _eigene.Add(id); }
            OffenAendern(id, true);
        }
    }

    private void FremdAendern(PlanerDatenbank db)
    {
        var uhr = Stopwatch.StartNew();
        var ids = db.EinsatzIdsImZeitraum(_von, _bis).Where(i => !_eigene.Contains(i) && !IstTesteintrag(i)).ToList();
        Messen("ids lesen", uhr, $"{ids.Count} fremde Einträge");
        if (ids.Count == 0) return;
        Aendern(db, ids[_zufall.Next(ids.Count)], "fremd ändern");
    }

    /// <summary>
    /// Hinweis eines Eintrags ändern. Zuerst mit dem Stand, den wir kennen; hat jemand anderes
    /// dazwischen geändert, wird überschrieben (Stand neu lesen, noch einmal) wie "Meine Eingabe speichern".
    /// </summary>
    private void Aendern(PlanerDatenbank db, int id, string art) =>
        Ueberschreiben(db, id, art, _ich, ("hinweis", $"Stresstest {DateTime.Now:HH:mm:ss} {Environment.MachineName}"));

    /// <summary>Werte in einen Eintrag schreiben; Konflikt = Stand neu lesen und überschreiben. true = gespeichert.</summary>
    private bool Ueberschreiben(PlanerDatenbank db, int id, string art, int? benutzer, params (string Spalte, object? Wert)[] werte)
    {
        var uhr = Stopwatch.StartNew();
        var vorher = db.Sichern(id);
        if (vorher == null)
        {
            Messen(art, uhr, "Eintrag gibt es nicht mehr");
            lock (_sperre) { _ursprung.Remove(id); _eigene.Remove(id); }
            return false;
        }
        // Stand von eben; schreibt jemand genau dazwischen, gibt es einen Konflikt (der wird unten überschrieben)
        long? version = PlanerDatenbank.VersionVon(vorher);
        var e = db.Handeln(benutzer, h => h.Aendern(id, version, werte));
        SperreMessen(db);
        string ergebnis = "ok";
        if (e.Ergebnis == Speicherergebnis.Veraltet)
        {
            lock (_sperre) { _konflikte++; _fehlerArten["Konflikt"] = _fehlerArten.GetValueOrDefault("Konflikt") + 1; }
            var jetzt = db.Sichern(id);
            version = PlanerDatenbank.VersionVon(jetzt);
            e = db.Handeln(benutzer, h => h.Aendern(id, version, werte));
            SperreMessen(db);
            ergebnis = e.Gespeichert ? "Konflikt, überschrieben" : "Konflikt, " + e.Ergebnis;
        }
        else if (!e.Gespeichert) ergebnis = e.Ergebnis.ToString();
        Messen(art, uhr, $"#{id} {ergebnis}");

        // Ersten Stand merken, damit Stopp ihn wiederherstellen kann
        if (e.Gespeichert)
            lock (_sperre)
                if (!_ursprung.ContainsKey(id)) _ursprung[id] = vorher;
        return e.Gespeichert;
    }

    // =================================================================
    //  1.242 Kollegen simulieren: wie ein Mensch eine Zelle anklicken,
    //  tippen, speichern
    // =================================================================

    private static readonly string[] Saetze =
    {
        "Kabel verlegen", "Trafo tauschen", "Störung beheben", "Hausanschluss setzen", "Muffe setzen",
        "Kabelfehler orten", "Begehung Leitung", "Station prüfen", "Mast tauschen", "Zähler setzen",
        "Freileitung abbauen", "Erdung messen", "Schaltung vorbereiten", "Baustelle einrichten"
    };
    private static readonly string[] SimFelder = { "Taetigkeit", "Ort", "Hinweis" };

    /// <summary>Position des simulierten Kollegen in die Tabelle sitzung schreiben (wie ein echtes Fenster).</summary>
    private void SimMelden(PlanerDatenbank db, DateOnly? tag, int? einsatzId, int? mitarbeiterId, string? feld, bool tippt, string? entwurf)
    {
        var (id, name) = _sim!.Value;
        var uhr = Stopwatch.StartNew();
        db.SitzungMelden(_simSchluessel, id, name, tag, einsatzId, einsatzId == null ? mitarbeiterId : null, null, feld, tippt, entwurf);
        lock (_sperre)
        {
            if (!_zeiten.TryGetValue("melden", out var liste)) _zeiten["melden"] = liste = new List<double>();
            liste.Add(uhr.Elapsed.TotalMilliseconds);   // nur zählen, nicht jede Meldung ins Protokoll
        }
    }

    /// <summary>Wartet ms Millisekunden; false = abgebrochen oder Pause gedrückt.</summary>
    private bool Warten(int ms, CancellationToken token)
    {
        try { Task.Delay(ms, token).Wait(); } catch { return false; }
        return !token.IsCancellationRequested && !_pausiert;
    }

    private void SimSchritt(PlanerDatenbank db, List<int> mitarbeiter, CancellationToken token)
    {
        // 1. Ziel wählen: vorhandenen Eintrag der Woche (Feld zufällig) oder leere Zeile einer Person
        var ids = db.EinsatzIdsImZeitraum(_von, _bis).Where(i => !IstTesteintrag(i)).ToList();
        int? einsatzId = null;
        DateOnly tag;
        int? ma;
        string feld;
        if (ids.Count > 0 && _zufall.NextDouble() < 0.6)
        {
            int id = ids[_zufall.Next(ids.Count)];
            var stand = db.Sichern(id);
            if (stand == null) return;
            tag = DateOnly.Parse(Convert.ToString(stand.Einsatz["datum"])![..10]);
            ma = stand.Einsatz["mitarbeiter_id"] is { } m and not DBNull ? Convert.ToInt32(m) : null;
            einsatzId = id;
            feld = SimFelder[_zufall.Next(SimFelder.Length)];
        }
        else
        {
            if (mitarbeiter.Count == 0) return;
            tag = ZufallsTag();
            ma = mitarbeiter[_zufall.Next(mitarbeiter.Count)];
            feld = "Taetigkeit";
        }

        // 2. Zelle anklicken, kurz überlegen
        SimMelden(db, tag, einsatzId, ma, feld, false, null);
        if (!Warten(_zufall.Next(600, 1600), token)) { SimMelden(db, tag, einsatzId, ma, feld, false, null); return; }

        // 3. Buchstabe für Buchstabe tippen, jede Sekunde den Zwischenstand melden (Live mitlesen)
        string text = Saetze[_zufall.Next(Saetze.Length)] + (_zufall.Next(3) == 0 ? $" {_zufall.Next(1, 99)}" : "");
        var getippt = new System.Text.StringBuilder();
        var seitMeldung = Stopwatch.StartNew();
        foreach (char c in text)
        {
            double proMinute = Dispatcher.Invoke(() => _tempo.Value);
            int pause = (int)(60000 / proMinute * (0.6 + 0.8 * _zufall.NextDouble()));
            if (!Warten(pause, token))
            {
                SimMelden(db, tag, einsatzId, ma, feld, false, null);   // wie Esc: nichts gespeichert
                Schreiben("abgebrochen", 0, $"beim Tippen von \"{text}\"");
                return;
            }
            getippt.Append(c);
            if (seitMeldung.ElapsedMilliseconds >= 1000)
            {
                SimMelden(db, tag, einsatzId, ma, feld, true, getippt.ToString());
                seitMeldung.Restart();
            }
        }
        SimMelden(db, tag, einsatzId, ma, feld, true, text);

        // 4. Speichern (Enter) im Namen des simulierten Kollegen
        string spalte = PlanerDatenbank.Spalten[feld];
        var (simId, simName) = _sim!.Value;
        if (einsatzId is int vorhanden)
        {
            Ueberschreiben(db, vorhanden, "als " + simName.Split(' ')[0], simId, (spalte, text));
        }
        else
        {
            var uhr = Stopwatch.StartNew();
            var e = db.Handeln(simId, h => h.Neu(tag, ma, null, (spalte, text)));
            SperreMessen(db);
            Messen("als " + simName.Split(' ')[0], uhr, e.Gespeichert ? $"neu {Datumshilfe.Anzeige(tag)}: {text}" : e.Ergebnis.ToString());
            if (e.Gespeichert && e.NeueId is int neu)
            {
                lock (_sperre) { _ursprung[neu] = null; _eigene.Add(neu); }
                OffenAendern(neu, true);
                einsatzId = neu;
            }
        }
        SimMelden(db, tag, einsatzId, ma, feld, false, null);

        // 5. Zu viele angefasst? Einen zurücknehmen. Dann kurz verschnaufen.
        int hoechstens = 30;
        Dispatcher.Invoke(() => { if (int.TryParse(_hoechstens.Text, out int h) && h > 0) hoechstens = h; });
        if (_ursprung.Count > hoechstens) Zuruecknehmen(db, _ursprung.Keys.ElementAt(_zufall.Next(_ursprung.Count)));
        Warten(_zufall.Next(1000, 3500), token);
    }

    private void WocheLesen(PlanerDatenbank db)
    {
        var tag = ZufallsTag();
        var uhr = Stopwatch.StartNew();
        var woche = Wochenplan.Laden(db, tag);
        Messen("Woche lesen", uhr, $"KW um {Datumshilfe.Anzeige(tag)}, {woche.Zeilen.Count} Zeilen, {woche.Art}");
    }

    /// <summary>
    /// Einen angefassten Eintrag zurücksetzen: vom Test angelegte löschen, fremde auf ihren alten Stand.
    /// Gegen den Stand, der JETZT da ist (auch wenn inzwischen jemand anderes geändert hat).
    /// </summary>
    private void Zuruecknehmen(PlanerDatenbank db, int id)
    {
        EinsatzSicherung? ursprung;
        lock (_sperre) if (!_ursprung.TryGetValue(id, out ursprung)) return;
        var uhr = Stopwatch.StartNew();
        for (int versuch = 0; versuch < 3; versuch++)
        {
            var jetzt = db.Sichern(id);
            if (jetzt == null && ursprung == null) break;   // schon weg
            // 1.244: Hat inzwischen jemand anderes (z. B. ein zweiter Stresstest) den Eintrag gelöscht,
            // bleibt er weg. Früher wurde er hier wiederhergestellt -> Reste im Plan.
            if (jetzt == null) break;
            var e = db.ZustaendeSetzen(new[] { new Zustandsschritt(id, jetzt, ursprung) }, _ich);
            if (e.Gespeichert) break;
            if (versuch == 2) { Messen("zurück", uhr, $"#{id} ging nicht: {e.Ergebnis}"); return; }
        }
        lock (_sperre) { _ursprung.Remove(id); _eigene.Remove(id); _zurueck++; }
        if (ursprung == null) OffenAendern(id, false);
        Messen("zurück", uhr, $"#{id}" + (ursprung == null ? " gelöscht" : " alter Stand"));
    }

    // =================================================================
    //  Messen, Anzeigen, Protokoll
    // =================================================================

    private void Messen(string art, Stopwatch uhr, string text) => Messen(art, uhr.Elapsed.TotalMilliseconds, text);

    private void Messen(string art, double ms, string text, bool insProtokoll = true)
    {
        lock (_sperre)
        {
            if (!_zeiten.TryGetValue(art, out var liste)) _zeiten[art] = liste = new List<double>();
            liste.Add(ms);
            _proben.Add(new StresstestAuswertung.Probe(_laufzeit.Elapsed.TotalSeconds, art, ms));
        }
        if (insProtokoll) Schreiben(art, ms, text);
    }

    /// <summary>1.243: Nach jeder Handlung: wie lange auf die Schreibsperre gewartet und wie lange geschrieben wurde.</summary>
    private void SperreMessen(PlanerDatenbank db)
    {
        var (warten, schreiben) = db.LetzteHandlung;
        Messen("Sperre warten", warten, "", false);
        Messen("schreiben", schreiben, "", false);
    }

    /// <summary>1.243: Alle 5 s Ping (SELECT 1), alle 10 s Größe der Datenbank- und Journal-Datei.</summary>
    private void Nebenbei(PlanerDatenbank db)
    {
        if (DateTime.Now >= _naechsterPing)
        {
            _naechsterPing = DateTime.Now.AddSeconds(5);
            try
            {
                var uhr = Stopwatch.StartNew();
                db.Ping();
                Messen("Ping", uhr.Elapsed.TotalMilliseconds, "", false);
            }
            catch (Exception fehler) { FehlerZaehlen(fehler); }
        }
        if (DateTime.Now >= _naechsteDatei)
        {
            _naechsteDatei = DateTime.Now.AddSeconds(10);
            try
            {
                string datei = _einstellungen.SqliteDateiImBetrieb();
                double Kb(string pfad) { var f = new FileInfo(pfad); return f.Exists ? f.Length / 1024.0 : 0; }
                lock (_sperre) _dateiProben.Add((_laufzeit.Elapsed.TotalSeconds, Kb(datei), Kb(datei + "-journal")));
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
    }

    /// <summary>1.243: Fehler zählen, nach Art sortiert (SQLite-Fehlercodes: 5/6 = gesperrt, 10/14 = Datei/Netz).</summary>
    private void FehlerZaehlen(Exception fehler)
    {
        string art = fehler switch
        {
            Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 5 or 6 } => "gesperrt",
            Microsoft.Data.Sqlite.SqliteException { SqliteErrorCode: 10 or 14 or 26 } => "Netz/Datei",
            TimeoutException => "Zeitüberschreitung",
            _ when fehler.Message.Contains("timeout", StringComparison.OrdinalIgnoreCase)
                   || fehler.Message.Contains("Zeitüberschreitung", StringComparison.OrdinalIgnoreCase) => "Zeitüberschreitung",
            _ when fehler.Message.Contains("locked", StringComparison.OrdinalIgnoreCase) => "gesperrt",
            IOException or UnauthorizedAccessException or FileNotFoundException => "Netz/Datei",
            _ => "sonstige"
        };
        lock (_sperre) { _fehler++; _fehlerArten[art] = _fehlerArten.GetValueOrDefault(art) + 1; _fehlerZeiten.Add(_laufzeit.Elapsed.TotalSeconds); }
        Schreiben("FEHLER", 0, $"[{art}] {fehler.Message}");
        Fehlerprotokoll.Schreiben("Stresstest", fehler);
    }

    private void Schreiben(string art, double ms, string text)
    {
        string zeile = $"{DateTime.Now:HH:mm:ss}  {art,-12} {ms,7:0} ms  {text}";
        Dispatcher.BeginInvoke(() =>
        {
            _verlauf.Items.Insert(0, zeile);
            while (_verlauf.Items.Count > 300) _verlauf.Items.RemoveAt(_verlauf.Items.Count - 1);
        });
        try
        {
            Directory.CreateDirectory(Fehlerprotokoll.Ordner);
            File.AppendAllText(Logdatei, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff};{Environment.MachineName};{art};{ms:0};{text}\n");
        }
        catch { /* Protokoll ist nur Beiwerk */ }
    }

    /// <summary>1.244: Reste löschen: "Stresstest …"-Einträge ab heute und gemerkte Einträge abgebrochener Tests.</summary>
    private async Task ResteAufraeumen(Button knopf)
    {
        if (_lauf != null) { Meldung.Show("Erst den laufenden Test stoppen.", "Stresstest"); return; }
        knopf.IsEnabled = false;
        try
        {
            var db = new PlanerDatenbank(_einstellungen);
            List<int> ids;
            lock (Offen) ids = Offen.ToList();
            var reste = await Task.Run(() => db.StresstestReste().Union(ids).ToList());
            if (reste.Count == 0) { Meldung.Show("Keine Reste gefunden.", "Stresstest"); return; }
            if (Meldung.Show($"{reste.Count} Testeinträge löschen?", "Stresstest", MessageBoxButton.YesNo, MessageBoxImage.Question)
                != MessageBoxResult.Yes) return;
            int geloescht = await Task.Run(() =>
            {
                // 1.474: alle auf einmal (je 200 ein Befehl); nur wenn das scheitert, wie früher einzeln
                try
                {
                    int da = db.StresstestSichernViele(reste).Count;
                    db.StresstestLoeschenViele(reste);
                    OffenEntfernen(reste);
                    return da;
                }
                catch (Exception gesamt) { Fehlerprotokoll.Schreiben("Stresstest aufräumen (alle auf einmal)", gesamt); }
                int n = 0;
                foreach (int id in reste)
                {
                    try
                    {
                        var jetzt = db.Sichern(id);
                        bool weg = jetzt == null;   // gibt es schon nicht mehr
                        if (!weg && db.ZustaendeSetzen(new[] { new Zustandsschritt(id, jetzt, null) }, _ich).Gespeichert) { n++; weg = true; }
                        if (weg) OffenAendern(id, false);
                    }
                    catch (Exception fehler) { Fehlerprotokoll.Schreiben("Stresstest aufräumen", fehler); }
                }
                return n;
            });
            Schreiben("AUFRÄUMEN", 0, $"{geloescht} Reste gelöscht");
            Meldung.Show($"{geloescht} Testeinträge gelöscht.", "Stresstest");
        }
        finally { knopf.IsEnabled = true; }
    }

    private void WerteAnzeigen()
    {
        var text = new System.Text.StringBuilder();
        lock (_sperre)
        {
            text.AppendLine($"Laufzeit {_laufzeit.Elapsed:hh\\:mm\\:ss}   angefasst {_ursprung.Count}   Konflikte {_konflikte}   " +
                            $"Fehler {_fehler}   zurückgenommen {_zurueck}");
            double minuten = Math.Max(1.0 / 60, _laufzeit.Elapsed.TotalMinutes);
            int aktionen = _proben.Count(p => StresstestAuswertung.IstAktion(p.Art));
            text.AppendLine($"Durchsatz {aktionen / minuten:0.0} Aktionen/min" + (_sim == null ? $" (eingestellt {_tempo.Value:0})" : "") +
                            (_fehlerArten.Count > 0 ? "   " + string.Join(", ", _fehlerArten.Select(f => $"{f.Key} {f.Value}")) : ""));
            if (_jahrLaeuft)   // 1.464: Fehlerüberwachung beim Test mit 7 Steuerern
                text.AppendLine($"Prüffehler {_jPruefFehler}   Fehlerliste {_jFehlerListe.Count}   je Steuerer: " +
                                string.Join(" ", Enumerable.Range(1, Steuerer).Select(i => $"S{i} {_jJeSteuerer[i]}")));
            text.AppendLine($"{"Aktion",-12} {"Anzahl",7} {"Mittel",8} {"95 %",8} {"Max",8}");
            foreach (var (art, liste) in _zeiten.OrderBy(z => z.Key))
            {
                var sortiert = liste.OrderBy(x => x).ToList();
                double p95 = sortiert[Math.Min(sortiert.Count - 1, (int)(sortiert.Count * 0.95))];
                text.AppendLine($"{art,-12} {liste.Count,7} {liste.Average(),6:0} ms {p95,5:0} ms {sortiert[^1],5:0} ms");
            }
        }
        _werte.Text = text.ToString().TrimEnd();
        LiveZeichnen();
    }

    /// <summary>1.473: Echtzeitgrafik mit den letzten 5 Minuten füttern (Kopie unter lock).</summary>
    private void LiveZeichnen()
    {
        double jetzt = _laufzeit.Elapsed.TotalSeconds;
        int dl = PlanerDatenbank.DeadlockWiederholt;
        List<StresstestAuswertung.Probe> proben;
        List<double> fehler, deadlocks;
        lock (_sperre)
        {
            if (_laufzeit.IsRunning) for (; _deadlocksGesehen < dl; _deadlocksGesehen++) _deadlockZeiten.Add(jetzt);
            _deadlocksGesehen = dl;
            int ab = _proben.FindLastIndex(p => p.T < jetzt - 300) + 1;   // nach Zeit sortiert: nur das Ende kopieren
            proben = _proben.GetRange(ab, _proben.Count - ab);
            fehler = _fehlerZeiten.ToList();
            deadlocks = _deadlockZeiten.ToList();
        }
        _live.Setzen(proben, fehler, deadlocks, jetzt);
    }
}
