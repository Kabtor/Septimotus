// =====================================================================
//  HauptFenster.Mehrnutzer.cs – andere Nutzer im Plan sehen (1.174)
// =====================================================================
//  Wunsch 30.11.2026: "Eine Anzeige wie in Excel mit mehreren Bearbeitern
//  ... ja, das wäre gut."
//  * Alle 3 Sekunden: eigene Zelle melden (nur wenn sie sich geändert hat,
//    sonst alle 9 Sekunden als "noch da"), die anderen dieser Woche lesen und
//    um ihre Zelle einen farbigen Rahmen mit Namen zeichnen (✎ = tippt gerade).
//  * Alle 6 Sekunden: hat jemand in dieser Woche etwas geändert? Dann neu
//    laden, aber nicht, während man selbst gerade in einer Zelle tippt.
//  Jede Person bekommt immer dieselbe Farbe (aus dem Namen berechnet).
//  1.206 (Wunsch): Haben zwei die gleiche Farbe (oder dieselbe Person in
//  mehreren Fenstern/Rechnern), bekommt der nächste die nächste freie Farbe.
//  VBA-Vergleich: Application.OnTime alle paar Sekunden.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private DispatcherTimer? _mehrnutzerTimer;
    /// <summary>Kennung dieses Fensters in der Tabelle sitzung (Rechner|Benutzer|Fenster).</summary>
    private readonly string _sitzung = $"{Environment.MachineName}|{Environment.UserName}|{Guid.NewGuid():N}";
    private string EigenerAnfang => $"{Environment.MachineName}|{Environment.UserName}|";
    private string _letzteMeldung = "";
    private DateTime _gemeldetUm = DateTime.MinValue;
    private DateTime _standGeprueft = DateTime.MinValue;
    private DateTime _letzterTick = DateTime.MinValue;   // 1.210
    /// <summary>Stand der angezeigten Woche beim letzten Laden (siehe PlanerDatenbank.WochenStand).</summary>
    private string? _wochenStand;
    private string? _auffrischStand;   // 1.254: dieser Stand wird gerade im Hintergrund geladen
    private List<FremdeSitzung> _andere = new();
    /// <summary>
    /// 1.183: Nach Fehlern in Folge wird nicht mehr endgültig aufgegeben (früher: Mehrnutzer-Anzeige
    /// still aus bis zum Neustart), sondern mit wachsendem Abstand weiter versucht:
    /// 15 s, 30 s, 1 min, 2 min, höchstens 5 min. Solange zeigt die Statusleiste einen roten Hinweis.
    /// </summary>
    private DateTime _naechsterVersuch = DateTime.MinValue;

    /// <summary>Beim Öffnen des Fensters starten (HauptFenster.xaml.cs).</summary>
    private void MehrnutzerStarten()
    {
        if (_mehrnutzerTimer != null) return;
        // 1.241: Takt 1 Sekunde, gearbeitet wird aber nur alle 3 Sekunden, außer beim Live-Mitlesen
        // (jemand tippt gerade, hier oder bei den anderen), siehe MehrnutzerTick
        _mehrnutzerTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1) };
        _mehrnutzerTimer.Tick += (_, _) => MehrnutzerTick();
        _mehrnutzerTimer.Start();
        Closed += (_, _) =>
        {
            _mehrnutzerTimer?.Stop();
            // 1.592: Netz weg: nicht abmelden (würde bis zum Zeitlimit hängen), die Sitzung läuft nach 20 s von selbst ab
            try { if (_db != null && !_db.NurLesen && _db.HatSitzung && !Verbindungslage.Weg) _db.SitzungAbmelden(_sitzung); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        };
    }

    /// <summary>
    /// Stand einer Woche lesen, VOR dem Laden (1.185, Prüfbericht M5). Speichert jemand zwischen
    /// Stand-Lesen und Laden, führt das höchstens zu einem überflüssigen Nachladen; andersherum
    /// (erst laden, dann Stand) wäre seine Änderung nie nachgeladen worden.
    /// </summary>
    private string? WochenStandLesen(DateOnly montag)
    {
        try { return _db?.WochenStand(montag, montag.AddDays(7)); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
    }

    /// <summary>
    /// Wird gerade in einer Zelle des Plans getippt? 1.279: Auch das Feld mit Formatierung
    /// (RichEditor, z. B. Tätigkeit) zählt, nicht nur ein einfaches Textfeld. Vorher galt dort
    /// "tippt nicht": kein ✎ bei den anderen, kein Live-Text, und ein Auffrischen nach einer
    /// fremden Änderung warf den gerade getippten Text still weg.
    /// VBA-Vergleich: If Application.Interactive And "Zelle im Bearbeitungsmodus" Then ...
    /// </summary>
    private bool TipptGerade => Keyboard.FocusedElement is System.Windows.Controls.Primitives.TextBoxBase t && IstInPlan(t);

    /// <summary>1.279: Text im gerade bearbeiteten Feld (einfaches Textfeld oder Feld mit Formatierung).</summary>
    private static string? EingabeText() => Keyboard.FocusedElement switch
    {
        TextBox t => t.Text,
        RichTextBox r => new System.Windows.Documents.TextRange(r.Document.ContentStart, r.Document.ContentEnd).Text.TrimEnd('\r', '\n'),
        _ => null
    };

    /// <summary>
    /// 1.281 (Wunsch 03.12.2026): Wer bearbeitet gerade diesen Eintrag (tippt in einer seiner Zellen)?
    /// null = niemand. Löschen, Leeren und Verschieben werden dann gesperrt, sonst wäre sein Text
    /// beim Speichern weg oder landete an der falschen Stelle. Stand: höchstens ein paar Sekunden alt.
    /// </summary>
    private string? WerBearbeitet(int? einsatzId) =>
        einsatzId == null ? null : _andere.FirstOrDefault(a => a.Bearbeitet && a.EinsatzId == einsatzId)?.Name;

    /// <summary>1.281: Meldung "X bearbeitet den Eintrag gerade". true = gesperrt (nichts tun).</summary>
    private bool GesperrtWeilBearbeitet(int? einsatzId, string was)
    {
        // 1.285: Eintrag einer anderen Abteilung: hier nur ansehen
        if (einsatzId != null && _alleZeilen.FirstOrDefault(z => z.EinsatzId == einsatzId)?.FremdeAbteilung is { } ab)
        {
            Meldung.Show($"Dieser Eintrag gehört zur Abteilung {ab}.\n\n{was} geht nur dort (oben am Abteilungsnamen umschalten).",
                         "Andere Abteilung", MessageBoxButton.OK, MessageBoxImage.Information);
            return true;
        }
        if (WerBearbeitet(einsatzId) is not { } wer) return false;
        Meldung.Show($"{wer} bearbeitet diesen Eintrag gerade.\n\n{was} geht erst, wenn dort fertig getippt ist (Enter oder Esc).",
                     "Gerade in Arbeit", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>
    /// 1.363 (Wunsch 05.12.2026): Wer schreibt gerade in genau dieser Zelle (gleicher Tag, gleicher Eintrag
    /// bzw. gleiche leere Zeile, gleiche Spalte)? null = niemand. Liest frisch aus der Datenbank; geht das
    /// nicht, gilt der Stand der letzten Abfrage. Andere Zellen desselben Eintrags bleiben frei.
    /// </summary>
    private string? WerSchreibtInZelle(PlanZeile z, string? feld) =>
        feld == null ? null : WerSchreibtInZellen(z, new[] { feld })?.Wer;

    /// <summary>
    /// 1.466: wie WerSchreibtInZelle, aber für mehrere Zellen desselben Eintrags mit nur einer Abfrage
    /// (Terminfenster im My-Planer ändert mehrere Felder auf einmal). Liefert Name und Spalte.
    /// </summary>
    private (string Wer, string Feld)? WerSchreibtInZellen(PlanZeile z, IReadOnlyCollection<string> felder)
    {
        if (_db == null || _db.NurLesen || felder.Count == 0 || z.Art == Zeilenart.Tageskopf) return null;
        List<FremdeSitzung> alle;
        try
        {
            if (!_db.HatSitzung) return null;
            using var messung = Leistungsprotokoll.Messen("Zelle frei?");
            alle = _db.AnwesendeSitzungen();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); alle = _andere; }
        string anfang = EigenerAnfang, name = _benutzer?.Name ?? Environment.UserName;
        foreach (var feld in felder)
            if (alle.FirstOrDefault(a => a.Bearbeitet && !PlanerDatenbank.IstEigeneSitzung(a, anfang, name)
                                         && GleicheZelle(a, z, feld)) is { } wer)
                return (wer.Name, feld);
        return null;
    }

    /// <summary>1.363: Meldet die Sitzung a dieselbe Zelle? Leere Zeilen über Person bzw. Standort (Infozeile).</summary>
    private static bool GleicheZelle(FremdeSitzung a, PlanZeile z, string feld) =>
        a.Datum == z.Datum && string.Equals(a.Feld, feld, StringComparison.OrdinalIgnoreCase)
        && (z.EinsatzId != null
            ? a.EinsatzId == z.EinsatzId
            : a.EinsatzId == null && (z.Art == Zeilenart.Info ? a.ZeileStandortId == z.StandortId
                                                                : a.ZeileMitarbeiterId == z.MitarbeiterId));

    /// <summary>1.363: Beim nächsten Takt (spätestens 1 s) melden, ohne die 3-Sekunden-Pause abzuwarten.</summary>
    private bool _sofortMelden;
    private void SofortMelden()
    {
        _sofortMelden = true;
        // erst wenn das Eingabefeld die Tastatur hat (sonst gilt "tippt nicht")
        Dispatcher.BeginInvoke(MehrnutzerTick, DispatcherPriority.Background);
    }

    private bool IstInPlan(DependencyObject d)
    {
        for (DependencyObject? x = d; x != null; x = VisualTreeHelper.GetParent(x))
            if (x == Plan) return true;
        return false;
    }

    private bool _tickLaeuft;
    private DateTime _tickSeit;

    /// <summary>
    /// 1.178: Die Datenbank-Arbeit läuft im Hintergrund (auf einem Netzlaufwerk oder Server
    /// dauert jede Abfrage spürbar, vorher ruckelte der Planer alle 3 Sekunden). Hier im
    /// Fenster-Thread wird nur gesammelt, was gemeldet werden soll, und danach gezeichnet.
    /// </summary>
    private async void MehrnutzerTick()
    {
        // 1.700: Ein Takt, der länger als 2 Minuten nicht zurückkommt (Abfrage hängt nach Netzabbruch), sperrt nicht mehr für immer
        if (_tickLaeuft && DateTime.Now - _tickSeit > TimeSpan.FromMinutes(2)) _tickLaeuft = false;
        if (_db == null || !IsVisible || _tickLaeuft || DateTime.Now < _naechsterVersuch) return;
        // 1.210: Fenster im Hintergrund (nicht vorne oder minimiert) fragen nur alle 15 Sekunden.
        // Das reicht, damit die anderen sie weiter als "anwesend" sehen (dort gilt 20 s).
        // Geänderte Wochen laden sie erst beim Anklicken (_auffrischenOffen, HauptFenster.Fenster.cs).
        bool hinten = !IsActive || WindowState == WindowState.Minimized;
        bool sofort = _sofortMelden;   // 1.363: Bearbeiten begonnen/beendet: Pausen überspringen
        if (!sofort && hinten && DateTime.Now - _letzterTick < TimeSpan.FromSeconds(15)) return;
        // 1.241: Live mitlesen (Einstellung "live_mitlesen"): solange hier oder bei einem anderen
        // getippt wird, jede Sekunde; sonst wie bisher alle 3 Sekunden.
        bool live = _db.LiveMitlesen;
        bool schnell = live && !hinten && (TipptGerade || _andere.Any(a => a.Bearbeitet));
        if (!sofort && !schnell && DateTime.Now - _letzterTick < TimeSpan.FromSeconds(2.9)) return;
        _letzterTick = DateTime.Now;
        _sofortMelden = false;
        using var messung = Leistungsprotokoll.Messen("Mehrnutzer-Abfrage" + (hinten ? " (Hintergrund)" : ""));
        var db = _db;
        var montag = _angezeigterMontag;

        // 1. Was soll gemeldet werden? (Fenster-Thread)
        Action? melden = null;
        string meldung = "";
        if (!db.NurLesen)
        {
            var z = Plan.CurrentCell.Item as PlanZeile;
            string? feld = (Plan.CurrentCell.Column as PlanSpalte)?.Feld;
            bool tippt = TipptGerade;
            // Wunsch 04.12.2026: Im My-Planer zählt der angeklickte Termin (bzw. der im offenen Terminfenster)
            if (_sicht == "MyPlaner" && MyMeldeEintrag() is var (myZeile, myBearbeitet, myFeld))
            {
                // 1.466: offenes Terminfenster meldet das Feld, in dem man gerade ist (sonst Tätigkeit)
                z = myZeile; feld = myZeile == null ? null : myFeld; tippt = myBearbeitet;
            }
            // 1.241: der Text, der gerade in der Zelle getippt wird (nur mit Live mitlesen)
            string? entwurf = live && tippt ? EingabeText() : null;
            bool hatZelle = z != null && z.Art != Zeilenart.Tageskopf && !z.IstOutlook && feld != null;
            meldung = hatZelle ? $"{z!.Datum}|{z.EinsatzId}|{z.MitarbeiterId}|{z.StandortId}|{feld}|{tippt}|{entwurf}" : "keine";
            if (meldung != _letzteMeldung || DateTime.Now - _gemeldetUm > TimeSpan.FromSeconds(9))
            {
                string name = _benutzer?.Name ?? Environment.UserName;
                int? ich = _benutzer?.Id;
                string sitzung = _sitzung;
                if (hatZelle)
                {
                    var (datum, einsatz, ma, st, art) = (z!.Datum, z.EinsatzId, z.MitarbeiterId, z.StandortId, z.Art);
                    melden = () => db.SitzungMelden(sitzung, ich, name, datum, einsatz,
                                                    einsatz == null && art != Zeilenart.Info ? ma : null,
                                                    einsatz == null && art == Zeilenart.Info ? st : null, feld, tippt, entwurf);
                }
                else melden = () => db.SitzungMelden(sitzung, ich, name, null, null, null, null, null, false);
            }
        }
        bool standPruefen = DateTime.Now - _standGeprueft > TimeSpan.FromSeconds(6) && !TipptGerade;
        if (standPruefen) _standGeprueft = DateTime.Now;
        string eigenerAnfang = EigenerAnfang;
        string eigenerName = _benutzer?.Name ?? Environment.UserName;

        // 2. Datenbank im Hintergrund
        _tickLaeuft = true;
        _tickSeit = DateTime.Now;
        string? stand = null;
        List<FremdeSitzung>? andere = null, alle = null, myAndere = null;
        Exception? fehler = null;
        try
        {
            await Task.Run(() =>
            {
                if (!db.HatSitzung) return;
                melden?.Invoke();
                if (standPruefen) stand = db.WochenStand(montag, montag.AddDays(7));
                // 1.247: alle Anwesenden holen (für die Statusleiste), die anderen dieser Woche daraus filtern
                alle = db.AnwesendeSitzungen();
                andere = alle.Where(a => !PlanerDatenbank.IstEigeneSitzung(a, eigenerAnfang, eigenerName)
                                         && a.Datum is DateOnly d && d >= montag && d < montag.AddDays(7)).ToList();
                // My-Planer zeigt mehrere Wochen: dort alle anderen mit einem Eintrag
                myAndere = alle.Where(a => !PlanerDatenbank.IstEigeneSitzung(a, eigenerAnfang, eigenerName) && a.EinsatzId != null).ToList();
            });
        }
        catch (Exception f) { fehler = f; }
        finally { _tickLaeuft = false; }

        // 3. Zurück im Fenster-Thread: auswerten und zeichnen
        if (fehler != null)
        {
            // z. B. Datenbank kurz gesperrt: zweimal still weitermachen, ab dem dritten Fehler in Folge
            // roter Hinweis und mit wachsendem Abstand neu versuchen.
            _fehlerInFolge++;
            if (_fehlerInFolge == 3) Fehlerprotokoll.Schreiben("MehrnutzerTick", fehler);
            // 1.592: Netz weg: sofort umschalten (Offline-Kopie, nur lesen) und alle 20 s prüfen, ob es wieder da ist
            if (Verbindungslage.Melden(fehler))
            {
                _naechsterVersuch = DateTime.Now.AddSeconds(20);
                NetzWegHinweis();
                return;
            }
            if (_fehlerInFolge >= 3)
            {
                int sekunden = Math.Min(300, 15 * (1 << Math.Min(_fehlerInFolge - 3, 5)));
                _naechsterVersuch = DateTime.Now.AddSeconds(sekunden);
                VerbindungsHinweis.Text = $"Keine Verbindung zur Datenbank: Änderungen anderer werden gerade NICHT angezeigt. " +
                                          $"Nächster Versuch um {_naechsterVersuch:HH:mm:ss}.";
                VerbindungsHinweisFeld.ToolTip = "Fehler: " + Fehlerprotokoll.VerstaendlichKurz(fehler);
                VerbindungsHinweisFeld.Visibility = Visibility.Visible;
            }
            return;
        }
        if (db.HatSitzung) Verbindungslage.WiederDa();   // 1.592 (meldet sich in NetzLageGeaendert)
        if (_fehlerInFolge >= 3)
        {
            // Verbindung wieder da: Hinweis weg, Woche frisch laden (es kann sich viel geändert haben)
            VerbindungsHinweisFeld.Visibility = Visibility.Collapsed;
            Statuszeile.Text = $"Verbindung zur Datenbank wieder da ({DateTime.Now:HH:mm:ss}).";
            _wochenStand = "";   // erzwingt beim nächsten Stand-Vergleich ein Neuladen
        }
        _fehlerInFolge = 0;
        if (melden != null) { _letzteMeldung = meldung; _gemeldetUm = DateTime.Now; }
        if (alle != null && _db == db) AnwesendeSetzen(alle);   // 1.247 (HauptFenster.Statusliste.cs)
        if (myAndere != null && _db == db && _myPlaner != null)
        {
            // Wer steht im My-Planer in welchem Termin? Gleiche Farben wie im Plan
            var farben = AndereFarben(myAndere);
            _myPlaner.AndereSetzen(myAndere.Select(a => (a.EinsatzId!.Value, a.Name, farben[a.Schluessel], a.Bearbeitet)).ToList());
        }
        if (_db != db || _angezeigterMontag != montag) return;   // inzwischen andere Woche: nächstes Mal
        try
        {
            if (stand != null)
            {
                if (_wochenStand != null && stand != _wochenStand && stand != _auffrischStand && !TipptGerade)
                {
                    if (!IsActive || WindowState == WindowState.Minimized)
                    {
                        _auffrischenOffen = true;   // 1.210: erst beim Anklicken laden
                        _wochenStand = stand;
                        Statuszeile.Text = $"Jemand hat um {DateTime.Now:HH:mm:ss} in dieser Woche etwas geändert. Wird beim Anklicken neu geladen.";
                        return;
                    }
                    // 1.250: im Hintergrund laden und dann austauschen (wie eine gemerkte Woche), statt die
                    // Oberfläche dafür anzuhalten. Auf dem Netzlaufwerk hing sie dabei 3–7 Sekunden.
                    // 1.254: Den Stand erst als "angezeigt" merken, wenn das Auffrischen wirklich eingetauscht
                    // ist (AuffrischenAnwenden). Bis dahin nur "angestoßen" merken, damit der nächste Takt (3 s)
                    // nicht dasselbe noch einmal anstößt. Geht das Auffrischen schief oder wird verworfen,
                    // wird _auffrischStand wieder leer und der nächste Takt versucht es noch einmal.
                    // Vorher blieben zwei Fenster dann eine Weile unterschiedlich (Wunsch 02.12.2026).
                    _auffrischStand = stand;
                    _auffrischenOffen = false;
                    WocheImHintergrundAuffrischen(montag);
                    Statuszeile.Text = $"Neu geladen um {DateTime.Now:HH:mm:ss}: jemand hat in dieser Woche etwas geändert.";
                    // 1.243: Läuft ein Stresstest, messen, wie lange die fremde Änderung bis hierher gebraucht hat
                    if (Stresstest.LaeuftEiner) SichtbarMessen(db, montag);
                }
                else if (_wochenStand == null) _wochenStand = stand;
            }
            if (andere != null)
            {
                _andere = andere;
                AndereZeichnen();
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }
    private int _fehlerInFolge;

    /// <summary>
    /// 1.243 (Stresstest): Zeit von der letzten fremden Änderung der Woche (geaendert_am, Uhr des
    /// schreibenden Rechners) bis jetzt, wo sie im Plan steht. Nur Werte unter 2 Minuten zählen.
    /// </summary>
    private async void SichtbarMessen(PlanerDatenbank db, DateOnly montag)
    {
        int? ich = _benutzer?.Id;
        var jetzt = DateTime.Now;
        try
        {
            var zeit = await Task.Run(() => db.LetzteFremdeAenderung(montag, montag.AddDays(7), ich));
            if (zeit is DateTime z && (jetzt - z).TotalMilliseconds is var ms and > 0 and < 120000)
                Stresstest.SichtbarMelden(ms);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    /// <summary>Rahmen mit Namen um die Zellen der anderen (auch nach Scrollen, HauptFenster.xaml.cs).</summary>
    private void AndereZeichnen()
    {
        AndereEbene.Children.Clear();
        if (_andere.Count == 0 || _zeilen == null) return;
        double oben = Spaltenkopfhoehe();
        var farben = AndereFarben(_andere);
        foreach (var a in _andere)
        {
            if (a.Datum == null || a.Feld == null) continue;
            var zeile = ZeileVonSitzung(a);   // 1.247: HauptFenster.Statusliste.cs
            var spalte = Plan.Columns.FirstOrDefault(c => (c as PlanSpalte)?.Feld == a.Feld);
            if (zeile == null || spalte == null) continue;
            if (spalte.GetCellContent(zeile)?.Parent is not DataGridCell zelle || !zelle.IsVisible) continue;
            Rect r;
            try { r = zelle.TransformToAncestor(Plan).TransformBounds(new Rect(zelle.RenderSize)); }
            catch { continue; }
            if (r.Bottom <= oben) continue;
            var farbe = farben[a.Schluessel];
            double y = Math.Max(r.Top - 1, oben);
            var rahmen = new Border
            {
                BorderBrush = farbe, BorderThickness = new Thickness(2), Width = r.Width + 2, Height = Math.Max(0, r.Bottom + 1 - y),
                Background = new SolidColorBrush(Color.FromArgb(28, ((SolidColorBrush)farbe).Color.R, ((SolidColorBrush)farbe).Color.G, ((SolidColorBrush)farbe).Color.B))
            };
            // 1.241: Live mitlesen: was er gerade tippt, grau und kursiv über dem alten Zellinhalt
            if (a.Bearbeitet && a.Entwurf != null)
            {
                var grund = zelle.Background is SolidColorBrush { Color.A: > 200 } sb ? sb.Color : Colors.White;
                rahmen.Background = new SolidColorBrush(grund);
                rahmen.Child = new TextBlock
                {
                    Text = a.Entwurf, FontStyle = FontStyles.Italic, TextWrapping = TextWrapping.Wrap,
                    Foreground = zelle.Foreground, Opacity = 0.65, FontSize = zelle.FontSize,
                    Margin = new Thickness(3, 1, 3, 1), VerticalAlignment = VerticalAlignment.Center,
                    TextTrimming = TextTrimming.CharacterEllipsis
                };
                rahmen.ToolTip = $"{a.Name} tippt gerade (noch nicht gespeichert)";
            }
            Canvas.SetLeft(rahmen, r.Left - 1);
            Canvas.SetTop(rahmen, y);
            AndereEbene.Children.Add(rahmen);
            // Namensschild oben links über der Zelle (wie in Excel/Office)
            var schild = new Border
            {
                Background = farbe, CornerRadius = new CornerRadius(3, 3, 3, 0), Padding = new Thickness(4, 0, 4, 1),
                Child = new TextBlock
                {
                    Text = (a.Bearbeitet ? "✎ " : "") + a.Name, Foreground = Brushes.White, FontSize = 11, FontWeight = FontWeights.SemiBold
                }
            };
            schild.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            double sy = y - schild.DesiredSize.Height;
            if (sy < oben) sy = y + 2;   // ganz oben: ins Feld hinein
            Canvas.SetLeft(schild, r.Left - 1);
            Canvas.SetTop(schild, sy);
            AndereEbene.Children.Add(schild);
        }
    }

    // 12 gut unterscheidbare Farben (alle mit weißer Schrift lesbar)
    private static readonly string[] PersonenFarben =
    {
        "#D9480F", "#1971C2", "#2F9E44", "#9C36B5", "#C2255C", "#0C8599",
        "#E67700", "#5F3DC4", "#495057", "#A61E4D", "#087F5B", "#364FC7"
    };

    /// <summary>Lieblingsfarbe einer Person (immer dieselbe für denselben Namen).</summary>
    private static int PersonFarbNr(string name)
    {
        int h = 17;
        foreach (char c in name) h = unchecked(h * 31 + c);
        return Math.Abs(h % PersonenFarben.Length);
    }

    /// <summary>
    /// 1.206: Farbe je Sitzung. Jeder bekommt seine Lieblingsfarbe; ist sie schon vergeben
    /// (gleiche Farbe aus dem Namen oder dieselbe Person mehrmals), die nächste freie.
    /// Feste Reihenfolge (Name, dann Sitzung), damit die Farben beim Neuzeichnen nicht springen.
    /// </summary>
    private static Dictionary<string, Brush> AndereFarben(IEnumerable<FremdeSitzung> andere)
    {
        var ergebnis = new Dictionary<string, Brush>();
        var vergeben = new HashSet<int>();
        foreach (var a in andere.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase).ThenBy(x => x.Schluessel, StringComparer.Ordinal))
        {
            if (ergebnis.ContainsKey(a.Schluessel)) continue;
            int nr = PersonFarbNr(a.Name);
            for (int i = 0; i < PersonenFarben.Length && vergeben.Count < PersonenFarben.Length; i++)
            {
                int k = (nr + i) % PersonenFarben.Length;
                if (vergeben.Add(k)) { nr = k; break; }
            }
            ergebnis[a.Schluessel] = Farbumwandler.Pinsel(PersonenFarben[nr]) ?? Brushes.OrangeRed;
        }
        return ergebnis;
    }
}
