// =====================================================================
//  HauptFenster.Fenster.cs – mehrere Planer-Fenster gleichzeitig
// =====================================================================
//  Mit dem Knopf "＋ Fenster" (ganz rechts oben, oder Strg + N) öffnet
//  sich ein weiteres Planer-Fenster, z. B. für den zweiten Bildschirm.
//  So kann man in zwei (oder mehr) Kalenderwochen gleichzeitig arbeiten.
//
//  * Fenster 1 ist das Hauptfenster (dunkle Titelleiste wie bisher).
//    Die weiteren Fenster (2, 3 ...) haben eine etwas hellere Titelleiste,
//    oben rechts nur einen Knopf "+" und daneben ein Feld für einen
//    eigenen Namen (steht dann im Titel, sonst "Fenster 2").
//  * Jedes Fenster merkt sich in planer.ansicht.json seinen eigenen Teil:
//    Platz auf dem Bildschirm, Haken (WES, NOR ...), Spaltenbreiten, Zoom
//    und wie viele Wochen es vom Hauptfenster entfernt ist ("+1 KW").
//    Eine feste KW wird absichtlich nicht gemerkt, sonst öffnet es
//    nächste Woche eine alte Woche.
//  * Beim Start gehen alle Fenster wieder auf, die beim Beenden offen waren.
//  * Schließen:
//      Hauptfenster  -> Programm beenden (alle Fenster kommen beim
//                       nächsten Start wieder)
//      Zusatzfenster -> Frage "Nur dieses Fenster schließen" (kommt nicht
//                       wieder) oder "Programm beenden".
//  * Speichert ein Fenster eine Änderung, laden die anderen ihre Woche
//    neu, damit alle dasselbe zeigen.
//
//  VBA-Vergleich: wie "Ansicht > Neues Fenster" in Excel (Mappe:1, Mappe:2),
//  nur dass sich der Planer die Fenster auch über das Beenden hinaus merkt.
// =====================================================================

using System.ComponentModel;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // JSON-Optionen für planer.ansicht.json einmal anlegen und wiederverwenden (neu anlegen kostet jedes Mal)
    private static readonly JsonSerializerOptions AnsichtOptionen = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull
    };

    // -----------------------------------------------------------------
    //  Was in planer.ansicht.json steht
    // -----------------------------------------------------------------

    /// <summary>Die ganze Datei: ein Eintrag je Fenster.</summary>
    private sealed class AnsichtDaten
    {
        public List<FensterDaten> Fenster { get; set; } = new();

        /// <summary>Rahmenstil für Leisten, Knöpfe, Menüs (Rahmenfarben.cs, 1.83). null = Dunkel.</summary>
        public string? Rahmen { get; set; }

        // Mail nach Urlaubsentscheidung (UrlaubMail.cs), einstellbar mit Strg + X (nur zum Testen)
        public string? MailModus { get; set; }
        public string? TestMailAdresse { get; set; }

        /// <summary>1.236: Filter und Sonne im Auftragspool (früher %LOCALAPPDATA%\Wochenplaner\pool.ansicht).</summary>
        public PoolAnsichtDaten? Pool { get; set; }

        /// <summary>1.292: Me-Planer (Ansicht, Zoom, Größe), siehe HauptFenster.MePlaner.cs.</summary>
        public MyPlanerDaten? MyPlaner { get; set; }

        /// <summary>Alte Stelle für die Designs im Wechsel (galt für alle Fenster). Wird beim Laden zu Fenster 1 verschoben.</summary>
        public List<string>? Rotation { get; set; }
        public int RotationNaechste { get; set; }

        // Aus der Zeit vor den mehreren Fenstern (nur noch gelesen, für Fenster 1)
        public List<string>? Ausgeblendet { get; set; }
        public Dictionary<string, double>? Spaltenbreiten { get; set; }
    }

    /// <summary>1.236: Was sich der Auftragspool merkt (gilt für alle Fenster).</summary>
    private sealed class PoolAnsichtDaten
    {
        public bool Hell { get; set; }
        /// <summary>1.263: ausgeblendete Ablagen.</summary>
        public List<string>? Verborgen { get; set; }
        /// <summary>1.488: Zoom der Liste in Prozent (0 = noch nie gesetzt = 100).</summary>
        public int Zoom { get; set; }
        /// <summary>1.625: Reihenfolge der Spalten (Überschriften), wenn man sie mit der Maus verschoben hat.</summary>
        public List<string>? Spalten { get; set; }
    }

    /// <summary>Was sich EIN Fenster merkt.</summary>
    private sealed class FensterDaten
    {
        public int Nummer { get; set; } = 1;
        public List<string> Ausgeblendet { get; set; } = new();

        /// <summary>Spalte (Feld, z. B. "Taetigkeit") -> Breite. Nur was vom Standard abweicht.</summary>
        public Dictionary<string, double> Spaltenbreiten { get; set; } = new();
        /// <summary>
        /// 1.728: selbst gezogene Breiten je Design-Breitensatz (Schlüssel wie _designBreiten, "-" = ohne eigene
        /// Breiten). Beim Wechsel zu einem Design mit anderen Breiten (Old Robert, Maulwurf) und zurück kommen
        /// die eigenen Breiten wieder. VBA-Vergleich: je Blatt-Vorlage ein eigener Satz Spaltenbreiten.
        /// </summary>
        public Dictionary<string, Dictionary<string, double>> BreitenJeDesign { get; set; } = new();

        public int Zoom { get; set; } = 100;

        // Knopf "Modus" (HauptFenster.Modus.cs) und Zahnrad › Designs (HauptFenster.Design.cs)
        public string Sortierung { get; set; } = "Liste";
        public bool AbcAbwaerts { get; set; }
        public bool MeModus { get; set; }
        /// <summary>1.146: andere Darstellung (null = Tabelle, "Horizontal", "Personen", "Fahrzeuge").</summary>
        public string? Sicht { get; set; }
        /// <summary>1.544: Sichten (Horizontal, Personen-, Fahrzeug-Woche) nur Montag bis Freitag.</summary>
        public bool SichtArbeitswoche { get; set; }
        public bool MeMarkierung { get; set; } = true;   // roter Strich unter mir und meinem AV
        public bool OutlookTermine { get; set; } = true;  // 1.161: meine Outlook-Termine als Zeile (1.164: Standard ein)
        public int Blindfisch { get; set; }
        public int Kontrast { get; set; }   // 0 bis 3 (HauptFenster.Kontrast.cs)
        public string? Design { get; set; }
        /// <summary>Zahnrad › Designs › Eigene Einstellungen (1.83). Gilt, wenn Design = "Eigene Einstellungen".</summary>
        public EigenesDesign? Eigen { get; set; }
        /// <summary>1.106: Rahmen und Menüs dieses Fensters (null = wie oben in der Datei).</summary>
        public string? Rahmen { get; set; }
        /// <summary>Komplett-Designs im Wechsel für dieses Fenster: bei jedem Öffnen das nächste (ab zwei Designs).</summary>
        public List<string>? Rotation { get; set; }
        public int RotationNaechste { get; set; }

        /// <summary>Eigener Name (Zusatzfenster), z. B. "Team-Planung". null = "Fenster 2".</summary>
        public string? Name { get; set; }

        /// <summary>Wochen Abstand zum Hauptfenster (+1 = eine Woche später). Bei Fenster 1 immer 0.</summary>
        public int KwAbstand { get; set; }

        // Platz auf dem Bildschirm (in WPF-Einheiten). Breite 0 = noch nie gemerkt.
        public double Links { get; set; }
        public double Oben { get; set; }
        public double Breite { get; set; }
        public double Hoehe { get; set; }
        public bool Maximiert { get; set; }
        /// <summary>1.442: Mitte des maximierten Fensters (WPF-Einheiten) = auf welchem Bildschirm es maximiert war.</summary>
        public double? MaxMitteX { get; set; }
        public double? MaxMitteY { get; set; }
    }

    // -----------------------------------------------------------------
    //  Für alle Fenster gemeinsam ("static" = gehört nicht einem Fenster,
    //  sondern der Klasse; wie eine Public-Variable in einem VBA-Modul)
    // -----------------------------------------------------------------

    /// <summary>Alle offenen Planer-Fenster, Hauptfenster zuerst.</summary>
    private static readonly List<HauptFenster> AlleFenster = new();

    /// <summary>Inhalt von planer.ansicht.json (einmal gelesen, von allen Fenstern benutzt).</summary>
    private static AnsichtDaten? _ansicht;
    private static string _ansichtDatei = "";

    /// <summary>true, sobald das Programm beendet wird: dann fragt kein Fenster mehr nach.</summary>
    private static bool _wirdBeendet;

    // -----------------------------------------------------------------
    //  Für dieses eine Fenster
    // -----------------------------------------------------------------

    /// <summary>1 = Hauptfenster, 2, 3 ... = Zusatzfenster.</summary>
    public int Nummer { get; }

    private bool IstHauptfenster => Nummer == 1;

    /// <summary>Der Teil von planer.ansicht.json, der zu diesem Fenster gehört.</summary>
    private FensterDaten? _meineDaten;

    /// <summary>Ein anderes Fenster hat etwas gespeichert, während hier eine Zelle bearbeitet wurde.</summary>
    private bool _auffrischenOffen;

    /// <summary>Das Hauptfenster: Programmstart. Öffnet danach die gemerkten Zusatzfenster.</summary>
    public HauptFenster() : this(1, null) { }

    /// <summary>
    /// Ein Planer-Fenster mit Nummer. startTag = welche Woche es zeigt (null = heute).
    /// Der eigentliche Aufbau steht in HauptFenster.xaml.cs (Aufbauen).
    /// </summary>
    public HauptFenster(int nummer, DateOnly? startTag)
    {
        Nummer = nummer;
        AlleFenster.Add(this);
        using (Leistungsprotokoll.Messen("Fenster öffnen: Aufbauen gesamt"))
            Aufbauen(startTag ?? Heute());
        using (Leistungsprotokoll.Messen("Fenster öffnen: Platz setzen"))
            PlatzSetzen();
        if (!IstHauptfenster)
        {
            // Zusatzfenster: Knopf nur "+", daneben das Namensfeld
            KnopfNeuesFenster.Content = "＋";
            Symbole.Pruefen(KnopfNeuesFenster);
            FensterName.Visibility = Visibility.Visible;
            FensterName.Text = _meineDaten?.Name ?? "";
            TitelSetzen();
        }
        // 1.547: beim Anklicken im Hintergrund laden statt die Oberfläche anzuhalten. Nach dem Aufwachen
        // oder Netzwechsel wartete NeuLaden sonst bis zu 16 s auf die Datenbank (Fenster eingefroren).
        Activated += (_, _) =>
        {
            if (!_auffrischenOffen || _bearbeitetGerade) return;
            _auffrischenOffen = false;
            WocheImHintergrundAuffrischen(_angezeigterMontag);
        };
        Plan.ContextMenuOpening += Plan_MenueOeffnet;   // 1.77: Rechtsklick Name beim Steuerer = Grunddaten
        Plan.PreviewKeyDown += Plan_MenueTaste;           // Nachttest 28.12.2026 (Punkt 56): Umschalt + F10 / Menütaste
        MenueTastaturEinrichten();
        Vorlesen.Ansagen(Statuszeile);
        TooltipsUnterLeiste(Menueband);          // 1.723 (Punkt 33): Tooltips der Leisten oben erscheinen darunter (HauptFenster.Hilfe.cs)
        TooltipsUnterLeiste(LeisteObenRahmen);   // 1.723 (Punkt 21): Bildschirmleser sagt neue Statusmeldungen an   // 1.723: Knopfzeilen im Rechtsklickmenü auch mit den Pfeiltasten (HauptFenster.Tastatur.cs)
        Activated += (_, _) => SkillTreeSchliessen();
        Activated += (_, _) => HinweisZoomSetzen();   // Hinweise in der Blindfisch-Stufe dieses Fensters   // 1.69: Klick in den Planer schließt den Skill Tree
        // Zoom erst setzen, wenn die Tabelle steht (die Bildlaufleisten gibt es vorher noch nicht)
        Loaded += (_, _) =>
        {
            if (_meineDaten is { Zoom: not 100 } d)
                Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => SetzeZoom(d.Zoom));
        };
    }

    /// <summary>
    /// Beim Programmstart (App.xaml.cs): die Zusatzfenster wieder öffnen,
    /// die beim letzten Beenden offen waren.
    /// </summary>
    /// <summary>1.423: Nummern gemerkter Fenster, die beim Start noch geöffnet werden (nicht neu vergeben).</summary>
    private static readonly HashSet<int> NochZuOeffnen = new();

    public void GemerkteFensterOeffnen()
    {
        if (_ansicht == null || !IstHauptfenster) return;
        var liste = _ansicht.Fenster.Where(f => f.Nummer > 1).OrderBy(f => f.Nummer).ToList();
        foreach (var f in liste) NochZuOeffnen.Add(f.Nummer);
        // 1.423 (Tempo-Prüfung T2): nicht mehr alle sofort beim Start. Erst wenn das Hauptfenster
        // steht und nichts mehr zu tun hat ("ApplicationIdle"), eins nach dem anderen. So kann man
        // im Hauptfenster schon arbeiten; die Zusatzfenster nehmen die Woche aus dem gemeinsamen
        // Gedächtnis. VBA-Vergleich: Application.OnTime statt alles im Workbook_Open.
        void Naechstes(int i)
        {
            if (i >= liste.Count || !IsVisible) { NochZuOeffnen.Clear(); return; }
            bool vorne = IsActive;
            var daten = liste[i];
            NochZuOeffnen.Remove(daten.Nummer);
            var fenster = new HauptFenster(daten.Nummer, _angezeigterMontag.AddDays(7 * daten.KwAbstand));
            fenster.ShowActivated = false;   // 1.200: nicht nach vorn springen, das Hauptfenster bleibt vorne
            fenster.Show();
            if (vorne) Activate();   // das Hauptfenster soll vorne bleiben (nur wenn es vorne war)
            Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, () => Naechstes(i + 1));
        }
        if (liste.Count > 0) Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, () => Naechstes(0));
    }

    // -----------------------------------------------------------------
    //  Name und Titel
    // -----------------------------------------------------------------

    /// <summary>"KW 48 / 2026", setzt ZeigeWoche.</summary>
    private string _kwTitel = "";

    /// <summary>Wie das Fenster heißt: eigener Name oder "Fenster 2".</summary>
    private string Anzeigename =>
        string.IsNullOrWhiteSpace(_meineDaten?.Name) ? $"Fenster {Nummer}" : _meineDaten!.Name!;

    /// <summary>Titelleiste (und damit Taskleiste, Alt + Tab).</summary>
    private void TitelSetzen() =>
        // 1.550: Test-Installation deutlich kennzeichnen (Titel des Hauptfensters muss mit "Wochenplaner" beginnen,
        // darauf wartet das Startbild).
        // 1.635 (Anwender 21.12.2026): Nebenfenster zeigen ihren eigenen Namen vorne, ohne Namen die Nummer
        // ("Team A – Wochenplaner – KW 51 / 2026", "2 – Wochenplaner – …"), damit man sie in der Taskleiste
        // auseinanderhält (dort wird der Titel hinten abgeschnitten).
        Title = (IstHauptfenster ? "" : (string.IsNullOrWhiteSpace(_meineDaten?.Name) ? Nummer.ToString() : _meineDaten!.Name!.Trim()) + " – ")
                + (Fehlerprotokoll.IstTestInstallation ? "Wochenplaner TEST" : "Wochenplaner")
                + (_kwTitel.Length > 0 ? " – " + _kwTitel : "");

    private void FensterName_KeyDown(object sender, System.Windows.Input.KeyEventArgs e)
    {
        if (e.Key == System.Windows.Input.Key.Enter)
        {
            Plan.Focus();   // Feld verlassen -> LostKeyboardFocus übernimmt den Namen
            e.Handled = true;
        }
        else if (e.Key == System.Windows.Input.Key.Escape)
        {
            FensterName.Text = _meineDaten?.Name ?? "";   // alten Namen zurück
            Plan.Focus();
            e.Handled = true;
        }
    }

    /// <summary>Feld verlassen: Namen übernehmen, Titel ändern, merken.</summary>
    private void FensterName_LostKeyboardFocus(object sender, System.Windows.Input.KeyboardFocusChangedEventArgs e)
    {
        if (_meineDaten == null) return;
        string? neu = string.IsNullOrWhiteSpace(FensterName.Text) ? null : FensterName.Text.Trim();
        if (neu == _meineDaten.Name) return;
        _meineDaten.Name = neu;
        TitelSetzen();
        AnsichtSpeichern();
    }

    // -----------------------------------------------------------------
    //  planer.ansicht.json lesen und schreiben
    // -----------------------------------------------------------------

    /// <summary>Liest (beim ersten Fenster) die Datei und sucht den Eintrag dieses Fensters.</summary>
    private FensterDaten MeineAnsichtLaden(Einstellungen einstellungen)
    {
        if (_ansicht == null)
        {
            _ansichtDatei = Path.Combine(einstellungen.Ordner, "planer.ansicht.json");
            try
            {
                if (File.Exists(_ansichtDatei))
                    _ansicht = JsonSerializer.Deserialize<AnsichtDaten>(File.ReadAllText(_ansichtDatei));
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* kaputte Datei: neu anfangen */ }
            _ansicht ??= new AnsichtDaten();
            Rahmenfarben.Anwenden(_ansicht.Rahmen);   // Leisten, Knöpfe, Menüs (1.83)
            MailEinstellungLaden(einstellungen.TestMailAdresse);

            // Alte Datei (nur Haken und Breiten, noch ohne Fensterliste): gehört zu Fenster 1
            if (!_ansicht.Fenster.Any(f => f.Nummer == 1))
                _ansicht.Fenster.Insert(0, new FensterDaten
                {
                    Nummer = 1,
                    Ausgeblendet = _ansicht.Ausgeblendet ?? new(),
                    Spaltenbreiten = _ansicht.Spaltenbreiten ?? new()
                });
            _ansicht.Ausgeblendet = null;
            _ansicht.Spaltenbreiten = null;
        }

        _meineDaten = _ansicht.Fenster.FirstOrDefault(f => f.Nummer == Nummer);
        if (_meineDaten == null)
        {
            _meineDaten = new FensterDaten { Nummer = Nummer };
            _ansicht.Fenster.Add(_meineDaten);
        }
        StartDesignAnwenden(_meineDaten, einstellungen.StartDesign);
        RotationAnwenden(_meineDaten);
        return _meineDaten;
    }

    /// <summary>
    /// 1.580 (Anwender): Hat dieses Fenster noch kein gemerktes Design (erste Installation),
    /// bekommt es das Start-Design aus planer.vorgaben.json samt Rahmen. Wer schon etwas gewählt
    /// hat, behält es. VBA-Vergleich: If IsEmpty(Design) Then Design = Vorgabe.
    /// </summary>
    private static void StartDesignAnwenden(FensterDaten daten, string startDesign)
    {
        if (string.IsNullOrWhiteSpace(startDesign) || daten.Design != null || daten.Eigen != null) return;
        if (KomplettDesigns.Finde(startDesign) is not { } kd) return;
        daten.Design = kd.Name;
        daten.Rahmen = kd.Werte.Rahmen ?? daten.Rahmen;
        AnsichtDateiSchreiben(null);
    }

    /// <summary>Die Komplett-Designs im Wechsel für dieses Fenster (Designs-Fenster › "Rotieren …").</summary>
    internal IReadOnlyList<string> RotationsDesigns => _meineDaten?.Rotation ?? new List<string>();

    /// <summary>Neue Liste für den Wechsel dieses Fensters merken (leer = aus) und gleich in die Datei schreiben.</summary>
    internal void RotationSetzen(IEnumerable<string> namen)
    {
        if (_meineDaten == null) return;
        var liste = namen.Distinct().ToList();
        _meineDaten.Rotation = liste.Count > 0 ? liste : null;
        _meineDaten.RotationNaechste = 0;
        AnsichtDateiSchreiben(null);
    }

    /// <summary>"Für alle Fenster übernehmen": die Rotation dieses Fensters gilt dann für jedes Fenster.</summary>
    private void RotationAnAlle()
    {
        if (_ansicht == null || _meineDaten == null) return;
        foreach (var f in _ansicht.Fenster)
        {
            if (ReferenceEquals(f, _meineDaten)) continue;
            f.Rotation = _meineDaten.Rotation?.ToList();
            f.RotationNaechste = 0;
        }
        AnsichtDateiSchreiben(null);
    }

    /// <summary>
    /// Stehen mindestens zwei Komplett-Designs im Wechsel, bekommt dieses Fenster beim Öffnen das
    /// nächste davon (samt Rahmen). Der Zähler steht in der Datei, so geht es beim nächsten Start weiter.
    /// VBA-Vergleich: wie ein Zähler in einer Zelle, der bei jedem Öffnen um eins weiterläuft (Mod Anzahl).
    /// </summary>
    private static void RotationAnwenden(FensterDaten daten)
    {
        if (_ansicht == null) return;
        // Bis 1.449 galt die Rotation für alle Fenster (oben in der Datei): einmal zu Fenster 1 verschieben
        if (_ansicht.Rotation != null)
        {
            if (_ansicht.Fenster.FirstOrDefault(f => f.Nummer == 1) is { Rotation: null } erstes)
                erstes.Rotation = _ansicht.Rotation;
            _ansicht.Rotation = null;
            _ansicht.RotationNaechste = 0;
        }
        var namen = (daten.Rotation ?? new()).Where(n => KomplettDesigns.Finde(n) != null).ToList();
        if (namen.Count < 2) return;
        int i = Math.Abs(daten.RotationNaechste) % namen.Count;
        var kd = KomplettDesigns.Finde(namen[i])!;
        daten.Design = kd.Name;
        daten.Eigen = null;
        daten.Rahmen = kd.Werte.Rahmen ?? daten.Rahmen;
        daten.RotationNaechste = i + 1;
        AnsichtDateiSchreiben(null);
    }

    /// <summary>
    /// 1.472 (Anwender): Strg + Q = sofort das nächste Komplett-Design aus dem Wechsel dieses Fensters
    /// (samt Rahmen); der Zähler läuft weiter wie beim Öffnen. Ohne Wechsel (weniger als zwei Designs)
    /// ein zufälliges Komplett-Design, das nicht das jetzige ist.
    /// </summary>
    private void NaechstesDesign()
    {
        if (_meineDaten == null) return;
        var namen = (_meineDaten.Rotation ?? new()).Where(n => KomplettDesigns.Finde(n) != null).ToList();
        KomplettDesign? kd;
        if (namen.Count >= 2)
        {
            int i = Math.Abs(_meineDaten.RotationNaechste) % namen.Count;
            if (namen[i] == _design && namen.Count > 1) i = (i + 1) % namen.Count;   // nicht zweimal dasselbe
            kd = KomplettDesigns.Finde(namen[i]);
            _meineDaten.RotationNaechste = i + 1;
        }
        else
        {
            var auswahl = KomplettDesigns.Alle.Where(k => k.Name != _design).ToList();
            kd = auswahl.Count > 0 ? auswahl[Random.Shared.Next(auswahl.Count)] : null;
        }
        if (kd == null) return;
        _eigen = null;
        DesignAnwenden(kd.Name);
        KontrastSetzen(_kontrast);
        NeuLaden(weitersagen: false);
        RahmenSetzen(kd.Werte.Rahmen ?? _rahmen, speichern: true);
        AnsichtSpeichern();
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
        Statuszeile.Text = namen.Count >= 2 ? $"Design „{kd.Name}“ (Wechsel, Strg + Q = nächstes)."
                                            : $"Zufälliges Design „{kd.Name}“ (Strg + Q = nächstes).";
    }

    /// <summary>Trägt den jetzigen Zustand dieses Fensters in seinen Teil der Datei ein.</summary>
    private void MeineDatenAktualisieren()
    {
        if (_meineDaten is not { } d) return;
        d.Ausgeblendet = _ausgeblendet.OrderBy(x => x).ToList();
        d.Spaltenbreiten = GeaenderteBreiten();
        d.Zoom = _zoomProzent;
        d.Sortierung = _sortierung.ToString();
        d.AbcAbwaerts = _abcAbwaerts;
        d.MeModus = _meModus;
        d.Sicht = _sicht;
        d.SichtArbeitswoche = _sichtArbeitswoche;
        d.MeMarkierung = _meMarkierung;
        d.OutlookTermine = _outlookTermine;
        d.Blindfisch = _blindStufe;
        d.Kontrast = _kontrast;
        d.Design = _design;
        d.Eigen = _eigen;
        d.Rahmen = _rahmen;

        // Abstand zum Hauptfenster in Wochen
        var haupt = AlleFenster.FirstOrDefault(f => f.IstHauptfenster);
        d.KwAbstand = IstHauptfenster || haupt == null
            ? 0
            : (_angezeigterMontag.DayNumber - haupt._angezeigterMontag.DayNumber) / 7;

        // Platz auf dem Bildschirm. RestoreBounds = Größe, die es "nicht maximiert" hätte.
        if (IsLoaded)
        {
            var platz = WindowState == WindowState.Normal ? new Rect(Left, Top, ActualWidth, ActualHeight) : RestoreBounds;
            if (!platz.IsEmpty && platz.Width > 100)
            {
                d.Links = Math.Round(platz.Left);
                d.Oben = Math.Round(platz.Top);
                d.Breite = Math.Round(platz.Width);
                d.Hoehe = Math.Round(platz.Height);
            }
            d.Maximiert = WindowState == WindowState.Maximized;
            // 1.442: Wird ein maximiertes Fenster (z. B. mit Win + Umschalt + Pfeil) auf einen anderen
            // Bildschirm gelegt, bleibt RestoreBounds auf dem alten. Darum die echte Lage mit merken.
            d.MaxMitteX = d.MaxMitteY = null;
            if (d.Maximiert && MaximiertMitte() is { } mitte) { d.MaxMitteX = Math.Round(mitte.X); d.MaxMitteY = Math.Round(mitte.Y); }
        }
    }

    /// <summary>Schreibt planer.ansicht.json (alle Fenster). Fehler nur in der Statuszeile.</summary>
    private static void AnsichtDateiSchreiben(HauptFenster? fuerMeldung)
    {
        if (_ansicht == null || _ansichtDatei.Length == 0) return;
        try
        {
            _ansicht.Fenster = _ansicht.Fenster.OrderBy(f => f.Nummer).ToList();
            File.WriteAllText(_ansichtDatei, JsonSerializer.Serialize(_ansicht, AnsichtOptionen));
        }
        catch (Exception fehler)
        {
            if (fuerMeldung != null)
                fuerMeldung.Statuszeile.Text = "Ansicht konnte nicht gemerkt werden: " + Fehlerprotokoll.VerstaendlichKurz(fehler);
        }
    }

    /// <summary>1.442: Mitte des Fensters, wie es gerade wirklich auf dem Bildschirm liegt (in WPF-Einheiten).</summary>
    private Point? MaximiertMitte()
    {
        var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
        if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out var r)) return null;
        var mitte = new Point((r.Links + r.Rechts) / 2.0, (r.Oben + r.Unten) / 2.0);
        return PresentationSource.FromVisual(this)?.CompositionTarget?.TransformFromDevice.Transform(mitte) ?? mitte;
    }

    /// <summary>
    /// Setzt Position und Größe aus den gemerkten Daten. Liegt der gemerkte Platz
    /// nicht mehr auf einem Bildschirm (z. B. zweiter Bildschirm abgesteckt), bleibt
    /// das Fenster auf dem Hauptbildschirm.
    /// </summary>
    private void PlatzSetzen()
    {
        if (_meineDaten is not { Breite: > 100, Hoehe: > 100 } d) return;

        // Gesamtfläche aller Bildschirme. Mindestens 100 x 50 der Titelleiste
        // müssen darauf liegen, sonst bekäme man das Fenster nicht mehr zu fassen.
        var alle = new Rect(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop,
                            SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight);
        var titel = new Rect(d.Links, d.Oben, Math.Min(d.Breite, 100), 50);
        // 1.447: Ein Fenster ganz am linken oder oberen Rand ragt mit seinem unsichtbaren Rahmen (ca. 7 Punkte)
        // über die Bildschirmkante. Darum nur verlangen, dass genug von der Titelleiste sichtbar ist.
        var sichtbar = Rect.Intersect(alle, titel);
        if (sichtbar.IsEmpty || sichtbar.Width < 40 || sichtbar.Height < 20) return;

        WindowStartupLocation = WindowStartupLocation.Manual;
        Left = d.Links;
        Top = d.Oben;
        Width = d.Breite;
        Height = d.Hoehe;
        // 1.442: maximiert auf einem anderen Bildschirm als der gemerkte Normal-Platz:
        // das Fenster klein in die Mitte jenes Bildschirms legen, dann maximiert es dort.
        if (d is { Maximiert: true, MaxMitteX: double mx, MaxMitteY: double my }
            && !new Rect(d.Links, d.Oben, d.Breite, d.Hoehe).Contains(new Point(mx, my))
            && alle.Contains(new Point(mx, my)))
        {
            Width = Math.Min(d.Breite, 400);
            Height = Math.Min(d.Hoehe, 300);
            Left = mx - Width / 2;
            Top = my - Height / 2;
        }
        // Maximieren erst, wenn das Fenster steht: dann auf dem Bildschirm, auf dem es liegt
        if (d.Maximiert)
            SourceInitialized += (_, _) => WindowState = WindowState.Maximized;
    }

    // -----------------------------------------------------------------
    //  Neues Fenster öffnen (Knopf "＋ Fenster", Strg + N)
    // -----------------------------------------------------------------

    private void NeuesFenster_Click(object sender, RoutedEventArgs e) => NeuesFensterOeffnen();

    /// <param name="gleicheStelle">1.522 (Wachhund): genau an derselben Stelle und Woche statt versetzt mit der Woche danach.</param>
    private void NeuesFensterOeffnen(bool gleicheStelle = false)
    {
        if (_db == null || _ansicht == null) return;
        Plan.CommitEdit(DataGridEditingUnit.Row, true);
        MeineDatenAktualisieren();

        // Kleinste freie Nummer ab 2 (ein neues Fenster bekommt noch keinen Namen)
        int nummer = 2;
        while (AlleFenster.Any(f => f.Nummer == nummer) || NochZuOeffnen.Contains(nummer)) nummer++;

        // 1.526 (Meldung Anwender 13.12.2026: neues Fenster immer ganz schmal): Ist dieses Fenster maximiert,
        // nimmt Windows als Größe "nicht maximiert" die letzte Größe vor dem Maximieren. War die zufällig ganz
        // schmal, kam jedes neue Fenster schmal. Dann bekommt das neue Fenster 70 % x 80 % des Bildschirms.
        // VBA-Vergleich: Application.WindowState = xlNormal und dann .Width/.Height selbst setzen.
        Rect? platzNeu = null;
        if (!gleicheStelle && WindowState == WindowState.Maximized && BildschirmInEinheiten() is Rect bild)
            platzNeu = new Rect(bild.Left + bild.Width * 0.15 + 40, bild.Top + bild.Height * 0.1 + 40, bild.Width * 0.7, bild.Height * 0.8);

        // Das neue Fenster übernimmt die Ansicht von diesem (Haken, Breiten, Zoom),
        // steht etwas versetzt daneben und zeigt die Woche danach.
        var vorlage = _meineDaten!;
        _ansicht.Fenster.RemoveAll(f => f.Nummer == nummer);   // alter Rest eines geschlossenen Fensters
        _ansicht.Fenster.Add(new FensterDaten
        {
            Nummer = nummer,
            Ausgeblendet = new(vorlage.Ausgeblendet),
            Spaltenbreiten = new(vorlage.Spaltenbreiten),
            BreitenJeDesign = vorlage.BreitenJeDesign.ToDictionary(p => p.Key, p => new Dictionary<string, double>(p.Value)),
            Zoom = vorlage.Zoom,
            Sortierung = vorlage.Sortierung,
            AbcAbwaerts = vorlage.AbcAbwaerts,
            MeModus = vorlage.MeModus,
            Sicht = vorlage.Sicht,
            SichtArbeitswoche = vorlage.SichtArbeitswoche,
            MeMarkierung = vorlage.MeMarkierung,
            OutlookTermine = vorlage.OutlookTermine,
            Blindfisch = vorlage.Blindfisch,
            Kontrast = vorlage.Kontrast,
            Design = vorlage.Design,
            Eigen = vorlage.Eigen?.Kopie(),   // 1.105: neues Fenster bekommt auch die eigenen Einstellungen
            Rahmen = _rahmen,                  // 1.106: und denselben Rahmen
            Links = platzNeu is Rect pl ? Math.Round(pl.Left) : vorlage.Links + (gleicheStelle ? 0 : 40),
            Oben = platzNeu is Rect po ? Math.Round(po.Top) : vorlage.Oben + (gleicheStelle ? 0 : 40),
            // 1.522: Beim Wachhund ist ActualWidth veraltet (der Aufbau hängt), darum die Größe laut Windows
            Breite = platzNeu is Rect pb ? Math.Round(pb.Width) : gleicheStelle && WindowState == WindowState.Normal && WindowsGroesse().Breite > 100 ? Math.Round(WindowsGroesse().Breite) : vorlage.Breite,
            Hoehe = platzNeu is Rect ph ? Math.Round(ph.Height) : gleicheStelle && WindowState == WindowState.Normal && WindowsGroesse().Hoehe > 100 ? Math.Round(WindowsGroesse().Hoehe) : vorlage.Hoehe,
            Maximiert = gleicheStelle && WindowState == WindowState.Maximized
        });

        // 1.291: jeden Schritt messen (Messprotokoll), siehe Aufbauen
        HauptFenster fenster;
        using (Leistungsprotokoll.Messen("Fenster öffnen: Fenster bauen"))
            fenster = new HauptFenster(nummer, _angezeigterMontag.AddDays(gleicheStelle ? 0 : 7));
        using (Leistungsprotokoll.Messen("Fenster öffnen: anzeigen (Show, erstes Zeichnen)"))
            fenster.Show();
        fenster.Activate();
        using (Leistungsprotokoll.Messen("Fenster öffnen: Ansicht-Datei schreiben"))
            AnsichtDateiSchreiben(this);
    }

    /// <summary>1.526: Arbeitsbereich (Bildschirm ohne Taskleiste) dieses Fensters in WPF-Einheiten, null wenn unbekannt.</summary>
    private Rect? BildschirmInEinheiten()
    {
        var quelle = PresentationSource.FromVisual(this);
        if (quelle?.CompositionTarget == null) return null;
        var zuPixel = quelle.CompositionTarget.TransformToDevice;
        var vonPixel = quelle.CompositionTarget.TransformFromDevice;
        var mitte = zuPixel.Transform(new Point(Left + ActualWidth / 2, Top + ActualHeight / 2));
        if (WindowState == WindowState.Maximized && MaximiertMitte() is { } m) mitte = zuPixel.Transform(m);
        Rect bereich = ArbeitsbereichAn(mitte);
        if (bereich.Width <= 0 || bereich.Height <= 0) return null;
        return new Rect(vonPixel.Transform(bereich.TopLeft), vonPixel.Transform(bereich.BottomRight));
    }

    // -----------------------------------------------------------------
    //  Andere Fenster nach einer Änderung auffrischen
    // -----------------------------------------------------------------

    /// <summary>
    /// Sagt allen anderen Fenstern, dass sich in der Datenbank etwas geändert hat.
    /// Erst wenn dieses Fenster fertig gezeichnet hat (Priorität Background),
    /// damit man hier nicht warten muss.
    /// </summary>
    private void AndereFensterAuffrischen()
    {
        foreach (var anderes in AlleFenster.Where(f => f != this).ToList())
            anderes.Dispatcher.BeginInvoke(DispatcherPriority.Background, anderes.VonAussenGeaendert);
    }

    private void VonAussenGeaendert()
    {
        if (!IsLoaded) return;
        // Wird hier gerade eine Zelle bearbeitet? Dann nicht dazwischenfunken,
        // sondern auffrischen, sobald das Fenster wieder aktiv wird (oder selbst speichert).
        if (_bearbeitetGerade) { _auffrischenOffen = true; return; }
        // 1.210: Fenster im Hintergrund laden erst, wenn man sie anklickt. Vorher lud bei jedem
        // Speichern JEDES offene Fenster sofort neu, alle im selben Fenster-Thread: mit vielen
        // Fenstern hing der Planer (und der Rechner) nach jedem Eintrag.
        if (!IsActive || WindowState == WindowState.Minimized)
        {
            _auffrischenOffen = true;
            Statuszeile.Text = $"Geändert um {DateTime.Now:HH:mm:ss} in einem anderen Fenster. Wird beim Anklicken neu geladen.";
            return;
        }
        NeuLaden(weitersagen: false);
    }

    // -----------------------------------------------------------------
    //  Schließen
    // -----------------------------------------------------------------

    protected override void OnClosing(CancelEventArgs e)
    {
        base.OnClosing(e);
        // 1.244: Ein laufender Stresstest muss erst zurücknehmen. Schließt das Hauptfenster, endet das
        // Programm sofort (ShutdownMode) und seine Testeinträge blieben in der Datenbank stehen.
        if (!e.Cancel && Stresstest.LaeuftEiner && (IstHauptfenster || _wirdBeendet))
        {
            e.Cancel = true;
            if (IstHauptfenster)
                Meldung.Show(this, "Es läuft noch ein Stresstest. Bitte ihn zuerst mit „Stopp und zurücknehmen“ beenden, " +
                             "sonst bleiben seine Testeinträge in der Datenbank.", "Wochenplaner",
                             MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        if (e.Cancel || _wirdBeendet) return;

        if (!IstHauptfenster)
        {
            var antwort = Meldung.Show(this,
                "Nur dieses Fenster schließen oder den ganzen Wochenplaner beenden?\n\n" +
                "Ein einzeln geschlossenes Fenster kommt beim nächsten Start nicht wieder. " +
                "Beim Beenden merkt sich der Planer alle offenen Fenster.",
                $"„{Anzeigename}“ schließen", MessageBoxButton.YesNoCancel, MessageBoxImage.Question,
                new[] { "Nur dieses Fenster schließen", "Programm beenden", "Abbrechen" });

            if (antwort == MessageBoxResult.Yes)
            {
                Plan.CommitEdit(DataGridEditingUnit.Row, true);
                _ansicht?.Fenster.RemoveAll(f => f.Nummer == Nummer);
                AnsichtDateiSchreiben(null);
                return;   // dieses Fenster schließt
            }

            e.Cancel = true;   // dieses Fenster bleibt erst einmal offen ...
            if (antwort == MessageBoxResult.No)
            {
                // ... und das Hauptfenster beendet gleich alles (siehe unten)
                var haupt = AlleFenster.FirstOrDefault(f => f.IstHauptfenster);
                Dispatcher.BeginInvoke(() => haupt?.Close());
            }
            return;
        }

        // Hauptfenster: Programm beenden. Offene Eingaben in allen Fenstern speichern,
        // dann jedes Fenster seinen Zustand eintragen lassen und die Datei einmal schreiben.
        _wirdBeendet = true;
        foreach (var fenster in AlleFenster.ToList())
        {
            try { fenster.Plan.CommitEdit(DataGridEditingUnit.Row, true); } catch { /* beim Beenden egal */ }
            fenster.MeineDatenAktualisieren();
        }
        AnsichtDateiSchreiben(null);
        foreach (var fenster in AlleFenster.Where(f => f != this).ToList())
            fenster.Close();
    }

    protected override void OnClosed(EventArgs e)
    {
        base.OnClosed(e);
        AlleFenster.Remove(this);
        // Programm geht zu: Mails, die noch auf weitere Entscheidungen warten, jetzt verschicken
        if (AlleFenster.Count == 0) UrlaubMail.AlleSenden(_db, null);
    }

    /// <summary>Kurze Meldung unten in der Statuszeile (z. B. "Mail verschickt").</summary>
    internal void StatusMelden(string text) => Statuszeile.Text = text;

    /// <summary>Mail-Einstellung aus planer.ansicht.json übernehmen (beim Start).</summary>
    /// <param name="vorgabe">1.183: Vorgabe aus planer.einstellungen.json ("TestMailAdresse"), früher fest im Code.</param>
    private static void MailEinstellungLaden(string vorgabe)
    {
        // Während der Testphase (Strg + X erlaubt) gehen die Mails ohne Einstellung an die Testadresse
        UrlaubMail.Modus = _ansicht?.MailModus ?? (BenutzerWechselEingebaut ? UrlaubMail.Test : UrlaubMail.Echt);
        UrlaubMail.TestAdresse = _ansicht?.TestMailAdresse ?? vorgabe;
    }

    /// <summary>Mail-Einstellung merken (aus dem Strg + X-Fenster).</summary>
    private void MailEinstellungSpeichern(string modus, string adresse)
    {
        UrlaubMail.Modus = modus;
        UrlaubMail.TestAdresse = adresse;
        if (_ansicht == null) return;
        _ansicht.MailModus = modus;
        _ansicht.TestMailAdresse = adresse;
        AnsichtDateiSchreiben(this);
    }
}
