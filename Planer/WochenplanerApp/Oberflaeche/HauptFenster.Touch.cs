// =====================================================================
//  HauptFenster.Touch.cs – Bedienung mit dem Finger (Touchbildschirm)
// =====================================================================
//  Wünsche (28.11.2026):
//   1. Zoomen mit zwei Fingern (auseinander ziehen = größer, zusammen = kleiner)
//   2. Lange drücken = Rechtsklickmenü, und zwar zuverlässig. Bisher machte
//      Windows daraus einen Rechtsklick beim Loslassen, und das Menü ging
//      oft sofort wieder zu. Jetzt zählt das Programm selbst die Zeit und
//      öffnet das Menü erst NACH dem Loslassen, dann stört kein Finger mehr.
//   3. Klick auf die Zoomanzeige unten rechts: Menü mit festen Stufen
//
//  So geht's: WPF meldet jeden Finger einzeln (TouchDown, TouchMove,
//  TouchUp), jeder hat eine eigene Nummer (TouchDevice.Id). Wir merken uns,
//  wo die Finger gerade sind. Sind es zwei, wird ihr Abstand mit dem Abstand
//  am Anfang verglichen: doppelt so weit = doppelter Zoom.
//
//  Die Maus merkt davon nichts, sie geht genau wie bisher.
//  VBA-Vergleich: gibt es in Excel-VBA nicht, Excel macht das selbst.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // ---- Finger merken ------------------------------------------------
    private readonly Dictionary<int, Point> _finger = new();   // Finger-Nummer -> Stelle (im Fenster)
    private double _zweiFingerAbstand;                          // Abstand beim Aufsetzen des zweiten Fingers
    private int _zweiFingerZoom;                                // Zoom in diesem Moment

    // ---- Langes Drücken -------------------------------------------------
    private const int LangDrueckenMs = 600;                     // so lange drücken = Rechtsklick
    private const double LangDrueckenWackeln = 12;              // so weit darf der Finger dabei wandern
    private DispatcherTimer? _langDruecken;
    private bool _langGedrueckt;
    private Point _drueckStart;                                 // im Fenster
    private Point _drueckImPlan;                                // in der Tabelle (für die Menü-Stelle)
    private DependencyObject? _drueckElement;

    /// <summary>Einmal beim Start: Finger-Ereignisse an der Tabelle anmelden.</summary>
    private void TouchEinrichten()
    {
        // Windows soll aus langem Drücken keinen eigenen Rechtsklick machen, das übernehmen wir
        Stylus.SetIsPressAndHoldEnabled(Plan, false);
        Plan.PreviewTouchDown += Plan_FingerAuf;
        Plan.PreviewTouchMove += Plan_FingerBewegt;
        Plan.PreviewTouchUp += Plan_FingerWeg;
        Plan.LostTouchCapture += (_, e) => _finger.Remove(e.TouchDevice.Id);
        // 1.231: Doppeltippen mit Finger oder Stift (Monteure draußen am Tablet/Laptop)
        Plan.PreviewStylusDown += Plan_StiftAuf;
        Plan.PreviewStylusUp += Plan_StiftWeg;

        _langDruecken = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(LangDrueckenMs) };
        _langDruecken.Tick += (_, _) =>
        {
            _langDruecken.Stop();
            _langGedrueckt = true;   // beim Loslassen kommt das Menü
            Statuszeile.Text = "Loslassen: Menü öffnet sich";
        };

        // Nach einem Fingermenü wieder "Menü an der Maus" für normale Rechtsklicks
        if (Plan.ContextMenu != null)
            Plan.ContextMenu.Closed += (_, _) =>
            {
                Plan.ContextMenu.Placement = PlacementMode.MousePoint;
                Plan.ContextMenu.HorizontalOffset = Plan.ContextMenu.VerticalOffset = 0;
            };
    }

    // ---- Doppeltippen (1.231) --------------------------------------------
    // Windows erkennt einen Doppelklick nur, wenn beide Klicks fast genau an derselben Stelle sind
    // (wenige Pixel). Mit dem Finger oder dem Stift trifft man das oft nicht, dann passierte beim
    // Doppeltippen auf "Produkt" nichts. Hier zählt: zweimal kurz getippt, höchstens 30 Pixel
    // auseinander und innerhalb der Doppelklick-Zeit von Windows. Gilt für alle, auch ohne Planrecht.
    private const double DoppelTippAbstand = 30;
    private long _tippAufUm, _tippWegUm, _doppelGetipptUm;
    private Point _tippAufStelle, _letzterTippStelle;
    private bool _letzterTippKurz;

    private void Plan_StiftAuf(object? sender, StylusDownEventArgs e)
    {
        var stelle = e.GetPosition(Plan);
        long jetzt = Environment.TickCount64;
        bool doppelt = _letzterTippKurz
                       && jetzt - _tippWegUm <= GetDoubleClickTime()
                       && Abstand(stelle, _letzterTippStelle) <= DoppelTippAbstand;
        _tippAufUm = jetzt;
        _tippAufStelle = stelle;
        _letzterTippKurz = false;
        if (!doppelt) return;

        // Zweites Tippen: dieselbe Aktion wie der Doppelklick mit der Maus, an der Stelle des ersten Tippens
        var element = Plan.InputHitTest(_letzterTippStelle) as DependencyObject;
        if (SucheEltern<DataGridCell>(element)?.Column is not PlanSpalte spalte
            || SucheEltern<DataGridRow>(element)?.Item is not PlanZeile zeile
            || !(zeile.IstOutlook || DoppelklickHatAktion(spalte, zeile))) return;
        _doppelGetipptUm = jetzt;
        e.Handled = true;
        // erst nach dem Tippen ausführen: Ordner öffnen oder Rückfragen sollen das Tippen nicht unterbrechen
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () => Doppelklick(element));
    }

    private void Plan_StiftWeg(object? sender, StylusEventArgs e)
    {
        var stelle = e.GetPosition(Plan);
        long jetzt = Environment.TickCount64;
        // kurz und nicht gewandert = ein Tippen (lang gedrückt = Menü, gewandert = Bildlauf)
        _letzterTippKurz = jetzt - _doppelGetipptUm > 1000   // nach einem Doppeltippen zählt das nächste Tippen neu
                           && jetzt - _tippAufUm < LangDrueckenMs && Abstand(stelle, _tippAufStelle) <= LangDrueckenWackeln;
        _letzterTippStelle = _tippAufStelle;
        _tippWegUm = jetzt;
    }

    private void Plan_FingerAuf(object? sender, TouchEventArgs e)
    {
        var stelle = e.GetTouchPoint(this).Position;
        _finger[e.TouchDevice.Id] = stelle;

        if (_finger.Count == 1)
        {
            // Erster Finger: Uhr für "lange drücken" starten
            _drueckStart = stelle;
            _drueckImPlan = e.GetTouchPoint(Plan).Position;
            _drueckElement = e.OriginalSource as DependencyObject;
            _langGedrueckt = false;
            _langDruecken?.Stop();
            _langDruecken?.Start();
        }
        else if (_finger.Count == 2)
        {
            // Zweiter Finger: jetzt wird gezoomt, kein Menü
            LangDrueckenAbbrechen();
            var p = _finger.Values.ToList();
            _zweiFingerAbstand = Abstand(p[0], p[1]);
            _zweiFingerZoom = _zoomProzent;
            e.Handled = true;
        }
    }

    private void Plan_FingerBewegt(object? sender, TouchEventArgs e)
    {
        if (!_finger.ContainsKey(e.TouchDevice.Id)) return;
        var stelle = e.GetTouchPoint(this).Position;
        _finger[e.TouchDevice.Id] = stelle;

        // Finger gewandert (z. B. Bildlauf): dann ist es kein langes Drücken
        if (_finger.Count == 1 && Abstand(stelle, _drueckStart) > LangDrueckenWackeln) LangDrueckenAbbrechen();

        if (_finger.Count == 2 && _zweiFingerAbstand > 20)
        {
            var p = _finger.Values.ToList();
            double faktor = Abstand(p[0], p[1]) / _zweiFingerAbstand;
            // Auf 5 % runden, damit der Zoom nicht bei jedem Zittern neu rechnet
            int neu = (int)Math.Round(_zweiFingerZoom * faktor / 5.0) * 5;
            if (neu != _zoomProzent) SetzeZoom(neu);
            e.Handled = true;   // nicht nebenbei Zellen markieren
        }
    }

    private void Plan_FingerWeg(object? sender, TouchEventArgs e)
    {
        bool warZoom = _finger.Count >= 2;
        _finger.Remove(e.TouchDevice.Id);
        if (warZoom) { e.Handled = true; LangDrueckenAbbrechen(); return; }

        _langDruecken?.Stop();
        if (!_langGedrueckt) return;   // kurzer Tipp: ganz normal wie ein Mausklick
        _langGedrueckt = false;
        e.Handled = true;              // kein Mausklick hinterher, der das Menü gleich wieder schließt

        // Erst wenn der Finger weg ist und alles verarbeitet ist, das Menü öffnen
        var element = _drueckElement;
        var stelle = _drueckImPlan;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            var menue = Plan.ContextMenu;
            if (menue == null || element == null) return;
            MenueVorbereiten(element);   // Zelle markieren, Einträge an/aus (HauptFenster.Bearbeiten.cs)
            menue.PlacementTarget = Plan;
            menue.Placement = PlacementMode.RelativePoint;
            menue.HorizontalOffset = stelle.X;
            menue.VerticalOffset = stelle.Y;
            menue.IsOpen = true;
            Statuszeile.Text = "";
        });
    }

    private void LangDrueckenAbbrechen()
    {
        _langDruecken?.Stop();
        if (_langGedrueckt) Statuszeile.Text = "";
        _langGedrueckt = false;
    }

    private static double Abstand(Point a, Point b) => (a - b).Length;

    // ---- Maus: Strg + Mausrad / Strg + Mausrad-Klick überall im Fenster --------
    //  Wunsch (28.11.2026):
    //   - Strg + Mausrad über dem Plan: Zoom des Plans (wie bisher, Plan_PreviewMouseWheel)
    //   - Strg + Mausrad über Knöpfen, Leisten usw.: Blindfischstufe (0 bis 3) rauf/runter
    //   - Strg + Mausrad drücken: über dem Plan Zoom 100 %, sonst Blindfisch aus (Stufe 0)

    private void MausZoomEinrichten()
    {
        // "Preview" am Fenster kommt VOR dem Plan an, darum hier nur, was NICHT über dem Plan ist
        PreviewMouseWheel += (_, e) =>
        {
            if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control) || UeberPlan(e)) return;
            int neu = Math.Clamp(_blindStufe + (e.Delta > 0 ? 1 : -1), 0, 3);
            if (neu != _blindStufe) { BlindfischSetzen(neu); AnsichtSpeichern(); }
            e.Handled = true;
        };
        // 1.744 (Anwender 27.12.2026): Bei offenem Menü (Zahnrad, Rechtsklick) kam Strg + Mausrad nie im
        // Fenster an, weil das Menü die Maus festhält. Jetzt: Menü zu und so zoomen, als wäre es nicht da.
        // VBA-Vergleich: wie ein Klick neben ein offenes Kontextmenü, nur dass der Zoom gleich mitkommt.
        if (!_menueZoomAngemeldet)
        {
            _menueZoomAngemeldet = true;
            EventManager.RegisterClassHandler(typeof(ContextMenu), PreviewMouseWheelEvent,
                new MouseWheelEventHandler((s, e) =>
                {
                    if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control) || s is not ContextMenu menue) return;
                    if (menue.PlacementTarget is not DependencyObject ziel || Window.GetWindow(ziel) is not HauptFenster fenster) return;
                    e.Handled = true;
                    menue.IsOpen = false;
                    fenster.MenueZoom(e.Delta);
                }));
        }
        PreviewMouseDown += (_, e) =>
        {
            if (e.ChangedButton != MouseButton.Middle || !Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            if (UeberPlan(e)) SetzeZoom(100);
            else if (_blindStufe != 0) { BlindfischSetzen(0); AnsichtSpeichern(); }
            e.Handled = true;
        };
    }

    // ---- Seitliche Maustasten (1.365) -----------------------------------------
    //  Wunsch 05.12.2026: Die Daumentasten der Maus (zurück = XButton1, vor = XButton2) machen
    //  Rückgängig (wie Strg + Z) und Wiederholen (wie Strg + Y), in der Liste und im My-Planer.
    //  Tippt man gerade in einer Zelle oder einem Feld, passiert nichts (dort gehört die Eingabe dem Feld).
    //  VBA-Vergleich: wie Application.OnKey "^z", nur für die Maus.
    private void SeitenTastenEinrichten()
    {
        PreviewMouseDown += (_, e) =>
        {
            if (e.ChangedButton is not (MouseButton.XButton1 or MouseButton.XButton2)) return;
            bool vor = e.ChangedButton == MouseButton.XButton2;
            if (_bearbeitetGerade || Keyboard.FocusedElement is TextBoxBase) return;   // beim Tippen nichts tun
            if (_sicht == "MyPlaner" && _myPlaner != null) e.Handled = _myPlaner.SeitenTaste(vor);
            else if (_sicht == null && !Plan.IsReadOnly)
            {
                if (vor) Wiederholen(); else Rueckgaengig();
                e.Handled = true;
            }
        };
        // Loslassen auch abfangen, sonst blättert z. B. ein Browser-Steuerelement zusätzlich zurück
        PreviewMouseUp += (_, e) =>
        {
            if (e.ChangedButton is MouseButton.XButton1 or MouseButton.XButton2 && !_bearbeitetGerade
                && Keyboard.FocusedElement is not TextBoxBase && (_sicht == "MyPlaner" || (_sicht == null && !Plan.IsReadOnly)))
                e.Handled = true;
        };
    }

    /// <summary>Ist die Maus gerade über der Tabelle (dem Plan)?</summary>
    // 1.340 (Anwender 05.12.2026): Die Knopfleiste des My-Planers (Tag, Woche, 3 Wochen …) liegt zwar in der
    // Sicht über dem Plan, ist für Strg + Mausrad aber eine Leiste: dort Blindfischstufe statt Plan-Zoom.
    // 1.365 (Wunsch 05.12.2026): Strg + Mausrad über der Knopfleiste zoomte wieder den Plan. Ursache: In den Lücken
    // zwischen den Knöpfen (und in der zweiten Zeile der Leiste bei schmalem Fenster) hatte die Leiste keinen
    // Hintergrund, die Maus "traf" dort die Sicht-Ebene dahinter und das zählte als Plan. Jetzt entscheidet
    // zusätzlich die Lage der Maus: nur wenn sie wirklich über der Planfläche und nicht über der Knopfleiste steht,
    // wird der Plan gezoomt (auch wenn gerade etwas die Maus festhält). VBA-Vergleich: X/Y gegen den Rahmen prüfen.
    private static bool _menueZoomAngemeldet;

    /// <summary>Strg + Mausrad kam in einem offenen Menü an: über dem Plan zoomen, sonst Blindfischstufe.</summary>
    private void MenueZoom(int delta)
    {
        var stelle = Mouse.GetPosition(this);
        if (PunktImPlan(stelle) && InputHitTest(stelle) is DependencyObject unter && UeberPlan(unter)) Zoomen(delta > 0 ? +10 : -10);
        else
        {
            int neu = Math.Clamp(_blindStufe + (delta > 0 ? 1 : -1), 0, 3);
            if (neu != _blindStufe) { BlindfischSetzen(neu); AnsichtSpeichern(); }
        }
    }

    private bool UeberPlan(MouseEventArgs e)
    {
        var stelle = e.GetPosition(this);
        return UeberPlan(e.OriginalSource) && PunktImPlan(stelle) && !InMyLeiste(e.OriginalSource as DependencyObject, stelle);
    }

    /// <summary>1.365: Liegt die Stelle (im Fenster) auf der sichtbaren Planfläche (Tabelle oder Sicht)?</summary>
    private bool PunktImPlan(Point imFenster)
    {
        FrameworkElement f = _sichtEbene is { IsVisible: true } ebene ? ebene : Plan;
        var q = TranslatePoint(imFenster, f);
        return q.X >= 0 && q.Y >= 0 && q.X <= f.ActualWidth && q.Y <= f.ActualHeight;
    }

    /// <summary>1.365: Gehört das Element oder die Stelle (im Fenster) zur Knopfleiste des My-Planers?</summary>
    private bool InMyLeiste(DependencyObject? element, Point imFenster) =>
        _sicht == "MyPlaner" && _myPlaner != null && (_myPlaner.InLeiste(element) || _myPlaner.InLeiste(this, imFenster));
    private bool UeberPlan(object? quelle) =>
        quelle is DependencyObject d && (d == Plan || SucheEltern<DataGrid>(d) == Plan
            // 1.160: die Sichten (Horizontal ...) liegen über dem Plan und zoomen mit ihm
            || (_sichtEbene is { IsVisible: true } ebene && d is System.Windows.Media.Visual v && (v == ebene || v.IsDescendantOf(ebene))));

    // ---- Zwei Finger über Knöpfen und Leisten: Blindfischstufe ------------------
    //  Wunsch 28.11.2026: Fingerzoom im Plan geht, bei den Steuerelementen auch gewünscht.
    //  Blindfisch hat nur 4 Stufen (0 bis 3), darum zählt hier nicht jeder Millimeter:
    //  Finger ein gutes Stück (um 30 %) auseinander = eine Stufe größer, zusammen = eine kleiner.
    private readonly Dictionary<int, Point> _leistenFinger = new();
    private double _leistenAbstand;
    private const double BlindSchwelle = 1.25;   // 1.502: etwas leichter (vorher 1.3)

    // ---- Vergessene Finger (1.502) ----------------------------------------------
    //  Meldung Anwender 09.12.2026: Zwei-Finger-Zoom im My-Planer und auf der Knopfleiste wird oft schlecht
    //  oder gar nicht erkannt; nach Zoomen in der Liste ging es danach besser.
    //  Ursache: Die Finger stehen in Listen (_finger, _leistenFinger, _sichtFinger). Kam das Loslassen eines
    //  Fingers hier nie an (der Tipp öffnete ein Fenster oder Menü, die Ansicht wechselte, das Wischen des
    //  Bildlaufs hatte den Finger festgehalten), blieb er für immer "auf dem Bildschirm". Dann zählte der
    //  Planer beim nächsten Zoom drei Finger statt zwei und tat nichts. Windows vergibt die Finger-Nummern
    //  wieder neu; zufällig gleiche Nummern (z. B. beim Zoomen in der Liste) räumten den Rest manchmal weg,
    //  darum ging es danach oft besser.
    //  Jetzt: Bei jedem neuen Finger fliegen alle Finger aus den Listen, die Windows schon nicht mehr meldet
    //  (TouchDevice.IsActive), und beim Abmelden eines Fingers (Deactivated) wird er überall gelöscht.
    //  VBA-Vergleich: vor dem Zählen die Liste von Leichen befreien.
    private readonly Dictionary<int, TouchDevice> _fingerGeraete = new();

    private void FingerAufraeumen(TouchDevice neu)
    {
        foreach (var (id, geraet) in _fingerGeraete.ToList())
            if (id != neu.Id && !geraet.IsActive) FingerVergessen(id, "nicht mehr aktiv");
        if (_fingerGeraete.TryGetValue(neu.Id, out var alt) && alt == neu) return;
        _fingerGeraete[neu.Id] = neu;
        neu.Deactivated += (_, _) =>
        {
            // Ereignis kommt beim Loslassen; danach erst aufräumen, damit die TouchUp-Handler den Finger noch sehen
            Dispatcher.BeginInvoke(DispatcherPriority.Input, () =>
            {
                if (_fingerGeraete.TryGetValue(neu.Id, out var g) && g == neu && !neu.IsActive) FingerVergessen(neu.Id, null);
            });
        };
    }

    private void FingerVergessen(int id, string? grund)
    {
        _fingerGeraete.Remove(id);
        bool war = _finger.Remove(id) | _leistenFinger.Remove(id) | _sichtFinger.Remove(id);
        _sichtFingerQuelle.Remove(id);
        _sichtFingerLeiste.Remove(id);
        if (_sichtVorschau && _sichtFinger.Count < 2 && _sichtEbene != null) SichtVorschauFertig(_sichtEbene);
        if (war && grund != null) Leistungsprotokoll.Notiz($"Finger {id} vergessen ({grund})");
    }

    private void LeistenTouchEinrichten()
    {
        // 1.502: zuerst (vor allen anderen Finger-Handlern) vergessene Finger aufräumen, siehe FingerAufraeumen
        AddHandler(PreviewTouchDownEvent, new EventHandler<TouchEventArgs>((_, e) => FingerAufraeumen(e.TouchDevice)),
                   handledEventsToo: true);
        PreviewTouchDown += (_, e) =>
        {
            if (UeberPlan(e.OriginalSource)) return;   // im Plan zoomt Plan_FingerAuf
            _leistenFinger[e.TouchDevice.Id] = e.GetTouchPoint(this).Position;
            if (_leistenFinger.Count == 2)
            {
                var p = _leistenFinger.Values.ToList();
                _leistenAbstand = Abstand(p[0], p[1]);
                e.Handled = true;   // kein Knopfdruck nebenbei
            }
        };
        PreviewTouchMove += (_, e) =>
        {
            if (!_leistenFinger.ContainsKey(e.TouchDevice.Id)) return;
            _leistenFinger[e.TouchDevice.Id] = e.GetTouchPoint(this).Position;
            if (_leistenFinger.Count != 2 || _leistenAbstand < 20) return;
            var p = _leistenFinger.Values.ToList();
            double faktor = Abstand(p[0], p[1]) / _leistenAbstand;
            int schritt = faktor >= BlindSchwelle ? 1 : faktor <= 1 / BlindSchwelle ? -1 : 0;
            if (schritt != 0)
            {
                int neu = Math.Clamp(_blindStufe + schritt, 0, 3);
                if (neu != _blindStufe) { BlindfischSetzen(neu); AnsichtSpeichern(); }
                _leistenAbstand = Abstand(p[0], p[1]);   // ab hier neu zählen, für die nächste Stufe
            }
            e.Handled = true;
        };
        void Weg(TouchEventArgs e)
        {
            bool warZoom = _leistenFinger.Count >= 2;
            if (_leistenFinger.Remove(e.TouchDevice.Id) && warZoom) e.Handled = true;
        }
        PreviewTouchUp += (_, e) => Weg(e);
        LostTouchCapture += (_, e) => _leistenFinger.Remove(e.TouchDevice.Id);
    }

    // ---- Zwei Finger in den Sichten und im My-Planer (1.331) --------------------
    //  Meldung 05.12.2026: Fingerzoom ging im My-Planer gar nicht. Die Sichten liegen als eigene Ebene
    //  über dem Plan, die Finger-Ereignisse hingen aber nur an der Tabelle. Hier dasselbe für die Ebene:
    //  über der Knopfleiste des My-Planers = Blindfischstufe (wie bei den anderen Leisten), sonst Plan-Zoom.
    //  Ein Finger bleibt ganz normal (Bildlauf, Tippen).
    //
    //  1.365 (Wunsch 05.12.2026: "Finger-Zoom im My-Planer ist hakelig, das ging schon deutlich besser"):
    //  Bisher wurde bei jedem 5-%-Schritt der echte Zoom gesetzt. Dann musste WPF alles neu anordnen (auch die
    //  versteckte Tabelle dahinter), und der My-Planer baute Tag/Woche/Monat jedes Mal komplett neu. Außerdem
    //  schob der Bildlauf (Wischen mit dem Finger) beim Zoomen mit. Jetzt:
    //   * Während die Finger auf dem Bildschirm sind, wird nur das fertige Bild vergrößert (RenderTransform,
    //     kostet fast nichts). Erst beim Loslassen wird der Zoom einmal richtig gesetzt.
    //   * Sobald der zweite Finger aufsetzt, hört das Wischen des Bildlaufs auf.
    //  VBA-Vergleich: Application.ScreenUpdating = False während der Änderungen, am Ende einmal neu zeichnen.
    private readonly Dictionary<int, Point> _sichtFinger = new();
    private readonly HashSet<int> _sichtFingerLeiste = new();
    private readonly Dictionary<int, DependencyObject?> _sichtFingerQuelle = new();
    private double _sichtAbstand;
    private int _sichtZoom;
    private bool _sichtLeiste;
    private bool _sichtVorschau;            // gerade nur das Bild vergrößert (Zoom noch nicht gesetzt)
    private double _sichtFaktor = 1;        // Vergrößerung der Vorschau gegenüber _sichtZoom
    private Point _sichtMitte;              // Mitte zwischen den Fingern (in der Sicht-Ebene)
    private object? _planFlaecheClip;       // ClipToBounds der Planfläche vor der Vorschau

    private void SichtTouchEinrichten(UIElement ebene)
    {
        ebene.PreviewTouchDown += (_, e) =>
        {
            var stelle = e.GetTouchPoint(this).Position;
            _sichtFinger[e.TouchDevice.Id] = stelle;
            _sichtFingerQuelle[e.TouchDevice.Id] = e.OriginalSource as DependencyObject;
            // 1.339: je Finger merken, ob er auf der Knopfleiste aufsetzt (vorher zählte nur der zweite Finger;
            // lag der erste auf der Leiste und der zweite knapp darunter, zoomte stattdessen der Plan)
            // 1.365: auch nach der Lage, damit Lücken zwischen den Knöpfen zur Leiste zählen
            if (InMyLeiste(e.OriginalSource as DependencyObject, stelle)) _sichtFingerLeiste.Add(e.TouchDevice.Id);
            else _sichtFingerLeiste.Remove(e.TouchDevice.Id);
            if (_sichtFinger.Count != 2) return;
            var p = _sichtFinger.Values.ToList();
            _sichtAbstand = Abstand(p[0], p[1]);
            _sichtZoom = _zoomProzent;
            _sichtLeiste = _sichtFinger.Keys.Any(_sichtFingerLeiste.Contains);
            _sichtMitte = TranslatePoint(new Point((p[0].X + p[1].X) / 2, (p[0].Y + p[1].Y) / 2), ebene);
            WischenBeenden(ebene);   // 1.365: der Bildlauf soll beim Zoomen nicht mitschieben
            Leistungsprotokoll.Notiz($"Zwei Finger in der Sicht: {(_sichtLeiste ? "Knopfleiste (Blindfisch)" : "Plan-Zoom")}, getroffen {e.OriginalSource?.GetType().Name}");
            e.Handled = true;   // kein Tippen und kein Bildlauf nebenbei
        };
        ebene.PreviewTouchMove += (_, e) =>
        {
            if (!_sichtFinger.ContainsKey(e.TouchDevice.Id)) return;
            _sichtFinger[e.TouchDevice.Id] = e.GetTouchPoint(this).Position;
            if (_sichtFinger.Count != 2 || _sichtAbstand < 20) return;
            var p = _sichtFinger.Values.ToList();
            double faktor = Abstand(p[0], p[1]) / _sichtAbstand;
            if (_sichtLeiste)
            {
                int schritt = faktor >= BlindSchwelle ? 1 : faktor <= 1 / BlindSchwelle ? -1 : 0;
                if (schritt != 0)
                {
                    int stufe = Math.Clamp(_blindStufe + schritt, 0, 3);
                    if (stufe != _blindStufe) { BlindfischSetzen(stufe); AnsichtSpeichern(); }
                    _sichtAbstand = Abstand(p[0], p[1]);
                }
            }
            else SichtVorschau(ebene, faktor);   // 1.365: nur das Bild vergrößern, Zoom erst beim Loslassen
            e.Handled = true;
        };
        void Weg(int id)
        {
            bool warZoom = _sichtFinger.Count >= 2;
            bool hatte = _sichtFinger.Remove(id);
            _sichtFingerQuelle.Remove(id);
            if (hatte && warZoom && _sichtFinger.Count < 2) SichtVorschauFertig(ebene);
        }
        // 1.365: Loslassen am Fenster abhören (auch schon erledigte), nicht nur an der Ebene: Rutscht ein Finger beim
        // Zoomen auf eine Leiste und hebt dort ab, blieb er sonst "auf dem Bildschirm" und die Vorschau hängen.
        AddHandler(PreviewTouchUpEvent, new EventHandler<TouchEventArgs>((_, e) =>
        {
            bool warZoom = _sichtFinger.Count >= 2 && _sichtFinger.ContainsKey(e.TouchDevice.Id);
            Weg(e.TouchDevice.Id);
            if (warZoom) e.Handled = true;
        }), handledEventsToo: true);
        ebene.LostTouchCapture += (_, e) => Weg(e.TouchDevice.Id);
    }

    /// <summary>1.365: Vorschau beim Fingerzoom: das Bild der Sicht um die Fingermitte vergrößern (ohne neu anzuordnen).</summary>
    private void SichtVorschau(UIElement ebene, double faktor)
    {
        if (_sichtZoom <= 0) return;
        // nur so weit, wie der Zoom später auch geht (50 bis 200 %)
        faktor = Math.Clamp(faktor, ZoomMin / (double)_sichtZoom, ZoomMax / (double)_sichtZoom);
        if (!_sichtVorschau)
        {
            _sichtVorschau = true;
            // Was größer gezeichnet wird, soll nicht über die Leisten ragen
            _planFlaecheClip = PlanFlaeche.ReadLocalValue(ClipToBoundsProperty);
            PlanFlaeche.ClipToBounds = true;
        }
        _sichtFaktor = faktor;
        ebene.RenderTransform = new System.Windows.Media.ScaleTransform(faktor, faktor, _sichtMitte.X, _sichtMitte.Y);
        ZoomAnzeige.Text = ZoomAusVorschau() + " %";
    }

    /// <summary>Zoom, der beim Loslassen gesetzt wird (auf 5 % gerundet wie im Plan).</summary>
    private int ZoomAusVorschau() => Math.Clamp((int)Math.Round(_sichtZoom * _sichtFaktor / 5.0) * 5, ZoomMin, ZoomMax);

    /// <summary>1.365: Finger weg: Vorschau zurücknehmen und den Zoom einmal richtig setzen.</summary>
    private void SichtVorschauFertig(UIElement ebene)
    {
        if (!_sichtVorschau) return;
        _sichtVorschau = false;
        int neu = ZoomAusVorschau();
        _sichtFaktor = 1;
        ebene.RenderTransform = System.Windows.Media.Transform.Identity;
        if (_planFlaecheClip is bool alt) PlanFlaeche.ClipToBounds = alt; else PlanFlaeche.ClearValue(ClipToBoundsProperty);
        if (neu != _zoomProzent) SetzeZoom(neu); else ZoomAnzeige.Text = _zoomProzent + " %";
    }

    /// <summary>
    /// 1.365: Läuft unter den Fingern ein Wischen (Bildlauf mit PanningMode), dieses beenden.
    /// VBA-Vergleich: ein laufendes Makro (hier: den Bildlauf) mit "Exit Sub" verlassen.
    /// </summary>
    private void WischenBeenden(UIElement ebene)
    {
        foreach (var quelle in _sichtFingerQuelle.Values)
        {
            for (var d = quelle; d != null && d != ebene; d = d is System.Windows.Media.Visual ? System.Windows.Media.VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d))
            {
                if (d is not UIElement el || !el.IsManipulationEnabled) continue;
                try { if (Manipulation.IsManipulationActive(el)) Manipulation.CompleteManipulation(el); }
                catch (InvalidOperationException) { }   // schon vorbei: nichts zu tun
            }
        }
    }

    // ---- Zoomstufen per Klick auf die Anzeige unten rechts ------------------

    private static readonly int[] ZoomStufen = { 50, 75, 90, 100, 110, 125, 150, 175, 200 };

    private void ZoomAnzeige_Klick(object sender, MouseButtonEventArgs e)
    {
        var menue = new ContextMenu { PlacementTarget = ZoomAnzeige, Placement = PlacementMode.Top };
        foreach (int stufe in ZoomStufen)
        {
            var punkt = new MenuItem
            {
                Header = stufe + " %",
                IsCheckable = true,
                IsChecked = stufe == _zoomProzent,
                FontWeight = stufe == _zoomProzent ? FontWeights.Bold : FontWeights.Normal
            };
            punkt.Click += (_, _) => SetzeZoom(stufe);
            menue.Items.Add(punkt);
        }
        MenueGroesse(menue);   // im Blindfischmodus größer (HauptFenster.Modus.cs)
        menue.IsOpen = true;
        e.Handled = true;
    }
}
