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
        PreviewMouseDown += (_, e) =>
        {
            if (e.ChangedButton != MouseButton.Middle || !Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
            if (UeberPlan(e)) SetzeZoom(100);
            else if (_blindStufe != 0) { BlindfischSetzen(0); AnsichtSpeichern(); }
            e.Handled = true;
        };
    }

    /// <summary>Ist die Maus gerade über der Tabelle (dem Plan)?</summary>
    // 1.340 (Anwender 05.12.2026): Die Knopfleiste des My-Planers (Tag, Woche, 3 Wochen …) liegt zwar in der
    // Sicht über dem Plan, ist für Strg + Mausrad aber eine Leiste: dort Blindfischstufe statt Plan-Zoom.
    private bool UeberPlan(MouseEventArgs e) =>
        UeberPlan(e.OriginalSource) && !(_sicht == "MyPlaner" && _myPlaner != null && _myPlaner.InLeiste(e.OriginalSource as DependencyObject));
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
    private const double BlindSchwelle = 1.3;

    private void LeistenTouchEinrichten()
    {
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
    private readonly Dictionary<int, Point> _sichtFinger = new();
    private readonly HashSet<int> _sichtFingerLeiste = new();
    private double _sichtAbstand;
    private int _sichtZoom;
    private bool _sichtLeiste;

    private void SichtTouchEinrichten(UIElement ebene)
    {
        ebene.PreviewTouchDown += (_, e) =>
        {
            _sichtFinger[e.TouchDevice.Id] = e.GetTouchPoint(this).Position;
            // 1.339: je Finger merken, ob er auf der Knopfleiste aufsetzt (vorher zählte nur der zweite Finger;
            // lag der erste auf der Leiste und der zweite knapp darunter, zoomte stattdessen der Plan)
            if (_myPlaner != null && _myPlaner.InLeiste(e.OriginalSource as DependencyObject)) _sichtFingerLeiste.Add(e.TouchDevice.Id);
            else _sichtFingerLeiste.Remove(e.TouchDevice.Id);
            if (_sichtFinger.Count != 2) return;
            var p = _sichtFinger.Values.ToList();
            _sichtAbstand = Abstand(p[0], p[1]);
            _sichtZoom = _zoomProzent;
            _sichtLeiste = _sichtFinger.Keys.Any(_sichtFingerLeiste.Contains);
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
            else
            {
                int neu = (int)Math.Round(_sichtZoom * faktor / 5.0) * 5;   // auf 5 % gerundet wie im Plan
                if (neu != _zoomProzent) SetzeZoom(neu);
            }
            e.Handled = true;
        };
        ebene.PreviewTouchUp += (_, e) =>
        {
            bool warZoom = _sichtFinger.Count >= 2;
            if (_sichtFinger.Remove(e.TouchDevice.Id) && warZoom) e.Handled = true;
        };
        ebene.LostTouchCapture += (_, e) => _sichtFinger.Remove(e.TouchDevice.Id);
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
