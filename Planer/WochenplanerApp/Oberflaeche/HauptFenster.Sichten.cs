// =====================================================================
//  HauptFenster.Sichten.cs – andere Darstellungen der Woche (1.146, beta)
// =====================================================================
//  Wunsch 29.11.2026: "zum Testen" im Modus-Menü drei neue Sichten:
//    * Horizontal  Tage nebeneinander, darunter die Teams (AV + Zugeteilte),
//                  wie das Excel-Planer einer anderen Abteilung
//                  (je Tag Name, Tätigkeit, Ort, Auftrag, Fahrzeug; unten wer
//                  abwesend ist und wer ohne Team ist)
//    * Personen-Woche  jede Person eine Zeile, die Tage als Spalten:
//                  auf einen Blick, wer die ganze Woche was macht
//    * Fahrzeug-Woche  jedes Fahrzeug eine Zeile: wer fährt es an welchem Tag,
//                  doppelt belegt rot
//  Die Sicht liegt als Ebene über der Tabelle (gleicher Zoom mit Strg + Rad).
//  Doppelklick auf einen Tag oben: zurück in den normalen Plan, zu diesem Tag.
//  1.152 Planen (Horizontal, Personen-Woche): Doppelklick auf einen Eintrag =
//  bearbeiten (seit 1.518 das Terminfenster wie im My-Planer), Doppelklick auf leere Fläche = neuer
//  Eintrag, Eintrag ziehen = anderes Team / anderer Tag / andere Person.
//  Spalten lassen sich über den Bildschirm hinaus breiter ziehen, der Knopf
//  "Woche einpassen" (oder Doppelklick auf eine Spaltengrenze) holt die
//  ganze Woche wieder auf einen Bildschirm.
//  Gemerkt je Fenster in planer.ansicht.json (FensterDaten.Sicht).
//  VBA-Vergleich: wie ein zweites Tabellenblatt, das dieselben Daten
//  anders anordnet.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>null = normale Tabelle, sonst "Horizontal", "Personen" oder "Fahrzeuge".</summary>
    private string? _sicht;
    private Border? _sichtEbene;

    /// <summary>1.152: Spaltenbreiten je Sicht, wenn von Hand gezogen (fehlt = Woche passt aufs Fenster).</summary>
    private readonly Dictionary<string, double[]> _sichtBreiten = new();
    /// <summary>1.152: rechnet die Spalten der gerade gezeigten Sicht aufs Fenster ein.</summary>
    private Action? _sichtEinpassen;
    /// <summary>1.152: Bildlaufstand der Sicht, damit sie nach dem Speichern nicht nach oben springt.</summary>
    private (double X, double Y) _sichtBildlauf;
    private ScrollViewer? _sichtRoller;
    /// <summary>1.544 (Wunsch 13.12.2026): Sichten nur Montag bis Freitag (Knopf „Arbeitswoche / Ganze Woche“ wie im My-Planer).</summary>
    private bool _sichtArbeitswoche;

    private static readonly CultureInfo De = new("de-DE");

    /// <summary>Text auf dem Modus-Knopf, wenn eine Sicht an ist.</summary>
    private string? SichtName => _sicht switch
    {
        "Horizontal" => "Horizontal",
        "Personen" => "Personen-Woche",
        "Fahrzeuge" => "Fahrzeug-Woche",
        "MyPlaner" => "My-Planer",
        _ => null
    };

    /// <summary>Darf ich in den Sichten planen? (wie im Plan: nicht schreibgeschützt)</summary>
    private bool SichtPlanbar => _db != null && !Plan.IsReadOnly;

    private void SichtSetzen(string? sicht)
    {
        // 1.454 (Wunsch 06.12.2026): Von der Liste in den My-Planer: der in der Liste markierte Tag (und in der
        // Planungsansicht die Person dieser Zeile) soll dort gleich zu sehen sein.
        // 1.485: auch der Tageskopf (dann ohne Person) und, wenn keine aktive Zelle da ist, die erste markierte Zelle
        if (_sicht == null && sicht == "MyPlaner"
            && (Plan.CurrentCell.Item as PlanZeile ?? Plan.SelectedCells.Select(c => c.Item).OfType<PlanZeile>().FirstOrDefault()) is { } markiert)
            _myStartZiel = (markiert.Datum, markiert.Art == Zeilenart.Tageskopf ? null : markiert.MitarbeiterId);
        _sicht = sicht;
        _sichtBildlauf = (0, 0);
        _sichtRoller = null;
        MenuebandSetzen();   // im My-Planer ohne Excel-Menüband
        ModusGeaendert();   // speichert, beschriftet, lädt neu -> SichtAktualisieren
    }

    /// <summary>Nach jedem Laden: Sicht neu bauen bzw. ausblenden.</summary>
    private void SichtAktualisieren()
    {
        if (_sicht == null)
        {
            if (_sichtEbene != null) _sichtEbene.Visibility = Visibility.Collapsed;
            Plan.Visibility = Visibility.Visible;
            _sichtRoller = null;
            MaskottchenSetzen();
            return;
        }
        if (_sichtEbene == null)
        {
            _sichtEbene = new Border();
            // 1.152: Hintergrund wie der Plan (Rahmenfarbe des Designs) statt weiß
            _sichtEbene.SetResourceReference(Border.BackgroundProperty, "LeisteHintergrund");
            _sichtEbene.SetResourceReference(TextElement.ForegroundProperty, "LeisteSchrift");
            Panel.SetZIndex(_sichtEbene, 1000);
            // 1.149: Schrift wie der Plan (Komplett-Design), ändert sich mit
            _sichtEbene.SetBinding(TextElement.FontFamilyProperty, new System.Windows.Data.Binding("FontFamily") { Source = Plan });
            if (Plan.Parent is Panel eltern) eltern.Children.Add(_sichtEbene);
            SichtTouchEinrichten(_sichtEbene);   // 1.331: zwei Finger zoomen auch hier (HauptFenster.Touch.cs)
            // 1.160 (Wunsch): Strg + Mausrad zoomt die Sicht wie den Plan, Umschalt + Mausrad rollt seitlich
            _sichtEbene.PreviewMouseWheel += (_, e) =>
            {
                if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) { Zoomen(e.Delta > 0 ? +10 : -10); e.Handled = true; }
                else if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && _sichtRoller != null)
                {
                    _sichtRoller.ScrollToHorizontalOffset(_sichtRoller.HorizontalOffset - e.Delta);
                    e.Handled = true;
                }
            };
        }
        // Bildlauf merken (gleiche Sicht wird nur neu gebaut, z. B. nach dem Speichern)
        if (_sichtRoller != null) _sichtBildlauf = (_sichtRoller.HorizontalOffset, _sichtRoller.VerticalOffset);
        _sichtRoller = null;
        _sichtEinpassen = null;
        _sichtEbene.Visibility = Visibility.Visible;
        Plan.Visibility = Visibility.Hidden;
        MaskottchenSetzen();   // 1.154: Eckbild liegt über der Sicht
        try
        {
            _sichtEbene.Child = _sicht switch
            {
                "Horizontal" => HorizontalBauen(),
                "Personen" => PersonenWocheBauen(),
                "Fahrzeuge" => FahrzeugWocheBauen(),
                "MyPlaner" => MyPlanerZeigen(),   // HauptFenster.MyPlaner.cs
                _ => null
            };
        }
        catch (Exception f)
        {
            _sichtEbene.Child = new TextBlock { Text = "Diese Sicht konnte nicht gebaut werden:\n" + Fehlerprotokoll.VerstaendlichKurz(f), Margin = new Thickness(12) };
        }
    }

    // -----------------------------------------------------------------
    //  Bausteine
    // -----------------------------------------------------------------

    /// <summary>Die Tage der Woche (Tageskopf-Zeilen). 1.154: Samstag und Sonntag immer (zum Planen am Wochenende);
    /// "Woche einpassen" passt Montag bis Freitag ins Fenster, das Wochenende liegt rechts daneben (seitlich rollen).</summary>
    private List<PlanZeile> SichtTage() =>
        _alleZeilen.Where(z => z.Art == Zeilenart.Tageskopf && !(_sichtArbeitswoche && Wochenende(z.Datum)))
                   .GroupBy(z => z.Datum).Select(g => g.First()).OrderBy(k => k.Datum).ToList();

    private static bool Wochenende(DateOnly d) => d.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;

    /// <summary>1.154: gezogene freie Person (hat an dem Tag noch nichts).</summary>
    private sealed record FreiDaten(int MitarbeiterId, DateOnly Datum, string Name);
    private const string FreiFormat = "Wochenplaner.FreiePerson";

    /// <summary>Personenzeilen (mit oder ohne Eintrag) ohne abgehakte Gruppen.</summary>
    /// 1.150: im Me-Modus nur ich, mein AV und sein Team (bei einer Team-Org: alle mit dieser Org am Tag), je Tag.
    private List<PlanZeile> SichtPersonen()
    {
        var alle = Sichtbar(_alleZeilen).Where(z => z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.MitarbeiterId != null).ToList();
        if (!_meModus || _benutzer is not { } ich) return alle;
        var raus = new List<PlanZeile>();
        foreach (var tag in alle.GroupBy(z => z.Datum))
        {
            var meine = tag.Where(z => z.MitarbeiterId == ich.Id).ToList();
            if (meine.Count == 0) continue;
            int? av = MeinAv(tag.Key, alle);
            var teams = meine.Where(ImTeam).Select(z => z.Org!.Trim()).ToHashSet(StringComparer.OrdinalIgnoreCase);
            raus.AddRange(tag.Where(z => z.MitarbeiterId == ich.Id || (av != null && (z.MitarbeiterId == av || z.AvMitarbeiterId == av))
                                         || (ImTeam(z) && teams.Contains(z.Org!.Trim()))));
        }
        return raus;
    }

    /// <summary>Org mit Haken "Team" (Grunddaten › Org): alle mit dieser Org am Tag gehören zusammen.</summary>
    private static bool ImTeam(PlanZeile z) => z.IstTeamOrg && !string.IsNullOrWhiteSpace(z.Org);

    /// <summary>Gehört zum Team dieser Org.</summary>
    private static bool ImTeam(PlanZeile z, string org) => ImTeam(z) && string.Equals(z.Org!.Trim(), org, StringComparison.OrdinalIgnoreCase);

    /// <summary>Mein AV an dem Tag: ich selbst, wenn ich AV bin, sonst der, dem ich zugeteilt bin.</summary>
    private int? MeinAv(DateOnly tag, IEnumerable<PlanZeile> zeilen)
    {
        if (_benutzer is not { } ich) return null;
        var meine = zeilen.Where(z => z.Datum == tag && z.MitarbeiterId == ich.Id).ToList();
        if (meine.Any(z => z.IstAv && z.EinsatzId != null)) return ich.Id;
        return meine.Select(z => z.AvMitarbeiterId).FirstOrDefault(a => a != null);
    }

    /// <summary>1.150 Me-Markierung: Name roter Strich darunter, wenn ich das bin oder (bin ich kein AV) mein AV.</summary>
    private FrameworkElement NameMitStrich(PlanZeile p, double groesse, bool fett, bool ohneStrich = false)
    {
        var t = T(p.Name, groesse, fett, Farbumwandler.Pinsel(p.NameSchrift));
        if (ohneStrich || !MeMarkiert(p)) return t;
        var b = new Border { Child = t, HorizontalAlignment = HorizontalAlignment.Left, BorderThickness = new Thickness(0, 0, 0, 2) };
        b.SetResourceReference(Border.BorderBrushProperty, "MeStrichFarbe");
        return b;
    }

    /// <summary>Me-Markierung an: bin ich das, oder (bin ich kein AV) mein AV?</summary>
    private bool MeMarkiert(PlanZeile p) =>
        _meMarkierung && _benutzer is { } ich
        && (p.MitarbeiterId == ich.Id || (MeinAv(p.Datum, _alleZeilen) is int av && av != ich.Id && p.MitarbeiterId == av));

    private static Brush P(string? farbe, string ersatz) => Farbumwandler.Pinsel(farbe) ?? Farbumwandler.Pinsel(ersatz)!;

    /// <summary>Text. farbe = null: Schriftfarbe der Zelle (passt zum Hintergrund, 1.152).</summary>
    private static TextBlock T(string? text, double groesse = 12, bool fett = false, Brush? farbe = null, bool kursiv = false)
    {
        var t = new TextBlock
        {
            Text = text ?? "", FontSize = groesse, FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal,
            FontStyle = kursiv ? FontStyles.Italic : FontStyles.Normal, TextTrimming = TextTrimming.CharacterEllipsis
        };
        if (farbe != null) t.Foreground = farbe;
        return t;
    }

    /// <summary>Leiser Text (Rolle, Ort): Schriftfarbe der Zelle, etwas blasser. 1.152: umbrechen statt abschneiden.</summary>
    private static TextBlock Leise(string text, double groesse = 11)
    {
        var t = T(text, groesse);
        t.Opacity = 0.72;
        t.TextWrapping = TextWrapping.Wrap;
        return t;
    }

    /// <summary>Lesbare Schrift auf diesem Hintergrund (schwarz oder weiß).</summary>
    private static Brush SchriftAuf(Brush? hinten)
    {
        if (hinten is not SolidColorBrush s || s.Color.A < 60) return Brushes.Black;
        var c = s.Color;
        return 0.299 * c.R + 0.587 * c.G + 0.114 * c.B < 140 ? Brushes.White : Brushes.Black;
    }

    /// <summary>Kleines farbiges Schild (Org, Fahrzeug). 1.150: hat das Design Zell-Knöpfe (3D, Rand, Rundung),
    /// sehen die Schilder genauso aus (gleiche Ressourcen wie im Plan).</summary>
    private Border Schild(string text, string? hinten, string? schrift, bool fett = false)
    {
        // 1.520 (Anwender 10.12.2026, Hochspannung): Designs mit dunklen Zeilen geben dem Fahrzeug nur eine
        // Schriftfarbe (im Plan farbige Schrift auf dunkler Zeile). Ohne eigenen Hintergrund stand die helle
        // Schrift hier auf Hellgrau und war kaum lesbar. Dann: durchsichtig mit Rand in der Schriftfarbe.
        // Haben Hintergrund und Schrift zu wenig Kontrast, wird die Schrift schwarz oder weiß.
        var hintenPinsel = P(hinten, "#E0E0E0");
        var schriftPinsel = P(schrift, "#000000");
        bool ohneHintergrund = Farbumwandler.Pinsel(hinten) == null && Farbumwandler.Pinsel(schrift) is SolidColorBrush;
        if (!ohneHintergrund && hintenPinsel is SolidColorBrush hp && schriftPinsel is SolidColorBrush sp
            && Farben.Kontrast(Farben.Leuchtdichte(hp.Color), Farben.Leuchtdichte(sp.Color)) < 3)
            schriftPinsel = SchriftAuf(hintenPinsel);
        var b = new Border
        {
            Background = ohneHintergrund ? Brushes.Transparent : hintenPinsel, CornerRadius = new CornerRadius(3),
            BorderBrush = ohneHintergrund ? schriftPinsel : null, BorderThickness = new Thickness(ohneHintergrund ? 1 : 0),
            Margin = new Thickness(0, 1, 4, 1), HorizontalAlignment = HorizontalAlignment.Left
        };
        var t = T(text, 11, fett, schriftPinsel);
        if (ohneHintergrund) { b.Child = t; t.Margin = new Thickness(5, 0, 5, 0); return b; }
        t.Margin = new Thickness(5, 1, 5, 1);
        if (Wirksam?.ZellKnoepfe is not { Count: > 0 }) { b.Child = t; return b; }
        b.SetResourceReference(Border.CornerRadiusProperty, "ZellKnopfRundung");
        b.SetResourceReference(Border.BorderThicknessProperty, "ZellKnopfDicke");
        b.SetResourceReference(Border.BorderBrushProperty, "ZellKnopfRand");
        var g = new Grid();
        var glanz = new Border { IsHitTestVisible = false };
        glanz.SetResourceReference(Border.BackgroundProperty, "ZellKnopfGlanz");
        glanz.SetResourceReference(Border.CornerRadiusProperty, "ZellKnopfRundung");
        var licht = new Border { IsHitTestVisible = false };
        licht.SetResourceReference(Border.BorderBrushProperty, "ZellKnopfLicht");
        licht.SetResourceReference(Border.BorderThicknessProperty, "ZellKnopfKanteHell");
        var schatten = new Border { IsHitTestVisible = false };
        schatten.SetResourceReference(Border.BorderBrushProperty, "ZellKnopfSchatten");
        schatten.SetResourceReference(Border.BorderThicknessProperty, "ZellKnopfKanteDunkel");
        g.Children.Add(glanz); g.Children.Add(licht); g.Children.Add(schatten); g.Children.Add(t);
        t.Margin = new Thickness(7, 2, 7, 2);
        b.Child = g;
        return b;
    }

    /// <summary>Erste Zeile eines mehrzeiligen Textes.</summary>
    private static string Kurz(string? text) => (text ?? "").Split('\n').Select(x => x.Trim()).FirstOrDefault(x => x != "") ?? "";

    /// <summary>Gitter: links Zeilenköpfe, oben die Tage. zellen(zeile, tag) liefert den Inhalt.
    /// 1.152: leerDoppelklick = neuer Eintrag in dieser Zelle, ablegen = gezogener Eintrag landet hier.</summary>
    private FrameworkElement Gitter<TZeile>(string ecke, List<PlanZeile> tage, IList<TZeile> zeilen,
        Func<TZeile, FrameworkElement> kopf, Func<TZeile, PlanZeile, FrameworkElement?> zelle, double tagBreite,
        Func<TZeile, Brush?>? zeilenFarbe = null, Func<TZeile, PlanZeile, Brush?>? zellFarbe = null,
        Action<TZeile, PlanZeile>? leerDoppelklick = null, Action<TZeile, PlanZeile, object>? ablegen = null,
        Func<TZeile, PlanZeile, bool>? meZeile = null)
    {
        // 1.152 (Wunsch): Spalten mit festen Pixelbreiten. Am Anfang passt die Woche genau ins Fenster,
        // gezogene Spalten dürfen breiter werden als der Bildschirm (dann seitlicher Bildlauf).
        // Ohne Stern-Spalten misst WPF nichts mehr nach dem längsten Text.
        string sicht = _sicht ?? "";
        // 1.519: Horizontal als Excel-Tabelle (Design SichtTabelle): zweite Kopfzeile mit den Unterspalten,
        // dicke Linie zwischen den Tagen, Inhalt ohne Innenabstand (die Zeilen haben eigene Linien)
        bool tabelle = SichtAlsTabelle;
        int kopfZeilen = tabelle ? 2 : 1;
        if (tabelle) tagBreite = Math.Max(tagBreite, 520);
        double minTag = tabelle ? 480 : Math.Max(90, tagBreite * 0.5);   // 1.542: Tabelle lieber seitlich rollen als quetschen
        var g = new Grid { SnapsToDevicePixels = true };
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(tabelle ? 0 : 150) });   // 1.542: im Excel gibt es keine Teamspalte
        foreach (var _ in tage) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(tagBreite) });
        for (int k = 0; k < kopfZeilen; k++) g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        // Fläche ohne eigene Farbe im Design: Knopf-/Flächenfarbe des Rahmens (1.152, statt weiß)
        var flaeche = TryFindResource("FlaecheHintergrund") as Brush ?? Brushes.White;

        Border Zelle(UIElement inhalt, int zeile, int spalte, Brush? hinten = null)
        {
            var b = new Border { Child = inhalt, BorderThickness = new Thickness(0, 0, tabelle && spalte > 0 ? 2 : 1, 1),
                                 Padding = tabelle && spalte > 0 ? new Thickness(0) : new Thickness(5, 3, 5, 3),
                                 Background = hinten ?? flaeche };
            TextElement.SetForeground(b, SchriftAuf(hinten ?? flaeche));
            b.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
            Grid.SetRow(b, zeile); Grid.SetColumn(b, spalte);
            g.Children.Add(b);
            return b;
        }

        // Kopfzeile: Tag und Datum in der Tagesfarbe
        var eckeText = tabelle && tage.Count > 0 ? T("KW " + ISOWeek.GetWeekOfYear(tage[0].Datum.ToDateTime(TimeOnly.MinValue)).ToString("00"), 22) : T(ecke, 12, true);
        eckeText.SetResourceReference(TextBlock.ForegroundProperty, "KopfSchrift");
        var eckeKasten = Zelle(eckeText, 0, 0);
        if (tabelle)
        {
            var zweite = T(ecke, TabellenSchrift, true);
            zweite.SetResourceReference(TextBlock.ForegroundProperty, "KopfSchrift");
            Zelle(zweite, 1, 0).SetResourceReference(Border.BackgroundProperty, "KopfHintergrund");
        }
        eckeKasten.SetResourceReference(Border.BackgroundProperty, "KopfHintergrund");
        for (int i = 0; i < tage.Count; i++)
        {
            var tag = tage[i];
            // 1.518 (Anwender 10.12.2026): Wochentag und Datum nebeneinander (bricht nur bei schmaler Spalte um)
            Panel st = new WrapPanel();
            var wt = T(tag.Datum.ToString("dddd", De), 13, true, P(tag.TagKopfSchrift, "#FFFFFF"));
            wt.Margin = new Thickness(0, 0, 8, 0);
            var dt = T(tag.Datum.ToString("dd.MM.yyyy", De) + (tag.Feiertag != null ? "  " + tag.Feiertag : ""), 13, false, P(tag.TagKopfSchrift, "#FFFFFF"));
            dt.VerticalAlignment = VerticalAlignment.Bottom;
            st.Children.Add(wt);
            st.Children.Add(dt);
            Border k;
            if (tabelle)
            {
                Zelle(TabellenKopf(), 1, i + 1);
                k = Zelle(TabellenTagKopf(tag), 0, i + 1);
            }
            else k = Zelle(st, 0, i + 1, P(tag.TagKopfFarbe, "#808080"));
            var datum = tag.Datum;
            k.Cursor = Cursors.Hand;
            k.ToolTip = "Doppelklick: diesen Tag im normalen Plan zeigen";
            k.MouseLeftButtonDown += (_, e) => { if (e.ClickCount == 2) ZumTag(datum); };
        }

        for (int r = 0; r < zeilen.Count; r++)
        {
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var reihe = zeilen[r];
            var hinten = zeilenFarbe?.Invoke(reihe);
            Zelle(kopf(reihe), r + kopfZeilen, 0, hinten);
            // 1.159 (Wunsch): Me-Markierung: meine Team-Zeile rot unterstrichen (je Tag, an dem es mein Team ist;
            // die Kopfzelle links, wenn es an irgendeinem Tag meins ist)
            if (meZeile != null && _meMarkierung)
            {
                void Strich(int spalte)
                {
                    var linie = new System.Windows.Shapes.Rectangle { Height = 2, VerticalAlignment = VerticalAlignment.Bottom, IsHitTestVisible = false };
                    linie.SetResourceReference(System.Windows.Shapes.Shape.FillProperty, "MeStrichFarbe");
                    Grid.SetRow(linie, r + kopfZeilen); Grid.SetColumn(linie, spalte);
                    Panel.SetZIndex(linie, 5);
                    g.Children.Add(linie);
                }
                bool irgendwo = false;
                for (int i = 0; i < tage.Count; i++)
                    if (meZeile(reihe, tage[i])) { Strich(i + 1); irgendwo = true; }
                if (irgendwo) Strich(0);
            }
            for (int i = 0; i < tage.Count; i++)
            {
                var tag = tage[i];
                var inhalt = zelle(reihe, tag) ?? new Border();
                var z = Zelle(inhalt, r + kopfZeilen, i + 1, zellFarbe?.Invoke(reihe, tag) ?? hinten);
                z.MouseLeftButtonDown += (_, e) =>
                {
                    if (e.ClickCount != 2) return;
                    // 1.156: Strg + Doppelklick springt immer in den normalen Plan
                    if (leerDoppelklick != null && SichtPlanbar && !Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
                        Dispatcher.BeginInvoke(DispatcherPriority.Input, () => leerDoppelklick(reihe, tag));
                    else ZumTag(tag.Datum);
                };
                // 1.156: Rechtsklick: in den normalen Plan springen (bzw. neuer Eintrag)
                var menue = new ContextMenu();
                var zeigen = new MenuItem { Header = "Im normalen Plan zeigen", InputGestureText = "Strg + Doppelklick" };
                zeigen.Click += (_, _) => ZumTag(tag.Datum);
                menue.Items.Add(zeigen);
                if (leerDoppelklick != null && SichtPlanbar)
                {
                    var neu = new MenuItem { Header = "Neuer Eintrag …", InputGestureText = "Doppelklick" };
                    neu.Click += (_, _) => leerDoppelklick(reihe, tag);
                    menue.Items.Add(neu);
                }
                z.ContextMenu = menue;
                if (ablegen != null && SichtPlanbar) Ablage(z, d => ablegen(reihe, tag, d));
            }
        }

        // Spaltengrenzen: Griff ziehen = nur diese Spalte breiter/schmaler (die anderen bleiben),
        // Doppelklick = ganze Woche wieder aufs Fenster einpassen
        var leer = new ControlTemplate(typeof(Thumb));
        var fuell = new FrameworkElementFactory(typeof(Border));
        fuell.SetValue(Border.BackgroundProperty, Brushes.Transparent);
        leer.VisualTree = fuell;
        var roller = new ScrollViewer
        {
            Content = g, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        };
        // 1.545 (Wunsch 13.12.2026): beim Ziehen am Rand rollen wie im Plan. DragOver kommt auch bei stillstehender
        // Maus immer wieder, je näher am Rand, desto schneller. VBA-Vergleich: ActiveWindow.SmallScroll in einer Schleife.
        roller.AddHandler(UIElement.PreviewDragOverEvent, new DragEventHandler((_, e) =>
        {
            const double rand = 50;
            var pos = e.GetPosition(roller);
            double w = roller.ViewportWidth > 0 ? roller.ViewportWidth : roller.ActualWidth;
            double h = roller.ViewportHeight > 0 ? roller.ViewportHeight : roller.ActualHeight;
            double Tempo(double abstand) => abstand >= rand ? 0 : (rand - Math.Max(0, abstand)) * 0.6 + 4;
            if (pos.Y < rand) roller.ScrollToVerticalOffset(roller.VerticalOffset - Tempo(pos.Y));
            else if (pos.Y > h - rand) roller.ScrollToVerticalOffset(roller.VerticalOffset + Tempo(h - pos.Y));
            if (pos.X < rand + g.ColumnDefinitions[0].Width.Value && roller.HorizontalOffset > 0)
                roller.ScrollToHorizontalOffset(roller.HorizontalOffset - Tempo(pos.X - g.ColumnDefinitions[0].Width.Value));
            else if (pos.X > w - rand) roller.ScrollToHorizontalOffset(roller.HorizontalOffset + Tempo(w - pos.X));
        }), true);
        void Merken() => _sichtBreiten[sicht] = g.ColumnDefinitions.Select(c => c.Width.Value).ToArray();
        for (int c = 0; c < g.ColumnDefinitions.Count; c++)
        {
            var spalte = g.ColumnDefinitions[c];
            if (tabelle && c == 0) continue;
            double min = c == 0 ? 90 : minTag;
            var griff = new Thumb { Width = 6, Template = leer, Cursor = Cursors.SizeWE, HorizontalAlignment = HorizontalAlignment.Right,
                                    Margin = new Thickness(0, 0, -3, 0),
                                    ToolTip = "Ziehen: Spalte breiter oder schmaler (auch über den Bildschirm hinaus)\nDoppelklick: ganze Woche einpassen" };
            griff.DragDelta += (_, e) =>
            {
                spalte.Width = new GridLength(Math.Max(min, spalte.Width.Value + e.HorizontalChange));
                Merken();
            };
            griff.MouseDoubleClick += (_, e) => { e.Handled = true; SichtEinpassen(); };
            Grid.SetColumn(griff, c); Grid.SetRowSpan(griff, g.RowDefinitions.Count);
            Panel.SetZIndex(griff, 10);
            g.Children.Add(griff);
        }

        // Breiten: gemerkte (von Hand gezogen) oder passend zum Fenster
        void Einpassen()
        {
            double platz = roller.ViewportWidth > 0 ? roller.ViewportWidth : roller.ActualWidth;
            if (platz <= 0 || tage.Count == 0) return;
            double erste = g.ColumnDefinitions[0].Width.Value;
            int werktage = tage.Count(t => !Wochenende(t.Datum));
            double je = Math.Max(minTag, Math.Floor((platz - erste - 1) / (werktage > 0 ? werktage : tage.Count)));
            for (int i = 1; i < g.ColumnDefinitions.Count; i++) g.ColumnDefinitions[i].Width = new GridLength(je);
        }
        if (_sichtBreiten.TryGetValue(sicht, out var gemerkt) && gemerkt.Length == g.ColumnDefinitions.Count)
            for (int i = 0; i < gemerkt.Length; i++) g.ColumnDefinitions[i].Width = new GridLength(tabelle && i == 0 ? 0 : gemerkt[i]);
        else _sichtBreiten.Remove(sicht);
        _sichtEinpassen = Einpassen;
        roller.SizeChanged += (_, _) => { if (!_sichtBreiten.ContainsKey(sicht)) Einpassen(); };
        roller.ScrollChanged += (_, e) =>
        {
            // Bildlaufleiste kommt/geht: Platz hat sich geändert
            if (e.ViewportWidthChange != 0 && !_sichtBreiten.ContainsKey(sicht)) Einpassen();
            if (e.ViewportWidthChange != 0 || e.ViewportHeightChange != 0 || e.ExtentWidthChange != 0 || e.ExtentHeightChange != 0)
                MaskottchenSetzen();   // 1.157: Eckbild steht auf der Bildlaufleiste der Sicht
        };
        var stand = _sichtBildlauf;
        roller.Loaded += (_, _) =>
        {
            if (!_sichtBreiten.ContainsKey(sicht)) Einpassen();
            roller.ScrollToHorizontalOffset(stand.X);
            roller.ScrollToVerticalOffset(stand.Y);
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, MaskottchenSetzen);
        };
        _sichtRoller = roller;
        return roller;
    }

    /// <summary>1.152: Knopf "Woche einpassen": gezogene Breiten vergessen, alle Tage passen wieder aufs Fenster.</summary>
    private void SichtEinpassen()
    {
        if (_sicht != null) _sichtBreiten.Remove(_sicht);
        _sichtEinpassen?.Invoke();
        _sichtRoller?.ScrollToHorizontalOffset(0);
    }

    /// <summary>
    /// 1.546: Strg + Mausrad kippen in einer Sicht: alle Tagesspalten um 10 % je Raste breiter (rechts) bzw. schmaler (links).
    /// Die Breiten bleiben gemerkt wie nach dem Ziehen; „Woche einpassen“ stellt zurück. VBA-Vergleich: Columns.ColumnWidth * 1.1
    /// </summary>
    private void SichtStrecken(int weite)
    {
        if (_sicht == null || _sichtRoller?.Content is not Grid g || g.ColumnDefinitions.Count < 2) return;
        double faktor = Math.Pow(1.1, weite / 120.0);
        for (int i = 1; i < g.ColumnDefinitions.Count; i++)
            g.ColumnDefinitions[i].Width = new GridLength(Math.Clamp(g.ColumnDefinitions[i].Width.Value * faktor, 90, 2400));
        _sichtBreiten[_sicht] = g.ColumnDefinitions.Select(c => c.Width.Value).ToArray();
    }

    /// <summary>Doppelklick in einer Sicht: zurück zum normalen Plan, an diesen Tag.</summary>
    private void ZumTag(DateOnly tag)
    {
        _sicht = null;
        ModusGeaendert();
        ZeigeWoche(tag, zumTag: true);
    }

    /// <summary>Oben über jeder Sicht: Name, Hinweis, rechts der Knopf "Woche einpassen".</summary>
    private FrameworkElement MitTitel(string titel, string erklaerung, FrameworkElement inhalt, bool planbar)
    {
        var d = new DockPanel();
        var kopf = new DockPanel { Margin = new Thickness(8, 6, 8, 6) };
        var knopf = new Button { Content = "⇔ Woche einpassen", Padding = new Thickness(10, 4, 10, 4), VerticalAlignment = VerticalAlignment.Center,
                                 Margin = new Thickness(10, 0, 0, 0),
                                 ToolTip = "Alle Tage wieder genau aufs Fenster (nach dem Breiterziehen von Spalten)" };
        if (TryFindResource("DunklerKnopf") is Style stil) knopf.Style = stil;
        knopf.Click += (_, _) => SichtEinpassen();
        DockPanel.SetDock(knopf, Dock.Right);
        kopf.Children.Add(knopf);
        // 1.544 (Wunsch): wie im My-Planer zwischen Arbeitswoche (Mo–Fr) und ganzer Woche umschalten
        var woche = new Button { Content = _sichtArbeitswoche ? "Ganze Woche" : "Arbeitswoche", Padding = new Thickness(10, 4, 10, 4),
                                 VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 0, 0),
                                 ToolTip = "Umschalten: Arbeitswoche (Mo–Fr) oder ganze Woche (Mo–So)" };
        if (TryFindResource("DunklerKnopf") is Style stil2) woche.Style = stil2;
        woche.Click += (_, _) =>
        {
            _sichtArbeitswoche = !_sichtArbeitswoche;
            if (_sicht != null) _sichtBreiten.Remove(_sicht);   // Spalten neu aufs Fenster einpassen
            AnsichtSpeichern();
            SichtAktualisieren();
        };
        DockPanel.SetDock(woche, Dock.Right);
        kopf.Children.Add(woche);
        var links = new StackPanel();
        links.Children.Add(T(titel + " (beta)", 15, true));
        string wie = planbar && SichtPlanbar
            ? " Doppelklick auf einen Eintrag: bearbeiten, auf eine leere Stelle: neuer Eintrag. Eintrag ziehen: in ein anderes Team, an einen anderen Tag. Strg + Doppelklick, Rechtsklick oder Doppelklick auf den Tag oben: in den normalen Plan."
            : " Nur zum Ansehen. Doppelklick auf einen Tag: zurück in den normalen Plan.";
        var e = T(erklaerung + wie, 12);
        e.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
        e.TextWrapping = TextWrapping.Wrap;
        links.Children.Add(e);
        kopf.Children.Add(links);
        DockPanel.SetDock(kopf, Dock.Top);
        d.Children.Add(kopf);
        d.Children.Add(inhalt);
        return d;
    }

    // -----------------------------------------------------------------
    //  1.152 Planen in den Sichten: Bearbeiten, Neu, Ziehen
    // -----------------------------------------------------------------

    /// <summary>Ein Eintrag in der Sicht: Doppelklick = bearbeiten, mit gedrückter Maus wegziehen = verschieben.</summary>
    private void SichtEintrag(FrameworkElement element, PlanZeile p)
    {
        if (!SichtPlanbar || p.EinsatzId is not int id) return;
        element.Cursor = Cursors.Hand;
        Point? start = null;
        element.PreviewMouseLeftButtonDown += (_, e) =>
        {
            if (e.ClickCount == 2)
            {
                start = null;
                if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;   // 1.156: Strg + Doppelklick -> Zelle springt in den Plan
                e.Handled = true;
                Dispatcher.BeginInvoke(DispatcherPriority.Input, () => SichtBearbeiten(p));
                return;
            }
            start = e.GetPosition(element);
        };
        // 1.156: Rechtsklick auf einen Eintrag: bearbeiten oder in den normalen Plan springen
        var menue = new ContextMenu();
        var bearbeiten = new MenuItem { Header = "Bearbeiten …", InputGestureText = "Doppelklick", FontWeight = FontWeights.SemiBold };
        bearbeiten.Click += (_, _) => SichtBearbeiten(p);
        var zeigen = new MenuItem { Header = "Im normalen Plan zeigen", InputGestureText = "Strg + Doppelklick" };
        zeigen.Click += (_, _) => ZumTag(p.Datum);
        menue.Items.Add(bearbeiten);
        menue.Items.Add(SichtOrgMenue(p));   // 1.518
        menue.Items.Add(zeigen);
        element.ContextMenu = menue;
        element.PreviewMouseMove += (_, e) =>
        {
            if (start is not Point a) return;
            if (e.LeftButton != MouseButtonState.Pressed) { start = null; return; }
            var b = e.GetPosition(element);
            if (Math.Abs(b.X - a.X) < SystemParameters.MinimumHorizontalDragDistance
                && Math.Abs(b.Y - a.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            start = null;
            if (p.UrlaubsantragId != null)
            {
                Statuszeile.Text = "Urlaub lässt sich nicht verschieben (über „Urlaub“ ändern).";
                return;
            }
            var daten = new DataObject(ZiehFormat, new ZiehDaten(id, p.Version, p.Name, p.Datum, p.SerienterminId));
            DragDrop.DoDragDrop(element, daten, DragDropEffects.Move);
        };
    }

    /// <summary>Zelle nimmt gezogene Einträge an (grüner Rahmen, solange etwas darüber schwebt).</summary>
    private void Ablage(Border zelle, Action<object> ablegen)
    {
        zelle.AllowDrop = true;
        bool Passt(IDataObject d) => d.GetDataPresent(ZiehFormat) || d.GetDataPresent(FreiFormat);
        var dicke = zelle.BorderThickness;
        void Normal() { zelle.BorderThickness = dicke; zelle.SetResourceReference(Border.BorderBrushProperty, "ZellLinie"); }
        zelle.DragEnter += (_, e) =>
        {
            if (!Passt(e.Data)) return;
            zelle.BorderBrush = P("#2E8B57", "#2E8B57");
            zelle.BorderThickness = new Thickness(2);
        };
        zelle.DragOver += (_, e) =>
        {
            e.Effects = Passt(e.Data) ? DragDropEffects.Move : DragDropEffects.None;
            e.Handled = true;
        };
        zelle.DragLeave += (_, _) => Normal();
        zelle.Drop += (_, e) =>
        {
            Normal();
            object? d = e.Data.GetData(ZiehFormat) as ZiehDaten ?? (object?)(e.Data.GetData(FreiFormat) as FreiDaten);
            if (d == null) return;
            e.Handled = true;
            // erst nach dem Ziehen (DoDragDrop ist dann fertig), sonst baut NeuLaden die Sicht unter uns um
            Dispatcher.BeginInvoke(DispatcherPriority.Input, () => ablegen(d));
        };
    }

    /// <summary>Leere Personenzeile an einem Tag (für einen neuen Eintrag); notfalls eine Kopie der Person.</summary>
    private PlanZeile? PersonAm(int mitarbeiterId, DateOnly tag)
    {
        var frei = _alleZeilen.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == mitarbeiterId && z.EinsatzId == null
                                                   && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan);
        if (frei != null) return frei;
        var irgendeine = _alleZeilen.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == mitarbeiterId && z.Art is Zeilenart.Person or Zeilenart.NichtImPlan);
        return irgendeine == null ? null : irgendeine with { EinsatzId = null, Version = null, SerienterminId = null, UrlaubsantragId = null };
    }

    /// <summary>
    /// Fenster für einen Eintrag öffnen (bestehend oder neu) und speichern.
    /// 1.518 (Anwender 10.12.2026): dasselbe Terminfenster wie im My-Planer (HauptFenster.MyPlaner.cs, MyBearbeiten):
    /// Zeit mit von/bis, Nummer + Enter füllt wie im Plan (Nummer eines Plugins, 5 Ziffern, Teil einer Nummer, Plugins),
    /// Team oben, Anhänger/Geräte, Produkt/Auftragsordner, Zellsperre. Vorher ein eigenes, kleineres Fenster.
    /// Mehrere freie Personen: erst ein kleines Menü an der Maus, wer es sein soll.
    /// VBA-Vergleich: ein UserForm für alle Blätter statt je Blatt ein eigenes.
    /// </summary>
    private void SichtBearbeiten(PlanZeile? p, IList<PlanZeile>? freie = null, DateOnly? tag = null, string? vorgabeOrg = null, int? vorgabeAv = null)
    {
        if (!SichtPlanbar) return;
        if (p != null)
        {
            if (p.MitarbeiterId is int pid)
                MyBearbeiten(p.Datum, pid, p.EinsatzId, null, null, t => OhneAvMelden(t));
            return;
        }
        DateOnly datum = tag ?? _angezeigterMontag;
        var personen = (freie ?? new List<PlanZeile>()).Where(z => z.MitarbeiterId != null).ToList();
        if (personen.Count == 0) return;
        void Oeffnen(PlanZeile wer) =>
            MyBearbeiten(datum, wer.MitarbeiterId!.Value, null, null, null, t => OhneAvMelden(t), vorgabeOrg, vorgabeAv);
        if (personen.Count == 1) { Oeffnen(personen[0]); return; }
        var menue = new ContextMenu { Placement = PlacementMode.MousePoint };
        menue.Items.Add(new MenuItem { Header = $"Neuer Eintrag am {Datumshilfe.Anzeige(datum)} für …", IsEnabled = false });
        foreach (var wer in personen)
        {
            var punkt = new MenuItem { Header = wer.Name };
            punkt.Click += (_, _) => Oeffnen(wer);
            menue.Items.Add(punkt);
        }
        menue.IsOpen = true;
    }

    // -----------------------------------------------------------------
    //  1.518 Rechtsklick auf einen Mitarbeiter: Org zuweisen
    // -----------------------------------------------------------------
    //  Wunsch Anwender 10.12.2026 (Horizontal): Rechtsklick auf einen Mitarbeiter, Org wählen. "AV" macht ihn
    //  zum eigenen Team (eigene Zeile, andere lassen sich hineinziehen), eine Team-Org (z. B. Spezialteam) steckt ihn in
    //  diese Team-Zeile, "Abwesend" usw. wie im Plan. Hat er an dem Tag noch keinen Eintrag, wird einer angelegt.
    //  Urlaub/Krank nur mit Recht "urlaub" (die Liste _orgs ist schon danach gefiltert).
    //  VBA-Vergleich: Rechtsklickmenü mit den Werten der Gültigkeitsliste von Spalte "Org".

    /// <summary>Untermenü "Org" mit allen Orgs; die aktuelle hat einen Haken.</summary>
    private MenuItem SichtOrgMenue(PlanZeile p)
    {
        var menue = new MenuItem { Header = "Org" };
        string? jetzt = p.EinsatzId != null ? p.Org?.Split('\n')[0].Trim() : null;
        foreach (var org in _orgs)
        {
            var punkt = new MenuItem { Header = org.Text, IsCheckable = false,
                                       IsChecked = string.Equals(org.Text, jetzt, StringComparison.OrdinalIgnoreCase) };
            if (org.Erklaerung is { Length: > 0 } e) punkt.ToolTip = e;
            var wahl = org;
            punkt.Click += (_, _) => SichtOrgSetzen(p, wahl);
            menue.Items.Add(punkt);
        }
        if (p.EinsatzId != null && !string.IsNullOrWhiteSpace(jetzt))
        {
            menue.Items.Add(new Separator());
            var leer = new MenuItem { Header = "Org leeren" };
            leer.Click += (_, _) => SichtOrgSetzen(p, null);
            menue.Items.Add(leer);
        }
        return menue;
    }

    private void SichtOrgSetzen(PlanZeile p, Auswahlwert? org)
    {
        if (!SichtPlanbar || p.MitarbeiterId is not int person) return;
        if (p.UrlaubsantragId != null || p.UrlaubBeantragt)
        {
            Meldung.Show(this, "Urlaub bitte über „Urlaub“ bzw. im Abwesenheitsplaner ändern.", "Wochenplaner",
                         MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        var werte = new List<(string, object?)> { ("org_id", org?.Id) };
        // AV oder Team-Org: er gehört dann keinem anderen AV mehr (sonst stünde er zusätzlich in dessen Team)
        bool eigenesTeam = org != null && (org.Text.Equals("AV", StringComparison.OrdinalIgnoreCase)
                                           || _teamOrgs.Any(t => t.Equals(org.Text, StringComparison.OrdinalIgnoreCase)));
        if (eigenesTeam && p.AvMitarbeiterId != null) werte.Add(("av_mitarbeiter_id", null));
        var zeile = p.EinsatzId != null ? p : PersonAm(person, p.Datum);
        if (zeile == null) { Statuszeile.Text = $"{p.Name} steht am {Datumshilfe.Anzeige(p.Datum)} nicht im Plan."; return; }
        if (zeile.EinsatzId == null && org == null) return;
        Speichern(zeile, werte.ToArray(), $"{p.Name} ({Datumshilfe.Anzeige(p.Datum)}): Org {org?.Text ?? "leer"}");
        OhneAvMelden(p.Datum);
    }

    private int? OrgId(string kuerzel) =>
        _orgs.FirstOrDefault(o => o.Text.Equals(kuerzel, StringComparison.OrdinalIgnoreCase))?.Id;

    /// <summary>Nach Änderungen am Team: wer steht jetzt ohne AV da? (wie nach dem Ziehen im Plan)</summary>
    private void OhneAvMelden(params DateOnly[] tage)
    {
        var ohne = tage.Distinct().SelectMany(OhneAvAm).Distinct().ToList();
        if (ohne.Count > 0)
            Meldung.Show(this, "Mitarbeiter ohne AV:\n\n• " + string.Join("\n• ", ohne) +
                               "\n\nSie stehen orange da, bis sie ein Team (AV) bekommen.",
                         "Mitarbeiter ohne AV", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // -----------------------------------------------------------------
    //  1) Horizontal: Tage nebeneinander, Teams untereinander
    // -----------------------------------------------------------------
    private FrameworkElement HorizontalBauen()
    {
        var tage = SichtTage();
        var leute = SichtPersonen();
        // 1.153 (Wunsch): Standorte unten bei "Anzeigen" ausgeblendet? Die Mitarbeiter eines
        // eingeblendeten AV stehen trotzdem bei ihm (auch wenn sie von einem ausgeblendeten Standort sind).
        var alleLeute = _alleZeilen.Where(z => z.Art is Zeilenart.Person or Zeilenart.NichtImPlan && z.MitarbeiterId != null).ToList();
        // Ein "Team" = AV mit Eintrag + alle, die ihm an dem Tag zugeteilt sind.
        // Jede Zeile gehört einem AV (gleicher AV = gleiche Zeile über die Woche).
        var avs = leute.Where(z => z.IstAv && z.EinsatzId != null && !z.Abwesend && !ImTeam(z))
                       .GroupBy(z => z.MitarbeiterId!.Value)
                       .OrderByDescending(g => g.Select(x => x.Datum).Distinct().Count()).ThenBy(g => g.First().Name, StringComparer.CurrentCultureIgnoreCase)
                       .Select(g => (Id: g.Key, Name: g.First().Name)).ToList();
        var avIds = avs.Select(a => a.Id).ToHashSet();
        bool IstAvAm(int id, DateOnly tag) => leute.Any(p => p.Datum == tag && p.MitarbeiterId == id && p.IstAv && p.EinsatzId != null && !p.Abwesend);
        // 1.544 (Wunsch 13.12.2026): Zeilen heißen „Team 1“, „Team 2“ … statt nach dem AV. Je Tag rücken die Teams
        // nach oben zusammen (Team 1 = erster AV des Tages), so stehen alle Teams eines Tages in denselben Linien.
        // Reihenfolge wie bisher: wer mehr Tage AV ist, zuerst; so bleibt ein AV meist in derselben Zeile.
        // Eine Zeile mehr bleibt leer: dorthin zieht man ein Team oder eine freie Person (= neues Team).
        // VBA-Vergleich: statt je AV eine feste Zeile werden die Teams je Spalte von oben "aufgefüllt".
        var amTag = tage.ToDictionary(t => t.Datum, t => avs.Where(a => IstAvAm(a.Id, t.Datum)).Select(a => a.Id).ToList());
        // 1.545 (Anwender): nur so viele Teamzeilen, wie es in der Woche gibt (mindestens eine)
        int teams = Math.Max(1, amTag.Values.Select(l => l.Count).DefaultIfEmpty(0).Max());
        int? AvIm(int nr, DateOnly tag) => amTag.TryGetValue(tag, out var l) && nr >= 1 && nr <= l.Count ? l[nr - 1] : null;
        string AvName(int id) => avs.FirstOrDefault(a => a.Id == id).Name ?? "";
        var zeilen = new List<(string Art, int Id, string Name)>();
        // Je Team-Org eine Zeile (immer da, damit man hineinziehen kann); Name = Kürzel der Org
        foreach (var teamOrg in _teamOrgs) zeilen.Add(("aus", 0, teamOrg));
        for (int nr = 1; nr <= teams; nr++) zeilen.Add(("team", nr, "Team " + nr));
        zeilen.Add(("ohne", 0, "Ohne Team"));
        zeilen.Add(("frei", 0, "Noch frei"));   // 1.154: wer an dem Tag noch nichts hat (ziehen oder Doppelklick)
        zeilen.Add(("abwesend", 0, "Abwesend"));

        // 1.152 (Wunsch): eine Person steht je Zelle nur EINMAL da, auch mit mehreren Einträgen
        // (z. B. drei Team-Arbeiten mit der Bühne): Name und Fahrzeuge einmal, darunter je Eintrag Tätigkeit und Ort.
        bool tabelle = SichtAlsTabelle;
        FrameworkElement Person(List<PlanZeile> eintraege, string rolle, bool ohneAuftrag = false, string? auftragRechts = null, bool auftragJeEintrag = false)
        {
            var p = eintraege[0];
            var st = new StackPanel { Margin = new Thickness(0, 0, 0, 4) };
            var oben = new DockPanel { Background = Brushes.Transparent };
            var r = Leise(rolle, 10); r.Width = 24; r.TextWrapping = TextWrapping.NoWrap;
            DockPanel.SetDock(r, Dock.Left);
            oben.Children.Add(r);
            var fahrzeuge = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Right };
            foreach (var f in eintraege.Where(x => !string.IsNullOrWhiteSpace(x.Fahrzeug)).GroupBy(x => Kurz(x.Fahrzeug), StringComparer.OrdinalIgnoreCase))
            {
                var e = f.First();
                var s = Schild(f.Key, e.FahrzeugFarbe, f.Any(x => x.FahrzeugDoppelt) ? "#C00000" : e.FahrzeugSchrift);
                s.Margin = new Thickness(4, 1, 0, 1);
                FahrzeugKlick(s, e);
                fahrzeuge.Children.Add(s);
            }
            // 1.544: ohne Fahrzeug ein leises „＋ Fahrzeug“ zum Anklicken
            if (fahrzeuge.Children.Count == 0 && eintraege.FirstOrDefault(x => x.EinsatzId != null) is { } ohne && FahrzeugWaehlbar(ohne))
            {
                var plus = Leise("＋ Fahrzeug", 10);
                plus.Margin = new Thickness(4, 1, 0, 1);
                plus.Opacity = 0.7;
                FahrzeugKlick(plus, ohne);
                fahrzeuge.Children.Add(plus);
            }
            // 1.544 (Wunsch): Auftragsnummer des Teams gut sichtbar rechts in der Zeile der letzten Person
            if (!string.IsNullOrWhiteSpace(auftragRechts))
            {
                var nr = T(auftragRechts, 13, true);
                nr.Margin = new Thickness(8, 0, 0, 0);
                nr.VerticalAlignment = VerticalAlignment.Center;
                nr.ToolTip = "Auftragsnummer";
                fahrzeuge.Children.Add(nr);
            }
            DockPanel.SetDock(fahrzeuge, Dock.Right);
            oben.Children.Add(fahrzeuge);
            // 1.159: bei AV und Team-Org ist die ganze Team-Zeile unterstrichen (Gitter meZeile), dann nicht noch der Name
            bool teamMarkiert = (rolle == "AV" || ImTeam(p, rolle)) && MeMarkiert(p);
            oben.Children.Add(NameMitStrich(p, 12, rolle == "AV", ohneStrich: teamMarkiert));
            SichtEintrag(oben, eintraege.FirstOrDefault(x => x.EinsatzId != null) ?? p);
            st.Children.Add(oben);
            foreach (var e in eintraege)
            {
                var teil = new StackPanel { Margin = new Thickness(24, 0, 0, eintraege.Count > 1 ? 2 : 0), Background = Brushes.Transparent };
                if (Kurz(e.Taetigkeit) is { Length: > 0 } t)
                {
                    var tt = T(t, 11); tt.TextWrapping = TextWrapping.Wrap; tt.TextTrimming = TextTrimming.None;
                    teil.Children.Add(tt);
                }
                // 1.152: Ort in eigener Zeile (vorher hinter der Tätigkeit abgeschnitten), dazu der Auftrag
                string ort = string.Join(" · ", new[] { Kurz(e.Ort) is { Length: > 0 } o ? "📍 " + o : "", ohneAuftrag || auftragJeEintrag ? "" : e.Auftrag ?? "" }.Where(x => x.Trim() != ""));
                if (ort != "") teil.Children.Add(Leise(ort));
                // 1.545 (Anwender): mehrere Aufträge: die Nummer fett rechts unter Tätigkeit und Ort, dann der nächste Auftrag
                if (auftragJeEintrag && !string.IsNullOrWhiteSpace(e.Auftrag))
                {
                    var nr = T(e.Auftrag.Trim(), 13, true);
                    nr.HorizontalAlignment = HorizontalAlignment.Right;
                    nr.ToolTip = "Auftragsnummer";
                    teil.Children.Add(nr);
                }
                teil.ToolTip = string.Join("\n", new[] { e.Name, e.Org, e.Taetigkeit, e.Ort, e.Hinweis, e.Zeit, e.Auftrag, e.Fahrzeug }
                                                .Where(x => !string.IsNullOrWhiteSpace(x)));
                if (teil.Children.Count > 0)
                {
                    SichtEintrag(teil, e);
                    st.Children.Add(teil);
                }
            }
            return st;
        }
        // Einträge je Person (Reihenfolge wie im Plan)
        IEnumerable<List<PlanZeile>> JePerson(IEnumerable<PlanZeile> liste) =>
            liste.GroupBy(x => x.MitarbeiterId).Select(g => g.ToList());

        var inhalt = Gitter("Team", tage, zeilen,
            z => T(z.Name, 12, z.Art is "team" or "aus", null, z.Art is not ("team" or "aus")),
            (z, tag) =>
            {
                var am = leute.Where(p => p.Datum == tag.Datum).ToList();
                var st = new StackPanel();
                if (z.Art == "aus")
                {
                    var team = am.Where(p => ImTeam(p, z.Name) && !p.Abwesend).ToList();
                    if (team.Count == 0) return null;
                    if (tabelle)
                    {
                        foreach (var p in JePerson(team)) foreach (var zeile in TabellenPerson(p, z.Name)) st.Children.Add(zeile);
                        return TabellenAuffuellen(st, 1, z.Name);
                    }
                    foreach (var p in JePerson(team)) st.Children.Add(Person(p, z.Name));
                }
                else if (z.Art == "team")
                {
                    if (AvIm(z.Id, tag.Datum) is not int avId) return tabelle ? TabellenAuffuellen(st, 4) : null;
                    var av = am.Where(p => p.MitarbeiterId == avId && p.IstAv && p.EinsatzId != null && !p.Abwesend).ToList();
                    var mas = JePerson(alleLeute.Where(p => p.Datum == tag.Datum && p.AvMitarbeiterId == avId && p.MitarbeiterId != avId && p.EinsatzId != null && !p.Abwesend && !ImTeam(p))).ToList();
                    if (tabelle)
                    {
                        foreach (var zeile in TabellenPerson(av, "AV")) st.Children.Add(zeile);
                        foreach (var m in mas)
                            foreach (var zeile in TabellenPerson(m, "MA")) st.Children.Add(zeile);
                        return TabellenAuffuellen(st, 4);
                    }
                    // 1.544: Auftragsnummer(n) des Teams einmal rechts unten (bei der letzten Person), nicht mehr klein beim Ort
                    // 1.545: hat der AV mehrere Einträge, steht die Nummer unter jedem Eintrag (sonst sieht man nicht, welche wozu gehört)
                    bool jeEintrag = av.Count(x => !string.IsNullOrWhiteSpace(x.Auftrag)) > 1;
                    string auftrag = jeEintrag ? "" : string.Join(" · ", av.Concat(mas.SelectMany(m => m)).Select(x => x.Auftrag?.Trim())
                                                          .Where(x => !string.IsNullOrEmpty(x)).Distinct(StringComparer.OrdinalIgnoreCase));
                    st.Children.Add(Person(av, "AV", ohneAuftrag: !jeEintrag, auftragRechts: mas.Count == 0 ? auftrag : null, auftragJeEintrag: jeEintrag));
                    for (int i = 0; i < mas.Count; i++)
                        st.Children.Add(Person(mas[i], "MA", ohneAuftrag: true, auftragRechts: i == mas.Count - 1 ? auftrag : null));
                }
                else if (z.Art == "ohne")
                {
                    // eingetragen, aber kein AV und keinem AV zugeteilt (Sonderdienst, Kurs, Mitarbeit ohne Gruppe ...)
                    foreach (var p in JePerson(am.Where(p => p.EinsatzId != null && !p.Abwesend && !ImTeam(p) && !(p.IstAv && avIds.Contains(p.MitarbeiterId!.Value))
                                                     && !(p.AvMitarbeiterId is int a && IstAvAm(a, tag.Datum)))))
                    {
                        string rolle = p[0].Org is { Length: > 0 and <= 4 } o ? o : "";
                        if (tabelle) foreach (var zeile in TabellenPerson(p, rolle == "" ? (p[0].Org ?? "") : rolle)) st.Children.Add(zeile);
                        else st.Children.Add(Person(p, rolle));
                    }
                    if (tabelle) return TabellenAuffuellen(st, 1, "");
                }
                else if (z.Art == "frei")
                {
                    // 1.154: noch nichts eingeplant und nicht abwesend. Ziehen = in ein Team,
                    // Doppelklick = Eintrag anlegen (z. B. Org "AV": dann bekommt er eine eigene Team-Zeile)
                    var wp = new WrapPanel();
                    foreach (var p in am.Where(p => p.Art == Zeilenart.Person && !am.Any(x => x.MitarbeiterId == p.MitarbeiterId && (x.EinsatzId != null || x.Abwesend)))
                                        .GroupBy(p => p.MitarbeiterId).Select(g => g.First()))
                    {
                        var s = Schild(p.Name, p.ZeilenFarbe, p.NameSchrift);
                        s.ToolTip = "Noch nichts eingeplant.\nZiehen: in ein Team\nDoppelklick: Eintrag anlegen (z. B. Org „AV“ = eigenes Team)";
                        FreiePerson(s, p);
                        wp.Children.Add(s);
                    }
                    return wp;
                }
                else
                {
                    var wp = new WrapPanel();
                    foreach (var p in am.Where(p => p.Abwesend).GroupBy(p => p.MitarbeiterId).Select(g => g.First()))
                    {
                        var s = Schild(p.Name + (string.IsNullOrWhiteSpace(p.Org) ? "" : " (" + p.Org + ")"), "#E8E8E8", "#606060");
                        SichtEintrag(s, p);
                        wp.Children.Add(s);
                    }
                    return wp;
                }
                return st;
            }, 250,
            null,
            // 1.150: Hintergrund wie im Plan: Zeilenfarbe des AV (bzw. der Team-Org) an dem Tag
            // 1.154: Tag ohne Eintrag: Farbe des Teams aus der Woche (sonst sah der Tag leer und dunkel aus)
            (z, tag) => z.Art switch
            {
                "team" => AvIm(z.Id, tag.Datum) is int avFarbe
                          ? Farbumwandler.Pinsel(leute.FirstOrDefault(p => p.Datum == tag.Datum && p.MitarbeiterId == avFarbe && p.IstAv)?.ZeilenFarbe)
                          : null,
                "aus" => Farbumwandler.Pinsel((leute.FirstOrDefault(p => p.Datum == tag.Datum && ImTeam(p, z.Name)) ?? leute.FirstOrDefault(p => ImTeam(p, z.Name)))?.ZeilenFarbe),
                _ => null
            },
            // Doppelklick auf leere Stelle: neuer Eintrag für jemanden, der an dem Tag noch frei ist
            (z, tag) =>
            {
                if (z.Art == "abwesend") { ZumTag(tag.Datum); return; }
                int? avHier = z.Art == "team" ? AvIm(z.Id, tag.Datum) : null;
                var freie = _alleZeilen.Where(p => p.Datum == tag.Datum && p.Art == Zeilenart.Person && p.MitarbeiterId != null
                                                   && !_alleZeilen.Any(x => x.Datum == tag.Datum && x.MitarbeiterId == p.MitarbeiterId && (x.EinsatzId != null || x.Abwesend)))
                                       .GroupBy(p => p.MitarbeiterId).Select(g => g.First())
                                       .OrderBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
                if (freie.Count == 0) { Statuszeile.Text = $"Am {Datumshilfe.Anzeige(tag.Datum)} ist niemand mehr frei."; return; }
                // 1.544: leeres Team = neues Team (Org AV), sonst Mitarbeit beim AV dieses Teams
                SichtBearbeiten(null, freie, tag.Datum,
                                z.Art switch { "team" => avHier == null ? "AV" : "Mitarbeit", "aus" => z.Name, _ => null },
                                avHier);
            },
            // Ablegen: anderes Team (AV), Team-Org, ohne Team; an einem anderen Tag wird der Eintrag dorthin verschoben
            (z, tag, d) =>
            {
                if (z.Art != "team")
                {
                    if (d is ZiehDaten zd) HorizontalAblegen(z.Art, z.Id, z.Name, tag.Datum, zd, IstAvAm);
                    else if (d is FreiDaten fd) FreiAblegen(z.Art, z.Id, z.Name, tag.Datum, fd, IstAvAm);
                    return;
                }
                // 1.544: Teamzeile = „Team n“ an diesem Tag; leer = neues Team
                if (AvIm(z.Id, tag.Datum) is int avId)
                {
                    if (d is ZiehDaten zd) HorizontalAblegen("team", avId, AvName(avId), tag.Datum, zd, IstAvAm);
                    else if (d is FreiDaten fd) FreiAblegen("team", avId, AvName(avId), tag.Datum, fd, IstAvAm);
                }
                else if (d is FreiDaten fd) FreiAblegen("team", fd.MitarbeiterId, fd.Name, tag.Datum, fd, IstAvAm);   // freie Person wird AV
                else if (d is ZiehDaten zd) InLeeresTeam(zd, tag.Datum, IstAvAm);
            },
            // Me-Markierung: mein Team (ich bin der AV oder ihm zugeteilt) bzw. die Team-Org, die ich an dem Tag habe
            (z, tag) => _benutzer is { } ich && z.Art switch
            {
                "team" => AvIm(z.Id, tag.Datum) is int meinTeam && (meinTeam == ich.Id || MeinAv(tag.Datum, _alleZeilen) == meinTeam),
                "aus" => _alleZeilen.Any(p => p.Datum == tag.Datum && p.MitarbeiterId == ich.Id && ImTeam(p, z.Name)),
                _ => false
            });
        return MitTitel("Horizontal: Tage nebeneinander",
                        "Je Tag die Teams von oben nach unten (Team 1, Team 2 …): der AV und wer ihm zugeteilt ist, mit Tätigkeit, Ort, Fahrzeug und rechts unten der Auftragsnummer. " +
                        "Ganze Teams ziehen: den AV an einen anderen Tag ziehen. In die leere Teamzeile gezogen = neues Team. Klick aufs Fahrzeug: Fahrzeug wählen. " +
                        "Unten alle ohne Team, wer noch frei ist (ziehen oder Doppelklick) und wer abwesend ist.", inhalt, true);
    }

    /// <summary>Gezogener Eintrag landet in Horizontal in einem Team / einer Team-Org / ohne Team, evtl. an einem anderen Tag.</summary>
    private void HorizontalAblegen(string art, int avId, string avName, DateOnly tag, ZiehDaten d, Func<int, DateOnly, bool> istAvAm)
    {
        var quelle = _alleZeilen.FirstOrDefault(x => x.EinsatzId == d.EinsatzId);
        if (quelle == null || quelle.MitarbeiterId is not int person)
        {
            Statuszeile.Text = "Dieser Eintrag ist in dieser Woche nicht zu finden (bitte im Plan verschieben).";
            return;
        }
        if (art == "abwesend") { Statuszeile.Text = "Abwesend trägt man über die Org im Plan oder über „Urlaub“ ein."; return; }
        // Der AV selbst darf in seiner Zeile auf jeden Tag (1.154), andere nur dorthin, wo der AV an dem Tag AV ist
        if (art == "team" && avId != person && !istAvAm(avId, tag)) { Statuszeile.Text = $"{avName} ist am {Datumshilfe.Anzeige(tag)} nicht AV."; return; }
        if (art == "team" && avId == person && quelle.Datum == tag) return;   // AV auf sein eigenes Team: nichts zu tun

        bool andererTag = quelle.Datum != tag;
        // 1.154: Wird die (letzte) AV-Arbeit an einen anderen Tag gezogen, verlieren die Mitarbeiter ihren AV:
        // fragen, ob sie mitkommen
        var mitnehmen = new List<PlanZeile>();
        // 1.156 (Wunsch): auch fragen, wenn der AV an dem Tag noch weitere AV-Arbeiten hat
        bool nochAv = _alleZeilen.Any(x => x.Datum == quelle.Datum && x.MitarbeiterId == person && x.IstAv && x.EinsatzId != null && x.EinsatzId != quelle.EinsatzId);
        if (andererTag && quelle.IstAv && art == "team" && avId == person)
        {
            var mas = _alleZeilen.Where(x => x.Datum == quelle.Datum && x.AvMitarbeiterId == person && x.MitarbeiterId != person
                                             && x.EinsatzId != null && x.UrlaubsantragId == null).ToList();
            // 1.155 (Wunsch): Wer am Zieltag schon etwas hat (Mitarbeit bei einem anderen AV, selbst AV,
            // Team-Org, sonst ein Eintrag) oder abwesend ist, kann auf keinen Fall mit
            string? Belegt(PlanZeile m)
            {
                var dort = _alleZeilen.Where(x => x.Datum == tag && x.MitarbeiterId == m.MitarbeiterId && (x.EinsatzId != null || x.Abwesend)).ToList();
                if (dort.Count == 0) return null;
                var x = dort.First();
                if (x.Abwesend) return "abwesend";
                if (x.IstAv) return "selbst AV";
                if (ImTeam(x)) return x.Org!.Trim();
                if (x.AvMitarbeiterId is int a && _alleZeilen.FirstOrDefault(y => y.MitarbeiterId == a && y.Datum == tag) is { } av)
                    return "Mitarbeit bei " + av.Name;
                return "schon eingeplant" + (string.IsNullOrWhiteSpace(x.Org) ? "" : " (" + Kurz(x.Org) + ")");
            }
            var frei = mas.Where(m => Belegt(m) == null).ToList();
            var besetzt = mas.Where(m => Belegt(m) != null).GroupBy(m => m.MitarbeiterId).Select(g => g.First()).ToList();
            string zielTag = Datumshilfe.Anzeige(tag), altTag = Datumshilfe.Anzeige(quelle.Datum);
            string nichtMit = besetzt.Count == 0 ? "" :
                $"Können nicht mit (am {zielTag} schon belegt), bleiben am {altTag}{(nochAv ? " bei " + quelle.Name : " ohne AV")}:\n• " +
                string.Join("\n• ", besetzt.Select(m => $"{m.Name}: {Belegt(m)}")) + "\n\n";
            if (frei.Count > 0)
            {
                string namen = string.Join(", ", frei.Select(m => m.Name).Distinct());
                var antwort = Meldung.Show(this,
                    nichtMit +
                    $"Am {zielTag} frei: {namen}.\n\n" +
                    $"Mitnehmen: sie kommen mit auf den {zielTag} (bleiben bei {quelle.Name}).\n" +
                    (nochAv ? $"Am alten Tag lassen: sie bleiben am {altTag} bei {quelle.Name} (dort gibt es noch weitere AV-Arbeiten)."
                            : $"Am alten Tag lassen: sie bleiben am {altTag} und stehen dann ohne AV da."),
                    "Mitarbeiter mitnehmen?", MessageBoxButton.YesNoCancel, MessageBoxImage.Question, new[] { "Mitnehmen", "Am alten Tag lassen", "Abbrechen" });
                if (antwort == MessageBoxResult.Cancel) return;
                if (antwort == MessageBoxResult.Yes) mitnehmen = frei;
            }
            else if (besetzt.Count > 0 && !nochAv)
            {
                var antwort = Meldung.Show(this, nichtMit + $"Trotzdem {quelle.Name} auf den {zielTag} verschieben?",
                    "Mitarbeiter können nicht mit", MessageBoxButton.OKCancel, MessageBoxImage.Warning);
                if (antwort != MessageBoxResult.OK) return;
            }
        }
        if (andererTag)
        {
            var ziel = PersonAm(person, tag) ?? quelle with { Datum = tag, EinsatzId = null, Version = null };
            if (!EintragVerschieben(d, ziel, hinweise: false)) return;
            foreach (var m in mitnehmen)
            {
                var mz = PersonAm(m.MitarbeiterId!.Value, tag) ?? m with { Datum = tag, EinsatzId = null, Version = null };
                EintragVerschieben(new ZiehDaten(m.EinsatzId!.Value, null, m.Name, m.Datum, m.SerienterminId), mz, hinweise: false);
            }
        }

        var werte = new List<(string, object?)>();
        if (art == "team" && avId != person)
        {
            if (quelle.AvMitarbeiterId != avId) werte.Add(("av_mitarbeiter_id", avId));
            // Mitarbeiter wird zugeteilt: Org "Mitarbeit", wenn leer, AV oder Team-Org (ein AV wird so zum Mitarbeiter)
            if ((string.IsNullOrWhiteSpace(quelle.Org) || quelle.IstAv || ImTeam(quelle)) && OrgId("Mitarbeit") is int mitarbeit)
                werte.Add(("org_id", mitarbeit));
        }
        else if (art == "ohne")
        {
            if (quelle.AvMitarbeiterId != null) werte.Add(("av_mitarbeiter_id", null));
        }
        else if (art == "aus")
        {
            if (!ImTeam(quelle, avName) && OrgId(avName) is int teamOrg) werte.Add(("org_id", teamOrg));
            if (quelle.AvMitarbeiterId != null) werte.Add(("av_mitarbeiter_id", null));
        }
        if (werte.Count > 0)
        {
            string wohin = art switch { "team" => "Team " + avName, "aus" => avName, _ => "ohne Team" };
            // Nach dem Verschieben hat der Eintrag eine neue Version: dann nicht mehr prüfen
            var zeile = quelle with { Datum = tag, Version = andererTag ? null : quelle.Version };
            Speichern(zeile, werte.ToArray(), $"{quelle.Name} ({Datumshilfe.Anzeige(tag)}) → {wohin}");
        }
        OhneAvMelden(andererTag ? new[] { quelle.Datum, tag } : new[] { tag });
    }

    /// <summary>1.544: Darf man bei diesem Eintrag das Fahrzeug wählen? (wie im My-Planer)</summary>
    private bool FahrzeugWaehlbar(PlanZeile z) =>
        SichtPlanbar && z.EinsatzId != null && z.FremdeAbteilung == null && z.UrlaubsantragId == null && !z.UrlaubBeantragt;

    /// <summary>1.544 (Wunsch 13.12.2026): Klick aufs Fahrzeug (auch ein schon verplantes) öffnet die Fahrzeugauswahl wie im Plan.</summary>
    private void FahrzeugKlick(FrameworkElement element, PlanZeile z)
    {
        if (!FahrzeugWaehlbar(z)) return;
        element.Cursor = Cursors.Hand;
        element.ToolTip = (element.ToolTip is string t ? t + "\n" : "") + "Klick: Fahrzeug wählen";
        element.MouseLeftButtonUp += (_, e) =>
        {
            e.Handled = true;
            var menue = new ContextMenu { PlacementTarget = element, Placement = PlacementMode.Bottom };
            MenueGroesse(menue);
            FahrzeugPunkte(menue, z, _ => { });
            menue.IsOpen = true;
        };
    }

    /// <summary>
    /// 1.544: Eintrag in die leere Teamzeile gezogen = er bildet ein neues Team. Ein AV (mit Team) zieht an den Tag um
    /// (wie bisher in seiner eigenen Zeile, mit der Frage, ob die Mitarbeiter mitkommen); ein Mitarbeiter wird am selben
    /// Tag selbst AV (Org „AV“, ohne Zuteilung).
    /// </summary>
    private void InLeeresTeam(ZiehDaten d, DateOnly tag, Func<int, DateOnly, bool> istAvAm)
    {
        var quelle = _alleZeilen.FirstOrDefault(x => x.EinsatzId == d.EinsatzId);
        if (quelle?.MitarbeiterId is not int person) { Statuszeile.Text = "Dieser Eintrag ist in dieser Woche nicht zu finden (bitte im Plan verschieben)."; return; }
        if (quelle.IstAv) { HorizontalAblegen("team", person, quelle.Name, tag, d, istAvAm); return; }
        if (quelle.Datum != tag)
        {
            Statuszeile.Text = $"Bitte {quelle.Name} zuerst an den {Datumshilfe.Anzeige(tag)} ziehen, dann in die leere Teamzeile (wird dort AV).";
            return;
        }
        if (OrgId("AV") is not int avOrg) { Statuszeile.Text = "Die Org „AV“ fehlt in den Grunddaten."; return; }
        var werte = new List<(string, object?)> { ("org_id", avOrg) };
        if (quelle.AvMitarbeiterId != null) werte.Add(("av_mitarbeiter_id", null));
        Speichern(quelle, werte.ToArray(), $"{quelle.Name} ({Datumshilfe.Anzeige(tag)}) → neues Team (AV)");
        OhneAvMelden(tag);
    }

    /// <summary>1.154: freie Person (Zeile "Noch frei"): ziehen oder Doppelklick = Eintrag anlegen.</summary>
    private void FreiePerson(FrameworkElement element, PlanZeile p)
    {
        if (!SichtPlanbar || p.MitarbeiterId is not int id) return;
        element.Cursor = Cursors.Hand;
        // 1.518: Rechtsklick: Org zuweisen (z. B. AV = eigenes Team, Abwesend) oder Eintrag anlegen
        var menue = new ContextMenu();
        var anlegen = new MenuItem { Header = "Eintrag anlegen …", InputGestureText = "Doppelklick", FontWeight = FontWeights.SemiBold };
        anlegen.Click += (_, _) => SichtBearbeiten(null, new List<PlanZeile> { p }, p.Datum);
        menue.Items.Add(anlegen);
        menue.Items.Add(SichtOrgMenue(p));
        element.ContextMenu = menue;
        Point? start = null;
        element.PreviewMouseLeftButtonDown += (_, e) =>
        {
            if (e.ClickCount == 2)
            {
                e.Handled = true; start = null;
                Dispatcher.BeginInvoke(DispatcherPriority.Input, () => SichtBearbeiten(null, new List<PlanZeile> { p }, p.Datum));
                return;
            }
            start = e.GetPosition(element);
        };
        element.PreviewMouseMove += (_, e) =>
        {
            if (start is not Point a) return;
            if (e.LeftButton != MouseButtonState.Pressed) { start = null; return; }
            var b = e.GetPosition(element);
            if (Math.Abs(b.X - a.X) < SystemParameters.MinimumHorizontalDragDistance
                && Math.Abs(b.Y - a.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            start = null;
            DragDrop.DoDragDrop(element, new DataObject(FreiFormat, new FreiDaten(id, p.Datum, p.Name)), DragDropEffects.Move);
        };
    }

    /// <summary>1.154: freie Person in ein Team / eine Team-Org gezogen: neuer Eintrag (Mitarbeit + AV bzw. die Org).</summary>
    private void FreiAblegen(string art, int avId, string avName, DateOnly tag, FreiDaten f, Func<int, DateOnly, bool> istAvAm)
    {
        if (art is "frei" or "abwesend") return;
        if (PersonAm(f.MitarbeiterId, tag) is not { } zeile) { Statuszeile.Text = $"{f.Name} steht am {Datumshilfe.Anzeige(tag)} nicht im Plan."; return; }
        if (art == "ohne") { SichtBearbeiten(null, new List<PlanZeile> { zeile }, tag); return; }
        if (art == "team" && avId == f.MitarbeiterId) { SichtBearbeiten(null, new List<PlanZeile> { zeile }, tag, "AV"); return; }
        if (art == "team" && !istAvAm(avId, tag)) { Statuszeile.Text = $"{avName} ist am {Datumshilfe.Anzeige(tag)} nicht AV."; return; }
        var werte = new List<(string, object?)>();
        if (art == "team")
        {
            if (OrgId("Mitarbeit") is int mitarbeit) werte.Add(("org_id", mitarbeit));
            werte.Add(("av_mitarbeiter_id", avId));
        }
        else if (art == "aus" && OrgId(avName) is int teamOrg) werte.Add(("org_id", teamOrg));
        if (werte.Count == 0) return;
        Speichern(zeile, werte.ToArray(), $"{f.Name} ({Datumshilfe.Anzeige(tag)}) → {(art == "team" ? "Team " + avName : avName)}");
    }

    // -----------------------------------------------------------------
    //  2) Personen-Woche: wer macht die ganze Woche was
    // -----------------------------------------------------------------
    private FrameworkElement PersonenWocheBauen()
    {
        var tage = SichtTage();
        var leute = SichtPersonen();
        // Reihenfolge wie im Plan am ersten Tag, in dem die Person vorkommt
        var reihen = leute.GroupBy(p => p.MitarbeiterId!.Value)
                          .Select(g => (Id: g.Key, Erste: g.First()))
                          .ToList();
        var inhalt = Gitter("Mitarbeiter", tage, reihen,
            r => NameMitStrich(r.Erste, 12, false, ohneStrich: true),   // 1.162: Strich geht über die ganze Zeile (meZeile)
            (r, tag) =>
            {
                var es = leute.Where(p => p.Datum == tag.Datum && p.MitarbeiterId == r.Id && (p.EinsatzId != null || p.Abwesend)).ToList();
                if (es.Count == 0) return null;
                var st = new StackPanel();
                foreach (var p in es)
                {
                    // 1.152: jeder Eintrag ein eigenes Stück (bearbeiten/ziehen)
                    var stueck = new StackPanel { Background = Brushes.Transparent, Margin = new Thickness(0, 0, 0, es.Count > 1 ? 3 : 0) };
                    var zeile = new WrapPanel();
                    if (!string.IsNullOrWhiteSpace(p.Org)) zeile.Children.Add(Schild(p.Org!, p.OrgFarbe, p.OrgSchrift, p.IstAv));
                    if (!string.IsNullOrWhiteSpace(p.Fahrzeug)) zeile.Children.Add(Schild(Kurz(p.Fahrzeug), p.FahrzeugFarbe, p.FahrzeugDoppelt ? "#C00000" : p.FahrzeugSchrift));
                    stueck.Children.Add(zeile);
                    string text = Kurz(p.Taetigkeit);
                    if (p.AvMitarbeiterId is int av && av != p.MitarbeiterId &&
                        _alleZeilen.FirstOrDefault(x => x.MitarbeiterId == av && x.Datum == tag.Datum) is { } avZeile)
                        text = (text == "" ? "" : text + " · ") + "bei " + avZeile.Name;
                    if (text != "") { var t = T(text, 11); t.TextWrapping = TextWrapping.Wrap; stueck.Children.Add(t); }
                    if (Kurz(p.Ort) is { Length: > 0 } ort) stueck.Children.Add(Leise("📍 " + ort));   // 1.150: mit Ort
                    stueck.ToolTip = string.Join("\n", new[] { p.Org, p.Taetigkeit, p.Ort, p.Hinweis, p.Fahrzeug }.Where(x => !string.IsNullOrWhiteSpace(x)));
                    if (p.Abwesend) stueck.Opacity = 0.55;
                    SichtEintrag(stueck, p);
                    st.Children.Add(stueck);
                }
                return st;
            }, 175,
            r => Farbumwandler.Pinsel(r.Erste.ZeilenFarbe),
            null,
            // Doppelklick auf leere Stelle: neuer Eintrag für diese Person an diesem Tag
            (r, tag) =>
            {
                if (PersonAm(r.Id, tag.Datum) is not { } frei) { Statuszeile.Text = $"{r.Erste.Name} steht am {Datumshilfe.Anzeige(tag.Datum)} nicht im Plan."; return; }
                SichtBearbeiten(null, new List<PlanZeile> { frei }, tag.Datum);
            },
            // Ablegen: Eintrag zu dieser Person an diesem Tag
            (r, tag, o) =>
            {
                if (o is not ZiehDaten d) return;
                var quelle = _alleZeilen.FirstOrDefault(x => x.EinsatzId == d.EinsatzId);
                if (quelle != null && quelle.MitarbeiterId == r.Id && quelle.Datum == tag.Datum) return;
                var ziel = PersonAm(r.Id, tag.Datum) ?? r.Erste with { Datum = tag.Datum, EinsatzId = null, Version = null };
                EintragVerschieben(d, ziel);
            },
            // 1.162 (Wunsch): Me-Markierung über die ganze Woche: meine Zeile, und je Tag die meines AV
            (r, tag) => _benutzer is { } ich
                        && (r.Id == ich.Id || (MeinAv(tag.Datum, _alleZeilen) is int av && av != ich.Id && r.Id == av)));
        return MitTitel("Personen-Woche",
                        "Jede Person eine Zeile, die Tage als Spalten: Org, Fahrzeug, Tätigkeit, Ort und bei wem jemand mitarbeitet.", inhalt, true);
    }

    // -----------------------------------------------------------------
    //  3) Fahrzeug-Woche: wer fährt welches Fahrzeug an welchem Tag
    // -----------------------------------------------------------------
    private FrameworkElement FahrzeugWocheBauen()
    {
        var tage = SichtTage();
        var leute = SichtPersonen().Where(p => !string.IsNullOrWhiteSpace(p.Fahrzeug)).ToList();
        var fahrzeuge = leute.GroupBy(p => Kurz(p.Fahrzeug))
                             .Select(g => (Name: g.Key, Farbe: g.First().FahrzeugFarbe, Schrift: g.First().FahrzeugSchrift, Tage: g.Select(x => x.Datum).Distinct().Count()))
                             .OrderByDescending(f => f.Tage).ThenBy(f => f.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
        var inhalt = Gitter("Fahrzeug", tage, fahrzeuge,
            f =>
            {
                var st = new StackPanel();
                st.Children.Add(Schild(f.Name, f.Farbe, f.Schrift, true));
                st.Children.Add(Leise($"{f.Tage} von {tage.Count} Tagen", 10));
                return st;
            },
            (f, tag) =>
            {
                var es = leute.Where(p => p.Datum == tag.Datum && Kurz(p.Fahrzeug) == f.Name).ToList();
                if (es.Count == 0) return null;
                var st = new StackPanel();
                bool doppelt = es.Select(p => p.AvMitarbeiterId ?? p.MitarbeiterId).Distinct().Count() > 1 || es.Any(p => p.FahrzeugDoppelt);
                // 1.152: jede Person nur einmal
                foreach (var g in es.GroupBy(p => p.MitarbeiterId))
                {
                    var p = g.First();
                    var stueck = new StackPanel { Background = Brushes.Transparent };
                    stueck.Children.Add(T(p.Name + (p.IstAv ? " (AV)" : ""), 12, p.IstAv, doppelt ? P("#C00000", "#C00000") : null));
                    foreach (var t in g.Select(x => Kurz(x.Taetigkeit)).Where(x => x != "").Distinct()) stueck.Children.Add(Leise(t));
                    SichtEintrag(stueck, p);
                    st.Children.Add(stueck);
                }
                st.ToolTip = (doppelt ? "Doppelt belegt?\n" : "") + string.Join("\n", es.Select(p => p.Name + ": " + Kurz(p.Taetigkeit)));
                return st;
            }, 190);
        return MitTitel("Fahrzeug-Woche",
                        "Jedes Fahrzeug eine Zeile: wer es an welchem Tag hat. Rot = an dem Tag von mehreren Teams eingetragen.", inhalt, false);
    }
}
