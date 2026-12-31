// =====================================================================
//  MyPlaner.Planung.cs – Planungsansicht im My-Planer (1.296, Zeitstrahl seit 1.306)
// =====================================================================
//  Wunsch 04.12.2026: wie die Planungsansicht in Outlook.
//   * Links fest die Leute der Abteilung (Reihenfolge wie im Plan, nach
//     Plangruppe getrennt), oben die Tage und darunter die Stunden als
//     Zeitstrahl (gezeigte Stunden wie in Tag/Woche, ab Werk 6–17 Uhr).
//   * Jeder Termin ist ein Balken an seiner Uhrzeit, in der Farbe seiner
//     Org; ohne Uhrzeit geht er über den ganzen Tag. Überschneiden sich
//     Termine, liegen sie untereinander.
//   * Darunter je Fahrzeug ein dünner Streifen: wer hat es wann
//     (rot umrandet = doppelt belegt), grau = nicht verfügbar.
//   * Ziehen: Balken auf eine andere Zeit, einen anderen Tag und/oder
//     zu einer anderen Person; an den Enden länger/kürzer ziehen; auf
//     einen Fahrzeugstreifen am selben Tag = dieses Fahrzeug eintragen.
//     Doppelklick auf eine freie Stelle = neuer Termin für die Person zu
//     dieser Uhrzeit. Strg + Mausrad kippen / Pfeil links-rechts = breiter.
//  1.306: statt vieler Karten-Steuerelemente je Zelle nur noch ein
//  schlichter Balken je Termin auf einer Fläche je Person (viel flotter).
//  VBA-Vergleich: ein Gantt-Diagramm, das ein Makro aus dem Wochenblatt
//  zeichnet (Formen per .Left/.Width an die Uhrzeit gesetzt).
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class MyPlaner
{
    private const double NamenBreite = 150, BahnHoehe = 22, FahrzeugHoehe = 18, KopfHoehe = 44;

    /// <summary>Planungsansicht: Person der gewählten Zeile (neuer Termin, Enter). null = keine gewählt.</summary>
    private int? _planPerson;
    /// <summary>1.454: Zeile dieser Person nach dem Aufbau in die Mitte rollen (einmal, beim Wechsel aus der Liste).</summary>
    private int? _planZielPerson;

    /// <summary>Namen für den Hinweis beim Ziehen.</summary>
    private readonly Dictionary<int, string> _planNamen = new();
    private readonly Dictionary<int, string> _planFahrzeugNamen = new();

    // Aufbau der gezeigten Woche (für Mausposition -> Tag/Uhrzeit/Zeile)
    private DateOnly[] _planTage = Array.Empty<DateOnly>();
    private double _tagBreite, _stundeBreite;
    private Panel? _planKoerper;
    private readonly List<(double Oben, double Hoehe, int? Person, int? Fahrzeug)> _planZeilen = new();
    private double _planBreiteGebaut;

    /// <summary>Breite eines Tages, mit Strg + Mausrad kippen, Pfeil links/rechts oder an der Trennlinie gezogen (0 = ab Werk).</summary>
    private double _planTagBreite;
    private const double PlanTagMax = 8000;

    /// <summary>
    /// Gezeigte Stunden der Planungsansicht. Wie in Tag/Woche (ab Werk 6–17 Uhr), aber der Tag wächst von
    /// allein, wenn ein Termin früher anfängt oder später aufhört (Wunsch 04.12.2026).
    /// </summary>
    private int _planVon = 6, _planBis = 17;
    private int PlanStunden => Math.Max(1, _planBis - _planVon);

    /// <summary>Kopfzeile (Tage + Stunden) und die Tagesschilder darin (die Schrift wandert beim Scrollen mit).</summary>
    private Canvas? _planKopf;
    private readonly List<(TextBlock Text, int TagIndex)> _planTagSchilder = new();

    /// <summary>Angeklickter Termin (hervorgehoben; an seinen Enden länger/kürzer ziehen).</summary>
    private int? _planAuswahl;

    /// <summary>
    /// 1.483 (Wunsch 08.12.2026): Mit Strg markierte Termine (EinsatzIds). Strg + Klick auf einen Termin nimmt
    /// seine Gruppe mit (AV und alle ihm Zugeteilten, bzw. alle derselben Team-Org wie Spezialteam am Tag); Strg + Klick
    /// auf einen markierten nimmt nur diesen wieder heraus. Zieht man einen davon, wandern alle mit.
    /// </summary>
    private readonly HashSet<int> _planMehr = new();

    /// <summary>Ein laufendes Ziehen eines Balkens: 0 = verschieben, 1 = Anfang, 2 = Ende.</summary>
    private sealed class BalkenZug
    {
        public required PlanZeile Z;
        public required Border Balken;
        public Point Start;
        public int Modus;
        public double Greif;            // Stunden zwischen Balkenanfang und Mauspunkt
        public TimeSpan? Von, Bis;      // Uhrzeit vorher (null = ganzer Tag)
        public bool Laeuft;
    }
    private BalkenZug? _balkenZug;

    private double X(int tagIndex, TimeSpan zeit) =>
        tagIndex * _tagBreite + Math.Clamp((zeit.TotalHours - _planVon) * _stundeBreite, 0, _tagBreite);

    private void PlanungBauen(bool zuAnker)
    {
        // Wunsch 04.12.2026: seitlich endlos scrollen. Gebaut werden die Woche des Ankers und Wochen
        // davor und danach; kommt man beim Scrollen an einen Rand, rückt das Fenster eine Woche
        // weiter (PlanungRand). VBA-Vergleich: ein Blatt, das beim Scrollen hinten Spalten anhängt.
        // ---- Breite: Tagesbreite, mindestens 14 Punkte je Stunde ----
        double platz = Math.Max(300, ActualWidth - NamenBreite - 22);
        _planBreiteGebaut = ActualWidth;
        // Ab Werk wie in Outlook: ein Tag nimmt etwa drei Viertel des Fensters ein (Wunsch 04.12.2026)
        // Stunden: früheste/späteste Uhrzeit der Termine in den gebauten Wochen (mindestens 6–17 Uhr wie eingestellt)
        _planVon = _vonStunde; _planBis = _bisStunde;
        foreach (var m in PlanungWochen())
            if (_wochen.TryGetValue(m, out var w0))
                foreach (var z0 in w0)
                    if (z0.EinsatzId != null && !z0.IstOutlook && Zeitspanne(z0.Zeit) is { } sp0)
                    {
                        _planVon = Math.Min(_planVon, (int)Math.Floor(sp0.Von.TotalHours));
                        _planBis = Math.Max(_planBis, (int)Math.Ceiling(sp0.Bis.TotalHours));
                    }
        _planVon = Math.Clamp(_planVon, 0, 23);
        _planBis = Math.Clamp(_planBis, _planVon + 1, 24);
        // Die Breite je Stunde bleibt: wächst der Tag, wird er breiter (gemerkt wird die Breite für die eingestellten Stunden)
        // 1.330 (Anwender 05.12.2026): ab Werk 75 % bei großem Fenster bis 85 % bei kleinem (je kleiner, je mehr)
        double tagAnteil = 0.85 - 0.10 * Math.Clamp((platz - 600) / 1000.0, 0, 1);
        double grundBreite = Math.Clamp(_planTagBreite > 0 ? _planTagBreite : platz * tagAnteil, Stunden * 14.0, PlanTagMax);
        _stundeBreite = grundBreite / Stunden;
        _tagBreite = Math.Floor(_stundeBreite * PlanStunden);
        _stundeBreite = _tagBreite / PlanStunden;
        // So viele Wochen links und rechts, dass immer mehr als ein Bild voll da ist (sonst rückte es ständig weiter)
        _planRand = Math.Clamp((int)Math.Ceiling((ActualWidth + 1) / Math.Max(1, _tagBreite * TagSpalten.Length)), 1, 8);
        var montag = Datumshilfe.Montag(_anker);
        var wochen = PlanungWochen();
        var tage = _planTage = wochen.SelectMany(m => TagSpalten.Select(i => m.AddDays(i))).ToArray();
        Sicherstellen(wochen, vorne: true);
        int kw = ISOWeek.GetWeekOfYear(_anker.ToDateTime(TimeOnly.MinValue));
        PlanungTitel(_anker);
        _planNamen.Clear();
        _planFahrzeugNamen.Clear();
        _planZeilen.Clear();

        if (!_wochen.TryGetValue(montag, out _))
        {
            _flaeche.Children.Add(new TextBlock { Text = "Woche wird geladen …", Margin = new Thickness(16), FontSize = 14, Opacity = 0.8 });
            return;
        }
        // Wochen, die noch laden, sind erst leer und kommen beim Neuzeichnen dazu; die Woche des Ankers zuerst (Reihenfolge der Leute)
        var woche = wochen.OrderBy(m => m == montag ? 0 : 1).SelectMany(m => _wochen.TryGetValue(m, out var w) ? w : new List<PlanZeile>()).ToList();

        double breite = _tagBreite * tage.Length;

        // ---- Wer? Personen in der Reihenfolge des Plans ----
        var personen = new List<(int Id, string Name, string Gruppe, string? Farbe)>();
        var schonDa = new HashSet<int>();
        // Nur die Gruppen, die unten bei "Anzeigen" angehakt sind (wie im Plan)
        foreach (var z in _plan.MySichtbar(woche))
            if (z.MitarbeiterId is int id && z.Art == Zeilenart.Person && !z.NameFremd && !z.NurInGruppen && schonDa.Add(id))
                personen.Add((id, z.Name, z.Plangruppe, z.ZeilenFarbe));
        foreach (var p in personen) _planNamen[p.Id] = p.Name;
        if (_planPerson is int gewaehlt && !_planNamen.ContainsKey(gewaehlt)) _planPerson = null;

        var eintraege = woche.Where(z => z.EinsatzId != null && z.MitarbeiterId != null && !z.IstOutlook)
                             .GroupBy(z => z.EinsatzId).Select(g => g.First()).ToList();
        var jePerson = eintraege.GroupBy(z => z.MitarbeiterId!.Value).ToDictionary(g => g.Key, g => g.ToList());
        // Team je Tag und AV einmal vorab (nicht für jeden Balken die ganze Woche durchsuchen)
        var teams = eintraege.Where(z => z.AvMitarbeiterId != null)
                             .GroupBy(z => (z.Datum, z.AvMitarbeiterId!.Value))
                             .ToDictionary(g => g.Key, g => g.Select(z => (Id: z.MitarbeiterId!.Value, z.Name)).Distinct().ToList());

        // Welche Wochen sind nach dem Aufbau im Bild? Nach denen richtet sich die Zeilenhöhe.
        {
            // Gleiche Rechnung wie in PlanungRand (sonst würde beim Scrollen ständig neu gebaut)
            var linksTag = zuAnker ? tage.FirstOrDefault(t => t >= _anker, tage[0]) : _planLinks?.Tag ?? _anker;
            double anteil = zuAnker ? 0 : _planLinks?.Anteil ?? 0;
            int li = Math.Max(0, Array.IndexOf(tage, linksTag));
            double sicht = Math.Max(1, ActualWidth - NamenBreite - SystemParameters.VerticalScrollBarWidth);
            int bis = Math.Min(tage.Length - 1, (int)(((li + anteil) * _tagBreite + sicht - 1) / Math.Max(1, _tagBreite)));
            _planHoeheWochen = tage.Skip(li).Take(bis - li + 1).Select(Datumshilfe.Montag).ToHashSet();
            _planHoeheNeuGebaut = true;
        }

        // ---- Gerüst: links Namen (fest), oben Tage+Stunden (fest), rechts unten der Zeitstrahl ----
        var namen = new StackPanel { UseLayoutRounding = false };
        var koerper = new StackPanel { Width = breite, UseLayoutRounding = false };
        double oben = 0;

        void Ueberschrift(string text, string? farbe)
        {
            double h = 22;
            var n = new Border { Height = h, Background = farbe == null ? Abgeschwaecht(null, 0x55) : Deckend(farbe, "#E8E8E8"), Padding = new Thickness(6, 2, 4, 0),
                                 Child = new TextBlock { Text = text, FontWeight = FontWeights.SemiBold, FontSize = 12, TextTrimming = TextTrimming.CharacterEllipsis } };
            if (farbe != null) ((TextBlock)n.Child).Foreground = new SolidColorBrush(Color.FromRgb(0x1A, 0x1A, 0x1A));
            namen.Children.Add(n);
            koerper.Children.Add(new Border { Height = h, Background = Abgeschwaecht(farbe, 0x30) });
            oben += h;
        }

        bool mehrereGruppen = personen.Select(p => p.Gruppe).Distinct().Count() > 1;
        string? letzteGruppe = null;
        foreach (var (pid, name, gruppe, farbe) in personen)
        {
            if (mehrereGruppen && gruppe != letzteGruppe) Ueberschrift(string.IsNullOrWhiteSpace(gruppe) ? "Ohne Plangruppe" : gruppe, farbe);
            letzteGruppe = gruppe;
            var flaeche = new Canvas { Background = Brushes.Transparent, ClipToBounds = true };
            var bahnenJeWoche = BalkenLegen(flaeche, jePerson.TryGetValue(pid, out var liste) ? liste : new(), teams);
            // Höhe nach den Wochen im Bild (Wunsch 04.12.2026: springt nur beim Wechsel in eine andere Woche)
            int bahnen = bahnenJeWoche.Where(w => _planHoeheWochen.Contains(w.Key)).Select(w => w.Value).DefaultIfEmpty(1).Max();
            double h = Math.Max(1, bahnen) * BahnHoehe + 4;
            flaeche.Height = h;
            // Höhe fest wie beim Namen links: sonst rundet WPF beim Zoomen beide Seiten verschieden und die Zeilen verrutschen
            var zeile = new Border { Child = flaeche, BorderThickness = new Thickness(0, 0, 0, 1), Height = h + 1,
                                     Background = pid == _planPerson ? new SolidColorBrush(Color.FromArgb(0x30, 0x80, 0x80, 0x80)) : Brushes.Transparent };
            zeile.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
            int person = pid;
            flaeche.MouseLeftButtonDown += (_, e) => FreieStelleGeklickt(person, e.GetPosition(flaeche), e.ClickCount);
            koerper.Children.Add(zeile);
            var n = new Border
            {
                Height = h + 1, Background = Deckend(farbe, "#E8E8E8"), Padding = new Thickness(6, 3, 4, 0), BorderThickness = new Thickness(0, 0, 1, 1), ToolTip = name,
                Child = new TextBlock { Text = name, FontWeight = pid == _personId ? FontWeights.Bold : FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis,
                                        Foreground = new SolidColorBrush(Color.FromRgb(0x1A, 0x1A, 0x1A)) }
            };
            // Rechtsklick auf den Namen: Grunddaten der Person (wie im Plan)
            n.MouseRightButtonUp += (_, e) => { _plan.MyNameRechtsklick(person); e.Handled = true; };
            n.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
            namen.Children.Add(n);
            _planZeilen.Add((oben, h + 1, pid, null));
            oben += h + 1;
        }

        // ---- Fahrzeugstreifen ----
        var fahrzeuge = _plan.MyFahrzeuge();
        // 1.342 (Anwender 05.12.2026): Sind unten bei "Anzeigen" Orte weggehakt, auch deren Fahrzeuge
        // weglassen. Es bleibt ein Fahrzeug, wenn es zu einem Standort gehört, an dem eine angezeigte Person
        // ist, wenn es keinen Standort hat oder wenn eine angezeigte Person es in diesen Wochen fährt.
        // VBA-Vergleich: wie ein AutoFilter, der die Fahrzeugzeilen nach den sichtbaren Standorten mitfiltert.
        if (_plan.MyFilterAktiv)
        {
            var sichtbar = _plan.MySichtbar(woche).Where(z => z.MitarbeiterId != null).ToList();
            var standorte = sichtbar.Where(z => z.PersonStandortId != null).Select(z => z.PersonStandortId!.Value).ToHashSet();
            var gefahren = sichtbar.Where(z => !string.IsNullOrWhiteSpace(z.Fahrzeug))
                                   .Select(z => ErsteZeile(z.Fahrzeug).Trim().ToUpperInvariant()).ToHashSet();
            fahrzeuge = fahrzeuge.Where(f => f.StandortId is not int st || standorte.Contains(st)
                                          || gefahren.Contains(f.Text.Trim().ToUpperInvariant())).ToList();
        }
        if (fahrzeuge.Count > 0)
        {
            Ueberschrift("Fahrzeuge", null);
            var belegt = eintraege.Where(z => !string.IsNullOrWhiteSpace(z.Fahrzeug))
                                  .GroupBy(z => ErsteZeile(z.Fahrzeug).ToUpperInvariant()).ToDictionary(g => g.Key, g => g.ToList());
            foreach (var f in fahrzeuge)
            {
                _planFahrzeugNamen[f.Id] = f.Text;
                string farbe = eintraege.FirstOrDefault(z => ErsteZeile(z.Fahrzeug).Equals(f.Text, StringComparison.OrdinalIgnoreCase))?.FahrzeugFarbe
                               ?? f.Farbe ?? "#D6C1B5";
                var streifen = new Canvas { Height = FahrzeugHoehe, Background = Brushes.Transparent, ClipToBounds = true };
                FahrzeugLegen(streifen, f, farbe, belegt.TryGetValue(f.Text.Trim().ToUpperInvariant(), out var wer) ? wer : new());
                var zeile = new Border { Child = streifen, BorderThickness = new Thickness(0, 0, 0, 1), Height = FahrzeugHoehe + 1 };
                zeile.SetResourceReference(Border.BorderBrushProperty, "ZellLinie");
                koerper.Children.Add(zeile);
                int fid = f.Id;
                var fname = new Border
                {
                    Height = FahrzeugHoehe + 1, Background = Pinsel(farbe, "#D6C1B5"), Padding = new Thickness(5, 0, 4, 0), ToolTip = f.Info ?? f.Text,
                    BorderThickness = new Thickness(0, 0, 1, 1), BorderBrush = new SolidColorBrush(Color.FromArgb(60, 0, 0, 0)),
                    Child = new TextBlock { Text = f.Text, FontSize = 11, Foreground = Brushes.Black, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis }
                };
                // Rechtsklick auf das Fahrzeug: wie in der Fahrzeugliste
                fname.MouseRightButtonUp += (_, e) => { _plan.MyFahrzeugRechtsklick(fid); e.Handled = true; };
                namen.Children.Add(fname);
                _planZeilen.Add((oben, FahrzeugHoehe + 1, null, f.Id));
                oben += FahrzeugHoehe + 1;
            }
        }

        // Hintergrund: Sa/So/Feiertag, Stundenlinien, Tagesgrenzen, Arbeitszeit, heute
        var grund = new Canvas { Width = breite, Height = oben, IsHitTestVisible = false };
        for (int i = 0; i < tage.Length; i++)
        {
            double x0 = i * _tagBreite;
            if (TagGrund(tage[i]) is { } tg) grund.Children.Add(Rechteck(x0, 0, _tagBreite, oben, tg));
            if (tage[i] == Heute) grund.Children.Add(Rechteck(x0, 0, _tagBreite, oben, new SolidColorBrush(Color.FromArgb(0x22, 0x4F, 0xA3, 0xE0))));
            for (int h = _planVon; h < _planBis; h++)
            {
                double x = x0 + (h - _planVon) * _stundeBreite;
                if (h is < 7 or >= 17) grund.Children.Add(Rechteck(x, 0, _stundeBreite, oben, new SolidColorBrush(Color.FromArgb(22, 0, 0, 0))));
                var linie = new Rectangle { Width = h == _planVon ? 2 : 1, Height = oben, Opacity = h == _planVon ? 0.9 : 0.35 };
                linie.SetResourceReference(Shape.FillProperty, "ZellLinie");
                Canvas.SetLeft(linie, x);
                grund.Children.Add(linie);
            }
        }
        var koerperFlaeche = new Grid { Width = breite, HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Top };
        koerperFlaeche.Children.Add(grund);
        koerperFlaeche.Children.Add(koerper);
        _planKoerper = koerperFlaeche;

        // Kopf: Tage (Wochentagsfarbe) und darunter die Stunden
        var kopf = _planKopf = new Canvas { Width = breite, Height = KopfHoehe };
        _planTagSchilder.Clear();
        int schritt = _stundeBreite >= 24 ? 1 : _stundeBreite >= 12 ? 2 : 3;
        for (int i = 0; i < tage.Length; i++)
        {
            var tag = tage[i];
            var k = TagKopf(tag);
            bool wochenAnfang = i == 0 || Datumshilfe.Montag(tag) != Datumshilfe.Montag(tage[i - 1]);
            var zelle = new Border
            {
                Width = _tagBreite - 2, Height = 22, Background = Pinsel(k?.TagFarbe, "#808080"), Padding = new Thickness(6, 2, 6, 2), Cursor = Cursors.Hand,
                ToolTip = "Klick: diesen Tag in der Wochenansicht zeigen\nRechtsklick: Tagesbreite ab Werk",
                Child = new TextBlock
                {
                    Text = tag.ToString("dddd dd.MM.", De) + (wochenAnfang ? $"  · KW {ISOWeek.GetWeekOfYear(tag.ToDateTime(TimeOnly.MinValue))}" : "")
                           + (k?.Feiertag is { Length: > 0 } fe ? "  " + fe : ""),
                    Foreground = Pinsel(k?.TagSchrift, "#FFFFFF"), FontWeight = tag == Heute ? FontWeights.Bold : FontWeights.SemiBold,
                    TextTrimming = TextTrimming.CharacterEllipsis
                }
            };
            _planTagSchilder.Add(((TextBlock)zelle.Child, i));
            zelle.MouseLeftButtonDown += (_, e) => { _gewaehlt = tag; ArtSetzen(Art.Woche); e.Handled = true; };
            // 1.335 (Anwender 05.12.2026): Rechtsklick auf den Tag = Standardbreite der Tage wiederherstellen
            var menue = new ContextMenu();
            var abWerk = new MenuItem { Header = "Standardbreite der Tage wiederherstellen", InputGestureText = "Strg+0" };
            abWerk.Click += (_, _) => PlanTagBreiteAbWerk();
            menue.Items.Add(abWerk);
            _plan.TagMenueAnhaengen(menue, tag);   // 1.798: Punkte der Plugins für diesen Tag
            zelle.ContextMenu = menue;
            Canvas.SetLeft(zelle, i * _tagBreite + 1);
            kopf.Children.Add(zelle);
            for (int h = _planVon; h < _planBis; h += schritt)
            {
                var t = new TextBlock { Text = h.ToString(), FontSize = 11, Opacity = 0.85 };
                Canvas.SetLeft(t, i * _tagBreite + (h - _planVon) * _stundeBreite + 2);
                Canvas.SetTop(t, 25);
                kopf.Children.Add(t);
            }
        }

        // Trennlinie zwischen den Tagen packen und ziehen: alle Tage werden so breit (Wunsch 04.12.2026)
        for (int i = 0; i < tage.Length; i++)
        {
            var griff = new Border { Width = 8, Height = KopfHoehe, Background = Brushes.Transparent, Cursor = Cursors.SizeWE,
                                     ToolTip = "Ziehen: alle Tage breiter oder schmaler" };
            Canvas.SetLeft(griff, (i + 1) * _tagBreite - 4);
            int tagNr = i;
            bool zieht = false;
            griff.MouseLeftButtonDown += (_, e) => { zieht = true; griff.CaptureMouse(); e.Handled = true; };
            // Beim Ziehen wird nur die fertige Darstellung gestreckt (flüssig); neu gebaut wird erst beim Loslassen.
            // VBA-Vergleich: ScreenUpdating aus, erst am Ende einmal neu zeichnen.
            // GetPosition rechnet die Streckung schon heraus: mal der aktuellen Streckung = Punkt auf dem Bildschirm
            double faktorJetzt = 1;
            double Ziel(MouseEventArgs e) =>
                Math.Clamp(e.GetPosition(kopf).X * faktorJetzt / (tagNr + 1), PlanStunden * 14.0, PlanTagMax);
            void Strecken(double faktor)
            {
                faktorJetzt = faktor;
                var t = faktor == 1 ? Transform.Identity : new ScaleTransform(faktor, 1);
                kopf.RenderTransform = t;
                if (_planKoerper != null) _planKoerper.RenderTransform = t;
            }
            griff.MouseMove += (_, e) =>
            {
                if (!zieht) return;
                Strecken(Ziel(e) / _tagBreite);
            };
            griff.MouseLeftButtonUp += (_, e) =>
            {
                if (!zieht) return;
                double neu = Ziel(e);
                zieht = false;
                griff.ReleaseMouseCapture();
                Strecken(1);
                PlanTagBreiteSetzen(neu);
                e.Handled = true;
            };
            griff.LostMouseCapture += (_, _) => { if (zieht) { zieht = false; Strecken(1); } };
            kopf.Children.Add(griff);
        }

        // ---- Zusammensetzen ----
        var gitter = new Grid();
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(NamenBreite) });
        gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        gitter.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        var ecke = _planEcke = new TextBlock { Text = $"KW {kw}", FontSize = 11, Opacity = 0.75, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(6, 0, 0, 4) };
        gitter.Children.Add(ecke);
        var kopfRoller = new ScrollViewer { Content = kopf, HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden,
                                            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false };
        var kopfMitEcke = MitEcke(kopfRoller, out var leistenEcke);
        Grid.SetColumn(kopfMitEcke, 1);
        gitter.Children.Add(kopfMitEcke);
        var namenRoller = new ScrollViewer { Content = namen, VerticalScrollBarVisibility = ScrollBarVisibility.Hidden,
                                             HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false };
        Grid.SetRow(namenRoller, 1);
        gitter.Children.Add(namenRoller);
        _roller = new ScrollViewer { Content = koerperFlaeche, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                                     HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false,
                                     // 1.331: mit dem Finger in alle Richtungen schieben (wie Monat/3 Wochen hoch/runter)
                                     PanningMode = PanningMode.Both };
        Grid.SetRow(_roller, 1);
        Grid.SetColumn(_roller, 1);
        gitter.Children.Add(_roller);
        EckeAnbinden(leistenEcke, _roller);
        var roller = _roller;
        // 1.331: Was wir selbst an Kopf/Namen weitergeben, kommt dort als ScrollChanged zurück, oft ein Bild
        // später. Dieses "Echo" darf den Zeitstrahl nicht zurückziehen (sonst stand Mausrad-drücken hoch/runter
        // fast still). Deshalb merken, welchen Wert wir zuletzt gesetzt haben, und genau den nicht zurückgeben.
        double kopfGesetzt = double.NaN, namenGesetzt = double.NaN;
        roller.ScrollChanged += (_, e) =>
        {
            if (e.HorizontalChange != 0 || e.ViewportWidthChange != 0) { kopfGesetzt = e.HorizontalOffset; kopfRoller.ScrollToHorizontalOffset(e.HorizontalOffset); TagSchilderNachfuehren(e.HorizontalOffset); }
            if (e.VerticalChange != 0) { namenGesetzt = e.VerticalOffset; namenRoller.ScrollToVerticalOffset(e.VerticalOffset); }
        };
        // Rollt jemand (oder ein Maustreiber) direkt Kopf oder Namen, den Zeitstrahl mitnehmen
        kopfRoller.ScrollChanged += (_, e) =>
        {
            if (e.HorizontalChange == 0 || _mitteLaeuft || Math.Abs(e.HorizontalOffset - kopfGesetzt) < 0.5) return;
            if (Math.Abs(roller.HorizontalOffset - e.HorizontalOffset) > 0.5) roller.ScrollToHorizontalOffset(e.HorizontalOffset);
        };
        namenRoller.ScrollChanged += (_, e) =>
        {
            if (e.VerticalChange == 0 || _mitteLaeuft || Math.Abs(e.VerticalOffset - namenGesetzt) < 0.5) return;
            if (Math.Abs(roller.VerticalOffset - e.VerticalOffset) > 0.5) roller.ScrollToVerticalOffset(e.VerticalOffset);
        };
        // 1.369 (Meldung 05.12.2026, Bild "die Linien matchen nicht immer"): Der Zeitstrahl hat unten eine
        // waagrechte Bildlaufleiste, die Namensspalte nicht. Ganz unten durfte der Zeitstrahl deshalb um die
        // Höhe dieser Leiste weiter rollen als die Namen, und Namen und Zeilen standen versetzt. Jetzt bekommt
        // die Namensspalte unten genau so viel leeren Platz, wie die Leiste dem Zeitstrahl wegnimmt.
        // VBA-Vergleich: wie zwei Fenster mit "Synchroner Bildlauf", bei denen eines unten eine Zeile mehr hat.
        void NamenAusgleichen()
        {
            double fehlt = Math.Max(0, namenRoller.ViewportHeight - roller.ViewportHeight);
            if (Math.Abs(namen.Margin.Bottom - fehlt) > 0.5) namen.Margin = new Thickness(0, 0, 0, fehlt);
            if (Math.Abs(namenRoller.VerticalOffset - roller.VerticalOffset) > 0.5) namenRoller.ScrollToVerticalOffset(roller.VerticalOffset);
        }
        roller.ScrollChanged += (_, e) => { if (e.ViewportHeightChange != 0 || e.ExtentHeightChange != 0) NamenAusgleichen(); };
        namenRoller.SizeChanged += (_, _) => NamenAusgleichen();
        // Mausrad über den Namen: wie über dem Zeitstrahl
        namenRoller.PreviewMouseWheel += (_, e) => { roller.ScrollToVerticalOffset(roller.VerticalOffset - e.Delta / 3.0); e.Handled = true; };
        _flaeche.Children.Add(gitter);
        roller.ScrollChanged += (_, e) => { if (e.HorizontalChange != 0 || e.ExtentWidthChange != 0) PlanungRand(roller); };
        if (zuAnker)
        {
            // Start und "Heute": der Ankertag (heute) steht mit seinem Anfang links am Rand.
            // Gemerkt als "dieser Tag links": Lädt gleich danach eine Nachbarwoche und es wird neu
            // gezeichnet, gilt das Ziel weiter (sonst landete man in 1.309 doch wieder am Montag).
            var ziel = tage.FirstOrDefault(t => t >= _anker, tage[0]);
            double stunden = 0;   // Wunsch 04.12.2026: Tag ganz von Anfang an zeigen (Schild nicht unter den Namen)
            _planLinks = (ziel, stunden / PlanStunden);
        }
        if (_planLinks != null)
        {
            bool oben0 = zuAnker;
            // 1.368 (Meldung 05.12.2026): Den Tag links schon VOR dem ersten Zeichnen einstellen (fertig = false), nicht
            // erst bei "Loaded". Sonst stand die neue Fläche ein Bild lang ganz links, also in der Vorwoche (z. B. 31.08.
            // statt 07.09.), und sprang dann zurück – bei jeder nachgeladenen Woche wieder. _planLinks bleibt bis
            // "Loaded" stehen: ein Neuzeichnen dazwischen (der neue Bildlauf steht noch auf 0) nimmt dasselbe Ziel.
            void Hinrollen(bool fertig)
            {
                if (_planZielPerson is int zp && _roller != null
                    && _planZeilen.FirstOrDefault(z => z.Person == zp) is { Hoehe: > 0 } zeile)
                {
                    _roller.ScrollToVerticalOffset(Math.Max(0, zeile.Oben - (_roller.ViewportHeight - zeile.Hoehe) / 2));
                    if (fertig) _planZielPerson = null;
                }
                else if (oben0) _roller?.ScrollToVerticalOffset(0);
                if (_planLinks is (DateOnly lt, double la))
                {
                    int li = Array.IndexOf(_planTage, lt);
                    if (li >= 0) _roller?.ScrollToHorizontalOffset((li + la) * _tagBreite);
                    if (fertig) _planLinks = null;
                }
            }
            Hinrollen(fertig: false);
            NachAufbau(() => Hinrollen(fertig: true));
        }
        else NachAufbau(() => TagSchilderNachfuehren(_roller?.HorizontalOffset ?? 0));
        // 1.368: Da der Bildlauf jetzt schon vor dem ersten Zeichnen stimmt, kommt nach "Loaded" kein ScrollChanged
        // mehr. Rand und Zeilenhöhen deshalb einmal selbst prüfen (wie vorher nach dem Zurechtrücken).
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, () => { if (_roller == roller) PlanungRand(roller); });
        if (_planPerson == null) _gewaehlt = null;   // sonst legte Enter einen Termin bei der falschen Person an
    }

    /// <summary>
    /// Die Schrift eines Tagesschilds bleibt beim Scrollen links im Bild stehen, bis der Tag zu Ende ist
    /// (Wunsch 04.12.2026, wie die Monatsnamen in Outlook).
    /// </summary>
    private void TagSchilderNachfuehren(double links)
    {
        foreach (var (text, i) in _planTagSchilder)
        {
            double anfang = i * _tagBreite, ende = (i + 1) * _tagBreite;
            // ActualWidth wäre die ganze Schildbreite (Text füllt das Schild): die echte Textbreite messen
            text.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            double platz = Math.Max(0, ende - anfang - 16 - text.DesiredSize.Width);
            double rein = links > anfang && links < ende ? Math.Min(links - anfang, platz) : 0;
            if (Math.Abs(text.Margin.Left - rein) > 0.5) text.Margin = new Thickness(rein, 0, 0, 0);
        }
    }

    /// <summary>Die gebauten Wochen um den Anker.</summary>
    private List<DateOnly> PlanungWochen()
    {
        var m = Datumshilfe.Montag(_anker);
        return Enumerable.Range(-_planRand, 2 * _planRand + 1).Select(i => m.AddDays(7 * i)).ToList();
    }

    /// <summary>Wochen links und rechts der Ankerwoche (mindestens eine).</summary>
    private int _planRand = 1;

    /// <summary>Beim Weiterrücken: welcher Tag (und welcher Anteil davon) stand links im Bild.</summary>
    private (DateOnly Tag, double Anteil)? _planLinks;

    // 1.517 (Meldung Anwender 10.12.2026): Titel, KW in der Ecke links oben und die Woche des Hauptfensters
    // (KW oben in der Leiste, Datum, KW-Knöpfe unten) zeigten verschiedene Wochen: die Ecke blieb bei der Woche
    // vom Aufbau stehen, das Hauptfenster folgte dem seitlichen Rollen gar nicht. Jetzt folgt alles dem Tag,
    // der links im Bild steht; das Hauptfenster erst, wenn man kurz (0,6 s) ruhig steht.
    // VBA-Vergleich: Worksheet_SelectionChange setzt die KW-Zelle oben, Application.OnTime für den Rest.
    private TextBlock? _planEcke;
    private System.Windows.Threading.DispatcherTimer? _planWocheTimer;
    private DateOnly _planWocheZiel;

    private void PlanungTitel(DateOnly tag)
    {
        int kw = ISOWeek.GetWeekOfYear(tag.ToDateTime(TimeOnly.MinValue));
        _titel.Text = $"{tag.ToString("dddd dd.MM.yyyy", De)}  (KW {kw})";
        if (_planEcke != null) _planEcke.Text = $"KW {kw}";
        _planWocheZiel = tag;
        if (_planWocheTimer == null)
        {
            _planWocheTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(600) };
            _planWocheTimer.Tick += (_, _) =>
            {
                _planWocheTimer!.Stop();
                if (_art == Art.Planung && _zug == null && !_mitteLaeuft) _plan.MyZeigeWoche(_planWocheZiel);
            };
        }
        _planWocheTimer.Stop();
        _planWocheTimer.Start();
    }

    /// <summary>
    /// Beim seitlichen Scrollen: Titel nachführen und am Rand (weniger als ein Tag übrig) eine Woche
    /// weiterrücken. Der Tag links im Bild bleibt dabei stehen, man merkt das Umbauen kaum.
    /// </summary>
    /// <summary>Wochen (Montage), nach denen sich die Zeilenhöhen gerade richten.</summary>
    private HashSet<DateOnly> _planHoeheWochen = new();
    private bool _planHoeheNeuGebaut;

    private void PlanungRand(ScrollViewer roller)
    {
        if (_bautGerade || _tagBreite <= 0 || _planTage.Length == 0 || roller != _roller) return;
        // 1.517: Titel auch beim Ziehen eines Balkens nachführen (vorher blieb er dann stehen)
        double xTitel = _sanftAngemeldet && _sanftRoller == roller && !double.IsNaN(_zielX) ? _zielX : roller.HorizontalOffset;
        // Tag, der links den größeren Teil des Bildes hat (ist vom linken Tag weniger als die Hälfte übrig, schon der nächste)
        PlanungTitel(_planTage[Math.Clamp((int)(xTitel / _tagBreite + 0.5), 0, _planTage.Length - 1)]);
        if (_balkenZug != null) return;
        // 1.335: Gleitet es gerade (Pfeiltasten), zählt fürs Merken das Ziel, nicht die Zwischenstellung -
        // sonst blieb nach dem Neubau ein halber Tag unter der Namensspalte stehen
        double x = _sanftAngemeldet && _sanftRoller == roller && !double.IsNaN(_zielX) ? _zielX : roller.HorizontalOffset;
        double pos = x / _tagBreite;
        int i = Math.Clamp((int)pos, 0, _planTage.Length - 1);
        var links = _planTage[i];
        int richtung = roller.HorizontalOffset < _tagBreite * 0.5 ? -1
                     : roller.ExtentWidth > 0 && roller.HorizontalOffset + roller.ViewportWidth > roller.ExtentWidth - _tagBreite * 0.5 ? 1 : 0;
        if (richtung == 0)
        {
            // Andere Wochen im Bild als beim Aufbau? Dann Zeilenhöhen neu (der Tag links bleibt stehen)
            int bis = Math.Min(_planTage.Length - 1, (int)((roller.HorizontalOffset + roller.ViewportWidth - 1) / _tagBreite));
            var jetzt = _planTage.Skip(i).Take(bis - i + 1).Select(Datumshilfe.Montag).ToHashSet();
            if (jetzt.SetEquals(_planHoeheWochen)) return;
            // Erster Bildlauf nach dem Aufbau: nur übernehmen (Schätzung beim Bauen kann um einen Tag abweichen; sonst Endlosschleife)
            if (_planHoeheNeuGebaut) { _planHoeheNeuGebaut = false; _planHoeheWochen = jetzt; return; }
            _planLinks = (links, pos - i);
            double oben0 = roller.VerticalOffset;
            Zeigen(zuAnker: false);
            NachAufbau(() => _roller?.ScrollToVerticalOffset(oben0), sofort: true);   // 1.368: vor dem ersten Zeichnen
            return;
        }
        _planLinks = (links, pos - i);
        _anker = Datumshilfe.Montag(_anker).AddDays(7 * richtung);
        _gewaehlt = null;
        double oben = roller.VerticalOffset;
        Zeigen(zuAnker: false);
        NachAufbau(() => _roller?.ScrollToVerticalOffset(oben), sofort: true);   // 1.368
    }

    // ---- Flüssig zoomen und strecken (1.313) ------------------------------------------------
    // Neu bauen kostet bei mehreren Wochen spürbar Zeit. Darum beim Strecken (Strg + Mausrad kippen,
    // Pfeil links/rechts) erst nur das fertige Bild in die Breite ziehen und einmal neu bauen,
    // sobald 0,3 Sekunden nichts mehr kommt. VBA-Vergleich: Application.OnTime statt bei jedem Klick rechnen.
    private System.Windows.Threading.DispatcherTimer? _planBauTimer;
    private double _planStreckZiel;

    private void PlanungSpaeterBauen()
    {
        if (_planBauTimer == null)
        {
            _planBauTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
            _planBauTimer.Tick += (_, _) =>
            {
                _planBauTimer!.Stop();
                if (_art != Art.Planung) return;
                if (_planStreckZiel > 0)
                {
                    double ziel = _planStreckZiel;
                    _planStreckZiel = 0;
                    PlanVorschau(1);
                    PlanTagBreiteSetzen(ziel);
                }
                else Neuzeichnen();
            };
        }
        _planBauTimer.Stop();
        _planBauTimer.Start();
    }

    private void PlanungStrecken(double faktor)
    {
        double basis = _planStreckZiel > 0 ? _planStreckZiel : _tagBreite;
        _planStreckZiel = Math.Clamp(basis * faktor, PlanStunden * 14.0, PlanTagMax);
        PlanVorschau(_planStreckZiel / Math.Max(1, _tagBreite));
        PlanungSpaeterBauen();
    }

    /// <summary>Vorschau: Kopf und Zeitstrahl nur gestreckt zeichnen (1 = normal).</summary>
    private void PlanVorschau(double faktor)
    {
        // 1.329: um den linken Bildrand strecken (nicht um den Anfang der ganzen Fläche), sonst wanderte
        // das Bild erst weg und sprang nach dem Neuzeichnen zurück
        double links = _roller?.HorizontalOffset ?? 0;
        var t = Math.Abs(faktor - 1) < 0.001 ? Transform.Identity : new ScaleTransform(faktor, 1, links, 0);
        if (_planKopf != null) _planKopf.RenderTransform = t;
        if (_planKoerper != null) _planKoerper.RenderTransform = t;
    }

    /// <summary>Neue Tagesbreite setzen, merken und neu zeichnen; die Stelle im Bild bleibt (gleiche Uhrzeit links).</summary>
    private void PlanTagBreiteSetzen(double breite)
    {
        breite = Math.Floor(Math.Clamp(breite, PlanStunden * 14.0, PlanTagMax));
        if (Math.Abs(breite - _tagBreite) < 1) return;
        double? oben = _roller?.VerticalOffset;
        if (_roller != null && _tagBreite > 0 && _planTage.Length > 0)
        {
            double pos = _roller.HorizontalOffset / _tagBreite;   // in Tagen
            int i = Math.Clamp((int)pos, 0, _planTage.Length - 1);
            _planLinks = (_planTage[i], pos - i);                 // derselbe Tag bleibt links (PlanungBauen)
        }
        _planTagBreite = breite / PlanStunden * Stunden;   // gemerkt für die eingestellten Stunden
        Merken();
        Zeigen(zuAnker: false);
        NachAufbau(() => { if (oben is double o) _roller?.ScrollToVerticalOffset(o); }, sofort: true);   // 1.368
    }

    /// <summary>Tagesbreite zurück auf "ab Werk" (75-85 % des Fensters); der Tag links im Bild bleibt.</summary>
    private void PlanTagBreiteAbWerk()
    {
        SanftEnde();
        double? oben = _roller?.VerticalOffset;
        if (_roller != null && _tagBreite > 0 && _planTage.Length > 0)
        {
            int i = Math.Clamp((int)Math.Round(_roller.HorizontalOffset / _tagBreite), 0, _planTage.Length - 1);
            _planLinks = (_planTage[i], 0);   // am Tagesanfang ausrichten
        }
        _planTagBreite = 0;
        Merken();
        Zeigen(zuAnker: false);
        NachAufbau(() => { if (oben is double o) _roller?.ScrollToVerticalOffset(o); }, sofort: true);   // 1.368
    }

    private static Rectangle Rechteck(double x, double y, double b, double h, Brush farbe)
    {
        var r = new Rectangle { Width = Math.Max(0, b), Height = Math.Max(0, h), Fill = farbe };
        Canvas.SetLeft(r, x);
        Canvas.SetTop(r, y);
        return r;
    }

    /// <summary>Wo liegt ein Termin auf dem Zeitstrahl? (ohne Uhrzeit: der ganze Tag)</summary>
    private (double Links, double Rechts)? Lage(PlanZeile z)
    {
        int i = Array.IndexOf(_planTage, z.Datum);
        if (i < 0) return null;
        var sp = Zeitspanne(z.Zeit);
        if (sp == null) return (i * _tagBreite + 1, (i + 1) * _tagBreite - 1);
        double l = X(i, sp.Value.Von), r = X(i, sp.Value.Bis);
        if (r - l < 6) { r = Math.Min((i + 1) * _tagBreite, l + 6); l = r - 6; }   // außerhalb der Stunden: schmal am Rand
        return (l, r);
    }

    /// <summary>Balken einer Person auf ihre Fläche legen; überlappende untereinander. Ergebnis: Anzahl Bahnen je Woche (Montag).</summary>
    private Dictionary<DateOnly, int> BalkenLegen(Canvas flaeche, List<PlanZeile> liste, Dictionary<(DateOnly, int), List<(int Id, string Name)>> teams)
    {
        // Bahnen je Woche getrennt zählen: Überschneidungen einer Woche machen die anderen nicht höher
        var jeWoche = new Dictionary<DateOnly, int>();
        var bahnEnde = new List<double>();
        DateOnly? woche = null;
        foreach (var (z, lage) in liste.Select(z => (z, Lage(z))).Where(x => x.Item2 != null).OrderBy(x => x.Item2!.Value.Links))
        {
            var montag = Datumshilfe.Montag(z.Datum);
            if (montag != woche) { woche = montag; bahnEnde.Clear(); }
            var (l, r) = lage!.Value;
            int bahn = bahnEnde.FindIndex(ende => ende <= l + 0.5);
            if (bahn < 0) { bahn = bahnEnde.Count; bahnEnde.Add(r); } else bahnEnde[bahn] = r;
            var b = Balken(z, teams);
            b.Width = Math.Max(6, r - l - 1);
            // Fahrzeug nur, wenn der Balken breit genug ist (sonst bleibt der Platz für den Text)
            if (b.Child is DockPanel d && d.Children[0] is Border { Tag: "Fahrzeug" } fz)
            {
                fz.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                fz.Visibility = b.Width >= fz.DesiredSize.Width + 140 ? Visibility.Visible : Visibility.Collapsed;
            }
            b.Height = BahnHoehe - 2;
            Canvas.SetLeft(b, l);
            Canvas.SetTop(b, 2 + bahn * BahnHoehe);
            flaeche.Children.Add(b);
            jeWoche[montag] = bahnEnde.Count;
        }
        return jeWoche;
    }

    /// <summary>Ein Termin als schlichter Balken: Farbe der Org, eine Zeile Text, Details im Tooltip.</summary>
    private Border Balken(PlanZeile z, Dictionary<(DateOnly, int), List<(int Id, string Name)>> teams)
    {
        string org = ErsteZeile(z.Org);
        string text = org;
        int? av = z.IstAv ? z.MitarbeiterId : z.AvMitarbeiterId;
        if (av is int avId && teams.TryGetValue((z.Datum, avId), out var team))
        {
            var andere = team.Where(t => t.Id != z.MitarbeiterId && t.Id != avId).Select(t => t.Name).ToList();
            string? avName = z.IstAv ? null : team.FirstOrDefault(t => t.Id == avId).Name ?? (_planNamen.TryGetValue(avId, out var n) ? n : null);
            if (avName != null) text += " " + avName;
            if (andere.Count > 0) text += (avName != null ? " + " : " ") + string.Join(", ", andere);
        }
        string taetigkeit = ErsteZeile(z.Taetigkeit);
        if (taetigkeit.Length > 0) text += (text.Length > 0 ? " – " : "") + taetigkeit;
        if (!string.IsNullOrWhiteSpace(z.Ort)) text += ", " + ErsteZeile(z.Ort);
        var b = new Border
        {
            Background = Deckend(z.OrgFarbe, "#D9D9D9"), CornerRadius = new CornerRadius(3), Padding = new Thickness(4, 1, 3, 1),
            BorderThickness = new Thickness(1), BorderBrush = new SolidColorBrush(Color.FromArgb(90, 0, 0, 0)), ToolTip = Tipp(z),
            Cursor = Ziehbar(z) ? Cursors.SizeAll : Cursors.Hand,
            Child = new TextBlock { Text = text, FontSize = 11.5, Foreground = Lesbar(z.OrgSchrift, "#000000", Deckend(z.OrgFarbe, "#D9D9D9")), TextTrimming = TextTrimming.CharacterEllipsis,
                                    FontStyle = z.FremdeAbteilung != null ? FontStyles.Italic : FontStyles.Normal, IsHitTestVisible = false }
        };
        // Wunsch 04.12.2026: Ist genug Platz, steht rechts im Balken das Fahrzeug (in seiner Farbe, wie im Plan).
        // Ob es passt, entscheidet BalkenLegen, wenn die Breite feststeht.
        if (!string.IsNullOrWhiteSpace(z.Fahrzeug))
        {
            var fahrzeug = new Border
            {
                Background = Deckend(z.FahrzeugFarbe, "#D6C1B5"), CornerRadius = new CornerRadius(2), Padding = new Thickness(4, 0, 4, 0),
                Margin = new Thickness(6, 0, 0, 0), IsHitTestVisible = false, Tag = "Fahrzeug",
                Child = new TextBlock { Text = string.Join(", ", z.Fahrzeug.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)),
                                        FontSize = 10.5, Foreground = Lesbar(z.FahrzeugSchrift, "#000000", Deckend(z.FahrzeugFarbe, "#D6C1B5")), VerticalAlignment = VerticalAlignment.Center }
            };
            DockPanel.SetDock(fahrzeug, Dock.Right);
            var dock = new DockPanel { LastChildFill = true, IsHitTestVisible = false };
            var textTeil = b.Child;
            b.Child = null;
            dock.Children.Add(fahrzeug);
            dock.Children.Add(textTeil);
            b.Child = dock;
        }
        if (z.EinsatzId != null && z.EinsatzId == _planAuswahl) { BalkenHervorheben(b); _planAuswahlBalken = b; }
        else if (z.EinsatzId is int mehrId && _planMehr.Contains(mehrId)) BalkenHervorheben(b);
        KarteMerken(z, b);
        if (WirdGespeichert(z)) { b.Opacity = 0.55; b.Cursor = Cursors.Wait; b.ToolTip = "Wird gespeichert …"; }
        BalkenZiehbar(b, z);
        b.MouseRightButtonUp += (_, e) =>
        {
            var menue = _plan.MyKontextmenue(z, () => Bearbeiten(z.Datum, z.EinsatzId, null, null), t => WocheVeraltet(Datumshilfe.Montag(t)));
            menue.PlacementTarget = b;
            menue.IsOpen = true;
            e.Handled = true;
        };
        return b;
    }

    /// <summary>Fahrzeugstreifen: je Benutzung ein Balken an der Uhrzeit (rot umrandet = überschneidet sich), grau = nicht verfügbar.</summary>
    private void FahrzeugLegen(Canvas streifen, Auswahlwert f, string farbe, List<PlanZeile> wer)
    {
        for (int i = 0; i < _planTage.Length; i++)
        {
            var tag = _planTage[i];
            if (f.Ausfall?.Am(tag) == true)
            {
                var grau = new Border { Width = _tagBreite - 2, Height = FahrzeugHoehe - 2, Background = new SolidColorBrush(Color.FromArgb(0x90, 0x80, 0x80, 0x80)),
                                        ToolTip = $"{f.Text}: nicht verfügbar – {f.Ausfall!.Text}",
                                        Child = new TextBlock { Text = "nicht verfügbar", FontSize = 10, FontStyle = FontStyles.Italic, Margin = new Thickness(4, 0, 0, 0) } };
                Canvas.SetLeft(grau, i * _tagBreite + 1);
                Canvas.SetTop(grau, 1);
                streifen.Children.Add(grau);
            }
            var amTag = wer.Where(z => z.Datum == tag).Select(z => (z, Lage(z))).Where(x => x.Item2 != null).ToList();
            foreach (var (z, lage) in amTag)
            {
                var (l, r) = lage!.Value;
                bool doppelt = amTag.Any(x => x.z != z && x.z.MitarbeiterId != z.MitarbeiterId && x.Item2!.Value.Links < r && x.Item2.Value.Rechts > l);
                var b = new Border
                {
                    Width = Math.Max(6, r - l - 1), Height = FahrzeugHoehe - 2, Background = Deckend(farbe, "#D6C1B5"), CornerRadius = new CornerRadius(2),
                    BorderThickness = new Thickness(doppelt ? 2 : 0), BorderBrush = Brushes.Red, Padding = new Thickness(3, 0, 2, 0),
                    ToolTip = $"{f.Text}: {z.Name} ({ErsteZeile(z.Org)} {ErsteZeile(z.Taetigkeit)})" + (doppelt ? "\nDoppelt belegt!" : ""),
                    Child = new TextBlock { Text = z.Name, FontSize = 10, Foreground = doppelt ? Brushes.DarkRed : Brushes.Black,
                                            FontWeight = doppelt ? FontWeights.Bold : FontWeights.Normal, TextTrimming = TextTrimming.CharacterEllipsis }
                };
                // 1.461 (Anwender 06.12.2026): Klick auf eine Fahrzeug-Belegung öffnet den zugehörigen Termin.
                // Ein Klick auf eine leere Stelle im Streifen tut nichts.
                // VBA-Vergleich: wie ein Hyperlink in der Zelle, der zum Eintrag springt.
                b.Cursor = Cursors.Hand;
                var eintrag = z;
                bool gedrueckt = false;   // nur öffnen, wenn auch auf diesem Balken gedrückt wurde
                b.MouseLeftButtonDown += (_, e) => { gedrueckt = true; e.Handled = true; };
                b.MouseLeave += (_, _) => gedrueckt = false;
                b.MouseLeftButtonUp += (_, e) =>
                {
                    if (!gedrueckt) return;
                    gedrueckt = false;
                    e.Handled = true;
                    Bearbeiten(eintrag.Datum, eintrag.EinsatzId, null, null);
                };
                Canvas.SetLeft(b, l);
                Canvas.SetTop(b, 1);
                streifen.Children.Add(b);
            }
        }
    }

    // ---- Klicks und Ziehen ------------------------------------------------------

    /// <summary>Wo liegt der Punkt (im Zeitstrahl)? Tag, Uhrzeit in Stunden, Zeile.</summary>
    private (int TagIndex, double Stunde, (double Oben, double Hoehe, int? Person, int? Fahrzeug)? Zeile) PunktIm(Point p)
    {
        int i = Math.Clamp((int)(p.X / Math.Max(1, _tagBreite)), 0, Math.Max(0, _planTage.Length - 1));
        double stunde = _planVon + (p.X - i * _tagBreite) / Math.Max(1, _stundeBreite);
        foreach (var z in _planZeilen) if (p.Y >= z.Oben && p.Y < z.Oben + z.Hoehe) return (i, stunde, z);
        return (i, stunde, null);
    }

    private void FreieStelleGeklickt(int personId, Point inZeile, int klicks)
    {
        int i = Math.Clamp((int)(inZeile.X / Math.Max(1, _tagBreite)), 0, _planTage.Length - 1);
        var tag = _planTage[i];
        _planPerson = personId;
        _gewaehlt = tag;
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) MehrfachAufheben();   // 1.483
        FokusHolen();
        if (klicks != 2) return;
        double stunde = _planVon + (inZeile.X - i * _tagBreite) / Math.Max(1, _stundeBreite);
        var von = Runden(Math.Floor(stunde * 2) / 2);
        Bearbeiten(tag, null, null, $"{Zeittext.Format(von)} - {Zeittext.Format(von + TimeSpan.FromHours(1))}");
    }

    /// <summary>Schmaler als 3 × Rand: Balken nur verschieben, nicht länger/kürzer ziehen (Griffbreite selbst: Griff in MyPlaner.cs).</summary>
    private const double Rand = 7;

    /// <summary>Angeklickten Balken hervorheben (Rahmen in der Akzentfarbe), den vorigen zurücksetzen.</summary>
    private Border? _planAuswahlBalken;
    private void BalkenAuswaehlen(Border b, PlanZeile z)
    {
        if (_planAuswahlBalken != null && _planAuswahlBalken != b) BalkenNormal(_planAuswahlBalken);
        _planAuswahlBalken = b;
        _planAuswahl = z.EinsatzId;
        BalkenHervorheben(b);
    }
    private static void BalkenHervorheben(Border b)
    {
        b.BorderThickness = new Thickness(2);
        b.BorderBrush = Rahmenfarben.Pinsel("Akzent") ?? Brushes.DodgerBlue;
    }
    private static void BalkenNormal(Border b)
    {
        b.BorderThickness = new Thickness(1);
        b.BorderBrush = new SolidColorBrush(Color.FromArgb(90, 0, 0, 0));
    }

    private void BalkenZiehbar(Border b, PlanZeile z)
    {
        b.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            _planPerson = z.MitarbeiterId;
            if (e.ClickCount == 2) { _balkenZug = null; Bearbeiten(z.Datum, z.EinsatzId, null, null); return; }
            // 1.483: Strg + Klick markiert (mit Gruppe) bzw. nimmt heraus, gezogen wird dabei nicht
            if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) { MehrfachUmschalten(z); return; }
            if (z.EinsatzId is not int geklickt || !_planMehr.Contains(geklickt)) MehrfachAufheben();
            BalkenAuswaehlen(b, z);
            if (!Ziehbar(z) || _planKoerper == null) return;
            var sp = Zeitspanne(z.Zeit);
            double x = e.GetPosition(b).X;
            // An den Enden länger/kürzer ziehen, auch bei ganztägigen Terminen (die bekommen dann eine Uhrzeit)
            double griff = Griff(e, b.ActualWidth);   // 1.365: mit dem Finger breiter (MyPlaner.cs)
            int modus = b.ActualWidth < 3 * Rand ? 0 : x < griff ? 1 : x > b.ActualWidth - griff ? 2 : 0;
            var lage = Lage(z);
            double greif = lage == null ? 0 : (e.GetPosition(_planKoerper).X - lage.Value.Links) / Math.Max(1, _stundeBreite);
            _balkenZug = new BalkenZug { Z = z, Balken = b, Start = e.GetPosition(_wurzel), Modus = modus, Greif = greif, Von = sp?.Von, Bis = sp?.Bis };
            b.CaptureMouse();
        };
        b.MouseMove += (_, e) =>
        {
            if (_balkenZug == null || _balkenZug.Balken != b)
            {
                if (Ziehbar(z))
                {
                    double x = e.GetPosition(b).X, griff = Griff(e, b.ActualWidth);
                    b.Cursor = b.ActualWidth >= 3 * Rand && (x < griff || x > b.ActualWidth - griff) ? Cursors.SizeWE : Cursors.SizeAll;
                }
                return;
            }
            if (e.LeftButton != MouseButtonState.Pressed) return;
            if (!_balkenZug.Laeuft && (e.GetPosition(_wurzel) - _balkenZug.Start).Length < 5) return;
            _balkenZug.Laeuft = true;
            BalkenZugZeigen(_balkenZug, false);
            ZiehRollenStarten();   // 1.365: am Rand mitrollen (MyPlaner.cs)
        };
        b.MouseLeftButtonUp += (_, e) =>
        {
            if (_balkenZug is not { } zug || zug.Balken != b) return;
            // Erst merken und leeren, DANN loslassen: ReleaseMouseCapture ruft sofort LostMouseCapture
            // auf, das _balkenZug leert (Fehler in 1.306: Absturz beim Anklicken eines Termins)
            _balkenZug = null;
            b.ReleaseMouseCapture();
            GeistWeg();
            if (zug.Laeuft) BalkenZugZeigen(zug, true);
            e.Handled = true;
        };
        b.LostMouseCapture += (_, _) =>
        {
            if (_balkenZug?.Balken == b && Mouse.LeftButton != MouseButtonState.Pressed) { _balkenZug = null; GeistWeg(); }
        };
    }

    /// <summary>
    /// 1.434: Ziehen mit Esc abbrechen. Gespeichert wird erst beim Loslassen, bis dahin gibt es nur
    /// den Geist. Also: Geist weg, Maus freigeben, nichts speichern.
    /// VBA-Vergleich: wie Application.CutCopyMode = False – die Aktion verfällt einfach.
    /// </summary>
    private void BalkenZugAbbrechen()
    {
        var zug = _balkenZug;
        _balkenZug = null;          // erst leeren, dann loslassen (LostMouseCapture schaut darauf)
        zug?.Balken.ReleaseMouseCapture();
        GeistWeg();
    }

    /// <summary>Beim Ziehen das Ziel als Geist zeigen; ablegen = true: speichern (erst zeigen, dann speichern).</summary>
    private void BalkenZugZeigen(BalkenZug zug, bool ablegen)
    {
        if (_planKoerper == null) return;
        var z = zug.Z;
        var (i, stunde, zeile) = PunktIm(Mouse.GetPosition(_planKoerper));
        var tag = _planTage[i];
        TimeSpan viertel = TimeSpan.FromMinutes(15), anfang = TimeSpan.FromHours(_planVon), ende = TimeSpan.FromHours(_planBis);
        TimeSpan? von = zug.Von, bis = zug.Bis;
        int? person = z.MitarbeiterId;
        int? fahrzeug = null;
        if (zug.Modus == 0)
        {
            if (zeile is { Fahrzeug: int fz }) fahrzeug = fz;
            else if (zeile is { Person: int p }) person = p;
            if (von is TimeSpan v0 && bis is TimeSpan b0)
            {
                var dauer = b0 - v0;
                var neu = Runden(stunde - zug.Greif);
                if (neu < anfang) neu = anfang;
                if (neu + dauer > ende) neu = ende - dauer < anfang ? anfang : ende - dauer;
                von = neu; bis = neu + dauer;
            }
        }
        else
        {
            // Länge ziehen: gleicher Tag, gleiche Person. Die Uhrzeit zählt vom Anfang DIESES Tages aus, auch
            // wenn die Maus schon über dem Nachbartag ist: so geht es vor 6 und nach 17 Uhr (bis 0 bzw. 24 Uhr),
            // der Tag wächst danach von allein. Ganztägig: Start bei den gezeigten Stunden.
            tag = z.Datum;
            von ??= anfang;
            bis ??= ende;
            int eigen = Array.IndexOf(_planTage, z.Datum);
            double st = _planVon + (Mouse.GetPosition(_planKoerper).X - eigen * _tagBreite) / Math.Max(1, _stundeBreite);
            var t = Runden(Math.Clamp(st, 0, 24));
            if (zug.Modus == 1) von = t > bis.Value - viertel ? bis.Value - viertel : t;
            else bis = t < von.Value + viertel ? von.Value + viertel : t;
        }

        // 1.483: mehrere markiert: alle wandern mit, jeder bleibt bei seinem Mitarbeiter
        if (zug.Modus == 0 && z.EinsatzId is int gezogen && _planMehr.Contains(gezogen) && _planMehr.Count > 1)
        {
            MehrereZiehen(zug, tag, von, person, fahrzeug, zeile, ablegen);
            return;
        }

        // Geist: Rechteck an der Zielstelle
        int ti = Array.IndexOf(_planTage, tag);
        double l = von is TimeSpan gv ? X(ti, gv) : ti * _tagBreite;
        double r = bis is TimeSpan gb ? X(ti, gb) : (ti + 1) * _tagBreite;
        var zz = zeile ?? _planZeilen.FirstOrDefault(x => x.Person == person);
        string text = fahrzeug is int f2
            ? (tag != z.Datum ? "Fahrzeug nur am selben Tag" : "Fahrzeug: " + (_planFahrzeugNamen.TryGetValue(f2, out var fn) ? fn : ""))
            : tag.ToString("ddd dd.MM.", De) + (von is TimeSpan a && bis is TimeSpan c ? $"  {Zeittext.Format(a)} - {Zeittext.Format(c)}" : "")
              + (person is int pp && pp != z.MitarbeiterId && _planNamen.TryGetValue(pp, out var pn) ? "  → " + pn : "");
        var ecke = _planKoerper.TranslatePoint(new Point(l, zz.Oben), _ueber);
        if (!ablegen)
        {
            GeistZeigen(new Rect(ecke.X, ecke.Y, Math.Max(30, r - l), Math.Max(22, Math.Min(zz.Hoehe, 40))), text);
            return;
        }

        // Ablegen
        if (fahrzeug is int fahrzeugId)
        {
            if (tag != z.Datum) { Neuzeichnen(); return; }
            string name = _planFahrzeugNamen.TryGetValue(fahrzeugId, out var n) ? n : "";
            ErstZeigenDannSpeichern(z, z with { Fahrzeug = name, FahrzeugSchrift = null }, () => _plan.MyFahrzeugSetzen(z, fahrzeugId));
            return;
        }
        bool zeitAendern = von != zug.Von || bis != zug.Bis;
        // 1.484 (Meldung 08.12.2026): Länge ziehen bei mehreren markierten: alle bekommen dieselbe Änderung
        if (zug.Modus != 0 && zeitAendern && von is TimeSpan gVon && bis is TimeSpan gBis
            && z.EinsatzId is int laengeId && _planMehr.Contains(laengeId) && _planMehr.Count > 1)
        {
            MehrereLaengeAendern(zug, gVon, gBis);
            return;
        }
        string? neueZeit = zeitAendern && von is TimeSpan nv && bis is TimeSpan nb ? Zeittext.Ersetzen(z.Zeit, nv, nb) : z.Zeit;
        int ziel = person ?? _personId;
        if (tag == z.Datum && ziel == z.MitarbeiterId && !zeitAendern) { Neuzeichnen(); return; }
        _planPerson = ziel;
        ErstZeigenDannSpeichern(z, z with { Datum = tag, MitarbeiterId = ziel, Zeit = neueZeit },
                                () => _plan.MyVerschieben(z, tag, ziel, neueZeit, zeitAendern));
    }

    /// <summary>Plangruppenfarbe leicht durchscheinend (für Namen und Überschriften), sonst ein Hauch Grau.</summary>
    private static Brush Abgeschwaecht(string? hex, byte alpha)
    {
        if (!string.IsNullOrWhiteSpace(hex) && Farbumwandler.Pinsel(hex) is SolidColorBrush b) return new SolidColorBrush(Color.FromArgb(alpha, b.Color.R, b.Color.G, b.Color.B));
        return new SolidColorBrush(Color.FromArgb(0x22, 0x80, 0x80, 0x80));
    }

    // ---- 1.483: mehrere Termine markieren und zusammen verschieben ---------------------------
    //  VBA-Vergleich: Zellen mit Strg anklicken (Mehrfachauswahl) und dann alle zusammen verschieben.

    /// <summary>Alle geladenen Termine (aus allen Wochen) mit dieser EinsatzId.</summary>
    /// <summary>1.494: Die gewählten Termine (markierte, sonst der angeklickte), z. B. zum Löschen mit Entf.</summary>
    private List<PlanZeile> PlanGewaehlte()
    {
        var ids = _planMehr.Count > 0 ? _planMehr.ToList() : _planAuswahl is int id ? new List<int> { id } : new List<int>();
        return ids.Select(TerminMitId).Where(x => x != null).Select(x => x!).ToList();
    }

    private PlanZeile? TerminMitId(int id) =>
        _wochen.Values.SelectMany(w => w).FirstOrDefault(x => x.EinsatzId == id && !x.IstOutlook);

    /// <summary>Die Gruppe eines Termins am selben Tag: AV mit seinen Zugeteilten, Team-Org (z. B. Spezialteam), sonst nur er.</summary>
    private List<PlanZeile> TerminGruppe(PlanZeile z)
    {
        var gruppe = new List<PlanZeile> { z };
        if (!_wochen.TryGetValue(Datumshilfe.Montag(z.Datum), out var w)) return gruppe;
        var tag = w.Where(x => x.Datum == z.Datum && x.EinsatzId != null && !x.IstOutlook).ToList();
        int? av = z.IstAv ? z.MitarbeiterId : z.AvMitarbeiterId;
        if (av is int avId)
            gruppe.AddRange(tag.Where(x => (x.IstAv && x.MitarbeiterId == avId) || x.AvMitarbeiterId == avId
                                           || (z.IstAv && x.MitarbeiterId == z.MitarbeiterId && x.IstAv)));
        if (z.IstTeamOrg && !string.IsNullOrWhiteSpace(z.Org))
            gruppe.AddRange(tag.Where(x => x.IstTeamOrg && string.Equals(x.Org?.Trim(), z.Org.Trim(), StringComparison.OrdinalIgnoreCase)));
        return gruppe.Where(Ziehbar).GroupBy(x => x.EinsatzId).Select(g => g.First()).ToList();
    }

    private void MehrfachUmschalten(PlanZeile z)
    {
        if (z.EinsatzId is not int id || !Ziehbar(z)) return;
        // Der vorher normal angeklickte Termin gehört mit dazu
        if (_planMehr.Count == 0 && _planAuswahl is int vorher && vorher != id) _planMehr.Add(vorher);
        if (_planMehr.Contains(id)) _planMehr.Remove(id);
        else foreach (var x in TerminGruppe(z)) _planMehr.Add(x.EinsatzId!.Value);
        _planAuswahl = null;
        _planAuswahlBalken = null;
        Neuzeichnen();
    }

    private void MehrfachAufheben()
    {
        if (_planMehr.Count == 0) return;
        foreach (var id in _planMehr)
            if (_kartenJeEintrag.TryGetValue(id, out var balken)) foreach (var b in balken) BalkenNormal(b);
        _planMehr.Clear();
    }

    /// <summary>Geist bzw. Ablegen, wenn mehrere markiert sind und einer davon gezogen wird.</summary>
    private void MehrereZiehen(BalkenZug zug, DateOnly tag, TimeSpan? von, int? person, int? fahrzeug,
                               (double Oben, double Hoehe, int? Person, int? Fahrzeug)? zeile, bool ablegen)
    {
        var z = zug.Z;
        int tage = tag.DayNumber - z.Datum.DayNumber;
        var verschiebung = von is TimeSpan nv && zug.Von is TimeSpan av ? nv - av : TimeSpan.Zero;
        bool gleichePerson = fahrzeug == null && (person ?? z.MitarbeiterId) == z.MitarbeiterId;
        var alle = _planMehr.Select(TerminMitId).Where(x => x != null).Select(x => x!).ToList();
        var zz = zeile ?? _planZeilen.FirstOrDefault(x => x.Person == z.MitarbeiterId);
        int ti = Array.IndexOf(_planTage, tag);
        var lage = Lage(z);
        double breite = lage == null ? _tagBreite : lage.Value.Rechts - lage.Value.Links;
        double l = ti * _tagBreite + (lage == null ? 0 : lage.Value.Links - Array.IndexOf(_planTage, z.Datum) * _tagBreite) + verschiebung.TotalHours * _stundeBreite;
        if (!ablegen)
        {
            string text = gleichePerson
                ? $"{alle.Count} Termine  " + (tage == 0 ? "" : $"{(tage > 0 ? "+" : "")}{tage} Tag{(Math.Abs(tage) == 1 ? "" : "e")}  ")
                  + (verschiebung == TimeSpan.Zero ? "" : $"{(verschiebung > TimeSpan.Zero ? "+" : "−")}{Zeittext.Format(verschiebung.Duration())} h")
                : "Mehrere: nur beim selben Mitarbeiter ablegen";
            var ecke = _planKoerper!.TranslatePoint(new Point(l, zz.Oben), _ueber);
            GeistZeigen(new Rect(ecke.X, ecke.Y, Math.Max(30, breite), Math.Max(22, Math.Min(zz.Hoehe, 40))), text);
            return;
        }
        if (!gleichePerson || (tage == 0 && verschiebung == TimeSpan.Zero)) { Neuzeichnen(); return; }

        var auftrag = new List<(PlanZeile Z, DateOnly Tag, string? NeueZeit, bool ZeitAendern)>();
        var paare = new List<(PlanZeile Alt, PlanZeile Neu)>();
        foreach (var x in alle)
        {
            var neuTag = x.Datum.AddDays(tage);
            string? neueZeit = x.Zeit;
            bool zeitAendern = false;
            if (verschiebung != TimeSpan.Zero && Zeitspanne(x.Zeit) is { } sp)
            {
                // Uhrzeit um dasselbe Stück schieben, aber im Tag lassen (0 bis 24 Uhr), Dauer bleibt
                var dauer = sp.Bis - sp.Von;
                var neuVon = sp.Von + verschiebung;
                if (neuVon < TimeSpan.Zero) neuVon = TimeSpan.Zero;
                if (neuVon + dauer > TimeSpan.FromHours(24)) neuVon = TimeSpan.FromHours(24) - dauer;
                neueZeit = Zeittext.Ersetzen(x.Zeit, neuVon, neuVon + dauer);
                zeitAendern = neueZeit != x.Zeit;
            }
            if (neuTag == x.Datum && !zeitAendern) continue;
            auftrag.Add((x, neuTag, neueZeit, zeitAendern));
            paare.Add((x, x with { Datum = neuTag, Zeit = neueZeit }));
        }
        if (auftrag.Count == 0) { Neuzeichnen(); return; }
        ErstZeigenDannSpeichernViele(paare, () => _plan.MyVerschiebenViele(auftrag));
    }

    /// <summary>
    /// 1.484/1.486: Anfang oder Ende eines markierten Termins gezogen: alle markierten bekommen GENAU diesen
    /// Anfang (bzw. dieses Ende), auch wenn sie vorher verschiedene Zeiten hatten (Wunsch 08.12.2026: alle
    /// sollen auf dieselbe Endzeit kommen). Das andere Ende bleibt, mindestens 15 Minuten bleiben.
    /// Termine ohne Uhrzeit bekommen die ganze neue Zeit des gezogenen.
    /// </summary>
    private void MehrereLaengeAendern(BalkenZug zug, TimeSpan neuVon, TimeSpan neuBis)
    {
        var viertel = TimeSpan.FromMinutes(15);
        var auftrag = new List<(PlanZeile Z, DateOnly Tag, string? NeueZeit, bool ZeitAendern)>();
        var paare = new List<(PlanZeile Alt, PlanZeile Neu)>();
        foreach (var x in _planMehr.Select(TerminMitId).Where(x => x != null).Select(x => x!))
        {
            TimeSpan v = neuVon, b = neuBis;
            if (Zeitspanne(x.Zeit) is { } sp)
            {
                if (zug.Modus == 1) { b = sp.Bis; if (v > b - viertel) v = b - viertel; }
                else { v = sp.Von; if (b < v + viertel) b = v + viertel; }
            }
            string? neueZeit = Zeittext.Ersetzen(x.Zeit, v, b);
            if (neueZeit == x.Zeit) continue;
            auftrag.Add((x, x.Datum, neueZeit, true));
            paare.Add((x, x with { Zeit = neueZeit }));
        }
        if (auftrag.Count == 0) { Neuzeichnen(); return; }
        ErstZeigenDannSpeichernViele(paare, () => _plan.MyVerschiebenViele(auftrag));
    }
}
