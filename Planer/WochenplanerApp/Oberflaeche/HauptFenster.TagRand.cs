// =====================================================================
//  HauptFenster.TagRand.cs – Wochentag und Datum senkrecht am Rand (1.89)
// =====================================================================
//  Wunsch (29.11.2026, Design "Old Robert"): Im alten Excel steht in
//  Spalte A "Sonntag, 29. November 2026" groß und senkrecht über den
//  ganzen Tag. Die Zeilen eines Tages sind wegen Zeilenumbrüchen
//  verschieden hoch, deshalb NICHT in Zellen, sondern ein eigenes
//  Element, das über der Tabelle zwischen Anfang und Ende des Tages
//  "schwebt" (Ebene TagRandEbene im HauptFenster.xaml).
//
//  So geht's: Nach jedem Scrollen (und nach dem Laden) werden die gerade
//  sichtbaren Tabellenzeilen durchgegangen. Je Tag merken wir die
//  Oberkante der ersten und die Unterkante der letzten Zeile. Dort hinein
//  kommt ein Kästchen in der Farbe des Wochentags mit dem gedrehten Text,
//  mittig über den GANZEN Tag (1.92, wie im Excel: der Text rollt mit und
//  bleibt nicht stehen). Zeilen außerhalb des Bildschirms baut WPF nicht
//  auf; ihre Höhe wird mit der mittleren Zeilenhöhe geschätzt.
//  VBA-Vergleich: wie eine Form (Shape), die man im Worksheet_Scroll
//  immer neben den passenden Zeilenblock schiebt.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private bool _tagRandGeplant;
    private DataGridRowsPresenter? _zeilenFlaeche;

    /// <summary>Neu zeichnen, sobald WPF mit dem Anordnen fertig ist (mehrere Aufrufe = einmal zeichnen).</summary>
    private void TagRandPlanen()
    {
        if (_tagRandGeplant) return;
        _tagRandGeplant = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => { _tagRandGeplant = false; TagRandZeichnen(); });
    }

    private void TagRandZeichnen()
    {
        TagBlockZeichnen();
        TagRandEbene.Children.Clear();
        MusterFlaecheSetzen();
        if (Wirksam?.TagSenkrecht != true || _schmal)
        {
            TagRandEbene.Visibility = Visibility.Collapsed;
            return;
        }
        TagRandEbene.Visibility = Visibility.Visible;

        // Tageskopf "Sonntag, 29. November 2026" mittig über den Spalten wie die verbundene Zelle B:P im
        // Excel (1.188): links frei bis hinter den Farbstreifen, bis zum Ende der letzten Spalte
        // (ohne Füllspalte). Vorher mittig im sichtbaren Bereich, das saß ein Stück zu weit links.
        double streifen = SpalteRand.Visibility == Visibility.Visible ? SpalteRand.ActualWidth : 0;
        double spalten = Plan.Columns.Where(s => s != SpalteFueller && s != SpalteRand && s != SpalteRandRechts && s.Visibility == Visibility.Visible)
                                     .Sum(s => s.ActualWidth);
        double sicht = Math.Max(200, streifen + spalten);
        if (Resources["TagKopfSichtBreite"] is not double alt || Math.Abs(alt - sicht) >= 1)
            Resources["TagKopfSichtBreite"] = sicht;
        if (Resources["TagKopfEinzug"] is not Thickness einzug || Math.Abs(einzug.Left - streifen) >= 1)
            Resources["TagKopfEinzug"] = new Thickness(streifen, 0, 0, 0);

        _zeilenFlaeche ??= SucheKind<DataGridRowsPresenter>(Plan);
        if (_zeilenFlaeche == null) return;

        // Sichtbarer Bereich der Zeilen: unter den Spaltenköpfen bis über die waagrechte Bildlaufleiste
        double oben = Spaltenkopfhoehe();
        _waagrechteLeiste ??= SucheLeiste(Plan, Orientation.Horizontal);
        double unten = Plan.ActualHeight - (_waagrechteLeiste is { IsVisible: true } l ? l.ActualHeight : 0);
        double breite = SpalteRand.ActualWidth;
        if (breite < 8 || unten <= oben) return;

        // Nur im Zeilenbereich zeichnen (nicht über Spaltenköpfe und Bildlaufleiste)
        TagRandEbene.Clip = new RectangleGeometry(new Rect(0, oben, TagRandEbene.ActualWidth, unten - oben));

        // Je Tag: erster und letzter Index in der Liste (auch Zeilen außerhalb des Bildschirms)
        var bereich = new Dictionary<DateOnly, (int Von, int Bis)>();
        for (int i = 0; i < Plan.Items.Count; i++)
            if (Plan.Items[i] is PlanZeile p && p.Art != Zeilenart.Tageskopf)
                bereich[p.Datum] = bereich.TryGetValue(p.Datum, out var b) ? (b.Von, i) : (i, i);

        // Je Tag: aufgebaute Zeilen mit Oberkante/Unterkante und Index
        var tage = new Dictionary<DateOnly, (double Oben, double Unten, int ErsterIdx, int LetzterIdx, PlanZeile Zeile)>();
        double summe = 0; int anzahl = 0;
        foreach (var zeile in _zeilenFlaeche.Children.OfType<DataGridRow>())
        {
            if (!zeile.IsVisible || zeile.Item is not PlanZeile z) continue;
            summe += zeile.ActualHeight; anzahl++;
            if (z.Art == Zeilenart.Tageskopf) continue;
            int idx = Plan.ItemContainerGenerator.IndexFromContainer(zeile);
            double y = zeile.TranslatePoint(new Point(0, 0), TagRandEbene).Y;
            double y2 = y + zeile.ActualHeight;
            tage[z.Datum] = tage.TryGetValue(z.Datum, out var t)
                ? (Math.Min(t.Oben, y), Math.Max(t.Unten, y2), Math.Min(t.ErsterIdx, idx), Math.Max(t.LetzterIdx, idx), t.Zeile)
                : (y, y2, idx, idx, z);
        }
        double mittel = anzahl > 0 ? summe / anzahl : 22;

        double links = Plan.TranslatePoint(new Point(0, 0), TagRandEbene).X;

        foreach (var (datum, (o, u, erster, letzter, z)) in tage)
        {
            // Ganzer Tag: fehlende Zeilen oberhalb/unterhalb mit mittlerer Höhe schätzen
            double von = o, bis = u;
            if (bereich.TryGetValue(datum, out var g) && erster >= 0)
            {
                von -= Math.Max(0, erster - g.Von) * mittel;
                bis += Math.Max(0, g.Bis - letzter) * mittel;
            }
            if (bis - von < 4) continue;
            var text = new TextBlock
            {
                Text = z.TagLang, FontWeight = FontWeights.Bold, FontFamily = Plan.FontFamily,
                FontSize = Math.Max(10, breite - 10),
                Foreground = Farbumwandler.Pinsel(z.TagSchrift) ?? Brushes.White,
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
                LayoutTransform = new RotateTransform(-90)   // von unten nach oben lesen, wie im Excel
            };
            var feld = new Border
            {
                Width = breite, Height = bis - von, ClipToBounds = true, Child = text,
                Background = Farbumwandler.Pinsel(z.TagFarbe) ?? Brushes.Gray,
                BorderBrush = Brushes.Black, BorderThickness = new Thickness(0, 0, 2, 0)
            };
            Canvas.SetLeft(feld, links);
            Canvas.SetTop(feld, von);
            TagRandEbene.Children.Add(feld);
        }
    }

    /// <summary>
    /// Rahmen in der Tagesfarbe um jeden Tag, von der Tagesüberschrift bis zur letzten Zeile
    /// (Designs mit TagBlockRahmen), auf Wunsch mit abgeschrägten Ecken und Leuchten.
    /// </summary>
    private void TagBlockZeichnen()
    {
        TagBlockEbene.Children.Clear();
        TagObenEbene.Children.Clear();
        TagOben.RenderTransform = Transform.Identity;
        TagOben.Clip = null;
        var e = Wirksam;
        if (e == null || e.TagBlockRahmen <= 0 || _schmal)
        {
            TagBlockEbene.Visibility = Visibility.Collapsed;
            return;
        }
        TagBlockEbene.Visibility = Visibility.Visible;
        _zeilenFlaeche ??= SucheKind<DataGridRowsPresenter>(Plan);
        if (_zeilenFlaeche == null) return;

        double oben = Spaltenkopfhoehe();
        _waagrechteLeiste ??= SucheLeiste(Plan, Orientation.Horizontal);
        double unten = Plan.ActualHeight - (_waagrechteLeiste is { IsVisible: true } l ? l.ActualHeight : 0);
        if (unten <= oben) return;
        // rechts nur bis zur senkrechten Bildlaufleiste, sonst läuft der Rahmen in sie hinein
        _senkrechteLeiste ??= SucheLeiste(Plan, Orientation.Vertical);
        double rechts = _senkrechteLeiste is { IsVisible: true } sl
            ? sl.TranslatePoint(new Point(0, 0), TagBlockEbene).X : TagBlockEbene.ActualWidth;
        TagBlockEbene.Clip = new RectangleGeometry(new Rect(0, oben, Math.Max(0, rechts), unten - oben));

        // Je Tag: erster und letzter Index in der Liste, diesmal mit Tagesüberschrift
        var bereich = new Dictionary<DateOnly, (int Von, int Bis)>();
        for (int i = 0; i < Plan.Items.Count; i++)
            if (Plan.Items[i] is PlanZeile p)
                bereich[p.Datum] = bereich.TryGetValue(p.Datum, out var b) ? (b.Von, i) : (i, i);

        var tage = new Dictionary<DateOnly, (double Oben, double Unten, int ErsterIdx, int LetzterIdx, string? Farbe)>();
        double summe = 0, x0 = double.NaN; int anzahl = 0;
        foreach (var zeile in _zeilenFlaeche.Children.OfType<DataGridRow>())
        {
            if (!zeile.IsVisible || zeile.Item is not PlanZeile z) continue;
            summe += zeile.ActualHeight; anzahl++;
            int idx = Plan.ItemContainerGenerator.IndexFromContainer(zeile);
            var punkt = zeile.TranslatePoint(new Point(0, 0), TagBlockEbene);
            if (double.IsNaN(x0)) x0 = punkt.X;
            double y2 = punkt.Y + zeile.ActualHeight;
            double y = punkt.Y + (z.Art == Zeilenart.Tageskopf ? Math.Max(0, e.TagAbstand) : 0);   // Abstand über dem Tag gehört nicht dazu
            tage[z.Datum] = tage.TryGetValue(z.Datum, out var t)
                ? (Math.Min(t.Oben, y), Math.Max(t.Unten, y2), Math.Min(t.ErsterIdx, idx), Math.Max(t.LetzterIdx, idx), t.Farbe ?? z.TagFarbe)
                : (y, y2, idx, idx, z.TagFarbe);
        }
        if (double.IsNaN(x0)) return;
        double mittel = anzahl > 0 ? summe / anzahl : 22;
        double breite = Plan.Columns.Where(s => s != SpalteFueller && s.Visibility == Visibility.Visible).Sum(s => s.ActualWidth);
        // Seitlich gerollt: die festen Spalten links bleiben stehen, also auch der linke Rand des Tages
        double seitlich = (_planScroller ??= SucheKind<ScrollViewer>(Plan))?.HorizontalOffset ?? 0;
        x0 += seitlich; breite -= seitlich;
        double dicke = e.TagBlockRahmen;

        foreach (var (datum, (o, u, erster, letzter, tagesfarbe)) in tage)
        {
            string? farbe = e.TagBlockFarbe ?? tagesfarbe;
            double von = o, bis = u;
            if (bereich.TryGetValue(datum, out var g) && erster >= 0)
            {
                von -= Math.Max(0, erster - g.Von) * mittel;
                bis += Math.Max(0, g.Bis - letzter) * mittel;
            }
            if (bis - von < dicke * 2 || breite < dicke * 2) continue;
            var flaeche = new Rect(x0 + dicke / 2, von + dicke / 2, breite - dicke, bis - von - dicke);
            Geometry form = e.TagBlockRundung > 0 ? new RectangleGeometry(flaeche, e.TagBlockRundung, e.TagBlockRundung)
                                                  : Leuchten.Form(flaeche, e.TagBlockSchraeg);
            if (e.TagBlockRundung > 0 || e.TagBlockSchraeg > 0)
            {
                // Ecken außerhalb der Rundung/Schräge in der Planfarbe zudecken, sonst sieht man dort
                // weiter die eckige Tageszeile und den Farbstreifen.
                var aussen = new Rect(x0, von, breite, bis - von);
                Geometry innen = e.TagBlockRundung > 0
                    ? new RectangleGeometry(aussen, e.TagBlockRundung + dicke / 2, e.TagBlockRundung + dicke / 2)
                    : Leuchten.Form(aussen, e.TagBlockSchraeg + dicke * 0.41);
                TagBlockEbene.Children.Add(new System.Windows.Shapes.Path
                {
                    Data = new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(aussen), innen),
                    Fill = Farbumwandler.Pinsel(e.DunkleZeilen ?? e.PlanHintergrund?.FirstOrDefault()) ?? Plan.Background ?? Brushes.White
                });
            }
            TagBlockEbene.Children.Add(new System.Windows.Shapes.Path
            {
                Data = form,
                Stroke = Farbumwandler.Pinsel(farbe) ?? Brushes.Gray,
                StrokeThickness = dicke,
                Effect = e.Leuchten > 0 ? Leuchten.Effekt(farbe, e.Leuchten * 1.5) : null
            });
        }
        TagObenRahmen(e, x0, breite, oben, rechts, tage);
    }

    /// <summary>
    /// Der stehende Tagesbalken oben (TagOben) liegt über dem Rahmen des Tagesblocks. Damit er beim
    /// Rollen genauso aussieht wie der Anfang des Tages, bekommt er hier dieselben runden oder
    /// schrägen Ecken oben und die Rahmenlinie links, oben und rechts. Unten bleibt er offen,
    /// dort geht der Rahmen des Tages weiter.
    /// </summary>
    private void TagObenRahmen(EigenesDesign e, double x0, double breite, double oben, double rechts,
        Dictionary<DateOnly, (double Oben, double Unten, int ErsterIdx, int LetzterIdx, string? Farbe)> tage)
    {
        if (TagOben.Visibility != Visibility.Visible || TagOben.Content is not PlanZeile z || TagOben.ActualHeight <= 0) return;
        double dicke = e.TagBlockRahmen;
        double hoehe = TagOben.ActualHeight;
        // Kommt der nächste Tag von unten nach, schiebt er den Balken nach oben hinaus,
        // statt unter ihm zu verschwinden (sonst deckt der Balken dessen Ecken zu).
        double schieben = 0;
        foreach (var (datum, tag) in tage)
            if (datum != z.Datum && tag.Oben > oben)
                schieben = Math.Max(schieben, oben + hoehe - tag.Oben);
        schieben = Math.Min(schieben, hoehe);
        if (schieben >= hoehe - 1) { TagOben.Clip = new RectangleGeometry(Rect.Empty); return; }
        if (schieben > 0)
        {
            TagOben.RenderTransform = new TranslateTransform(0, -schieben);
            TagOben.Clip = new RectangleGeometry(new Rect(0, schieben, TagOben.ActualWidth, hoehe - schieben));
        }
        double y = oben - schieben;
        double h = hoehe;
        if (h <= dicke || breite < dicke * 2) return;
        string? farbe = e.TagBlockFarbe ?? (tage.TryGetValue(z.Datum, out var t) ? t.Farbe : null) ?? z.TagFarbe;
        // Form nach unten verlängern: die unteren Ecken liegen dann außerhalb und werden abgeschnitten
        double mehr = Math.Max(e.TagBlockRundung, e.TagBlockSchraeg) * 2 + dicke + 10;
        var aussen = new Rect(x0, y, breite, h + mehr);
        var sichtbar = new RectangleGeometry(new Rect(0, oben, Math.Max(0, rechts), hoehe - schieben));
        if (e.TagBlockRundung > 0 || e.TagBlockSchraeg > 0)
        {
            Geometry innen = e.TagBlockRundung > 0
                ? new RectangleGeometry(aussen, e.TagBlockRundung + dicke / 2, e.TagBlockRundung + dicke / 2)
                : Leuchten.Form(aussen, e.TagBlockSchraeg + dicke * 0.41);
            TagObenEbene.Children.Add(new System.Windows.Shapes.Path
            {
                Data = new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(new Rect(x0, y, breite, h)), innen),
                Fill = Farbumwandler.Pinsel(e.DunkleZeilen ?? e.PlanHintergrund?.FirstOrDefault()) ?? Plan.Background ?? Brushes.White,
                Clip = sichtbar
            });
        }
        var linie = new Rect(x0 + dicke / 2, y + dicke / 2, breite - dicke, h + mehr);
        TagObenEbene.Children.Add(new System.Windows.Shapes.Path
        {
            Data = e.TagBlockRundung > 0 ? new RectangleGeometry(linie, e.TagBlockRundung, e.TagBlockRundung)
                                         : Leuchten.Form(linie, e.TagBlockSchraeg),
            Stroke = Farbumwandler.Pinsel(farbe) ?? Brushes.Gray,
            StrokeThickness = dicke,
            Effect = e.Leuchten > 0 ? Leuchten.Effekt(farbe, e.Leuchten * 1.5) : null,
            Clip = sichtbar
        });
    }

    // ---- Ausrichtung je Spalte (1.89, Old Robert) --------------------------

    /// <summary>Wie die Spalten im XAML gebaut sind (beim ersten Mal gemerkt).</summary>
    private Dictionary<PlanSpalte, (bool Mittig, bool Rechts)>? _ausrichtungGebaut;

    /// <summary>Ausrichtung aus dem Design (z. B. Tätigkeit mittig, ID rechts wie im Excel) oder wie gebaut.</summary>
    private void AusrichtungSetzen()
    {
        _ausrichtungGebaut ??= Plan.Columns.OfType<PlanSpalte>().ToDictionary(s => s, s => (s.Mittig, s.Rechts));
        var wunsch = Wirksam?.Ausrichtung;
        bool geaendert = false;
        foreach (var (spalte, gebaut) in _ausrichtungGebaut)
        {
            var (mittig, rechts) = wunsch != null && spalte.Header is string h && wunsch.TryGetValue(h, out var a)
                ? (a == "M", a == "R")
                : gebaut;
            if (spalte.Mittig == mittig && spalte.Rechts == rechts) continue;
            spalte.Mittig = mittig;
            spalte.Rechts = rechts;
            geaendert = true;
        }
        // 1.188: Schriftgröße je Spalte (Old Robert: "Eingetragen von" kleiner wie im Excel)
        var groessen = Wirksam?.SpaltenSchrift;
        foreach (var spalte in _ausrichtungGebaut.Keys)
        {
            double? g = groessen != null && groessen.TryGetValue(spalte.Feld, out double w) && w >= 6 ? w : null;
            if (spalte.Schriftgroesse == g) continue;
            spalte.Schriftgroesse = g;
            geaendert = true;
        }
        var hintergruende = Wirksam?.SpaltenHintergrund;
        foreach (var spalte in _ausrichtungGebaut.Keys)
        {
            string? hex = hintergruende != null && hintergruende.TryGetValue(spalte.Feld, out var f) ? f : null;
            var pinsel = hex != null ? Farbumwandler.Pinsel(hex) : null;
            if (pinsel == null && spalte.Hintergrund == null) continue;
            if (pinsel is SolidColorBrush neu && spalte.Hintergrund is SolidColorBrush alt && neu.Color == alt.Color) continue;
            pinsel?.Freeze();
            spalte.Hintergrund = pinsel;
            geaendert = true;
        }
        if (geaendert) PlanAuffrischen();
    }

    /// <summary>
    /// 1.542 (Fehler beim Designwechsel, Anwender 13.12.2026): Tabelle neu zeichnen. Steht gerade eine Zeile
    /// in Bearbeitung (Tippen, neue Zeile), verbietet WPF das Neuzeichnen ("Refresh ist während einer AddNew-
    /// oder EditItem-Transaktion nicht zulässig"). Darum erst die Bearbeitung abschließen; klappt es trotzdem
    /// nicht, kurz danach noch einmal versuchen statt einer Fehlermeldung.
    /// VBA-Vergleich: wie vor Application.ScreenUpdating erst die Zelle mit Enter verlassen.
    /// </summary>
    private void PlanAuffrischen()
    {
        if (!IsLoaded) return;
        try
        {
            Plan.CommitEdit(DataGridEditingUnit.Cell, true);
            Plan.CommitEdit(DataGridEditingUnit.Row, true);
            if (Plan.Items is System.ComponentModel.IEditableCollectionView ansicht)
            {
                if (ansicht.IsAddingNew) ansicht.CommitNew();
                if (ansicht.IsEditingItem) ansicht.CommitEdit();
            }
            Plan.Items.Refresh();
        }
        catch (InvalidOperationException)
        {
            Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
            {
                try { Plan.CancelEdit(); Plan.Items.Refresh(); }
                catch (InvalidOperationException stillerFehler) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben(stillerFehler); }
            });
        }
    }

    /// <summary>
    /// 1.108: Spaltenköpfe mit anderem Text (Old Robert: "Bereitschaft" über B und Name wie im Excel).
    /// Die Überschrift (Header) selbst bleibt, weil Ausrichtung, Spaltenwahl usw. sie als Schlüssel nutzen;
    /// nur die Anzeige wechselt über eine eigene Vorlage (HeaderTemplate).
    /// Text mit "&lt;" vorne: läuft nach links über die Spalte davor, linksbündig an deren linker Linie.
    /// Text mit "&gt;" hinten: keine Linie rechts (1.113, z. B. zwischen Name und ID wie im Excel).
    /// VBA-Vergleich: wie verbundene Zellen in Zeile 1, der Text läuft über zwei Spalten.
    /// </summary>
    private void KopfTextSetzen()
    {
        var wunsch = Wirksam?.KopfText;
        var spalten = Plan.Columns.OrderBy(c => c.DisplayIndex).Where(c => c.Visibility == Visibility.Visible).ToList();
        var ohneRechts = new HashSet<DataGridColumn>();
        var linksbuendig = new HashSet<DataGridColumn>();
        for (int n = 0; n < spalten.Count; n++)
        {
            var spalte = spalten[n];
            string? text = null;
            if (wunsch != null && spalte.Header is string h) wunsch.TryGetValue(h, out text);
            text = text?.Replace("{Dienst}", Erweiterungen.Dienst.Name);
            // Spalte "B" (Schlüssel bleibt) zeigt den Buchstaben der Tagesmarkierung (Erweiterungen/Dienst.cs)
            if (text == null && spalte.Header is "B" && Erweiterungen.Dienst.Kurz != "B") text = Erweiterungen.Dienst.Kurz;
            if (text == null) { spalte.ClearValue(DataGridColumn.HeaderTemplateProperty); continue; }
            bool links = text.StartsWith('<') && n > 0;
            bool rechtsOffen = text.EndsWith('>');
            text = text.TrimStart('<').TrimEnd('>');
            if (rechtsOffen) ohneRechts.Add(spalte);
            var tb = new FrameworkElementFactory(typeof(TextBlock));
            tb.SetValue(TextBlock.TextProperty, text);
            FrameworkElementFactory wurzel = tb;
            if (links)
            {
                var davor = spalten[n - 1];
                ohneRechts.Add(davor);
                linksbuendig.Add(spalte);
                // Canvas schneidet nicht ab und braucht keinen Platz: der Text darf in die Spalte davor ragen.
                // Linker Abstand 4 (Polster des Kopfs) zurücknehmen, dann steht der Text an der linken Linie + 2.
                double breite = davor.ActualWidth > 0 ? davor.ActualWidth : davor.Width.DisplayValue;
                tb.SetValue(Canvas.LeftProperty, -breite - 2);
                tb.SetValue(Canvas.TopProperty, -(FontSize * 0.7));
                wurzel = new FrameworkElementFactory(typeof(Canvas));
                wurzel.AppendChild(tb);
            }
            spalte.HeaderTemplate = new DataTemplate { VisualTree = wurzel };
        }
        // Eigene Kopf-Stile nur dort, wo nötig (Linie rechts weg, linksbündig)
        var dicke = Resources["KopfRandDicke"] is Thickness t ? t : new Thickness(0, 0, 1, 0);
        foreach (var spalte in Plan.Columns)
        {
            bool ohne = ohneRechts.Contains(spalte), li = linksbuendig.Contains(spalte);
            if (!ohne && !li)
            {
                // 1.126: ClearValue statt "= null": ein fest gesetztes null nimmt WPF ernst und zeigt
                // dann den Windows-Standardkopf (hell) statt des Design-Kopfs, z. B. nach Old Robert
                if (spalte.HeaderStyle?.Resources.Contains("KopfVerbunden") == true) spalte.ClearValue(DataGridColumn.HeaderStyleProperty);
                continue;
            }
            var st = new Style(typeof(DataGridColumnHeader), Plan.ColumnHeaderStyle);
            st.Resources["KopfVerbunden"] = true;
            if (ohne) st.Setters.Add(new Setter(Border.BorderThicknessProperty, new Thickness(dicke.Left, dicke.Top, 0, dicke.Bottom)));
            if (li) st.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Left));
            spalte.HeaderStyle = st;
        }
    }

    /// <summary>
    /// 1.127/1.129 (Mitternacht): die Zeilen werden links (vom Rand bis zur rechten Linie der ID-Spalte)
    /// und rechts auf gleicher Breite zum Rand hin dunkler. 1.129: nicht mehr als Schicht über allem
    /// (das machte auch die Schrift grau, "schmutzig"), sondern je Zelle ein Verlauf zwischen Farbe und Text,
    /// der die Farbe abdunkelt. Rechts bis zum Ende der Füllspalte, also bis an den Fensterrand.
    /// VBA-Vergleich: wie ein Farbverlauf als Fülleffekt, der über mehrere Spalten weiterläuft.
    /// </summary>
    private Dictionary<DataGridColumn, Brush> RandPinselBerechnen()
    {
        var ergebnis = new Dictionary<DataGridColumn, Brush>();
        double staerke = Math.Clamp(Wirksam?.RandSchatten ?? 0, 0, 1);
        if (staerke <= 0) return ergebnis;
        var spalten = Plan.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).ToList();
        double Breite(DataGridColumn c) => c.ActualWidth > 0 ? c.ActualWidth : c.Width.DisplayValue is var d && !double.IsNaN(d) ? d : 0;
        int bisId = spalten.FindIndex(c => (c as PlanSpalte)?.Feld == "IdNummer");
        if (bisId < 0) bisId = Math.Min(2, spalten.Count - 1);
        double rand = 0;
        for (int i = 0; i <= bisId; i++) rand += Breite(spalten[i]);
        double gesamt = spalten.Sum(Breite);
        if (rand <= 0 || gesamt <= 0) return ergebnis;
        // Stärke an Stelle x (0 = ganz außen): weich auslaufend
        double Dunkel(double abstandVomRand) => abstandVomRand >= rand ? 0 : staerke * Math.Pow(1 - abstandVomRand / rand, 1.6);
        double x = 0;
        foreach (var c in spalten)
        {
            double b = Breite(c), x0 = x, x1 = x + b;
            x = x1;
            if (b <= 0) continue;
            // Abstand zum nächsten Rand (links oder rechts), an Anfang, Mitte und Ende der Spalte
            double A(double p) => Math.Max(Dunkel(p), Dunkel(gesamt - p));
            double a0 = A(x0), am = A((x0 + x1) / 2), a1 = A(x1);
            if (a0 <= 0.005 && am <= 0.005 && a1 <= 0.005) continue;
            var v = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 0) };
            v.GradientStops.Add(new GradientStop(Color.FromArgb((byte)(255 * a0), 0, 0, 0), 0));
            v.GradientStops.Add(new GradientStop(Color.FromArgb((byte)(255 * am), 0, 0, 0), 0.5));
            v.GradientStops.Add(new GradientStop(Color.FromArgb((byte)(255 * a1), 0, 0, 0), 1));
            v.Freeze();
            ergebnis[c] = v;
        }
        return ergebnis;
    }

    /// <summary>Nach Größen- oder Breitenänderung den Rand-Verlauf neu rechnen (kurz gewartet, nicht bei jedem Pixel).</summary>
    private System.Windows.Threading.DispatcherTimer? _randWarten;
    private void RandSchattenSetzen()
    {
        if ((Wirksam?.RandSchatten ?? 0) <= 0 && !_randAktiv) return;
        _randWarten ??= new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(250) };
        _randWarten.Tick -= RandWartenTick;
        _randWarten.Tick += RandWartenTick;
        _randWarten.Stop();
        _randWarten.Start();
    }
    private bool _randAktiv;
    private void RandWartenTick(object? s, EventArgs e)
    {
        _randWarten?.Stop();
        _randAktiv = (Wirksam?.RandSchatten ?? 0) > 0;
        DickeLinienSetzen();
    }

    /// <summary>Zellstile der Spalten, wie sie gebaut wurden (für dicke Linien, 1.117).</summary>
    private Dictionary<DataGridColumn, Style?>? _zellStilGebaut;

    /// <summary>
    /// 1.117: Spalten mit dickerer Linie rechts (Old Robert: nach "Eingetragen von" wie im Excel).
    /// Ein eigener Zellstil auf Basis des bisherigen; der Trigger für erhöhte Infozeilen
    /// bekommt die dicke Linie auch, sonst würde er sie wieder dünn machen.
    /// </summary>
    /// <summary>1.173: Hintergrund hinter dem Plan. Ohne Angabe wie bisher die Leistenfarbe.</summary>
    private void PlanHintergrundSetzen(EigenesDesign? w)
    {
        PlanHintergrundGrundSetzen(w);
        PlanBildSetzen(w);
        // 1.212: Ist der Plan durchsichtig (Blaupause), sah man links neben der waagrechten
        // Bildlaufleiste (unter den festen Spalten) ein "Loch". Die Fläche bekommt dann die Farbe der Leiste.
        if (Plan.IsLoaded) BildlaufEckenFuellen();
        else Plan.Loaded += (_, _) => BildlaufEckenFuellen();
    }

    private void BildlaufEckenFuellen()
    {
        try
        {
            Plan.ApplyTemplate();
            if (Plan.Template?.FindName("DG_ScrollViewer", Plan) is not ScrollViewer sv) return;
            sv.ApplyTemplate();
            if (sv.Template?.FindName("PART_HorizontalScrollBar", sv) is not ScrollBar leiste
                || VisualTreeHelper.GetParent(leiste) is not Panel flaeche) return;
            // 1.214: nicht nur bei durchsichtigem Plan (Blaupause), sondern immer, wenn der Plan einen
            // eigenen Hintergrund hat (Glas-Verlauf, Bento ...). Sonst ist es ohnehin die Leistenfarbe.
            bool durchsichtig = !ReferenceEquals(Plan.Background, TryFindResource("LeisteHintergrund"));
            if (durchsichtig) flaeche.SetResourceReference(Panel.BackgroundProperty, "LeisteHintergrund");
            else flaeche.ClearValue(Panel.BackgroundProperty);

            // 1.213: dasselbe über und unter der senkrechten Leiste (neben dem Spaltenkopf und in der Ecke unten rechts)
            if (sv.Template?.FindName("PART_VerticalScrollBar", sv) is ScrollBar senkrecht
                && VisualTreeHelper.GetParent(senkrecht) is Grid raster)
            {
                foreach (var alt in raster.Children.OfType<System.Windows.Shapes.Rectangle>().Where(r => Equals(r.Tag, "BildlaufEcke")).ToList())
                    raster.Children.Remove(alt);
                if (durchsichtig)
                {
                    int spalte = Grid.GetColumn(senkrecht), zeile = Grid.GetRow(senkrecht);
                    foreach (int z in new[] { zeile - 1, zeile + 1 })
                    {
                        if (z < 0 || z >= Math.Max(1, raster.RowDefinitions.Count)) continue;
                        var ecke = new System.Windows.Shapes.Rectangle { Tag = "BildlaufEcke", IsHitTestVisible = false };
                        ecke.SetResourceReference(System.Windows.Shapes.Shape.FillProperty, "LeisteHintergrund");
                        Grid.SetColumn(ecke, spalte);
                        Grid.SetRow(ecke, z);
                        raster.Children.Insert(0, ecke);
                    }
                }
            }
        }
        catch (Exception stillerFehler) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben(stillerFehler); }
    }

    /// <summary>Das Bild hinter dem Plan (1.195), liegt in PlanFlaeche ganz unten.</summary>
    private Image? _planBild;

    /// <summary>
    /// 1.195 (Wunsch, Blaupause): Zeichnung groß hinter dem Plan. Dafür wandert der Hintergrund
    /// (Kästchenpapier) vom Plan auf die Fläche darunter, der Plan selbst wird durchsichtig,
    /// dazwischen liegt das Bild. Die Zeilen der Blaupause sind ohnehin fast durchsichtig.
    /// </summary>
    private double _musterAnteil;

    /// <summary>Muster (Warnstreifen, Rauten ...) am sichtbaren rechten Rand: bis zum Ende der letzten
    /// Spalte, aber nicht hinter der Bildlaufleiste oder rechts außerhalb des Fensters.
    /// Gilt für alle Designs, auch ohne senkrechten Tagesstreifen.</summary>
    private void MusterFlaecheSetzen()
    {
        double streifen = SpalteRand.Visibility == Visibility.Visible ? SpalteRand.ActualWidth : 0;
        double spalten = Plan.Columns.Where(s => s != SpalteFueller && s != SpalteRand && s != SpalteRandRechts && s.Visibility == Visibility.Visible)
                                     .Sum(s => s.ActualWidth);
        double sicht = Math.Max(200, streifen + spalten);
        _senkrechteLeiste ??= SucheLeiste(Plan, Orientation.Vertical);
        double fenster = Plan.ActualWidth - (_senkrechteLeiste is { IsVisible: true } sl ? sl.ActualWidth : 0);
        double flaeche = fenster > 0 ? Math.Min(sicht, fenster) : sicht;
        if (Resources["TagKopfMusterFlaeche"] is not double altF || Math.Abs(altF - flaeche) >= 1)
        {
            Resources["TagKopfMusterFlaeche"] = flaeche;
            MusterLageSetzen();
        }
    }

    private double _musterFest;
    private bool _musterMitte;

    /// <summary>
    /// Breite und Lage des Musters in der Tageszeile. Links bleibt Platz für Tag und Datum frei:
    /// wird das Fenster schmal, rückt das Muster nach rechts und wird schmaler, statt unter das Datum zu rutschen.
    /// </summary>
    private void MusterLageSetzen()
    {
        double flaeche = Resources["TagKopfMusterFlaeche"] is double f ? f : 1000;
        double frei = (Resources["TagNameBreite"] is double n ? n : 154) + 160;
        double breite = _musterAnteil > 0 ? flaeche * _musterAnteil : _musterFest;
        breite = Math.Max(0, Math.Min(breite, flaeche - frei));
        double x = _musterMitte ? (flaeche - breite) / 2 : flaeche - breite;
        Resources["TagKopfMusterBreite"] = breite;
        Resources["TagKopfMusterRand"] = new Thickness(Math.Max(frei, x), 0, 0, 0);
    }

    private void PlanBildSetzen(EigenesDesign? w)
    {
        var quelle = w?.PlanBild is { Length: > 0 } wert ? Eckbild.Laden(wert) : null;
        if (quelle == null)
        {
            if (_planBild != null) { PlanFlaeche.Children.Remove(_planBild); _planBild = null; PlanFlaeche.ClearValue(Panel.BackgroundProperty); }
            return;
        }
        if (_planBild == null)
        {
            _planBild = new Image
            {
                Stretch = Stretch.Uniform, StretchDirection = StretchDirection.Both, IsHitTestVisible = false,
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(60, 80, 60, 60)   // 1.198: gleiche Größe wie 1.196, 60 px höher (Wunsch)
            };
            PlanFlaeche.Children.Insert(0, _planBild);
        }
        _planBild.Source = quelle;
        // Eigenes Bild füllt die ganze Fläche (schneidet am Rand ab), die Blaupause-Zeichnung bleibt mittig ganz sichtbar
        bool fuellen = w!.PlanBildFuellen;
        _planBild.Stretch = fuellen ? Stretch.UniformToFill : Stretch.Uniform;
        _planBild.Margin = fuellen ? new Thickness(0) : new Thickness(60, 80, 60, 60);
        PlanFlaeche.Background = Plan.Background;   // Kästchenpapier nach unten
        Plan.Background = Brushes.Transparent;
    }

    private void PlanHintergrundGrundSetzen(EigenesDesign? w)
    {
        static Color F(string hex) => (Farbumwandler.Pinsel(hex) as SolidColorBrush)?.Color ?? Colors.Transparent;
        if (w?.PlanRaster is { } linie)
        {
            // Kästchenpapier: kleines Kachelbild mit einer Linie oben und links, wiederholt
            double g = Math.Max(6, w.PlanRasterGroesse);
            var grund = w.PlanHintergrund is { Count: > 0 } h ? F(h[0]) : Colors.White;
            var stift = new Pen(new SolidColorBrush(F(linie)), 1);
            var gruppe = new DrawingGroup();
            gruppe.Children.Add(new GeometryDrawing(new SolidColorBrush(grund), null, new RectangleGeometry(new Rect(0, 0, g, g))));
            gruppe.Children.Add(new GeometryDrawing(null, stift, new LineGeometry(new Point(0, 0.5), new Point(g, 0.5))));
            gruppe.Children.Add(new GeometryDrawing(null, stift, new LineGeometry(new Point(0.5, 0), new Point(0.5, g))));
            var kachel = new DrawingBrush(gruppe)
            {
                TileMode = TileMode.Tile, Viewport = new Rect(0, 0, g, g), ViewportUnits = BrushMappingMode.Absolute,
                Viewbox = new Rect(0, 0, g, g), ViewboxUnits = BrushMappingMode.Absolute, Stretch = Stretch.None
            };
            kachel.Freeze();
            Plan.Background = kachel;
        }
        else if (w?.PlanHintergrund is { Count: >= 2 } farben)
        {
            var verlauf = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 1) };
            for (int i = 0; i < farben.Count; i++) verlauf.GradientStops.Add(new GradientStop(F(farben[i]), (double)i / (farben.Count - 1)));
            verlauf.Freeze();
            Plan.Background = verlauf;
        }
        else if (w?.PlanHintergrund is { Count: 1 } eine) Plan.Background = new SolidColorBrush(F(eine[0]));
        else Plan.SetResourceReference(BackgroundProperty, "LeisteHintergrund");
    }

    private void DickeLinienSetzen()
    {
        _zellStilGebaut ??= Plan.Columns.ToDictionary(c => c, c => (Style?)c.CellStyle);
        var dick = Wirksam?.DickeLinieRechts;
        var ohne = Wirksam?.OhneLinieRechts;
        var knoepfe = Wirksam?.ZellKnoepfe;
        var farbe = (System.Windows.Data.IValueConverter)FindResource("Farbe");
        // 1.125: Aussehen der Zell-Knöpfe aus dem Design
        var w = Wirksam;
        Resources["ZellKnopfRundung"] = new CornerRadius(w?.ZellKnopfRundung ?? 6);
        Resources["ZellKnopfDicke"] = new Thickness(w?.ZellKnopfDicke ?? 1);
        // 1.127: leichter 3D-Effekt: Glanz oben, Schatten unten; ohne eigenen Rand eine Kante hell/dunkel
        double drei = Math.Clamp(w?.ZellKnopf3D ?? 0, 0, 1);
        double abstand = w?.ZellKnopfAbstand ?? 4;
        Resources["ZellKnopfAbstand"] = new Thickness(abstand, abstand * 0.75, abstand, abstand * 0.75);
        static Color A(byte grund, double alpha) => Color.FromArgb((byte)Math.Round(255 * Math.Clamp(alpha, 0, 1)), grund, grund, grund);
        bool pixel = w?.ZellKnopfPixel == true;
        if (w?.ZellKnopfOhneGlanz == true) Resources["ZellKnopfGlanz"] = Brushes.Transparent;   // 1.142: Fläche flach
        else if (drei > 0 && pixel)
        {
            // 1.129: 8-Bit: harte Streifen statt weichem Verlauf (oben heller Balken, unten dunkler)
            var glanz = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(0, 1) };
            glanz.GradientStops.Add(new GradientStop(A(255, 0.30 * drei), 0));
            glanz.GradientStops.Add(new GradientStop(A(255, 0.30 * drei), 0.2));
            glanz.GradientStops.Add(new GradientStop(A(0, 0), 0.2));
            glanz.GradientStops.Add(new GradientStop(A(0, 0), 0.8));
            glanz.GradientStops.Add(new GradientStop(A(0, 0.22 * drei), 0.8));
            glanz.GradientStops.Add(new GradientStop(A(0, 0.22 * drei), 1));
            glanz.Freeze();
            Resources["ZellKnopfGlanz"] = glanz;
        }
        else if (drei > 0)
        {
            var glanz = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(0, 1) };
            glanz.GradientStops.Add(new GradientStop(A(255, 0.40 * drei), 0));
            glanz.GradientStops.Add(new GradientStop(A(255, 0.10 * drei), 0.45));
            glanz.GradientStops.Add(new GradientStop(A(0, 0), 0.55));
            glanz.GradientStops.Add(new GradientStop(A(0, 0.22 * drei), 1));
            glanz.Freeze();
            Resources["ZellKnopfGlanz"] = glanz;
        }
        else Resources["ZellKnopfGlanz"] = Brushes.Transparent;
        // 1.144: 8-Bit-Kante als zwei eigene Ränder statt schrägem Verlauf (der lief bei breiten Knöpfen
        // schräg über die obere Kante, Screenshot)
        bool kanten = w?.ZellKnopfRand == null && drei > 0 && pixel;
        double dicke = w?.ZellKnopfDicke ?? 1;
        Resources["ZellKnopfKanteHell"] = kanten ? new Thickness(dicke, dicke, 0, 0) : new Thickness(0);
        Resources["ZellKnopfKanteDunkel"] = kanten ? new Thickness(0, 0, dicke, dicke) : new Thickness(0);
        Resources["ZellKnopfLicht"] = new SolidColorBrush(A(255, 0.80 * drei));
        Resources["ZellKnopfSchatten"] = new SolidColorBrush(A(0, 0.65 * drei));
        if (kanten) Resources["ZellKnopfDicke"] = new Thickness(0);
        else if (w?.ZellKnopfSchattenUnten is double unten && unten > 0)
        {
            // 1.215 (Wunsch, Glas): unten eine dunkle Kante, damit der Knopf deutlicher "steht"
            Resources["ZellKnopfKanteDunkel"] = new Thickness(0, 0, 0, unten);
            Resources["ZellKnopfSchatten"] = new SolidColorBrush(A(0, 0.38));
        }
        if (w?.ZellKnopfRand is { } r) Resources["ZellKnopfRand"] = Farbumwandler.Pinsel(r);
        else if (kanten) Resources["ZellKnopfRand"] = Brushes.Transparent;
        else if (drei > 0)
        {
            var kante = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(1, 1) };
            kante.GradientStops.Add(new GradientStop(A(255, 0.65 * drei), 0));
            kante.GradientStops.Add(new GradientStop(A(255, 0.15 * drei), 0.45));
            kante.GradientStops.Add(new GradientStop(A(0, 0.20 * drei), 0.55));
            kante.GradientStops.Add(new GradientStop(A(0, 0.65 * drei), 1));
            kante.Freeze();
            Resources["ZellKnopfRand"] = kante;
        }
        else Resources["ZellKnopfRand"] = Rahmenfarben.Pinsel("Akzent");
        // 1.129: Spaltenkopf als Streifen (Schwarz-Rot-Gold), sonst bleibt die Kopffarbe aus dem Design
        if (w?.KopfStreifen is { Count: > 0 } streifen)
        {
            var band = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(0, 1) };
            for (int i = 0; i < streifen.Count; i++)
            {
                var c = (Farbumwandler.Pinsel(streifen[i]) as SolidColorBrush)?.Color ?? Colors.Transparent;
                band.GradientStops.Add(new GradientStop(c, (double)i / streifen.Count));
                band.GradientStops.Add(new GradientStop(c, (double)(i + 1) / streifen.Count));
            }
            band.Freeze();
            Resources["KopfHintergrund"] = band;
        }
        // 1.173: Hintergrund hinter dem Plan (Verlauf, Kästchenpapier) und Abstand zwischen den Tagen
        PlanHintergrundSetzen(w);
        Resources["TagAbstand"] = new Thickness(0, Math.Max(0, w?.TagAbstand ?? 0), 0, 0);
        if (w?.KopfStreifen is not { Count: > 0 } && w?.KopfVerlauf is { Count: >= 2 } verlauf)
        {
            // 1.172: weicher Verlauf (moderne Designs), gleichmäßig über alle Farben verteilt
            var weich = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = new Point(0, 1) };
            for (int i = 0; i < verlauf.Count; i++)
                weich.GradientStops.Add(new GradientStop((Farbumwandler.Pinsel(verlauf[i]) as SolidColorBrush)?.Color ?? Colors.Transparent, (double)i / (verlauf.Count - 1)));
            weich.Freeze();
            Resources["KopfHintergrund"] = weich;
        }
        var randPinsel = RandPinselBerechnen();
        foreach (var (spalte, gebaut) in _zellStilGebaut)
        {
            string? feld = (spalte as PlanSpalte)?.Feld;
            bool istDick = feld != null && dick?.Contains(feld) == true;
            bool istOhne = feld != null && ohne?.Contains(feld) == true;
            bool istKnopf = feld != null && knoepfe?.Contains(feld) == true;
            randPinsel.TryGetValue(spalte, out var rand);
            if (!istDick && !istOhne && !istKnopf && rand == null)
            {
                spalte.CellStyle = gebaut;
                continue;
            }
            var st = new Style(typeof(DataGridCell), gebaut ?? Plan.CellStyle);
            if (rand != null) st.Setters.Add(new Setter(Markierung.RandDunkelProperty, rand));
            if (istDick || istOhne)
            {
                // Linie rechts dick (2) oder weg (0); der Trigger für erhöhte Infozeilen bekommt sie auch,
                // sonst würde er sie wieder auf die normale Dicke setzen
                // Gitternetz aus: auch die Linie unten weg
                var linie = new Thickness(0, 0, istDick ? 2 : 0, w?.GitterAus == true ? 0 : 1);
                st.Setters.Add(new Setter(Border.BorderThicknessProperty, linie));
                // 1.215 (Wunsch, Glas): nur bei dicker Linie. Bei "ohne Linie" behält die erhöhte Infozeile
                // ihren 3D-Rand (Licht oben, Schatten unten) aus HauptFenster.xaml, der hat rechts ohnehin keine Linie.
                if (istOhne && !istDick)
                {
                    // Letzte Zeile des Tages und (bei flachen Designs) Infozeilen: auch dort keine Linie rechts
                    double unten = Resources["LetzteZeileDicke"] is Thickness letzte ? letzte.Bottom : linie.Bottom;
                    var tl = new DataTrigger { Binding = new System.Windows.Data.Binding("TagLetzte"), Value = true };
                    tl.Setters.Add(new Setter(Border.BorderThicknessProperty, new Thickness(0, 0, 0, unten)));
                    st.Triggers.Add(tl);
                    if (w?.Flach == true)
                    {
                        var te = new DataTrigger { Binding = new System.Windows.Data.Binding("Erhoeht"), Value = true };
                        te.Setters.Add(new Setter(Border.BorderThicknessProperty, linie));
                        st.Triggers.Add(te);
                    }
                }
                if (istDick)
                {
                    var t = new DataTrigger { Binding = new System.Windows.Data.Binding("Erhoeht"), Value = true };
                    t.Setters.Add(new Setter(Border.BorderThicknessProperty, linie));
                    st.Triggers.Add(t);
                }
            }
            if (istKnopf)
            {
                // Zelle wie der Rest der Zeile, die Farbe steckt im "Knopf" (nur wenn etwas drinsteht)
                st.Setters.Add(new Setter(BackgroundProperty, Brushes.Transparent));
                st.Setters.Add(new Setter(Markierung.KnopfFarbeProperty,
                    new System.Windows.Data.Binding(feld + "Farbe") { Converter = farbe }));
                st.Setters.Add(new Setter(Markierung.KnopfProperty, true));
                foreach (var leer in new object?[] { null, "" })
                {
                    var t = new DataTrigger { Binding = new System.Windows.Data.Binding(feld), Value = leer };
                    t.Setters.Add(new Setter(Markierung.KnopfProperty, false));
                    st.Triggers.Add(t);
                }
            }
            spalte.CellStyle = st;
        }
    }
}
