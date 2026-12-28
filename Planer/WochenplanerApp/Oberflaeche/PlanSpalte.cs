// =====================================================================
//  PlanSpalte.cs – eine Textspalte, die Fett, Farbe und Links kann
// =====================================================================
//  Eine normale DataGridTextColumn zeigt nur Text. Im Wochenplan soll
//  eine Zelle aber auch
//    * fett, kursiv oder rot sein können (Hervorhebung von Hand),
//    * einen Link öffnen (Ort -> Google Maps, Auftrag -> Auftragsordner),
//    * beim Darüberfahren mit der Maus etwas erklären (Tooltip).
//
//  In XAML schreibt man dafür nur:
//      <o:PlanSpalte Header="Hinweis" Feld="Hinweis" Umbruch="True"/>
//  und die Spalte sucht sich selbst die passenden Werte der PlanZeile:
//      Hinweis        = der Text
//      HinweisFormat  = die Hervorhebung (fett, kursiv, Farbe)
//  Für Links gibt man zusätzlich LinkFeld="OrtLink" an.
//
//  VBA-Vergleich: wie eine eigene Prozedur "ZelleFormatieren(Zelle, Wert,
//  Fett, Farbe, Link)", die man für jede Spalte aufruft, statt jede Zelle
//  von Hand zu formatieren.
//
//  Bearbeiten: Beim Tippen, F2 oder Klick in eine markierte Zelle baut die
//  Spalte ein Eingabefeld (GenerateEditingElement):
//    * normale Spalten: ein Textfeld (Alt + Enter = neue Zeile wie in Excel)
//    * Spalten mit Auswahl="Org" usw.: eine aufklappbare Liste, in die man
//      auch tippen kann (wie eine Datenüberprüfung mit Liste in Excel)
//  Gespeichert wird NICHT hier, sondern im Hauptfenster (Plan_CellEditEnding).
// =====================================================================

using System.Diagnostics;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Documents;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public class PlanSpalte : DataGridTextColumn
{
    /// <summary>Name der Eigenschaft in PlanZeile, z. B. "Hinweis".</summary>
    public string Feld
    {
        get => _feld;
        set
        {
            _feld = value;
            // Für Strg + C: Was soll beim Kopieren aus dieser Spalte in die Zwischenablage?
            ClipboardContentBinding = new Binding(value) { Mode = BindingMode.OneWay };
        }
    }
    private string _feld = "";

    /// <summary>Langer Text bricht in die nächste Zeile um.</summary>
    public bool Umbruch { get; set; }

    /// <summary>Optional: Eigenschaft mit der Grund-Schriftfarbe, z. B. "OrgSchrift".</summary>
    public string? SchriftFeld { get; set; }

    /// <summary>Optional: Eigenschaft "fett ja/nein", z. B. "OrgFett".</summary>
    public string? FettFeld { get; set; }

    /// <summary>Optional: Eigenschaft "kursiv ja/nein", z. B. "NameKursiv".</summary>
    public string? KursivFeld { get; set; }

    /// <summary>Optional: Eigenschaft mit einem Link, z. B. "OrtLink". Ein Klick auf den Text öffnet ihn.</summary>
    public string? LinkFeld { get; set; }

    /// <summary>Optional: Eigenschaft mit einem Erklärtext für die Maus, z. B. "GruppeName".</summary>
    public string? TippFeld { get; set; }

    /// <summary>Optional: feste Schriftfarbe der Spalte, z. B. "#FFFFFF" (gilt, wenn sonst keine Farbe da ist).</summary>
    public string? Schriftfarbe { get; set; }

    /// <summary>Text der Spalte immer fett.</summary>
    public bool ImmerFett { get; set; }

    /// <summary>
    /// Kontrast (HauptFenster.Kontrast.cs): 0 = normale Schrift, 1 = kräftiger (Stufe 3),
    /// 2 = deutlich kräftiger (Stufe 4). Fetter Text wird dann noch fetter.
    /// </summary>
    public int Schriftstaerke { get; set; }

    /// <summary>Text in der Mitte der Zelle (z. B. für "B" und "ID").</summary>
    public bool Mittig { get; set; }

    /// <summary>1.89: Text rechtsbündig (z. B. ID wie im alten Excel, Design "Old Robert").</summary>
    public bool Rechts { get; set; }

    /// <summary>1.188: eigene Schriftgröße dieser Spalte (Old Robert: "Eingetragen von" 9 pt wie im Excel). null = wie der Plan.</summary>
    public double? Schriftgroesse { get; set; }
    /// <summary>Hintergrund aller Zellen dieser Spalte aus dem Design (EigenesDesign.SpaltenHintergrund). null = keiner.</summary>
    public Brush? Hintergrund { get; set; }

    private TextAlignment GrundAusrichtung => Rechts ? TextAlignment.Right : Mittig ? TextAlignment.Center : TextAlignment.Left;

    /// <summary>Name einer bool-Eigenschaft der PlanZeile: wenn true, Text rechtsbündig
    /// (Name im Gruppenmodus: die Zugeteilten rechts, der AV links).</summary>
    public string? RechtsFeld { get; set; }
    private System.Reflection.PropertyInfo? _pRechts;

    /// <summary>Name einer bool-Eigenschaft der PlanZeile: wenn true, Text mittig (Team-Gruppe im Gruppenmodus).</summary>
    public string? MitteFeld { get; set; }
    private System.Reflection.PropertyInfo? _pMitte;

    /// <summary>
    /// Name einer bool-Eigenschaft der PlanZeile: wenn true, wird die zweite Zeile kursiv
    /// (bei "Eingetragen von": Datum und Uhrzeit, nur bei Serienterminen).
    /// </summary>
    public string? ZweiteZeileKursivFeld { get; set; }

    /// <summary>
    /// 1.707 (Anwender 26.12.2026, „Eingetragen von“): passt der Text nicht in die Spalte, linksbündig
    /// statt mittig (sonst wird er links UND rechts abgeschnitten). Passt er, bleibt er mittig.
    /// </summary>
    public bool LinksWennZuBreit { get; set; }

    /// <summary>1.710: Eigenschaft der Zeile (bool oder Zahl); true bzw. > 0 = dickes rotes „!“ hinter dem Text, bei einer Zahl
    /// auch die Zahl (1.712, z. B. Anzahl fehlender Rückmeldungen).</summary>
    public string? WarnFeld { get; set; }
    private System.Reflection.PropertyInfo? _pWarn;
    private static readonly Brush WarnRot = Farbumwandler.Pinsel("#E00000")!;
    private static readonly Brush ZusatzGruen = Farbumwandler.Pinsel("#1E9E3A")!;
    private System.Reflection.PropertyInfo? _pZweiteKursiv;

    /// <summary>
    /// Optional: Name einer Auswahlliste ("Org", "Gruppe", "Fahrzeug", "Erledigt").
    /// Dann gibt es beim Bearbeiten eine Liste statt eines freien Textfelds.
    /// </summary>
    public string? Auswahl { get; set; }

    /// <summary>
    /// Liefert die Einträge einer Auswahlliste für eine Zeile. Setzt das Hauptfenster,
    /// weil nur es die Datenbank kennt. Die Zeile wird mitgegeben, weil z. B. die
    /// Liste "Gruppe" nur die AV dieses Tages enthält.
    /// Nicht "static": Bei mehreren Fenstern fragt jede Spalte ihr eigenes Fenster.
    /// </summary>
    public Func<string, PlanZeile, IList<Auswahlwert>>? AuswahlLiefern { get; set; }

    /// <summary>Wird aufgerufen, wenn eine offene Liste durch einen Klick daneben zuklappt.</summary>
    public Action? KlickDaneben { get; set; }

    /// <summary>
    /// 1.289: Tooltip erst beim Zeigen holen (z. B. Änderungsverlauf aus der Datenbank bei "Eingetragen
    /// von"). Vorher für jede Zelle zu laden wäre beim Blättern zu langsam. null = kein Tooltip.
    /// </summary>
    public Func<PlanZeile, string?>? TippLiefern { get; set; }

    /// <summary>
    /// 1.636: Spalte ohne eigenen Link, aber mit Web-Adresse fürs Handy (z. B. „Produkt“ =
    /// Auftragsordner). Wird erst beim Öffnen des Tooltips gefragt; der Tooltip zeigt dann den QR-Code.
    /// </summary>
    public Func<PlanZeile, (string Titel, string? Link)>? QrLiefern { get; set; }

    /// <summary>
    /// Rechtsklick auf einen Eintrag der aufgeklappten Fahrzeugliste (1.76): Grunddaten mit diesem
    /// Fahrzeug öffnen. null = geht nicht (kein Recht 'stammdaten').
    /// </summary>
    public Action<int>? FahrzeugRechtsklick { get; set; }

    /// <summary>Einträge der aufgeklappten Liste: größere Schrift, etwas Luft (besser lesbar und klickbar).</summary>
    internal static readonly Style ListenEintragStil = BaueListenEintragStil();
    private static Style BaueListenEintragStil()
    {
        var stil = new Style(typeof(ComboBoxItem));
        stil.Setters.Add(new Setter(Control.FontSizeProperty, 14.0));
        stil.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(6, 3, 6, 3)));
        // Hintergrund aus Auswahlwert.Farbe (z. B. Fahrzeuge in der Farbe ihres Standorts)
        stil.Setters.Add(new Setter(Control.BackgroundProperty,
                                    new Binding(nameof(Auswahlwert.Farbe)) { Converter = new Farbumwandler() }));
        // 1.494: Schrift passend zum Hintergrund (dunkle Designs: sonst weiß auf hellen Standortfarben)
        stil.Setters.Add(new Setter(Control.ForegroundProperty,
                                    new Binding(nameof(Auswahlwert.Farbe)) { Converter = new SchriftZuHintergrund() }));
        // 1.285: Kopfzeile "▸ Abteilung X" fett; Leute anderer Abteilungen kursiv in der Fremd-Farbe
        var kopf = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.Kopf)), Value = true };
        kopf.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.SemiBold));
        kopf.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("FremdFarbe")));
        stil.Triggers.Add(kopf);
        // 1.438 (Wunsch): in der Liste "Gruppe" stehen die AVs des Tages fett
        var av = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.Av)), Value = true };
        av.Setters.Add(new Setter(Control.FontWeightProperty, FontWeights.Bold));
        stil.Triggers.Add(av);
        var fremd = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.FremdName)), Value = true };
        fremd.Setters.Add(new Setter(Control.FontStyleProperty, FontStyles.Italic));
        fremd.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("FremdFarbe")));
        stil.Triggers.Add(fremd);
        // Unter der Maus bzw. per Pfeiltaste markiert malt Windows die Zeile hellblau (#E5F3FB/#CCE8FF). Eine weiße
        // Schrift (z. B. bei den farbigen Erledigt-Stufen) war darauf nicht zu lesen (Live-Test 27.12.2026: 1,1 : 1).
        foreach (var dp in new[] { ComboBoxItem.IsHighlightedProperty, ListBoxItem.IsSelectedProperty })
        {
            var hell = new Trigger { Property = dp, Value = true };
            hell.Setters.Add(new Setter(Control.ForegroundProperty, new SolidColorBrush(Color.FromRgb(0x1A, 0x1A, 0x1A))));
            stil.Triggers.Add(hell);
        }
        return stil;
    }

    /// <summary>
    /// Vorlage für die Fahrzeugliste: vorne ein dicker senkrechter Strich, wenn das Fahrzeug
    /// an diesem Tag schon verplant ist. Fahrzeuge ohne Strich bekommen denselben Platz frei
    /// (unsichtbarer Strich), damit alle Namen in einer Linie stehen.
    /// VBA-Vergleich: wie ein Rahmen links an der Zelle, je nach Bedingung sichtbar.
    /// </summary>
    internal static readonly DataTemplate FahrzeugVorlage = BaueFahrzeugVorlage();
    private static DataTemplate BaueFahrzeugVorlage()
    {
        var reihe = new FrameworkElementFactory(typeof(DockPanel));
        // Maus etwas länger darüber (0,8 s): Daten des Fahrzeugs und bei wem es schon eingetragen ist
        reihe.SetValue(FrameworkElement.ToolTipProperty, new Binding(nameof(Auswahlwert.Tipp)));
        reihe.SetValue(ToolTipService.InitialShowDelayProperty, 800);
        reihe.SetValue(ToolTipService.ShowDurationProperty, 30000);
        // Damit der Hinweis überall in der Zeile kommt, nicht nur über dem Text
        reihe.SetValue(Panel.BackgroundProperty, Brushes.Transparent);

        var strich = new FrameworkElementFactory(typeof(Border));
        strich.SetValue(FrameworkElement.WidthProperty, 5.0);
        strich.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 0, 6, 0));
        strich.SetValue(Border.CornerRadiusProperty, new CornerRadius(1));
        strich.SetValue(DockPanel.DockProperty, Dock.Left);
        // Farbe wie die dunkle Leiste oben mit den Knöpfen (LeisteHintergrund, Wunsch 28.11.2026).
        // Nicht verplant: durchsichtig, der Platz bleibt aber frei.
        var strichStil = new Style(typeof(Border));
        strichStil.Setters.Add(new Setter(Border.BackgroundProperty, Brushes.Transparent));
        var wennVerplant = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.Verplant)), Value = true };
        wennVerplant.Setters.Add(new Setter(Border.BackgroundProperty, new DynamicResourceExtension("LeisteHintergrund")));
        strichStil.Triggers.Add(wennVerplant);
        // 1.285: in einer ANDEREN Abteilung verplant: dickes X statt Strich (Wunsch 04.12.2026)
        var wennFremd = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.FremdVerplant)), Value = true };
        wennFremd.Setters.Add(new Setter(Border.BackgroundProperty, Brushes.Transparent));
        wennFremd.Setters.Add(new Setter(FrameworkElement.WidthProperty, 14.0));
        wennFremd.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(-2, 0, 2, 0)));
        strichStil.Triggers.Add(wennFremd);
        strich.SetValue(FrameworkElement.StyleProperty, strichStil);
        var kreuz = new FrameworkElementFactory(typeof(TextBlock));
        kreuz.SetValue(TextBlock.TextProperty, "✖");
        kreuz.SetValue(TextBlock.FontWeightProperty, FontWeights.Black);
        kreuz.SetValue(TextBlock.FontSizeProperty, 14.0);
        kreuz.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
        kreuz.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        kreuz.SetResourceReference(TextBlock.ForegroundProperty, "LeisteHintergrund");
        kreuz.SetBinding(UIElement.VisibilityProperty,
                         new Binding(nameof(Auswahlwert.FremdVerplant)) { Converter = new BooleanToVisibilityConverter() });
        strich.AppendChild(kreuz);
        reihe.AppendChild(strich);

        var text = new FrameworkElementFactory(typeof(TextBlock));
        text.SetValue(TextBlock.TextProperty, new Binding(nameof(Auswahlwert.Anzeige)));
        text.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        // An diesem Tag nicht verfügbar (Werkstatt ...): dunkelroter Text (Wunsch 29.11.2026, 1.76)
        var textStil = new Style(typeof(TextBlock));
        var wennWeg = new DataTrigger { Binding = new Binding(nameof(Auswahlwert.NichtVerfuegbar)), Value = true };
        wennWeg.Setters.Add(new Setter(TextBlock.ForegroundProperty, new SolidColorBrush(Color.FromRgb(0xA0, 0x00, 0x00))));
        textStil.Triggers.Add(wennWeg);
        text.SetValue(FrameworkElement.StyleProperty, textStil);
        reihe.AppendChild(text);

        return new DataTemplate(typeof(Auswahlwert)) { VisualTree = reihe };
    }

    // -----------------------------------------------------------------
    //  1.285: Einträge anderer Abteilungen zum Aufklappen
    // -----------------------------------------------------------------

    /// <summary>Welche Abteilungen sind in welcher Liste aufgeklappt? Bleibt gemerkt, solange das Programm läuft.</summary>
    private static readonly HashSet<(string Liste, int Abteilung)> Aufgeklappt = new();

    /// <summary>Die sichtbaren Einträge: eigene, Kopfzeilen und die aufgeklappten fremden.</summary>
    private List<Auswahlwert> Sichtbare(IList<Auswahlwert> alle)
    {
        // 1.720: Varianten mit Ziffer am Ende (z. B. „Team2“, wenn es „Team“ gibt) stehen nicht in der Liste,
        // man tippt sie von Hand. Gefunden werden sie trotzdem (FindeInListe sucht in der ganzen Liste im Tag).
        var namen = new HashSet<string>(alle.Where(w => !w.Kopf).Select(w => w.Text), StringComparer.OrdinalIgnoreCase);
        bool Variante(Auswahlwert w) => !w.Kopf && w.Text.Length > 1 && char.IsDigit(w.Text[^1])
                                        && namen.Contains(w.Text.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'));
        if (!alle.Any(w => w.Kopf)) return alle.Where(w => !Variante(w)).ToList();
        return alle.Where(w => !Variante(w))
                   .Where(w => !w.Fremd || w.Kopf || Aufgeklappt.Contains((Auswahl!, w.AbteilungId ?? 0)))
                   .Select(w => w.Kopf ? w with { Text = (Aufgeklappt.Contains((Auswahl!, w.AbteilungId ?? 0)) ? "▾ " : "▸ ") + w.Text } : w)
                   .ToList();
    }

    /// <summary>
    /// Klick auf eine Kopfzeile klappt auf/zu (die Liste bleibt offen, nichts wird eingetragen).
    /// Mit den Pfeiltasten wird eine Kopfzeile übersprungen.
    /// VBA-Vergleich: wie eine Gliederung (+/-) in Excel, nur in der Auswahlliste.
    /// </summary>
    private void KopfzeilenEinrichten(ComboBox liste, IList<Auswahlwert> alle)
    {
        if (!alle.Any(w => w.Kopf)) return;
        bool kopfGedrueckt = false;
        liste.PreviewMouseLeftButtonDown += (_, e) =>
        {
            kopfGedrueckt = false;
            if (e.OriginalSource is not DependencyObject quelle) return;
            if (ItemsControl.ContainerFromElement(liste, quelle) is not ComboBoxItem { DataContext: Auswahlwert { Kopf: true } k }) return;
            e.Handled = true;
            kopfGedrueckt = true;
            var schluessel = (Auswahl!, k.AbteilungId ?? 0);
            if (!Aufgeklappt.Remove(schluessel)) Aufgeklappt.Add(schluessel);
            var gewaehlt = liste.SelectedItem;
            string text = liste.Text;
            liste.ItemsSource = Sichtbare(alle);
            liste.SelectedItem = gewaehlt is Auswahlwert g ? ((List<Auswahlwert>)liste.ItemsSource).FirstOrDefault(w => w.Id == g.Id && !w.Kopf) : null;
            if (liste.SelectedItem == null) liste.Text = text;
            liste.IsDropDownOpen = true;
        };
        liste.PreviewMouseLeftButtonUp += (_, e) => { if (kopfGedrueckt) { e.Handled = true; kopfGedrueckt = false; } };
        Auswahlwert? letzte = liste.SelectedItem as Auswahlwert;
        liste.SelectionChanged += (_, _) =>
        {
            if (liste.SelectedItem is Auswahlwert { Kopf: true })
                liste.Dispatcher.BeginInvoke(() =>
                {
                    var l = (List<Auswahlwert>)liste.ItemsSource;
                    // Pfeiltaste nach unten/oben: auf den nächsten echten Eintrag in dieser Richtung
                    int i = liste.SelectedIndex, vorher = letzte == null ? -1 : l.IndexOf(letzte);
                    int schritt = i >= vorher ? 1 : -1;
                    int j = i + schritt;
                    while (j >= 0 && j < l.Count && l[j].Kopf) j += schritt;
                    liste.SelectedItem = j >= 0 && j < l.Count ? l[j] : letzte;
                });
            else if (liste.SelectedItem is Auswahlwert w) letzte = w;
        };
    }

    /// <summary>
    /// Freie Textspalte mit Hervorhebung (Tätigkeit, Ort, Hinweis ...): hier gehen
    /// einzelne Wörter fett/farbig. Nicht bei Listen (Org, Fahrzeug ...) und Spalten ohne Format.
    /// </summary>
    private bool IstFormatText =>
        Auswahl == null && typeof(PlanZeile).GetProperty(Feld + "Format") != null
        && PlanerDatenbank.Spalten.TryGetValue(Feld, out var spalte) && !spalte.EndsWith("_id");

    /// <summary>Breiteste Zeile messen (wie VBA TextWidth); breiter als die Zelle -> rechtsbündig, sonst wie eingestellt.</summary>
    // 1.707: Platz = Breite der SPALTE (nicht des Textfelds, das kann so schmal sein wie sein Text), Text je Stück
    // in seiner echten Schrift gemessen (Name fett, Datum normal). 1.705 rechnete alles fett und gegen das
    // Textfeld: so sprangen auch Texte um, die gepasst hätten.
    private void ZuBreitPruefen(TextBlock text)
    {
        if (!LinksWennZuBreit || Umbruch || ActualWidth <= 0) return;
        bool vonUns = _linksVonUns.TryGetValue(text, out _);
        if (!vonUns && text.TextAlignment != TextAlignment.Center) return;   // eigene Ausrichtung der Zeile: nicht anfassen
        double dpi = VisualTreeHelper.GetDpi(text).PixelsPerDip;
        double breitest = 0, zeile = 0;
        void Messen(string stueck, TextElement teil)
        {
            var teile = stueck.Replace("\r", "").Split('\n');
            for (int i = 0; i < teile.Length; i++)
            {
                if (i > 0) { breitest = Math.Max(breitest, zeile); zeile = 0; }
                if (teile[i].Length == 0) continue;
                var schrift = new Typeface(teil.FontFamily, teil.FontStyle, teil.FontWeight, teil.FontStretch);
                zeile += new FormattedText(teile[i], System.Globalization.CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                                           schrift, teil.FontSize, Brushes.Black, dpi).WidthIncludingTrailingWhitespace;
            }
        }
        foreach (var teil in Alle(text.Inlines))
        {
            if (teil is LineBreak) { breitest = Math.Max(breitest, zeile); zeile = 0; }
            else if (teil is Run r) Messen(r.Text, r);
        }
        breitest = Math.Max(breitest, zeile);
        bool zuBreit = breitest + text.Padding.Left + text.Padding.Right > ActualWidth - 2;   // 2 = Zellrand
        if (zuBreit) { text.TextAlignment = TextAlignment.Left; _linksVonUns.AddOrUpdate(text, true); }
        else if (vonUns) { text.TextAlignment = TextAlignment.Center; _linksVonUns.Remove(text); }
    }

    private static IEnumerable<Inline> Alle(InlineCollection teile)
    {
        foreach (var t in teile)
        {
            yield return t;
            if (t is Span s) foreach (var u in Alle(s.Inlines)) yield return u;
        }
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<TextBlock, object> _linksVonUns = new();

    // Farbe von Links wie in Excel
    private static readonly Brush LinkFarbe = Farbumwandler.Pinsel("#0563C1")!;


    // -----------------------------------------------------------------
    //  GenerateElement baut den Inhalt EINER Zelle. WPF ruft das nur für
    //  Zellen auf, die gerade sichtbar sind, und benutzt sie beim
    //  Scrollen wieder (Virtualisierung).
    // -----------------------------------------------------------------
    protected override FrameworkElement GenerateElement(DataGridCell cell, object dataItem)
    {
        var text = new TextBlock
        {
            Padding = new Thickness(3, 1, 3, 1),
            VerticalAlignment = VerticalAlignment.Center,
            TextWrapping = Umbruch ? TextWrapping.Wrap : TextWrapping.NoWrap,
            TextAlignment = GrundAusrichtung
        };
        // Klick auf einen Link öffnet ihn: das macht das Hauptfenster (Plan_MausGedrueckt),
        // damit es auch in einer schon markierten Zelle klappt.

        // Schneller als Bindings: Die Zelle wird direkt im Code gefüllt, und zwar jedes Mal,
        // wenn sie eine andere Zeile zeigt (DataContextChanged). Das passiert beim Blättern,
        // beim Scrollen (WPF benutzt Zellen wieder) und nach dem Speichern (die PlanZeile wird
        // dann durch eine neue ersetzt; sie selbst ändert sich nie, deshalb reicht das).
        // Früher hatte jede Zelle rund 15 Bindings; bei ~600 sichtbaren Zellen kostete das
        // beim Wochenwechsel spürbar Zeit.
        // VBA-Vergleich: statt Formeln in jeder Zelle ein Makro, das die Werte einmal hineinschreibt.
        text.DataContextChanged += (_, e) => { Fuellen(text, e.NewValue as PlanZeile); Fuellfarbe(cell, e.NewValue as PlanZeile); ZuBreitPruefen(text); MarkiertSchrift(cell, text); };
        // 1.723 (Bericht Bedienbarkeit, Punkt 4): auf der hellblauen Markierung weiße Schrift/Haken dunkel zeigen
        cell.Selected += (_, _) => MarkiertSchrift(cell, text);
        cell.Unselected += (_, _) => { if (text.DataContext is PlanZeile z) Fuellen(text, z); };
        if (LinksWennZuBreit && !Umbruch) cell.SizeChanged += (_, _) => ZuBreitPruefen(text);   // Spaltenbreite geändert
        // 1.289: Tooltip erst beim Öffnen aus der Datenbank holen (Fuellen setzt nur einen Platzhalter)
        text.ToolTipOpening += (_, e) =>
        {
            if (ReferenceEquals(text.ToolTip, AbgeschnittenMarke))
            {
                string voll = Klartext(text);
                if (voll.Length == 0 || !IstAbgeschnitten(text, cell, voll)) { e.Handled = true; return; }
                text.ToolTip = new TextBlock { Text = voll, TextWrapping = TextWrapping.Wrap, MaxWidth = 520, Tag = AbgeschnittenMarke };
                return;
            }
            if (QrLiefern != null && text.DataContext is PlanZeile qz)
            {
                (string titel, string? qrLink) = ("", null);
                try { (titel, qrLink) = QrLiefern(qz); } catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben(f); }
                if (qrLink != null && LinkTipp.QrBild(qrLink) is { } bild)
                {
                    var stapel = new StackPanel();
                    stapel.Children.Add(new TextBlock { Text = titel });
                    stapel.Children.Add(bild);
                    stapel.Children.Add(new TextBlock { Text = "Mit der Handykamera scannen", FontSize = 10, Opacity = 0.7,
                                                        HorizontalAlignment = HorizontalAlignment.Center });
                    text.ToolTip = stapel;
                }
                else e.Handled = true;   // kein Web-Weg: kein Tooltip
                return;
            }
            if (TippLiefern == null || text.DataContext is not PlanZeile z) return;
            string? tipp = null;
            try { tipp = TippLiefern(z); } catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben(f); }
            if (Tipp(tipp) is { } inhalt) text.ToolTip = inhalt;
            else e.Handled = true;   // nichts zu zeigen
        };
        // Nach dem Zeigen wieder die Marke einsetzen, damit beim nächsten Mal neu gemessen wird (Breite kann sich ändern)
        text.ToolTipClosing += (_, _) => { if (text.ToolTip is TextBlock { Tag: var m } && ReferenceEquals(m, AbgeschnittenMarke)) text.ToolTip = AbgeschnittenMarke; };
        Fuellen(text, dataItem as PlanZeile);
        Fuellfarbe(cell, dataItem as PlanZeile);
        return text;
    }

    /// <summary>
    /// 1.191: Füllfarbe aus der Hervorhebung (Menüband › Füllfarbe) als Hintergrund der ganzen Zelle.
    /// Ohne Füllfarbe gilt wieder der Stil (Zeilenfarbe, Markierung).
    /// VBA-Vergleich: Range.Interior.Color.
    /// </summary>
    private void Fuellfarbe(DataGridCell? cell, PlanZeile? z)
    {
        if (cell == null || z == null || (_pFormat == null && Hintergrund == null)) return;
        if (_pFormat?.GetValue(z) is Hervorhebung { Hintergrund: { Length: > 0 } hex } && Farbumwandler.Pinsel(hex) is { } pinsel)
            cell.Background = pinsel;
        else if (Hintergrund != null && z.Art != Zeilenart.Tageskopf)
            cell.Background = Hintergrund;
        else if (cell.ReadLocalValue(Control.BackgroundProperty) != DependencyProperty.UnsetValue)
            cell.ClearValue(Control.BackgroundProperty);
    }

    /// <summary>
    /// Tooltip immer linksbündig. Ein einfacher Text würde die Ausrichtung der Zelle
    /// erben (bei mittigen Spalten wie Gruppe also mittig).
    /// Eine Zeile, die mit "**" beginnt, wird fett (z. B. der AV über seiner Gruppe).
    /// </summary>
    private static object? Tipp(string? text)
    {
        if (string.IsNullOrEmpty(text)) return null;
        var block = new TextBlock { TextAlignment = TextAlignment.Left };
        var zeilen = text.Split('\n');
        for (int i = 0; i < zeilen.Length; i++)
        {
            if (i > 0) block.Inlines.Add(new System.Windows.Documents.LineBreak());
            string zeile = zeilen[i];
            if (zeile.StartsWith("**"))
                block.Inlines.Add(new System.Windows.Documents.Run(zeile[2..]) { FontWeight = FontWeights.Bold });
            else
                block.Inlines.Add(new System.Windows.Documents.Run(zeile));
        }
        return block;
    }

    // Die Eigenschaften der PlanZeile, die diese Spalte braucht (einmal gesucht, dann gemerkt)
    private System.Reflection.PropertyInfo? _pText, _pFormat, _pLink, _pSchrift, _pFett, _pKursiv, _pTipp;
    private bool _gesucht, _formatText;

    private static System.Reflection.PropertyInfo? Eigenschaft(string? name) =>
        name == null ? null : typeof(PlanZeile).GetProperty(name);

    /// <summary>Schreibt Text und Aussehen einer Zeile in die Zelle (Ersatz für die früheren Bindings).</summary>
    /// <summary>
    /// Zelle markiert und die Schrift hebt sich von der Markierfarbe kaum ab (Kontrast unter 3, z. B. weißer Haken):
    /// solange dunkle Schrift. Die Markierung selbst bleibt, wie sie ist. Beim Abwählen stellt Fuellen die Farbe zurück.
    /// </summary>
    private static void MarkiertSchrift(DataGridCell cell, TextBlock text)
    {
        if (!cell.IsSelected || Markierung.GetAus(cell)) return;
        if (cell.TryFindResource("MarkierFarbe") is not SolidColorBrush mark || text.Foreground is not SolidColorBrush schrift) return;
        if (Farben.Kontrast(Farben.Leuchtdichte(schrift.Color), Farben.Leuchtdichte(mark.Color)) < 3)
            text.Foreground = Farben.Leuchtdichte(mark.Color) > 0.18 ? Brushes.Black : Brushes.White;
    }

    private void Fuellen(TextBlock text, PlanZeile? z)
    {
        if (z == null) return;   // z. B. Platzhalter von WPF beim Wiederverwenden
        if (!_gesucht)
        {
            _pText = Eigenschaft(Feld); _pFormat = Eigenschaft(Feld + "Format"); _pLink = Eigenschaft(LinkFeld);
            _pSchrift = Eigenschaft(SchriftFeld); _pFett = Eigenschaft(FettFeld); _pKursiv = Eigenschaft(KursivFeld);
            _pTipp = Eigenschaft(TippFeld); _pZweiteKursiv = Eigenschaft(ZweiteZeileKursivFeld);
            _pRechts = Eigenschaft(RechtsFeld);
            _pMitte = Eigenschaft(MitteFeld);
            _pWarn = Eigenschaft(WarnFeld);
            _formatText = IstFormatText;
            _gesucht = true;
        }
        // Rechtsbündig? Jedes Mal setzen, die Zelle wird beim Scrollen für andere Zeilen wiederverwendet
        // (seit 1.89 immer setzen: das Design kann die Ausrichtung der Spalte ändern)
        text.TextAlignment = _pRechts?.GetValue(z) is true ? TextAlignment.Right
                           : _pMitte?.GetValue(z) is true ? TextAlignment.Center : GrundAusrichtung;

        string wert = _pText?.GetValue(z)?.ToString() ?? "";
        var h = _pFormat?.GetValue(z) as Hervorhebung;
        string? link = _pLink?.GetValue(z) as string;
        bool hatLink = !string.IsNullOrEmpty(link);

        // Text (bei Textspalten auch einzelne formatierte Wörter)
        if (_formatText) RichAnzeige.Setzen(text, wert, h?.Html);
        else if (_pZweiteKursiv?.GetValue(z) is true && wert.IndexOf('\n') is int umbruch and > 0)
        {
            text.Inlines.Clear();
            // TrimEnd('\r'): Der Zeilenumbruch kann "\r\n" sein; ein übrig gebliebenes "\r"
            // würde sonst als zusätzliche Leerzeile erscheinen
            text.Inlines.Add(new System.Windows.Documents.Run(wert[..umbruch].TrimEnd('\r')));
            text.Inlines.Add(new System.Windows.Documents.LineBreak());
            text.Inlines.Add(new System.Windows.Documents.Run(wert[(umbruch + 1)..]) { FontStyle = FontStyles.Italic });
        }
        else text.Text = wert;
        switch (_pWarn?.GetValue(z))
        {
            case true:
                text.Inlines.Add(new Run(" !") { Foreground = WarnRot, FontWeight = FontWeights.Black });
                break;
            case int anzahl when anzahl > 0:
                text.Inlines.Add(new Run(" !") { Foreground = WarnRot, FontWeight = FontWeights.Black });
                text.Inlines.Add(new Run(" " + anzahl) { Foreground = WarnRot, FontWeight = FontWeights.Bold });
                break;
        }
        if (Feld != null && Erweiterungen.Rueckmeldungen.HatZellZusatz(Feld))
        {
            if (Erweiterungen.Rueckmeldungen.ZellZusatz(Feld, z, normal: true) is { } normal)
            {
                if (text.Inlines.Count == 0 && text.Text.Length > 0) { string t = text.Text; text.Inlines.Add(new Run(t)); }
                text.Inlines.Add(new Run(normal));
            }
            if (Erweiterungen.Rueckmeldungen.ZellZusatz(Feld, z) is { } zusatz)
                text.Inlines.Add(new Run(zusatz) { Foreground = ZusatzGruen, FontWeight = FontWeights.Bold });
        }
        // 1.723 (Bericht Bedienbarkeit, Punkt 12): kleines ⚠ vor dem Fahrzeug, wenn es doppelt verplant ist oder der
        // Führerschein fehlt (dann ist FahrzeugSchrift gesetzt). Nicht nur an der Farbe erkennbar. Nur Anzeige.
        // 1.740 (Anwender 27.12.2026): ⚠ HINTER dem Fahrzeug (Ende der ersten Zeile), dazu roter Rahmen (HauptFenster.xaml)
        // Anwender 27.12.2026: Old Robert (Doppelbelegung wie im Excel) ohne ⚠, dort zeigt der rote Verlauf mit gelbem Rand die Warnung
        if (Feld == "Fahrzeug" && z.FahrzeugSchrift != null && text.Inlines.FirstInline != null
            && !(z.FahrzeugDoppelt && DataGridOwner != null && Markierung.GetExcelDoppelt(DataGridOwner)))
        {
            if (text.Inlines.FirstOrDefault(i => i is LineBreak) is { } umbruchStelle)
                text.Inlines.InsertBefore(umbruchStelle, new Run(" ⚠") { FontWeight = FontWeights.Bold });
            else text.Inlines.Add(new Run(" ⚠") { FontWeight = FontWeights.Bold });
        }

        // Größe und Unterstrichen (Hervorhebung oder Link)
        // 1.187: ohne eigene Größe gilt die Schrift des Plans (Design, z. B. Old Robert 14 wie im Excel),
        // nicht mehr fest 12. Vorher waren Org, Fahrzeug, Tätigkeit, Ort, Hinweis kleiner als die Namen.
        if (h?.Groesse is int g) text.FontSize = g;
        else if (Schriftgroesse is double s) text.FontSize = s;   // 1.188: Spaltengröße aus dem Design
        else text.ClearValue(TextBlock.FontSizeProperty);
        text.TextDecorations = h?.Unterstrichen == true || hatLink ? TextDecorations.Underline : null;

        // Schriftfarbe: Hervorhebung > Link-Blau > Grundfarbe > Schwarz
        var schrift = Farbumwandler.Pinsel(h?.Schrift)
                      ?? (hatLink ? LinkFarbe : null)
                      ?? Farbumwandler.Pinsel(_pSchrift != null ? _pSchrift.GetValue(z) as string : Schriftfarbe);
        if (schrift != null) text.Foreground = schrift;
        else text.SetResourceReference(TextBlock.ForegroundProperty, "PlanSchrift");   // Design (dunkle Zeilen: hell)

        // Fett / kursiv, wenn die Hervorhebung ODER das Grundfeld es sagt
        bool fett = h?.Fett == true || (_pFett != null ? _pFett.GetValue(z) is true : ImmerFett);
        text.FontWeight = Schriftstaerke switch
        {
            // Segoe UI kennt nur Normal, Halbfett, Fett und Schwarz (Black).
            // Damit Fettes in Stufe 4 noch auffällt (Wunsch, 1.65): normal höchstens
            // Halbfett, fett immer gleich Schwarz – so bleibt ein deutlicher Abstand.
            1 => fett ? FontWeights.Black : FontWeights.Medium,
            2 => fett ? FontWeights.Black : FontWeights.SemiBold,
            _ => fett ? FontWeights.Bold : FontWeights.Normal
        };
        bool kursiv = h?.Kursiv == true || _pKursiv?.GetValue(z) is true;
        text.FontStyle = kursiv ? FontStyles.Italic : FontStyles.Normal;

        // 1.193 (Old Robert): Infozeilen wie im Excel in Arial Narrow, dunkles Blaugrau
        // (Name 10 pt fett, ID "x45" 10,5 pt normal). Nur die Spalten Name und ID.
        if (Feld is "Name" or "IdNummer")
        {
            if (z.InfoSchriftart is { } art)
            {
                // 1.194: WPF ordnet "Arial Narrow" der Familie "Arial" mit schmaler Laufweite zu. Mit dem
                // Namen "Arial Narrow" fand es nur den normalen Schnitt, fett ging verloren. Darum
                // "Arial" + Condensed: so gibt es Arial Narrow normal UND fett (wie im Excel).
                bool schmal = art.EndsWith(" Narrow", StringComparison.OrdinalIgnoreCase);
                text.FontFamily = new FontFamily((schmal ? art[..^7] : art) + ", Calibri");
                text.FontStretch = schmal ? FontStretches.Condensed : FontStretches.Normal;
                text.FontSize = Feld == "Name" ? z.InfoNameGroesse ?? text.FontSize : z.InfoIdGroesse ?? text.FontSize;
                if (Farbumwandler.Pinsel(z.InfoFarbe) is { } infoFarbe) text.Foreground = infoFarbe;
                // Lagernummer in der Infozeile linksbündig wie im Excel
                if (Feld == "IdNummer") text.TextAlignment = TextAlignment.Left;
            }
            else if (text.ReadLocalValue(TextBlock.FontFamilyProperty) != DependencyProperty.UnsetValue)
            {
                text.ClearValue(TextBlock.FontFamilyProperty);
                text.ClearValue(TextBlock.FontStretchProperty);
            }
        }

        // Link: Adresse merken (für den Klick), Hand als Mauszeiger
        if (LinkFeld != null)
        {
            text.Tag = link;
            text.Cursor = hatLink ? Cursors.Hand : null;
        }

        // Tooltip: Erklärtext oder der Link selbst
        if (_pTipp != null && TippLiefern == null) text.ToolTip = Tipp(_pTipp.GetValue(z) as string);
        else if (TippLiefern != null) text.ToolTip = z.EinsatzId != null ? "…" : null;   // Inhalt kommt beim Öffnen (1.681: auch mit TippFeld)
        else if (QrLiefern != null) text.ToolTip = !string.IsNullOrWhiteSpace(z.AuftragLink) ? "…" : null;
        else if (LinkFeld != null) text.ToolTip = hatLink ? LinkTipp.Bauen(Tipp("Klicken öffnet:\n" + link)!, link) : null;
        if (text.ToolTip == null) text.ToolTip = AbgeschnittenMarke;   // geprüft wird erst beim Zeigen (Punkt 9)
    }

    // ---- 1.723 (Bericht Bedienbarkeit, Punkt 9): abgeschnittener Text als Tooltip ------------------
    // Die Spaltenbreiten bleiben, wie jeder sie sich zieht. Passt der Text nicht hinein, zeigt die Maus
    // darüber den ganzen Text. Gemessen wird erst, wenn der Tooltip aufgehen will (kostet beim Blättern nichts).
    // VBA-Vergleich: wie ein Kommentar, der nur erscheint, wenn "####" in der Zelle stünde.
    private static readonly string AbgeschnittenMarke = new('\u2026', 1);   // eigene Instanz, nicht der Text „…“ der anderen Platzhalter

    /// <summary>Der ganze Text der Zelle (alle Stücke, Zeilenumbrüche als \n).</summary>
    private static string Klartext(TextBlock text)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var teil in Alle(text.Inlines))
        {
            if (teil is LineBreak) sb.Append('\n');
            else if (teil is Run r) sb.Append(r.Text);
        }
        return sb.ToString().Trim();
    }

    /// <summary>Passt der Text nicht in die sichtbare Zelle (zu breit oder, mit Umbruch, zu hoch)?</summary>
    private static bool IstAbgeschnitten(TextBlock text, DataGridCell cell, string voll)
    {
        double breite = Math.Min(text.ActualWidth, cell.ActualWidth) - text.Padding.Left - text.Padding.Right - 1;
        double hoehe = Math.Min(text.ActualHeight, cell.ActualHeight) - text.Padding.Top - text.Padding.Bottom;
        if (breite <= 0 || hoehe <= 0) return false;
        var schrift = new Typeface(text.FontFamily, text.FontStyle, text.FontWeight, text.FontStretch);
        var ft = new FormattedText(voll, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, schrift, text.FontSize, Brushes.Black,
                                   VisualTreeHelper.GetDpi(text).PixelsPerDip);
        if (text.TextWrapping == TextWrapping.NoWrap)
            return ft.WidthIncludingTrailingWhitespace > breite + 1;
        ft.MaxTextWidth = breite + 1;
        return ft.Height > hoehe + 2;
    }

    // -----------------------------------------------------------------
    //  Eingabefeld zum Bearbeiten einer Zelle
    // -----------------------------------------------------------------
    protected override FrameworkElement GenerateEditingElement(DataGridCell cell, object dataItem)
    {
        if (Auswahl != null && dataItem is PlanZeile zeile)
        {
            // Aufklappbare Liste. IsEditable = man darf tippen; die Liste springt
            // zum passenden Eintrag (TextSearch über die Eigenschaft "Text").
            // 1.285: Die ganze Liste (mit den Einträgen anderer Abteilungen) steht im Tag; zu sehen sind
            // fremde Einträge erst, wenn man ihre Kopfzeile "▸ Abteilung X" aufklappt.
            var alle = AuswahlLiefern?.Invoke(Auswahl, zeile) ?? new List<Auswahlwert>();
            var liste = new ComboBox
            {
                IsEditable = true,
                IsTextSearchEnabled = true,
                StaysOpenOnEdit = true,
                Tag = alle,
                Padding = new Thickness(2, 0, 2, 0),
                MinWidth = 60,
                MaxDropDownHeight = 480,
                ItemContainerStyle = ListenEintragStil,
                // Fahrzeuge: Strich vorne, wenn schon verplant (alle Namen in einer Linie)
                ItemTemplate = Auswahl == "Fahrzeug" ? FahrzeugVorlage : null
            };
            TextSearch.SetTextPath(liste, nameof(Auswahlwert.Text));
            // Vorauswahl: der Eintrag, der gerade in der Zelle steht (bei Fahrzeug die erste Zeile)
            string? jetzt = typeof(PlanZeile).GetProperty(Feld)?.GetValue(zeile) as string;
            jetzt = jetzt?.Split('\n')[0].Trim();
            // Steht schon ein fremder Eintrag drin, dessen Abteilung gleich aufgeklappt zeigen
            if (alle.FirstOrDefault(w => !w.Kopf && string.Equals(w.Text, jetzt, StringComparison.OrdinalIgnoreCase)) is { Fremd: true } schon)
                Aufgeklappt.Add((Auswahl, schon.AbteilungId ?? 0));
            liste.ItemsSource = Sichtbare(alle);
            KopfzeilenEinrichten(liste, alle);
            liste.SelectedItem = ((IList<Auswahlwert>)liste.ItemsSource)
                                 .FirstOrDefault(w => !w.Kopf && string.Equals(w.Text, jetzt, StringComparison.OrdinalIgnoreCase));
            if (liste.SelectedItem == null) liste.Text = jetzt ?? "";

            // Die Liste klappt zu:
            //  * Eintrag mit der Maus angeklickt -> gleich übernehmen (sonst müsste man noch Enter drücken)
            //  * daneben geklickt (Maustaste noch gedrückt) -> Bearbeiten beenden und den Klick
            //    an die Zelle darunter weiterreichen (sonst wären drei Klicks nötig)
            //  * Esc -> Bearbeiten abbrechen, die Zelle sieht wieder normal aus
            object? vorher = liste.SelectedItem;
            liste.DropDownClosed += (_, _) =>
            {
                var tabelle = DataGridOwner;
                if (tabelle == null) return;
                if (Mouse.LeftButton == MouseButtonState.Pressed)
                {
                    liste.Dispatcher.BeginInvoke(() => tabelle.CommitEdit(DataGridEditingUnit.Row, true));
                    liste.Dispatcher.BeginInvoke(() => KlickDaneben?.Invoke(),
                                                 System.Windows.Threading.DispatcherPriority.Background);
                }
                else if (liste.SelectedItem != null && !Equals(liste.SelectedItem, vorher))
                    liste.Dispatcher.BeginInvoke(() => tabelle.CommitEdit(DataGridEditingUnit.Row, true));
                else if (Keyboard.IsKeyDown(Key.Escape))
                    liste.Dispatcher.BeginInvoke(() => tabelle.CancelEdit(DataGridEditingUnit.Row));
            };

            // Rechtsklick auf ein Fahrzeug in der offenen Liste: Liste zu, Bearbeiten abbrechen
            // (nichts wird eingetragen), dann die Grunddaten dieses Fahrzeugs öffnen (Wunsch 29.11.2026).
            // Klicks in der aufgeklappten Liste kommen auch bei der ComboBox an (die Liste ist ihr "Kind").
            if (Auswahl == "Fahrzeug")
                liste.PreviewMouseRightButtonUp += (_, e) =>
                {
                    if (FahrzeugRechtsklick is not { } oeffnen || e.OriginalSource is not DependencyObject quelle) return;
                    if (ItemsControl.ContainerFromElement(liste, quelle) is not ComboBoxItem { DataContext: Auswahlwert f }) return;
                    e.Handled = true;
                    liste.IsDropDownOpen = false;
                    DataGridOwner?.CancelEdit(DataGridEditingUnit.Row);
                    liste.Dispatcher.BeginInvoke(() => oeffnen(f.Id), System.Windows.Threading.DispatcherPriority.Background);
                };

            // Zelle leer machen (Entf oder Rücktaste):
            // Eine offene Liste merkt sich den markierten Eintrag und würde ihn bei Enter
            // wieder übernehmen (dann stünde der alte Eintrag wieder drin). Darum: sobald
            // die Zelle leer ist, Auswahl wegnehmen und die Liste schließen.
            // VBA-Vergleich: im Change-Ereignis "If Me.Text = "" Then ListIndex = -1: DropDown schließen".
            void LeerUndZu()
            {
                if (liste.Text.Trim().Length > 0) return;
                liste.SelectedItem = null;
                liste.IsDropDownOpen = false;   // schließen ohne den markierten Eintrag zu übernehmen
                liste.Text = "";
            }
            // 1.737 (Live-Test 27.12.2026): Variante an einen Eintrag angehängt („Team“ + „2“) ging verloren. Die
            // Variante steht nicht in der sichtbaren Liste; beim Schließen holte die Liste den markierten Eintrag
            // („Team“) zurück. Jetzt: Steht genau eine versteckte Variante im Text, kommt sie vor Enter/Tab/Wegklicken
            // in die Liste und wird gewählt. VBA-Vergleich: vor dem Speichern den getippten Wert in die Liste aufnehmen.
            void VarianteUebernehmen()
            {
                string t = liste.Text.Trim();
                if (t.Length == 0 || liste.ItemsSource is not IList<Auswahlwert> sichtbar) return;
                if (sichtbar.Any(w => !w.Kopf && w.Text.Equals(t, StringComparison.OrdinalIgnoreCase))) return;
                var versteckt = alle.FirstOrDefault(w => !w.Kopf && w.Text.Equals(t, StringComparison.OrdinalIgnoreCase));
                if (versteckt == null)
                {
                    // Nachttest 28.12.2026 (Punkt 54): „team2“ getippt + Enter bei offener Liste speicherte still den
                    // markierten Eintrag („AV“). Ohne genauen Treffer: zuklappen und den getippten Text behalten, dann
                    // meldet Plan_CellEditEnding „steht nicht in der Liste“ wie sonst auch.
                    if (liste.IsDropDownOpen || liste.SelectedItem is Auswahlwert { } w0 && !w0.Text.Equals(t, StringComparison.OrdinalIgnoreCase))
                    {
                        liste.IsDropDownOpen = false;
                        liste.SelectedItem = null;
                        liste.Text = t;
                    }
                    return;
                }
                // 1.740 (Anwender 27.12.2026: „Team“ gewählt + „2“ angehängt ging immer noch nicht): Bei offener Liste
                // übernimmt die ComboBox bei Enter den markierten Eintrag („Team“) und überschreibt die Variante.
                // Darum erst zuklappen, dann die Variante wählen (zugeklappt nimmt Enter nichts mehr aus der Liste).
                liste.IsDropDownOpen = false;
                liste.ItemsSource = sichtbar.Append(versteckt).ToList();
                liste.SelectedItem = versteckt;
            }
            liste.PreviewLostKeyboardFocus += (_, e) =>
            {
                if (e.NewFocus is DependencyObject neu && (ReferenceEquals(neu, liste) || liste.IsAncestorOf(neu))) return;
                VarianteUebernehmen();
            };
            liste.PreviewKeyDown += (_, e) =>
            {
                if (e.Key is Key.Enter or Key.Tab) VarianteUebernehmen();
                // Alt+Pfeil bei offener Liste: Windows würde sie schließen und dabei den gerade markierten Eintrag
                // übernehmen (Live-Test 27.12.2026: F2, Alt+Pfeil runter setzte gleich ✔!). Alt+Pfeil runter lässt
                // die Liste offen, Alt+Pfeil hoch schließt sie ohne Änderung.
                if (e.Key == Key.System && e.SystemKey is Key.Down or Key.Up && liste.IsDropDownOpen)
                {
                    e.Handled = true;
                    if (e.SystemKey == Key.Up) { liste.SelectedItem = vorher; liste.IsDropDownOpen = false; DataGridOwner?.CancelEdit(DataGridEditingUnit.Row); }
                    return;
                }
                if (e.Key is Key.Delete or Key.Back)
                {
                    // Erst die Taste wirken lassen (Text löschen), dann nachsehen, ob die Zelle leer ist
                    liste.Dispatcher.BeginInvoke(LeerUndZu, System.Windows.Threading.DispatcherPriority.Input);
                }
                else if (e.Key == Key.Enter && liste.Text.Trim().Length == 0)
                {
                    // Leere Zelle + Enter: selbst speichern und eine Zeile tiefer gehen,
                    // damit die Liste nichts mehr dazwischen zurückholen kann.
                    e.Handled = true;
                    LeerUndZu();
                    var tabelle = DataGridOwner;
                    if (tabelle == null) return;
                    var zeileJetzt = tabelle.CurrentCell.Item;
                    var spalteJetzt = tabelle.CurrentCell.Column;
                    tabelle.CommitEdit(DataGridEditingUnit.Cell, true);
                    tabelle.CommitEdit(DataGridEditingUnit.Row, true);
                    int nr = tabelle.Items.IndexOf(zeileJetzt);
                    if (nr >= 0 && nr + 1 < tabelle.Items.Count && spalteJetzt != null)
                        tabelle.Dispatcher.BeginInvoke(() =>
                        {
                            // Nach dem Speichern wurde die Zeile evtl. ausgetauscht: per Nummer weiter
                            if (nr + 1 >= tabelle.Items.Count) return;
                            tabelle.CurrentCell = new DataGridCellInfo(tabelle.Items[nr + 1], spalteJetzt);
                            tabelle.SelectedCells.Clear();
                            tabelle.SelectedCells.Add(tabelle.CurrentCell);
                        }, System.Windows.Threading.DispatcherPriority.Background);
                }
                else if (e.Key == Key.Tab && liste.Text.Trim().Length == 0)
                    LeerUndZu();   // Tab läuft danach normal weiter
            };
            return liste;
        }

        // Textspalten mit Hervorhebung: Eingabefeld, das einzelne Wörter formatieren kann
        if (IstFormatText)
        {
            var editor = new RichEditor();
            RichText.Fuellen(editor,
                typeof(PlanZeile).GetProperty(Feld)?.GetValue(dataItem) as string,
                (typeof(PlanZeile).GetProperty(Feld + "Format")?.GetValue(dataItem) as Hervorhebung)?.Html);
            return editor;
        }

        // Freies Textfeld. Der Text kommt aus dem Feld der PlanZeile (nur lesen: OneWay),
        // zurückgeschrieben wird über die Datenbank.
        var feld = new TextBox
        {
            Padding = new Thickness(1, 0, 1, 0),
            BorderThickness = new Thickness(0),
            VerticalContentAlignment = VerticalAlignment.Center,
            TextWrapping = Umbruch ? TextWrapping.Wrap : TextWrapping.NoWrap,
            TextAlignment = GrundAusrichtung,
            AcceptsReturn = false,
            AcceptsTab = false
        };
        // Der jetzige Text der Zelle. Bewusst ohne Binding: Zurückgeschrieben wird nicht
        // in die PlanZeile, sondern über die Datenbank (Hauptfenster, Plan_CellEditEnding).
        feld.Text = typeof(PlanZeile).GetProperty(Feld)?.GetValue(dataItem) as string ?? "";
        feld.PreviewKeyDown += AltEnterNeueZeile;
        return feld;
    }

    /// <summary>Alt + Enter: neue Zeile in der Zelle, wie in Excel. Enter allein speichert.</summary>
    private static void AltEnterNeueZeile(object sender, KeyEventArgs e)
    {
        if (sender is TextBox feld && e.Key == Key.System && e.SystemKey == Key.Enter)
        {
            int pos = feld.CaretIndex;
            feld.Text = feld.Text.Insert(pos, Environment.NewLine);
            feld.CaretIndex = pos + Environment.NewLine.Length;
            e.Handled = true;
        }
    }

    /// <summary>
    /// Wird aufgerufen, wenn das Bearbeiten beginnt. Hat man einfach losgetippt,
    /// soll der getippte Buchstabe im Feld stehen (wie in Excel: Tippen ersetzt den Inhalt).
    /// Für Textfelder macht das die eingebaute Textspalte schon richtig (base).
    /// </summary>
    protected override object PrepareCellForEdit(FrameworkElement editingElement, RoutedEventArgs editingEventArgs)
    {
        if (editingElement is RichEditor editor)
        {
            editor.Focus();
            if (editingEventArgs is TextCompositionEventArgs zeichen && !string.IsNullOrEmpty(zeichen.Text))
            {
                // Losgetippt: der Buchstabe ersetzt den Inhalt (wie in Excel)
                RichText.Fuellen(editor, zeichen.Text, null);
                editor.CaretPosition = editor.Document.ContentEnd;
            }
            else if (editingEventArgs is MouseButtonEventArgs maus)
            {
                // Zweiter Klick in die Zelle: Cursor dorthin, wo geklickt wurde
                editor.Dispatcher.BeginInvoke(() =>
                {
                    editor.CaretPosition = editor.GetPositionFromPoint(maus.GetPosition(editor), true)
                                           ?? editor.Document.ContentEnd;
                }, System.Windows.Threading.DispatcherPriority.Loaded);
            }
            else
            {
                editor.CaretPosition = editor.Document.ContentEnd;   // F2: Cursor ans Ende
            }
            return "";
        }
        if (editingElement is not ComboBox liste)
            return base.PrepareCellForEdit(editingElement, editingEventArgs);

        liste.Focus();
        liste.IsDropDownOpen = true;
        if (editingEventArgs is TextCompositionEventArgs getippt && !string.IsNullOrEmpty(getippt.Text))
        {
            // Erst nach dem Aufbau des Textfelds in der Liste setzen, sonst geht der Buchstabe verloren
            liste.Dispatcher.BeginInvoke(() =>
            {
                liste.Text = getippt.Text;
                if (liste.Template.FindName("PART_EditableTextBox", liste) is TextBox innen)
                    innen.CaretIndex = innen.Text.Length;
            }, System.Windows.Threading.DispatcherPriority.Input);
        }
        return liste.Text;
    }


    // -----------------------------------------------------------------
    //  Klick auf einen Link: im Browser öffnen.
    //  Nur Web-Adressen (http/https), damit kein Klick ein Programm startet.
    //  VBA-Vergleich: ThisWorkbook.FollowHyperlink Adresse
    // -----------------------------------------------------------------
    internal static void LinkOeffnen(string? adresse)
    {
        if (string.IsNullOrWhiteSpace(adresse)) return;

        // Nur Webseiten, Telefon (tel:) und E-Mail (mailto:) – nie Dateien oder Programme
        if (!Textformat.LinkErlaubt(adresse) || !Uri.TryCreate(adresse.Trim(), UriKind.Absolute, out var uri))
        {
            Meldung.Show("Dieser Link ist keine Web-, Telefon- oder E-Mail-Adresse und wird deshalb nicht geöffnet:\n\n" + adresse,
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        try
        {
            // UseShellExecute = "mit dem Standardprogramm öffnen": Browser, Outlook (mailto),
            // Teams oder Telefon-App (tel)
            string ziel = uri.Scheme is "http" or "https" ? uri.AbsoluteUri : adresse.Trim();
            Process.Start(new ProcessStartInfo(ziel) { UseShellExecute = true });
        }
        catch (Exception fehler)
        {
            Meldung.Show("Der Link konnte nicht geöffnet werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler),
                            "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }
}
