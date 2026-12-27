// =====================================================================
//  EigenesDesignFenster.cs – Fenster "Eigene Einstellungen" (1.83)
// =====================================================================
//  Aufbau (Wunsch: "schön und übersichtlich, leicht zu bedienen"):
//    oben:   Vorlage wählen | Laden | Speichern unter … | Löschen | Alles zurücksetzen
//    Mitte:  Karten nebeneinander (rutschen bei schmalem Fenster untereinander):
//            Rahmen und Menüs · Tabelle · Markierungen · Wochentage ·
//            Besondere Farben · Plangruppen · Org-Werte
//    unten:  Übernehmen | Abbrechen
//  Jede Farbe: Name, Farbfeld (Klick = Farbrad), ↺ = zurück auf Standard.
//  Jede Änderung ist sofort im Planer zu sehen (Vorschau); "Abbrechen"
//  stellt alles zurück.
//  VBA-Vergleich: ein UserForm mit Frames, je Frame ein Thema.
// =====================================================================

using Wochenplaner.Daten;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public sealed class EigenesDesignFenster : Window
{
    private EigenesDesign _d;
    private readonly IReadOnlyDictionary<string, string> _standard;
    private readonly IReadOnlyDictionary<string, (string Kopf, string KopfSchrift, string Linie, string Schrift, double Groesse)> _grund;
    private readonly string _standardDesign;
    private readonly string _ordner;
    private readonly Action<EigenesDesign> _vorschau;
    private readonly List<string> _plangruppen, _orgs;
    private readonly WrapPanel _karten = new() { Orientation = Orientation.Horizontal };
    private readonly ComboBox _vorlagen = new() { Width = 220, Margin = new Thickness(6, 0, 6, 0), VerticalContentAlignment = VerticalAlignment.Center };
    private bool _baut;   // true, solange die Felder gefüllt werden (keine Vorschau auslösen)

    /// <summary>Was nach "Übernehmen" gilt (inklusive Rahmen).</summary>
    public EigenesDesign Ergebnis => _d.Kopie();

    /// <summary>
    /// true = beim Schließen übernehmen. 1.88 (Wunsch): Schließen (X, Esc) übernimmt einfach,
    /// nur "Abbrechen" stellt alles zurück.
    /// </summary>
    public bool Uebernommen { get; private set; } = true;

    /// <summary>1.106: "Für alle Fenster übernehmen" gedrückt.</summary>
    public bool FuerAlle { get; private set; }

    // Schriften: oben die bewährten (gibt es auf jedem Firmenrechner, eine Vorlage sieht also beim
    // Kollegen gleich aus), darunter alle anderen, die auf diesem Rechner installiert sind (1.84).
    // Fehlt eine Schrift beim Kollegen, nimmt der Planer dort Segoe UI.
    private static readonly string[] Empfohlen = { "Segoe UI", "Calibri", "Arial", "Verdana", "Tahoma", "Cambria", "Consolas" };

    private static List<string> Schriften(string aktuell)
    {
        var installiert = Fonts.SystemFontFamilies.Select(f => f.Source).Distinct().OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();
        // Ganz oben die Schriften der Designpakete (z. B. eine Hausschrift), wenn auf diesem Rechner installiert
        var liste = installiert.Where(n => DesignPakete.Schriften.Any(s => n.StartsWith(s, StringComparison.OrdinalIgnoreCase))).ToList();
        liste.AddRange(Empfohlen.Where(e => !liste.Contains(e)));
        if (!liste.Contains(aktuell)) liste.Add(aktuell);   // z. B. Schrift aus einem Design, auch wenn nicht installiert
        liste.Add("──────────");
        liste.AddRange(installiert.Where(n => !liste.Contains(n)));
        return liste;
    }
    private static readonly double[] Groessen = { 10, 11, 12, 13, 14, 15, 16, 17, 18, 20 };
    private static readonly string[] Breiten = { "schmal", "mittel", "breit" };

    public EigenesDesignFenster(EigenesDesign start, IReadOnlyDictionary<string, string> standard,
                                List<string> plangruppen, List<string> orgs,
                                IReadOnlyDictionary<string, (string, string, string, string, double)> grund,
                                string standardDesign, string ordner, Action<EigenesDesign> vorschau,
                                IReadOnlyList<string>? rotation = null, Action<List<string>>? rotationSetzen = null)
    {
        Wischen.Einschalten(this);   // Bildlauf mit dem Finger
        _wechsel = rotation?.ToList() ?? new List<string>();
        _rotationSetzen = rotationSetzen;
        _d = start.Kopie();
        _standard = standard;
        _plangruppen = plangruppen;
        _orgs = orgs;
        _grund = grund;
        _standardDesign = standardDesign;
        _ordner = ordner;
        _vorschau = vorschau;

        Title = "Designs";
        // Nicht größer als der Bildschirm (Laptop)
        Width = Math.Min(1120, SystemParameters.WorkArea.Width - 40);
        Height = Math.Min(820, SystemParameters.WorkArea.Height - 40);
        MinWidth = 420;
        MinHeight = 400;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);
        PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape) Close(); };

        // ---- oben: Vorlagen ----
        // 1.88: "Alles zurücksetzen" ganz rechts (Wunsch), der Rest links
        var oben = new DockPanel { Margin = new Thickness(14, 12, 14, 6), LastChildFill = true };
        var obenLinks = new WrapPanel();
        var zuruecksetzen = Knopf("Alles zurücksetzen", () =>
        {
            // 1.97 (Wunsch): wirklich alles zurück, auch Komplett-Design und Rahmen = "Robert Reload"
            _d = KomplettDesigns.Alle[0].MitFarben(_standard);
            Neu();
        }, "Alles auf Standard: Robert Reloaded (dunkle Leisten, Farben aus der Datenbank)");
        zuruecksetzen.VerticalAlignment = VerticalAlignment.Top;
        DockPanel.SetDock(zuruecksetzen, Dock.Right);
        oben.Children.Add(zuruecksetzen);
        oben.Children.Add(obenLinks);
        obenLinks.Children.Add(Text("Vorlage:", leise: true));
        obenLinks.Children.Add(_vorlagen);
        obenLinks.Children.Add(Knopf("Laden", VorlageLaden, "Die gewählte Vorlage übernehmen (Vorschau, erst „Übernehmen“ speichert)"));
        obenLinks.Children.Add(Knopf("Speichern unter …", VorlageSpeichern, "Alles hier (auch Rahmen und Menüs) als Vorlage speichern"));
        obenLinks.Children.Add(Knopf("Löschen", VorlageLoeschen, "Die gewählte Vorlage löschen"));
        obenLinks.Children.Add(Knopf("Als Design exportieren …", DesignExportieren,
            "Alles hier (Rahmen, Farben, Eckbild, Hintergrundbild) als eine Datei .plandesign speichern, zum Weitergeben an Kollegen"));
        VorlagenFuellen();

        // ---- unten: Übernehmen / Abbrechen ----
        var unten = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(14, 8, 14, 12) };
        var ok = Knopf("Übernehmen", () => { Uebernommen = true; Close(); }, "Speichern und schließen");
        ok.IsDefault = true;
        ok.FontWeight = FontWeights.SemiBold;
        unten.Children.Add(ok);
        unten.Children.Add(Knopf("Für alle Fenster übernehmen", () => { Uebernommen = true; FuerAlle = true; Close(); },
                                 "Dieses Design (auch Rahmen und Menüs) in allen offenen Planerfenstern einstellen"));
        unten.Children.Add(Knopf("Abbrechen", () => { Uebernommen = false; Close(); }, "Alles wie vorher"));

        var rollen = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = _karten, Padding = new Thickness(8, 0, 8, 0) };
        var aussen = new DockPanel();
        DockPanel.SetDock(oben, Dock.Top);
        DockPanel.SetDock(unten, Dock.Bottom);
        aussen.Children.Add(oben);
        aussen.Children.Add(unten);
        aussen.Children.Add(rollen);
        Content = aussen;

        KartenBauen();
    }

    // =================================================================
    //  Karten
    // =================================================================

    private void Neu()
    {
        KartenBauen();
        Geaendert();
    }

    private void Geaendert()
    {
        if (!_baut) _vorschau(_d.Kopie());
    }

    private void KartenBauen()
    {
        _baut = true;
        _karten.Children.Clear();
        var g = _grund.TryGetValue(_d.Grunddesign ?? _standardDesign, out var gw) ? gw : _grund[_standardDesign];

        // ---- Rahmen und Menüs ----
        WrapPanel RahmenKacheln(IEnumerable<Rahmenstil> stile)
        {
        var rahmen = new WrapPanel();
        foreach (var stil in stile)
        {
            bool aktiv = stil.Name == (_d.Rahmen ?? Rahmenfarben.Alle[0].Name);
            var k = new Button
            {
                Width = 102, Height = 46, Margin = new Thickness(0, 0, 6, 6), Cursor = Cursors.Hand,
                Background = Farbumwandler.Pinsel(stil.Leiste), Foreground = Farbumwandler.Pinsel(stil.Schrift),
                BorderBrush = aktiv ? Rahmenfarben.Pinsel("AktivFarbe") : Farbumwandler.Pinsel(stil.KnopfRand),
                BorderThickness = new Thickness(aktiv ? 3 : 1),
                Template = FlacherKnopf(),
                ToolTip = stil.Name + " – Leisten, Knöpfe und Menüs",
                Content = new StackPanel
                {
                    Children =
                    {
                        new TextBlock { Text = stil.Name, FontSize = 12, FontWeight = aktiv ? FontWeights.Bold : FontWeights.Normal,
                                        HorizontalAlignment = HorizontalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis },
                        new Border { Height = 5, Width = 60, Margin = new Thickness(0, 5, 0, 0), CornerRadius = new CornerRadius(2),
                                     Background = Farbumwandler.Pinsel(stil.Knopf), BorderBrush = Farbumwandler.Pinsel(stil.Akzent),
                                     BorderThickness = new Thickness(0, 0, 0, 2) }
                    }
                }
            };
            k.Click += (_, _) => { _d.Rahmen = stil.Name; Neu(); };
            rahmen.Children.Add(k);
        }
        return rahmen;
        }
        // 1.97: höchstens drei Reihen, dann scrollen
        Karte("Rahmen und Menüs", MitAlleKnopf("Rahmen", Begrenzt(RahmenKacheln(Rahmenfarben.Alle.Where(x => x.Gruppe == null)), 3 * 52)), breit: true);
        // ---- Komplett-Designs (1.84): alles auf einmal als Ausgangspunkt laden ----
        WrapPanel KomplettKacheln(IEnumerable<KomplettDesign> designs)
        {
        var komplett = new WrapPanel();
        foreach (var kd in designs)
        {
            var stil = Rahmenfarben.Alle.FirstOrDefault(s => s.Name == kd.Werte.Rahmen) ?? Rahmenfarben.Alle[0];
            var tagStreifen = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 5, 0, 0) };
            foreach (var t in new[] { "farbe_montag", "farbe_dienstag", "farbe_mittwoch", "farbe_donnerstag", "farbe_freitag", "farbe_samstag", "farbe_sonntag" })
                tagStreifen.Children.Add(new Border { Width = 10, Height = 6, Margin = new Thickness(1, 0, 1, 0),
                                               Background = Farbumwandler.Pinsel(kd.Werte.Farben.GetValueOrDefault(t, _standard.GetValueOrDefault(t, "#FFFFFF"))) });
            var k = new Button
            {
                Width = 150, Height = 56, Margin = new Thickness(0, 0, 6, 6), Cursor = Cursors.Hand,
                Background = Farbumwandler.Pinsel(stil.Leiste), Foreground = Farbumwandler.Pinsel(stil.Schrift),
                BorderBrush = KomplettDesigns.KopfPinsel(kd.Werte) ?? Farbumwandler.Pinsel(kd.Werte.Kopf ?? stil.Akzent), BorderThickness = new Thickness(0, 4, 0, 0),
                Template = FlacherKnopf(), ToolTip = kd.Beschreibung + "\n\nKlick = als Ausgangspunkt laden (Vorschau), danach kann man alles anpassen.",
                Content = new StackPanel
                {
                    Children =
                    {
                        new TextBlock { Text = kd.Name, FontSize = 12, HorizontalAlignment = HorizontalAlignment.Center },
                        tagStreifen
                    }
                }
            };
            // Das Komplett-Design, das gerade gilt: Rahmen in der Aktiv-Farbe, fett, und beim Öffnen sichtbar
            // gerollt (die Liste zeigt nur zwei Reihen). Wie bei den Rahmen-Kacheln.
            if (kd.Name == _d.Vorlage && !_wechselWaehlen)
            {
                k.BorderBrush = Rahmenfarben.Pinsel("AktivFarbe");
                k.BorderThickness = new Thickness(3);
                if (((StackPanel)k.Content).Children[0] is TextBlock name) name.FontWeight = FontWeights.Bold;
                k.ToolTip = "Gerade aktiv: " + kd.Name + "\n\n" + k.ToolTip;
                k.Loaded += (_, _) => k.BringIntoView();
            }
            bool imWechsel = _wechsel.Contains(kd.Name);
            if (imWechsel)
            {
                // Kennzeichen oben rechts: dieses Design ist im Wechsel
                var inhalt = (UIElement)k.Content;
                k.Content = null;
                var mitZeichen = new Grid();
                mitZeichen.Children.Add(inhalt);
                mitZeichen.Children.Add(new TextBlock
                {
                    Text = _wechselWaehlen ? "✓" : "⟳", FontSize = 13, FontWeight = FontWeights.Bold,
                    HorizontalAlignment = HorizontalAlignment.Right, VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, -2, 6, 0)
                });
                mitZeichen.Width = 150;
                k.Content = mitZeichen;
            }
            if (_wechselWaehlen)
            {
                k.Opacity = imWechsel ? 1 : 0.55;
                k.ToolTip = kd.Beschreibung + "\n\nKlick = ins Rotieren aufnehmen oder herausnehmen.";
                k.Click += (_, _) =>
                {
                    if (!_wechsel.Remove(kd.Name)) _wechsel.Add(kd.Name);
                    Dispatcher.BeginInvoke(KartenBauen);
                };
            }
            else k.Click += (_, _) => { _d = kd.MitFarben(_standard); Neu(); };
            komplett.Children.Add(k);
        }
        return komplett;
        }
        Karte(_d.Vorlage is { } aktivesDesign && KomplettDesigns.Alle.Any(x => x.Name == aktivesDesign) ? $"Komplett-Designs – aktiv: {aktivesDesign}" : "Komplett-Designs", MitAlleKnopf("Komplett", Begrenzt(KomplettKacheln(KomplettDesigns.Alle.Where(x => x.Gruppe == null)), 2 * 62), WechselKnoepfe()), breit: true);

        // ---- Tabelle ----
        var tabelle = new StackPanel();
        var grundBox = Auswahl(_grund.Keys, _d.Grunddesign ?? _standardDesign, w => { _d.Grunddesign = w; Neu(); });
        tabelle.Children.Add(Zeile("Grunddesign", grundBox, "Die festen Designs als Ausgangspunkt"));
        tabelle.Children.Add(Zeile("Schriftart", Auswahl(Schriften(_d.Schrift ?? g.Schrift), _d.Schrift ?? g.Schrift,
                                                       w => { if (w.StartsWith('─')) return; _d.Schrift = w == g.Schrift ? null : w; Geaendert(); })));
        tabelle.Children.Add(Zeile("Schriftgröße", Auswahl(Groessen.Select(x => x.ToString()), (_d.Groesse ?? g.Groesse).ToString(),
                                                         w => { double z = double.Parse(w); _d.Groesse = z == g.Groesse ? null : z; Geaendert(); })));
        tabelle.Children.Add(FarbZeile("Spaltenkopf", () => _d.Kopf, v => _d.Kopf = v, g.Kopf));
        tabelle.Children.Add(FarbZeile("Schrift im Spaltenkopf", () => _d.KopfSchrift, v => _d.KopfSchrift = v, g.KopfSchrift));
        tabelle.Children.Add(FarbZeile("Linien (Gitternetz)", () => _d.Linie, v => _d.Linie = v, g.Linie));
        var gitter = new CheckBox { Content = Umbruch("Gitternetz ganz ausblenden"), IsChecked = _d.GitterAus, Margin = new Thickness(0, 8, 0, 0) };
        gitter.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        gitter.Click += (_, _) => { _d.GitterAus = gitter.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(gitter);
        var flach = new CheckBox { Content = Umbruch("Flach, ohne 3D-Kanten"), IsChecked = _d.Flach, Margin = new Thickness(0, 6, 0, 0) };
        flach.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        flach.Click += (_, _) => { _d.Flach = flach.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(flach);
        var senkrecht = new CheckBox { Content = Umbruch("Wochentag senkrecht im Streifen links"), IsChecked = _d.TagSenkrecht, Margin = new Thickness(0, 6, 0, 0) };
        senkrecht.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        senkrecht.Click += (_, _) => { _d.TagSenkrecht = senkrecht.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(senkrecht);
        var rechts = new CheckBox { Content = Umbruch("Farbstreifen des Wochentags auch rechts"), IsChecked = _d.RandRechts, Margin = new Thickness(0, 6, 0, 0) };
        rechts.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        rechts.Click += (_, _) => { _d.RandRechts = rechts.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(rechts);
        var excel = new CheckBox { Content = Umbruch("Markieren mit grünem Rahmen, Zellen behalten ihre Farbe"), IsChecked = _d.ExcelMarkierung, Margin = new Thickness(0, 6, 0, 0) };
        excel.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        var zeileDazu = new CheckBox { Content = Umbruch("dazu Rahmen um die ganze Zeile"), IsChecked = _d.ZeilenRahmenDazu, Margin = new Thickness(20, 4, 0, 0), IsEnabled = _d.ExcelMarkierung };
        zeileDazu.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        excel.Click += (_, _) => { _d.ExcelMarkierung = excel.IsChecked == true; zeileDazu.IsEnabled = _d.ExcelMarkierung; Geaendert(); };
        zeileDazu.Click += (_, _) => { _d.ZeilenRahmenDazu = zeileDazu.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(excel);
        tabelle.Children.Add(zeileDazu);
        var doppelt = new CheckBox { Content = Umbruch("Doppelt belegte Fahrzeuge mit Verlauf und gelbem Rand"), IsChecked = _d.ExcelDoppelt, Margin = new Thickness(0, 6, 0, 0) };
        doppelt.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        doppelt.Click += (_, _) => { _d.ExcelDoppelt = doppelt.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(doppelt);
        var info = new CheckBox { Content = Umbruch("Infozeilen fett ohne „Info“ („Nordhafen“ statt „Info Nordhafen“ kursiv)"), IsChecked = _d.InfoWieExcel, Margin = new Thickness(0, 6, 0, 0) };
        info.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        info.Click += (_, _) => { _d.InfoWieExcel = info.IsChecked == true; Geaendert(); };
        tabelle.Children.Add(info);
        Karte("Tabelle", tabelle);

        // ---- Markierungen ----
        var mark = new StackPanel();
        mark.Children.Add(FarbZeile("Markierte Zelle", () => _d.Markierung, v => _d.Markierung = v, "#CCE8FF"));
        mark.Children.Add(FarbZeile("Me-Markierung", () => _d.MeStrich, v => _d.MeStrich = v, "#E00000"));
        mark.Children.Add(BreitenZeile("Breite Me-Markierung", () => _d.MeBreite, v => _d.MeBreite = v));
        mark.Children.Add(FarbZeile("Aktive Zeile (Rahmen)", () => _d.AktiveZeile, v => _d.AktiveZeile = v, "#1F3864"));
        mark.Children.Add(BreitenZeile("Breite aktive Zeile", () => _d.AktiveBreite, v => _d.AktiveBreite = v));
        mark.Children.Add(FarbZeile("Ohne AV (Rahmen)", () => _d.OhneAv, v => _d.OhneAv = v, "#FF8C00"));
        Karte("Markierungen", mark);

        // ---- Wochentage ----
        var tage = new StackPanel();
        foreach (var (schluessel, name) in new[] { ("farbe_montag", "Montag"), ("farbe_dienstag", "Dienstag"), ("farbe_mittwoch", "Mittwoch"),
                                                    ("farbe_donnerstag", "Donnerstag"), ("farbe_freitag", "Freitag"),
                                                    ("farbe_samstag", "Samstag"), ("farbe_sonntag", "Sonntag") })
            tage.Children.Add(PlanFarbZeile(name, schluessel));
        Karte("Wochentage", tage);

        // ---- 1.102: Eckbild (Wunsch: im freien Feld ein Bild hochladen) ----
        Karte("Eckbild unten rechts", EckbildFeld());
        Karte("Hintergrundbild", HintergrundbildFeld());

        // ---- Plangruppen, darunter die besonderen Farben (1.102 zusammengelegt) ----
        var gruppen = new StackPanel();
        foreach (var name in _plangruppen) gruppen.Children.Add(PlanFarbZeile(name, EigeneFarbe.Plangruppe(name)));
        var unterTitel = new TextBlock { Text = "Besondere Farben", FontSize = 15, FontWeight = FontWeights.SemiBold,
                                         Margin = new Thickness(0, _plangruppen.Count > 0 ? 14 : 0, 0, 8) };
        unterTitel.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchrift");
        gruppen.Children.Add(unterTitel);
        gruppen.Children.Add(PlanFarbZeile("Name bei " + Erweiterungen.Dienst.Name, "farbe_bereitschaft_name"));
        gruppen.Children.Add(PlanFarbZeile("Fahrzeug doppelt belegt", "farbe_doppelbelegung"));
        Karte(_plangruppen.Count > 0 ? "Plangruppen (Zeilen)" : "Besondere Farben", gruppen);

        // ---- Org-Werte ----
        if (_orgs.Count > 0)
        {
            var org = new StackPanel();
            foreach (var name in _orgs) org.Children.Add(PlanFarbZeile(name, EigeneFarbe.Org(name)));
            Karte("Org-Werte (Zelle Org)", org);
        }

        // ---- ganz unten: eigene Plugins und Designs (nur für mich, EigeneErweiterungen.cs) ----
        // Nach Hinzufügen/Entfernen eines Designs alle Karten neu bauen, damit es oben in der Liste steht.
        Karte("Nur für mich: eigene Plugins und Designs", new EigeneErweiterungen(() => Dispatcher.BeginInvoke(KartenBauen)));
        _baut = false;
    }

    /// <summary>
    /// Feld für das Eckbild: zeigt das Bild, das gerade gilt. Bild hineinziehen oder anklicken
    /// (Datei auswählen). Darunter: "Kein Bild" und "Wie Rahmenstil".
    /// </summary>
    private FrameworkElement EckbildFeld()
    {
        var stil = Rahmenfarben.Alle.FirstOrDefault(s => s.Name == _d.Rahmen);
        string? wert = _d.Eckbild ?? (stil?.Maskottchen is { } m ? Eckbild.Eingebaut + m : null);
        void Setzen(string? neu) { _d.Eckbild = neu; Neu(); }
        var flaeche = BildAblage(wert, d => Setzen(d), "Eckbild auswählen",
            "Bild hierher ziehen oder klicken: steht dann unten rechts auf dem Rand des Planers (etwa 15 % der Fensterhöhe)");

        var knoepfe = new WrapPanel { Margin = new Thickness(0, 8, 0, 0) };
        knoepfe.Children.Add(Knopf("Kein Bild", () => Setzen(""), "Kein Bild unten rechts"));
        knoepfe.Children.Add(Knopf("Wie Rahmenstil", () => Setzen(null), "Das Bild des Rahmenstils, sonst keins"));
        var stapel = new StackPanel();
        stapel.Children.Add(flaeche);
        stapel.Children.Add(knoepfe);
        return stapel;
    }

    /// <summary>
    /// Feld für ein großes Bild hinter dem ganzen Plan (Wunsch 04.12.2026: "neben dem Eckbild auch
    /// ein Hintergrundbild"). Damit man es sieht, müssen die Zeilen etwas durchsichtig sein:
    /// dafür der Regler darunter (wie beim Design Glas).
    /// VBA-Vergleich: wie ein Hintergrundbild im Excel-Blatt (Seitenlayout › Hintergrund).
    /// </summary>
    private FrameworkElement HintergrundbildFeld()
    {
        void Setzen(string? neu)
        {
            _d.PlanBild = neu;
            if (neu != null)
            {
                _d.PlanBildFuellen = true;                                   // eigenes Bild: ganze Fläche füllen
                if (_d.ZeilenDeckkraft > 0.75) _d.ZeilenDeckkraft = 0.75;    // sonst sieht man es kaum
            }
            Neu();
        }
        var flaeche = BildAblage(_d.PlanBild, d => Setzen(d), "Hintergrundbild auswählen",
            "Bild hierher ziehen oder klicken: liegt dann groß hinter dem ganzen Plan");

        var stapel = new StackPanel();
        stapel.Children.Add(flaeche);
        var knoepfe = new WrapPanel { Margin = new Thickness(0, 8, 0, 0) };
        knoepfe.Children.Add(Knopf("Kein Bild", () => Setzen(null), "Kein Bild hinter dem Plan"));
        stapel.Children.Add(knoepfe);

        var fuellen = new CheckBox { Content = Umbruch("Ganze Fläche füllen (sonst mittig, ganz sichtbar)"), IsChecked = _d.PlanBildFuellen, Margin = new Thickness(0, 8, 0, 0) };
        fuellen.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        fuellen.Click += (_, _) => { _d.PlanBildFuellen = fuellen.IsChecked == true; Geaendert(); };
        stapel.Children.Add(fuellen);

        // Regler: wie deckend die Zeilen sind (100 % = Bild nur in den Lücken, 30 % = Bild scheint stark durch)
        var titel = Text("", leise: true);
        titel.Margin = new Thickness(0, 10, 0, 2);
        void TitelSetzen() => titel.Text = $"Zeilen deckend: {Math.Round(_d.ZeilenDeckkraft * 100)} %";
        TitelSetzen();
        var regler = new Slider { Minimum = 0.2, Maximum = 1, Value = _d.ZeilenDeckkraft, SmallChange = 0.05, LargeChange = 0.1,
                                  IsSnapToTickEnabled = true, TickFrequency = 0.05, Width = 220, HorizontalAlignment = HorizontalAlignment.Left,
                                  ToolTip = "Weniger deckend = das Hintergrundbild scheint durch die Zeilen" };
        regler.ValueChanged += (_, e) => { _d.ZeilenDeckkraft = Math.Round(e.NewValue, 2); TitelSetzen(); Geaendert(); };
        stapel.Children.Add(titel);
        stapel.Children.Add(regler);
        return stapel;
    }

    /// <summary>
    /// Ablage für ein Bild: zeigt das Bild, nimmt eine Datei per Hineinziehen oder Klick (Dateiauswahl).
    /// Die Datei wird in den Ordner "Eckbilder" neben planer.ansicht.json kopiert, damit sie auch
    /// dann noch da ist, wenn das Original verschoben wird.
    /// </summary>
    private Border BildAblage(string? wert, Action<string> genommen, string dialogTitel, string tooltip)
    {
        var bild = new Image { Source = Eckbild.Laden(wert), Stretch = Stretch.Uniform, MaxHeight = 190, Margin = new Thickness(6) };
        var hinweis = Text(wert == null || bild.Source == null ? "Bild hierher ziehen\noder klicken" : "", leise: true);
        hinweis.TextAlignment = TextAlignment.Center;
        hinweis.HorizontalAlignment = HorizontalAlignment.Center;
        hinweis.VerticalAlignment = VerticalAlignment.Center;
        var flaeche = new Border
        {
            Height = 200, CornerRadius = new CornerRadius(6), BorderThickness = new Thickness(2), Cursor = Cursors.Hand,
            AllowDrop = true, Background = Brushes.Transparent, ToolTip = tooltip,
            Child = new Grid { Children = { bild, hinweis } }
        };
        flaeche.SetResourceReference(Border.BorderBrushProperty, "KnopfRand");

        void DateiNehmen(string datei)
        {
            if (!Eckbild.Endungen.Contains(System.IO.Path.GetExtension(datei).ToLowerInvariant())) return;
            try
            {
                string ordner = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(_ordner) ?? AppContext.BaseDirectory, "Eckbilder");
                genommen(Eckbild.Uebernehmen(datei, ordner));
            }
            catch (Exception ex) { MessageBox.Show(this, "Das Bild konnte nicht übernommen werden:\n" + Fehlerprotokoll.Verstaendlich(ex), "Bild"); }
        }
        flaeche.MouseLeftButtonUp += (_, _) =>
        {
            var dlg = new Microsoft.Win32.OpenFileDialog { Title = dialogTitel, Filter = "Bilder|*.png;*.jpg;*.jpeg;*.gif;*.bmp" };
            if (dlg.ShowDialog(this) == true) DateiNehmen(dlg.FileName);
        };
        flaeche.DragOver += (_, e) =>
        {
            e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            e.Handled = true;
        };
        flaeche.Drop += (_, e) =>
        {
            if (e.Data.GetData(DataFormats.FileDrop) is string[] { Length: > 0 } dateien) DateiNehmen(dateien[0]);
        };
        return flaeche;
    }

    /// <summary>Eine Karte: Überschrift, darunter der Inhalt, abgerundeter Kasten.</summary>
    /// <summary>Bereich mit höchstens dieser Höhe, darüber scrollt er (das Mausrad scrollt am Ende außen weiter).</summary>
    private static ScrollViewer Begrenzt(UIElement inhalt, double hoehe)
    {
        var sv = new ScrollViewer { Content = inhalt, MaxHeight = hoehe, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                                    HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled };
        sv.PreviewMouseWheel += (s, e) =>
        {
            var v = (ScrollViewer)s;
            bool amEnde = e.Delta < 0 ? v.VerticalOffset >= v.ScrollableHeight : v.VerticalOffset <= 0;
            if (!amEnde) return;
            e.Handled = true;   // an den äußeren Bildlauf weitergeben
            var weiter = new MouseWheelEventArgs(e.MouseDevice, e.Timestamp, e.Delta) { RoutedEvent = UIElement.MouseWheelEvent };
            (VisualTreeHelper.GetParent(v) as UIElement)?.RaiseEvent(weiter);
        };
        return sv;
    }

    // ---- Komplett-Designs im Wechsel ----
    private readonly List<string> _wechsel;
    private readonly Action<List<string>>? _rotationSetzen;
    private bool _wechselWaehlen;

    /// <summary>
    /// "Rotieren …": danach wählt ein Klick auf die Kacheln aus, welche Designs im Wechsel sind.
    /// "Fertig" merkt die Auswahl; dieses Planer-Fenster bekommt dann bei jedem Öffnen das nächste davon ("Für alle Fenster übernehmen" = alle Fenster).
    /// </summary>
    private Button[] WechselKnoepfe()
    {
        // Läuft eine Rotation, gibt es darunter einen eigenen Knopf zum Abschalten
        if (_wechselWaehlen || _wechsel.Count < 2) return new[] { WechselKnopf() };
        var aus = new Button { Content = "Rotieren aus", Cursor = Cursors.Hand,
                               ToolTip = "Rotation für dieses Fenster abschalten: es behält das jetzige Design." };
        Knoepfe.Klein(aus);
        aus.SetResourceReference(StyleProperty, "DunklerKnopf");
        aus.Click += (_, _) =>
        {
            _wechsel.Clear();
            _rotationSetzen?.Invoke(new List<string>());
            Dispatcher.BeginInvoke(KartenBauen);
        };
        return new[] { WechselKnopf(), aus };
    }

    /// <summary>Schließen mit Übernehmen, während noch Designs für die Rotation gewählt werden: zählt wie "Fertig".</summary>
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        if (Uebernommen && _wechselWaehlen) WechselAbschliessen();
        base.OnClosing(e);
    }

    private void WechselAbschliessen()
    {
        _rotationSetzen?.Invoke(_wechsel.Count >= 2 ? _wechsel.ToList() : new List<string>());
        if (_wechsel.Count < 2) _wechsel.Clear();
        _wechselWaehlen = false;
    }

    private Button WechselKnopf()
    {
        var knopf = new Button
        {
            Content = _wechselWaehlen ? $"Fertig ({_wechsel.Count})" : _wechsel.Count >= 2 ? $"Rotieren ({_wechsel.Count}) …" : "Rotieren …",
            Cursor = Cursors.Hand,
            ToolTip = _wechselWaehlen
                ? "Fertig: die markierten Designs rotieren. Weniger als zwei markiert = Rotieren aus."
                : "Designs rotieren: mehrere Komplett-Designs auswählen. Dieses Planer-Fenster bekommt bei jedem Öffnen (auch beim Start) das nächste davon. Mit „Für alle Fenster übernehmen“ gilt es für alle Fenster."
        };
        Knoepfe.Klein(knopf);
        knopf.SetResourceReference(StyleProperty, "DunklerKnopf");
        if (_wechselWaehlen) Knoepfe.Haupt(knopf);
        knopf.Click += (_, _) =>
        {
            if (_wechselWaehlen) WechselAbschliessen();
            else _wechselWaehlen = true;
            Dispatcher.BeginInvoke(KartenBauen);
        };
        return knopf;
    }

    /// <summary>
    /// 1.118: Knopf "Alle ▾" unter einem begrenzten Bereich: klappt ihn ganz auf (alle Designs auf einmal),
    /// "Weniger ▴" wieder zu. 1.127: bleibt offen, solange das Fenster offen ist (auch wenn die Karten
    /// nach einem Klick neu gebaut werden); beim nächsten Öffnen ist er wieder begrenzt.
    /// </summary>
    private readonly HashSet<string> _aufgeklappt = new();

    private FrameworkElement MitAlleKnopf(string schluessel, ScrollViewer bereich, Button[]? zusatz = null)
    {
        double begrenzt = bereich.MaxHeight;
        if (_aufgeklappt.Contains(schluessel)) bereich.MaxHeight = double.PositiveInfinity;
        // rechts unten neben dem Bereich (Markierung im Screenshot 29.11.2026)
        DockPanel? reihe = null;
        var knopf = new Button { Content = double.IsInfinity(bereich.MaxHeight) ? "Weniger ▴" : "Alle ▾", Margin = new Thickness(8, 0, 0, 6),
                                 VerticalAlignment = VerticalAlignment.Bottom, MinWidth = 80, Cursor = Cursors.Hand,
                                 ToolTip = "Alle auf einmal zeigen (ohne Bildlauf)" };
        Knoepfe.Klein(knopf);
        knopf.SetResourceReference(StyleProperty, "DunklerKnopf");
        knopf.Click += (_, _) =>
        {
            bool zu = double.IsInfinity(bereich.MaxHeight);
            bereich.MaxHeight = zu ? begrenzt : double.PositiveInfinity;
            knopf.Content = zu ? "Alle ▾" : "Weniger ▴";
            if (zu)
            {
                bereich.ScrollToTop(); _aufgeklappt.Remove(schluessel);
                // nach dem Zuklappen wieder zu diesem Bereich (samt Überschrift) springen, nicht unten im Fenster bleiben
                reihe!.Dispatcher.BeginInvoke(() => reihe.BringIntoView(new Rect(0, -40, reihe.ActualWidth, reihe.ActualHeight + 40)),
                                              System.Windows.Threading.DispatcherPriority.Loaded);
            }
            else _aufgeklappt.Add(schluessel);
        };
        // Knopf nur zeigen, wenn wirklich mehr da ist, als in den Bereich passt.
        // 1.127: auch bei ScrollChanged prüfen; die Inhaltshöhe steht erst nach dem ersten Aufbau fest,
        // die Größe des Bereichs ändert sich danach nicht mehr (darum kam der Knopf erst beim Ziehen am Fenster)
        void Pruefen() =>
            knopf.Visibility = double.IsInfinity(bereich.MaxHeight) || bereich.ExtentHeight > bereich.ViewportHeight + 1
                ? Visibility.Visible : Visibility.Collapsed;
        bereich.SizeChanged += (_, _) => Pruefen();
        bereich.ScrollChanged += (_, _) => Pruefen();
        bereich.Loaded += (_, _) => bereich.Dispatcher.BeginInvoke(Pruefen, System.Windows.Threading.DispatcherPriority.Loaded);
        reihe = new DockPanel();
        var rechts = new StackPanel { VerticalAlignment = VerticalAlignment.Bottom };
        foreach (var z in zusatz ?? Array.Empty<Button>())
        {
            z.Margin = new Thickness(8, 0, 0, 6);
            z.MinWidth = 80;
            rechts.Children.Add(z);
        }
        rechts.Children.Add(knopf);
        DockPanel.SetDock(rechts, Dock.Right);
        reihe.Children.Add(rechts);
        reihe.Children.Add(bereich);
        return reihe;
    }

    private void Karte(string titel, UIElement inhalt, bool breit = false)
    {
        var kopf = new TextBlock { Text = titel, FontSize = 15, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 8) };
        kopf.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchrift");
        var stapel = new StackPanel();
        stapel.Children.Add(kopf);
        stapel.Children.Add(inhalt);
        var rand = new Border
        {
            Child = stapel, CornerRadius = new CornerRadius(6), Padding = new Thickness(14, 10, 14, 12),
            Margin = new Thickness(6), Width = breit ? 1066 : 340, BorderThickness = new Thickness(1)
        };
        rand.SetResourceReference(Border.BackgroundProperty, "FeldHintergrund");
        rand.SetResourceReference(Border.BorderBrushProperty, "MenueRand");
        // Schmales Fenster: die breite Karte passt sich an
        if (breit) _karten.SizeChanged += (_, _) => rand.Width = Math.Max(300, Math.Min(1066, _karten.ActualWidth - 16));
        _karten.Children.Add(rand);
    }

    // =================================================================
    //  Bausteine
    // =================================================================

    /// <summary>Farbe im Plan (Schlüssel wie in EigeneFarbe): Standard kommt aus der Datenbank.</summary>
    private FrameworkElement PlanFarbZeile(string text, string schluessel) =>
        FarbZeile(text,
                  () => _d.Farben.TryGetValue(schluessel, out var f) ? f : null,
                  v => { if (v == null) _d.Farben.Remove(schluessel); else _d.Farben[schluessel] = v; },
                  _standard.TryGetValue(schluessel, out var s) ? s : "#FFFFFF");

    /// <summary>Name | Farbfeld (Klick = Farbrad) | ↺ (zurück auf Standard, nur wenn eigene Farbe gesetzt).</summary>
    private FrameworkElement FarbZeile(string text, Func<string?> lesen, Action<string?> setzen, string standard)
    {
        var raster = new Grid { Margin = new Thickness(0, 3, 0, 3) };
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(30) });

        var name = Text(text);
        var feld = new Border
        {
            Width = 64, Height = 24, CornerRadius = new CornerRadius(3), BorderThickness = new Thickness(1), Cursor = Cursors.Hand,
            ToolTip = "Klicken: Farbe auswählen"
        };
        feld.SetResourceReference(Border.BorderBrushProperty, "KnopfRand");
        var zurueck = Knopf("↺", () => { }, "Zurück auf Standard");
        zurueck.Padding = new Thickness(5, 0, 5, 1);
        zurueck.Margin = new Thickness(6, 0, 0, 0);

        void Zeigen()
        {
            string? eigen = lesen();
            feld.Background = Farbumwandler.Pinsel(eigen ?? standard);
            zurueck.Visibility = eigen != null ? Visibility.Visible : Visibility.Hidden;
            name.FontStyle = eigen != null ? FontStyles.Normal : FontStyles.Italic;
            name.ToolTip = eigen != null ? $"Eigene Farbe {eigen} (Standard {standard})" : $"Standard {standard}";
        }
        feld.MouseLeftButtonUp += (_, _) =>
        {
            if (FarbAuswahl.Waehlen(this, lesen() ?? standard) is not { } neu) return;
            setzen(string.Equals(neu, standard, StringComparison.OrdinalIgnoreCase) ? null : neu.ToUpperInvariant());
            Zeigen();
            Geaendert();
        };
        zurueck.Click += (_, _) => { setzen(null); Zeigen(); Geaendert(); };
        Zeigen();

        Grid.SetColumn(feld, 1);
        Grid.SetColumn(zurueck, 2);
        raster.Children.Add(name);
        raster.Children.Add(feld);
        raster.Children.Add(zurueck);
        return raster;
    }

    /// <summary>Drei Knöpfe schmal | mittel | breit, der gewählte hervorgehoben.</summary>
    private FrameworkElement BreitenZeile(string text, Func<int> lesen, Action<int> setzen)
    {
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal };
        void Markieren()
        {
            for (int i = 0; i < knoepfe.Children.Count; i++)
                if (knoepfe.Children[i] is Button k)
                {
                    bool an = i == Math.Clamp(lesen(), 0, 2);
                    if (an) k.SetResourceReference(Control.BorderBrushProperty, "AktivFarbe"); else k.SetResourceReference(Control.BorderBrushProperty, "KnopfRand");
                    k.BorderThickness = new Thickness(an ? 2 : 1);
                    k.FontWeight = an ? FontWeights.Bold : FontWeights.Normal;
                }
        }
        for (int i = 0; i < 3; i++)
        {
            int stufe = i;
            var k = Knopf(Breiten[i], () => { setzen(stufe); Markieren(); Geaendert(); }, null);
            k.Padding = new Thickness(8, 2, 8, 2);
            k.Margin = new Thickness(0, 0, 4, 0);
            knoepfe.Children.Add(k);
        }
        Markieren();
        return Zeile(text, knoepfe);
    }

    private FrameworkElement Zeile(string text, FrameworkElement feld, string? tipp = null)
    {
        var raster = new Grid { Margin = new Thickness(0, 3, 0, 3), ToolTip = tipp };
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        Grid.SetColumn(feld, 1);
        raster.Children.Add(Text(text));
        raster.Children.Add(feld);
        return raster;
    }

    private static ComboBox Auswahl(IEnumerable<string> werte, string aktuell, Action<string> gewaehlt)
    {
        var box = new ComboBox { Width = 150, ItemsSource = werte.ToList() };
        box.SelectedItem = ((List<string>)box.ItemsSource).FirstOrDefault(w => w == aktuell);
        box.SelectionChanged += (_, _) => { if (box.SelectedItem is string w) gewaehlt(w); };
        return box;
    }

    private static TextBlock Text(string text, bool leise = false)
    {
        var t = new TextBlock { Text = text, VerticalAlignment = VerticalAlignment.Center, FontSize = 13 };
        t.SetResourceReference(TextBlock.ForegroundProperty, leise ? "LeisteSchriftLeise" : "LeisteSchrift");
        return t;
    }

    private static Button Knopf(string text, Action klick, string? tipp)
    {
        var k = new Button { Content = text, ToolTip = tipp, Margin = new Thickness(0, 0, 6, 0) };
        k.SetResourceReference(StyleProperty, "DunklerKnopf");
        Knoepfe.Normal(k);
        k.Click += (_, _) => klick();
        return k;
    }

    /// <summary>Knopf ohne Windows-Aussehen: nur Fläche + Rand (für die Rahmen-Vorschau).</summary>
    private static ControlTemplate FlacherKnopf()
    {
        var rand = new FrameworkElementFactory(typeof(Border));
        rand.SetValue(Border.CornerRadiusProperty, new CornerRadius(4));
        rand.SetBinding(Border.BackgroundProperty, new System.Windows.Data.Binding("Background") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        rand.SetBinding(Border.BorderBrushProperty, new System.Windows.Data.Binding("BorderBrush") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        rand.SetBinding(Border.BorderThicknessProperty, new System.Windows.Data.Binding("BorderThickness") { RelativeSource = System.Windows.Data.RelativeSource.TemplatedParent });
        var inhalt = new FrameworkElementFactory(typeof(ContentPresenter));
        inhalt.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
        inhalt.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
        rand.AppendChild(inhalt);
        return new ControlTemplate(typeof(Button)) { VisualTree = rand };
    }

    // =================================================================
    //  Vorlagen (je Vorlage eine Datei <Name>.json im Ordner Designvorlagen)
    // =================================================================

    private static readonly JsonSerializerOptions JsonOptionen = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull
    };

    private void VorlagenFuellen(string? waehlen = null)
    {
        var namen = new List<string>();
        try
        {
            if (Directory.Exists(_ordner))
                namen = Directory.GetFiles(_ordner, "*.json").Select(Path.GetFileNameWithoutExtension).OfType<string>()
                                 .OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();
        }
        catch { }
        _vorlagen.ItemsSource = namen;
        _vorlagen.SelectedItem = waehlen != null && namen.Contains(waehlen) ? waehlen : namen.FirstOrDefault();
        _vorlagen.IsEnabled = namen.Count > 0;
    }

    private string DateiVon(string name) => Path.Combine(_ordner, name + ".json");

    private void VorlageLaden()
    {
        if (_vorlagen.SelectedItem is not string name) return;
        try
        {
            var geladen = JsonSerializer.Deserialize<EigenesDesign>(File.ReadAllText(DateiVon(name)));
            if (geladen == null) return;
            geladen.Rahmen ??= _d.Rahmen;   // Vorlage ohne Rahmen: Rahmen bleibt
            _d = geladen;
            Neu();
        }
        catch (Exception f)
        {
            Meldung.Show(this, "Die Vorlage konnte nicht geladen werden:\n" + Fehlerprotokoll.Verstaendlich(f), "Vorlage", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void VorlageSpeichern()
    {
        string? name = Eingabe.Frage(this, "Name der Vorlage (z. B. „Hell mit großen Markierungen“):", "Vorlage speichern",
                                     _vorlagen.SelectedItem as string ?? "", 60, "Speichern");
        if (string.IsNullOrWhiteSpace(name)) return;
        name = string.Concat(name.Trim().Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
        try
        {
            Directory.CreateDirectory(_ordner);
            string datei = DateiVon(name);
            if (File.Exists(datei) && Meldung.Show(this, $"Die Vorlage „{name}“ gibt es schon. Überschreiben?", "Vorlage speichern",
                                                   MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Überschreiben", "Abbrechen" }) != MessageBoxResult.Yes) return;
            File.WriteAllText(datei, JsonSerializer.Serialize(_d, JsonOptionen));
            VorlagenFuellen(name);
        }
        catch (Exception f)
        {
            Meldung.Show(this, "Die Vorlage konnte nicht gespeichert werden:\n" + Fehlerprotokoll.Verstaendlich(f), "Vorlage", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    /// <summary>
    /// "Als Design exportieren …" (Wunsch 04.12.2026): das, was gerade eingestellt ist, als
    /// Design-Datei (.plandesign) speichern. Ein Kollege spielt sie über
    /// "Nur für mich: eigene Plugins und Designs › Design oder Paket hinzufügen …" ein und hat
    /// dann dieses Design in der Liste der Komplett-Designs. Eckbild und Hintergrundbild stecken
    /// als Text in der Datei, der passende Rahmenstil auch.
    /// Plangruppen- und Org-Farben kommen NICHT mit: die gehören zur Abteilung und kommen beim
    /// Kollegen aus seiner Datenbank.
    /// VBA-Vergleich: wie "Design speichern" in Office (.thmx), das man weitergeben kann.
    /// </summary>
    private void DesignExportieren()
    {
        string vorschlag = _vorlagen.SelectedItem as string ?? (Environment.UserName + "s Design");
        string? name = Eingabe.Frage(this, "Name des Designs (so steht es beim Kollegen in der Liste):", "Design exportieren", vorschlag, 40, "Exportieren");
        if (string.IsNullOrWhiteSpace(name)) return;
        name = name.Trim();
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Design exportieren", Filter = "Design (*.plandesign)|*.plandesign",
            FileName = string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c)) + DesignPakete.EndungEinzeln
        };
        if (dlg.ShowDialog(this) != true) return;
        try
        {
            var werte = _d.Kopie();
            werte.Vorlage = null;
            foreach (var k in werte.Farben.Keys.Where(k => k.StartsWith("plangruppe:") || k.StartsWith("org:")).ToList())
                werte.Farben.Remove(k);
            var design = new KomplettDesign(name, "Eigenes Design (exportiert am " + DateTime.Now.ToString("dd.MM.yyyy") + ")", werte, null);
            var paket = DesignPakete.Zusammenstellen(name, design.Beschreibung, Environment.UserName,
                                                     new[] { design }, Array.Empty<Rahmenstil>());
            File.WriteAllBytes(dlg.FileName, DesignPakete.Speichern(paket));
            Meldung.Show(this, $"Gespeichert:\n{dlg.FileName}\n\nDer Kollege spielt die Datei unten unter „Nur für mich: eigene Plugins und Designs“ " +
                               "mit „Design oder Paket hinzufügen …“ ein.", "Design exportieren", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f)
        {
            Daten.Fehlerprotokoll.Schreiben(f);
            Meldung.Show(this, "Das Design konnte nicht exportiert werden:\n" + Fehlerprotokoll.Verstaendlich(f), "Design exportieren", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void VorlageLoeschen()
    {
        if (_vorlagen.SelectedItem is not string name) return;
        if (Meldung.Show(this, $"Vorlage „{name}“ löschen?", "Vorlage löschen", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Löschen", "Abbrechen" }) != MessageBoxResult.Yes) return;
        try { File.Delete(DateiVon(name)); } catch { }
        VorlagenFuellen();
    }

    /// <summary>
    /// 1.186: Häkchen-Text, der in eine zweite Zeile umbricht, statt rechts abgeschnitten zu werden
    /// (Wunsch 30.11.2026). Eine TextBlock-Beschriftung kann umbrechen, ein reiner Text nicht.
    /// </summary>
    private static TextBlock Umbruch(string text) => new() { Text = text, TextWrapping = TextWrapping.Wrap };
}
