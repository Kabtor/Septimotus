// =====================================================================
//  HauptFenster.Report.cs – Report (Zahnrad › Report …), 1.128
// =====================================================================
//  Oben einen Zeitraum wählen, dann je Team-Org (Haken "Team" bei der
//  Org, z. B. Team) eine Karte:
//    * an wie vielen Tagen gearbeitet wurde,
//    * an wie vielen Werktagen (Mo–Fr ohne Feiertage) keine Arbeit war,
//    * darunter, was Plugins anhängen (z. B. die Team-Arbeiten aus der
//      Auftragsliste, Erweiterungen/ReportErweiterung.cs),
//  und eine Karte "Fahrzeuge": wie viele Tage jedes Fahrzeug im Einsatz war.
//  Die Regeln, was zählt, stehen in Daten/PlanerDatenbank.Report.cs.
//  Wird später erweitert (Wunsch 29.11.2026).
//  Ändert man Von/Bis oder drückt eine Schnellwahl, rechnet der Report
//  gleich neu (kein Knopf "Auswerten" mehr).
//  VBA-Vergleich: wie ein Auswertungsblatt, dessen Worksheet_Change bei
//  jeder Datumsänderung neu rechnet.
// =====================================================================
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private static int _reportZoom = 100;   // Strg + Mausrad im Report-Fenster (nur diese Sitzung)

    private void ReportZeigen()
    {
        if (_db == null) return;
        var db = _db;
        // Farben dieses Planerfensters zuerst ins Programm holen: auch die Karten der Plugins lesen sie dort.
        Rahmenfarben.Anwenden(_rahmen, alleNeu: false);
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var akzent = (Brush)Application.Current.FindResource("Akzent");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var fenster = new Window
        {
            // Anwender 27.12.2026: von Haus aus höher, damit man mehr sieht (höchstens so hoch wie der Bildschirm)
            Title = "Report", Width = 640, Height = Math.Max(680, Math.Min(1000, SystemParameters.WorkArea.Height - 60)), MinWidth = 600, MinHeight = 360,
            ShowInTaskbar = false, Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        ImDesign(fenster);

        // ---- Zeitraum ----------------------------------------------------
        var heute = Heute();
        var von = new TextBox { FontSize = 13, Padding = new Thickness(3), Text = Datumshilfe.Anzeige(new DateOnly(heute.Year, 1, 1)) };
        var bis = new TextBox { FontSize = 13, Padding = new Thickness(3), Text = Datumshilfe.Anzeige(heute) };
        System.Windows.Automation.AutomationProperties.SetName(von, "Zeitraum von");   // Nachttest 28.12.2026 (Punkt 58)
        System.Windows.Automation.AutomationProperties.SetName(bis, "Zeitraum bis");
        foreach (var feld in new[] { von, bis }) FeldImDesign(feld);
        Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>> feiertage = (a, b) => db.LadeFeiertage(a, b);

        FrameworkElement Beschriftet(string text, FrameworkElement feld, double breite)
        {
            var teil = new StackPanel { Width = breite, Margin = new Thickness(0, 0, 10, 0) };
            teil.Children.Add(new TextBlock { Text = text, Foreground = leise, FontSize = 12, Margin = new Thickness(1, 0, 0, 2) });
            teil.Children.Add(feld);
            return teil;
        }
        // Anwender 27.12.2026: kein Knopf „Auswerten“ mehr. Von/Bis ändern rechnet nach kurzer Pause neu
        // (damit nicht bei jeder getippten Ziffer), Enter sofort. Schnellwahl in derselben Zeile.
        var zeitraum = new WrapPanel();
        zeitraum.Children.Add(Beschriftet("Von", KalenderFeld.Bauen(von, feiertage, Heute), 150));
        zeitraum.Children.Add(Beschriftet("Bis", KalenderFeld.Bauen(bis, feiertage, Heute), 150));
        var warten = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(700) };
        bool selbstGesetzt = false;      // Auswerten schreibt das Datum schön formatiert zurück: das nicht als Änderung zählen
        void Geaendert()
        {
            if (selbstGesetzt || !fenster.IsLoaded) return;
            warten.Stop(); warten.Start();
        }

        // 1.132 (Wunsch): Umschalter unter dem Zeitraum, je Team-Org eine Karte und die Karte "Fahrzeuge"
        var teamOrgs = _teamOrgs.ToList();
        // 1.742 (Anwender 27.12.2026): eine Karte je Grund-Org, Varianten (Team2, Team3) zählen dort mit
        var karten = TeamOrgGruppe.NurGrund(teamOrgs).Select(o => (Name: o, Inhalt: new StackPanel())).ToList();
        karten.Add(("Fahrzeuge", new StackPanel()));
        int fahrzeugNr = karten.Count - 1;
        // 1.745: Karten der Plugins (z. B. „Aufträge“) hinter „Fahrzeuge“
        var pluginKarten = ReportErweiterung.Karten.ToList();
        foreach (var pk in pluginKarten) karten.Add((pk.Name, new StackPanel()));
        var pluginKartenTexte = new List<ReportAbschnitt>();   // 1.746: Abschnitt merken, Text erst beim Kopieren holen
        var ergebnis = new Border { Margin = new Thickness(0, 12, 0, 0), Child = karten[0].Inhalt };
        ReportErgebnis? letztes = null;
        // Kopiertext der Plugin-Abschnitte je Team-Org (für "Kopieren (für Excel)")
        var pluginTexte = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        // Anwender 27.12.2026: Karten als Reiter wie in den Grunddaten (Mitarbeiter, Fahrzeuge … Einstellungen)
        var umschalter = new TabControl
        {
            Background = Brushes.Transparent, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(0),
            BorderBrush = (Brush)Application.Current.FindResource("LeisteSchriftLeise"), Margin = new Thickness(0, 10, 0, 0)
        };
        var reiterStil = (Style)Application.Current.FindResource("DunklerReiter");
        void Karte(int nr)
        {
            ergebnis.Child = karten[nr].Inhalt;
            // 1.745: eine Plugin-Karte darf das Fenster breiter wünschen (z. B. drei Spalten), höchstens so breit wie der Bildschirm
            if (nr > fahrzeugNr && pluginKarten[nr - fahrzeugNr - 1].Breite is > 0 and var w && fenster.Width < w)
            {
                double frei = SystemParameters.WorkArea.Width - 20;
                double neu = Math.Min(w, frei);
                fenster.Left = Math.Max(SystemParameters.WorkArea.Left + 10, fenster.Left - (neu - fenster.Width) / 2);
                fenster.Width = neu;
            }
        }
        foreach (var (name, _) in karten) umschalter.Items.Add(new TabItem { Header = name, Style = reiterStil });
        umschalter.SelectionChanged += (_, e) => { if (e.OriginalSource == umschalter && umschalter.SelectedIndex >= 0) Karte(umschalter.SelectedIndex); };
        umschalter.SelectedIndex = 0;
        Karte(0);

        // Schnellwahl (in der Zeile mit Von/Bis)
        // Anwender 28.12.2026: die vier Knöpfe bleiben immer nebeneinander; reicht die Breite nicht, rutschen sie
        // nur gemeinsam unter Von/Bis (ein Block in der WrapPanel-Zeile statt vier einzelne Knöpfe).
        // Anwender 28.12.2026: oben etwas Luft, damit der gerutschte Block nicht am Datumsfeld klebt
        // (in einer Zeile mit Von/Bis ändert der Rand nichts, die Zeile ist durch Beschriftung + Feld höher).
        var schnell = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Bottom,
                                       Margin = new Thickness(0, 10, 0, 0) };
        zeitraum.Children.Add(schnell);
        void Schnell(string text, DateOnly a, DateOnly b)
        {
            var k = new Button { Content = text, Style = knopfStil, Margin = new Thickness(0, 0, 6, 0), VerticalAlignment = VerticalAlignment.Bottom };
            Knoepfe.Normal(k);
            k.Click += (_, _) =>
            {
                selbstGesetzt = true;
                von.Text = Datumshilfe.Anzeige(a); bis.Text = Datumshilfe.Anzeige(b);
                selbstGesetzt = false;
                warten.Stop();
                Auswerten(true);
            };
            schnell.Children.Add(k);
        }
        var monat1 = new DateOnly(heute.Year, heute.Month, 1);
        Schnell("Dieses Jahr", new DateOnly(heute.Year, 1, 1), new DateOnly(heute.Year, 12, 31));
        Schnell("Letztes Jahr", new DateOnly(heute.Year - 1, 1, 1), new DateOnly(heute.Year - 1, 12, 31));
        Schnell("Dieser Monat", monat1, monat1.AddMonths(1).AddDays(-1));
        Schnell("Letzter Monat", monat1.AddMonths(-1), monat1.AddDays(-1));
        // 1.754 (Anwender 28.12.2026): „Gesamt“ = vom ersten Tag mit einem Eintrag im Plan bis heute
        DateOnly erster = new(heute.Year, 1, 1);
        try
        {
            foreach (var r in db.PluginLesen("SELECT MIN(datum) AS d FROM einsatz"))
                if (r["d"] is DateTime dt) erster = DateOnly.FromDateTime(dt);   // SQL Server: Datumstyp
                else if (r["d"] is string t && t.Length >= 10                       // SQLite: Text 'JJJJ-MM-TT'
                         && DateOnly.TryParseExact(t[..10], "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                                                   System.Globalization.DateTimeStyles.None, out var d)) erster = d;
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("Report: erster Tag für „Gesamt“", f); }
        Schnell("Gesamt", erster, heute);

        // ---- Ergebnis ----------------------------------------------------

        TextBlock Text(string t, double groesse = 13, bool fett = false, Brush? farbe = null) =>
            new() { Text = t, FontSize = groesse, FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal,
                    Foreground = farbe ?? schrift, TextWrapping = TextWrapping.Wrap };

        // Eine große Zahl mit Erklärung, darunter aufklappbar die Tage
        void Kennzahl(StackPanel ziel, string titel, string zahl, string erklaerung, IReadOnlyList<DateOnly> tage, Action? pruefen = null)
        {
            var kasten = new Border { BorderBrush = akzent, BorderThickness = new Thickness(3, 0, 0, 0),
                                      Padding = new Thickness(10, 4, 4, 4), Margin = new Thickness(0, 0, 0, 12) };
            var inhalt = new StackPanel();
            inhalt.Children.Add(Text(titel, 13, false, leise));
            inhalt.Children.Add(Text(zahl, 24, true));
            inhalt.Children.Add(Text(erklaerung, 12, false, leise));
            if (tage.Count > 0)
            {
                var liste = Text(string.Join(", ", tage.Select(t => t.ToString("ddd dd.MM.yy", new System.Globalization.CultureInfo("de-DE")))), 12);
                liste.Margin = new Thickness(0, 4, 0, 0);
                var auf = new Expander { Header = Text("Tage anzeigen", 12, false, leise), Content = liste, Margin = new Thickness(0, 4, 0, 0) };
                inhalt.Children.Add(auf);
            }
            if (pruefen != null && tage.Count > 0)
            {
                var k = new Button { Content = "Tage prüfen …", Style = knopfStil,
                                     Margin = new Thickness(0, 6, 0, 0), HorizontalAlignment = HorizontalAlignment.Left,
                                     ToolTip = "Liste mit allem, was an den Tagen eingetragen war. Doppelklick springt zum Tag." };
                Knoepfe.Klein(k);
                k.Click += (_, _) => pruefen();
                inhalt.Children.Add(k);
            }
            kasten.Child = inhalt;
            ziel.Children.Add(kasten);
        }

        // Balkentabelle: Name | Zahl | Balken (Anteil am größten Wert)
        void BalkenZeile(Grid tabelle, string name, int tage, int max, IReadOnlyList<ReportTreffer>? treffer)
        {
            int i = tabelle.RowDefinitions.Count;
            tabelle.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var n = Text(name, 13);
            n.Margin = new Thickness(0, 3, 12, 3);
            var z = Text(tage.ToString(), 13, true);
            z.TextAlignment = TextAlignment.Right; z.Margin = new Thickness(0, 2, 8, 2);
            var balken = new Border { Background = akzent, Height = 10, CornerRadius = new CornerRadius(2), VerticalAlignment = VerticalAlignment.Center };
            // Breite als Anteil über ein Grid mit zwei Sternspalten
            var anteil = new Grid();
            anteil.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(Math.Max(0.0001, tage), GridUnitType.Star) });
            anteil.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(Math.Max(0.0001, max - tage), GridUnitType.Star) });
            anteil.Children.Add(balken);
            // 1.133: Klick auf Name oder Balken zeigt alle gefundenen Tage (wie eine Suche)
            if (treffer is { Count: > 0 })
            {
                anteil.Background = Brushes.Transparent;   // damit auch der leere Teil klickbar ist
                foreach (var el in new FrameworkElement[] { n, z, anteil })
                {
                    el.Cursor = System.Windows.Input.Cursors.Hand;
                    el.ToolTip = "Klicken: alle gefundenen Tage anzeigen";
                    el.MouseLeftButtonUp += (_, _) => TrefferZeigen(fenster, name, treffer);
                }
            }
            Grid.SetRow(n, i); Grid.SetRow(z, i); Grid.SetRow(anteil, i);
            Grid.SetColumn(z, 1); Grid.SetColumn(anteil, 2);
            tabelle.Children.Add(n); tabelle.Children.Add(z); tabelle.Children.Add(anteil);
        }
        Grid NeueTabelle()
        {
            var t = new Grid { Margin = new Thickness(0, 6, 0, 12) };
            t.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Auto) });
            t.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(44) });
            t.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            return t;
        }

        // laut = Hinweis bei falschem Datum (Enter, Schnellwahl). Beim Tippen still warten, bis das Datum stimmt.
        void Auswerten(bool laut = false)
        {
            if (!Datumshilfe.VersucheEingabe(von.Text, heute, out var a) || !Datumshilfe.VersucheEingabe(bis.Text, heute, out var b))
            {
                if (laut) Meldung.Show(fenster, "Bitte „Von“ und „Bis“ eintragen (TT.MM.JJJJ).", "Report", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (b < a) { if (laut) Meldung.Show(fenster, "„Bis“ liegt vor „Von“.", "Report", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            selbstGesetzt = true;
            if (!von.IsKeyboardFocusWithin) von.Text = Datumshilfe.Anzeige(a);
            if (!bis.IsKeyboardFocusWithin) bis.Text = Datumshilfe.Anzeige(b);
            selbstGesetzt = false;
            ReportErgebnis r;
            try { r = db.LadeReport(a, b, teamOrgs); }
            catch (Exception f) { Meldung.Show(fenster, Fehlerprotokoll.Verstaendlich(f), "Report", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
            letztes = r;
            foreach (var (_, inhalt) in karten) inhalt.Children.Clear();
            pluginTexte.Clear();

            foreach (var team in r.Teams)
            {
                var karte = karten.First(k => k.Name.Equals(team.Org, StringComparison.OrdinalIgnoreCase)).Inhalt;
                string org = team.Org;
                // 1.131 (Wunsch): Werktage zuerst, "Keine Arbeit" nur noch die Zahl
                Kennzahl(karte, "Werktage im Zeitraum", $"{r.Werktage} Tage", "Montag bis Freitag, ohne Feiertage.", Array.Empty<DateOnly>());
                Kennzahl(karte, org + " gearbeitet", $"{team.Tage.Count} Tage",
                         $"Jeder Tag, an dem {org} mit Tätigkeit oder Hinweis drinsteht (ganz leer = keine Arbeit). Nicht gezählt, wenn an dem Tag alle {org}-Einträge ein „x“ haben, " +
                         "„neu planen“ (außer „nicht fertig“) oder einen neuen Termin (Termin✓).", team.Tage,
                         () => TrefferZeigen(fenster, org + " gearbeitet", team.Eintraege.GroupBy(e => e.Datum).OrderBy(g => g.Key)
                             .Select(g => new ReportTreffer(g.Key, string.Join(", ", g.Select(e => e.Name).Where(x => x != "").Distinct()),
                                                            string.Join(" | ", g.SelectMany(e => e.Text.Split('\n')).Select(x => x.Trim()).Where(x => x != "").Distinct())))
                             .ToList()));
                Kennzahl(karte, $"Keine {org}-Arbeit", $"{team.TageOhne.Count} Tage",
                         $"Werktage ohne {org}-Arbeit.", team.TageOhne,
                         () => TrefferZeigen(fenster, $"Keine {org}-Arbeit", team.OhnePruefen, grundKopf: "Warum nicht gezählt"));

                // Abschnitte der Plugins (bei uns: Team-Arbeiten aus der Auftragsliste, 1.132)
                var anfrage = new ReportAnfrage(org, a, b, team.Eintraege, () => Auswerten(), tag => { ZeigeWoche(tag, true); Activate(); });
                var texte = pluginTexte[org] = new List<string>();
                foreach (var (vonPlugin, abschnitt, fehler) in ReportErweiterung.Bauen(anfrage))
                {
                    if (abschnitt?.Inhalt is FrameworkElement element)
                    {
                        karte.Children.Add(element);
                        if (!string.IsNullOrWhiteSpace(abschnitt.KopierText)) texte.Add(abschnitt.KopierText.TrimEnd());
                    }
                    else if (fehler != null)
                    {
                        var hin = Text($"Plugin „{vonPlugin}“: {fehler}", 13, false, leise); hin.Margin = new Thickness(0, 8, 0, 12);
                        karte.Children.Add(hin);
                    }
                }
            }

            // ---- Fahrzeuge: Name, Tage, Balken --------------------------
            var fzKarte = karten[fahrzeugNr].Inhalt;
            fzKarte.Children.Add(Text("Fahrzeuge im Einsatz (Tage)", 14, true));
            fzKarte.Children.Add(Text("Einträge mit „x“, „neu planen“ (außer „nicht fertig“) oder neuem Termin " +
                                       "(Termin✓) zählen nicht. Klick auf einen Balken zeigt die Tage.", 12, false, leise));
            if (r.Fahrzeuge.Count == 0) fzKarte.Children.Add(Text("Kein Fahrzeug im Zeitraum.", 13, false, leise));
            int max = Math.Max(1, r.Fahrzeuge.Count == 0 ? 1 : r.Fahrzeuge.Max(f => f.Tage));
            var tabelle = NeueTabelle();
            foreach (var (name, tage) in r.Fahrzeuge)
                BalkenZeile(tabelle, name, tage, max, r.FahrzeugTreffer.GetValueOrDefault(name));
            fzKarte.Children.Add(tabelle);

            // ---- 1.745: Karten der Plugins --------------------------------
            pluginKartenTexte.Clear();
            for (int i = 0; i < pluginKarten.Count; i++)
            {
                var (vonPlugin, name, _, bauen) = pluginKarten[i];
                var karte = karten[fahrzeugNr + 1 + i].Inhalt;
                var anfrage = new ReportAnfrage(name, a, b, Array.Empty<ReportEintrag>(), () => Auswerten(), tag => { ZeigeWoche(tag, true); Activate(); });
                var (abschnitt, fehler) = ReportErweiterung.KarteBauen(vonPlugin, bauen, anfrage);
                if (abschnitt?.Inhalt is FrameworkElement element)
                {
                    karte.Children.Add(element);
                    pluginKartenTexte.Add(abschnitt);
                }
                else if (fehler != null) karte.Children.Add(Text($"Plugin „{vonPlugin}“: {fehler}", 13, false, leise));
            }
        }
        warten.Tick += (_, _) => { warten.Stop(); Auswerten(); };
        von.TextChanged += (_, _) => Geaendert();
        bis.TextChanged += (_, _) => Geaendert();
        foreach (var feld in new[] { von, bis })
            feld.PreviewKeyDown += (_, e) => { if (e.Key == System.Windows.Input.Key.Enter) { warten.Stop(); Auswerten(true); e.Handled = true; } };
        fenster.Closed += (_, _) => warten.Stop();

        // Kopieren für Excel: Tabulator zwischen den Spalten
        var kopieren = new Button { Content = "Kopieren (für Excel)", Style = knopfStil,
                                    ToolTip = "Ergebnis in die Zwischenablage, in Excel einfach einfügen" };
        Knoepfe.Normal(kopieren);
        kopieren.Click += (_, _) =>
        {
            if (letztes is not { } r) return;
            var sb = new System.Text.StringBuilder();
            sb.AppendLine($"Report\t{Datumshilfe.Anzeige(r.Von)} bis {Datumshilfe.Anzeige(r.Bis)}");
            sb.AppendLine($"Werktage (Mo–Fr ohne Feiertage)\t{r.Werktage}");
            foreach (var team in r.Teams)
            {
                sb.AppendLine($"{team.Org} gearbeitet (Tage)\t{team.Tage.Count}");
                sb.AppendLine($"Keine {team.Org}-Arbeit (Tage)\t{team.TageOhne.Count}");
                foreach (var t in pluginTexte.GetValueOrDefault(team.Org) ?? new())
                {
                    sb.AppendLine();
                    sb.AppendLine(t);
                }
                sb.AppendLine();
            }
            sb.AppendLine("Fahrzeug\tTage");
            foreach (var (name, tage) in r.Fahrzeuge) sb.AppendLine($"{name}\t{tage}");
            foreach (var t in pluginKartenTexte.Select(x => x.KopierTextJetzt().TrimEnd()).Where(x => x != "")) { sb.AppendLine(); sb.AppendLine(t); }
            try { Clipboard.SetText(sb.ToString()); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        };
        var schliessen = new Button { Content = "Schließen", IsCancel = true, Style = knopfStil,
                                      Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(schliessen);
        // 1.136: IsCancel schließt nur Dialoge (ShowDialog); das Report-Fenster ist nicht modal
        schliessen.Click += (_, _) => fenster.Close();
        fenster.PreviewKeyDown += (_, e) => { if (e.Key == System.Windows.Input.Key.Escape) fenster.Close(); };
        var unten = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                     Margin = new Thickness(0, 10, 0, 0) };
        unten.Children.Add(kopieren);
        unten.Children.Add(schliessen);

        var oben = new StackPanel();
        oben.Children.Add(zeitraum);
        oben.Children.Add(umschalter);
        var alles = new DockPanel { Margin = new Thickness(14) };
        DockPanel.SetDock(oben, Dock.Top);
        DockPanel.SetDock(unten, Dock.Bottom);
        alles.Children.Add(oben);
        alles.Children.Add(unten);
        var rollen = new ScrollViewer { Content = ergebnis, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        alles.Children.Add(rollen);
        fenster.Content = alles;
        // 1.753 (Anwender 28.12.2026): Strg + Mausrad zoomt den Inhalt (wie Auftragspool und Listen), Strg + Rad-Klick = 100 %,
        // Rad-Klick = Steuerkreuz-Rollen; der Zoom bleibt für diese Sitzung. Blindfisch des Planers gilt auch hier.
        ListeZoomEinrichten(ergebnis, _reportZoom, (prozent, _) => _reportZoom = prozent);
        AutoRollenAn(fenster, ev => fenster.IsMouseOver && rollen.IsMouseOver ? (rollen, rollen) : (null, null));
        SeitlichRollenAn(fenster, () => fenster.IsMouseOver && rollen.IsMouseOver ? rollen : null);
        BlindfischListenfensterAnmelden(fenster);
        fenster.Loaded += (_, _) => Auswerten();
        fenster.Show();
    }

    // 1.133: Liste der gefundenen Tage. Doppelklick springt im Planer zu dem Tag.
    private void TrefferZeigen(Window besitzer, string titel, IReadOnlyList<ReportTreffer> treffer, string? grundKopf = null)
    {
        var de = new System.Globalization.CultureInfo("de-DE");
        var zeilen = treffer.Select(t => new TrefferZeile(t.Datum, t.Datum.ToString("ddd dd.MM.yyyy", de), t.Namen, t.Text, t.Grund)).ToList();
        var tabelle = new DataGrid
        {
            ItemsSource = zeilen, IsReadOnly = true, AutoGenerateColumns = false, HeadersVisibility = DataGridHeadersVisibility.Column,
            CanUserAddRows = false, SelectionMode = DataGridSelectionMode.Extended, GridLinesVisibility = DataGridGridLinesVisibility.Horizontal,
            FontSize = 13
        };
        void Spalte(string kopf, string feld, double breite, bool umbrechen = false)
        {
            var sp = new DataGridTextColumn { Header = kopf, Binding = new System.Windows.Data.Binding(feld),
                                              Width = breite > 0 ? new DataGridLength(breite) : new DataGridLength(1, DataGridLengthUnitType.Star) };
            if (umbrechen) sp.ElementStyle = new Style(typeof(TextBlock)) { Setters = { new Setter(TextBlock.TextWrappingProperty, TextWrapping.Wrap) } };
            tabelle.Columns.Add(sp);
        }
        Spalte("Tag", nameof(TrefferZeile.Tag), 120);
        Spalte("Mitarbeiter", nameof(TrefferZeile.Mitarbeiter), 180, true);
        Spalte("Im Planer (Tätigkeit / Hinweis)", nameof(TrefferZeile.ImPlaner), 0, true);
        if (grundKopf != null) Spalte(grundKopf, nameof(TrefferZeile.Grund), 220, true);

        var w = new Window
        {
            Title = $"{titel}: {treffer.Count} Tage", Width = 1000, Height = 520, MinWidth = 500, MinHeight = 250,
            ShowInTaskbar = false, Owner = besitzer, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        ImDesign(w);
        tabelle.Background = tabelle.RowBackground = (Brush)w.FindResource("FeldHintergrund");
        tabelle.Foreground = (Brush)w.FindResource("LeisteSchrift");
        tabelle.BorderBrush = tabelle.HorizontalGridLinesBrush = (Brush)w.FindResource("LeisteRand");
        tabelle.AlternatingRowBackground = null;
        var kopfStil = new Style(typeof(System.Windows.Controls.Primitives.DataGridColumnHeader));
        kopfStil.Setters.Add(new Setter(BackgroundProperty, w.FindResource("LeisteHintergrund")));
        kopfStil.Setters.Add(new Setter(ForegroundProperty, w.FindResource("LeisteSchrift")));
        kopfStil.Setters.Add(new Setter(BorderBrushProperty, w.FindResource("LeisteRand")));
        kopfStil.Setters.Add(new Setter(BorderThicknessProperty, new Thickness(0, 0, 1, 1)));
        kopfStil.Setters.Add(new Setter(PaddingProperty, new Thickness(6, 4, 6, 4)));
        kopfStil.Setters.Add(new Setter(FontWeightProperty, FontWeights.SemiBold));
        tabelle.ColumnHeaderStyle = kopfStil;
        tabelle.MouseDoubleClick += (_, _) => { if (tabelle.SelectedItem is TrefferZeile z) { ZeigeWoche(z.Datum, true); Activate(); } };

        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var kopieren = new Button { Content = "Kopieren (für Excel)", Style = knopfStil };
        Knoepfe.Normal(kopieren);
        kopieren.Click += (_, _) =>
        {
            var sb = new System.Text.StringBuilder("Tag\tMitarbeiter\tIm Planer" + (grundKopf != null ? "\t" + grundKopf : "") + "\r\n");
            foreach (var z in zeilen)
                sb.Append($"{Datumshilfe.Anzeige(z.Datum)}\t{z.Mitarbeiter}\t{z.ImPlaner}" + (grundKopf != null ? "\t" + z.Grund : "") + "\r\n");
            try { Clipboard.SetText(sb.ToString()); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        };
        var schliessen = new Button { Content = "Schließen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(schliessen);
        schliessen.Click += (_, _) => w.Close();
        var hinweis = new TextBlock { Text = "Doppelklick auf eine Zeile springt im Planer zu dem Tag.", FontSize = 12,
                                      Foreground = (Brush)Application.Current.FindResource("LeisteSchriftLeise"), VerticalAlignment = VerticalAlignment.Center };
        var unten = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal };
        knoepfe.Children.Add(kopieren); knoepfe.Children.Add(schliessen);
        DockPanel.SetDock(knoepfe, Dock.Right);
        unten.Children.Add(knoepfe); unten.Children.Add(hinweis);
        var alles = new DockPanel { Margin = new Thickness(12) };
        DockPanel.SetDock(unten, Dock.Bottom);
        alles.Children.Add(unten); alles.Children.Add(tabelle);
        w.Content = alles;
        w.Show();
    }
    /// <summary>
    /// Report-Fenster im Look dieses Planerfensters: Farben des Rahmens als eigene Ressourcen
    /// (bleiben, auch wenn ein anderes Planerfenster mit anderem Design aktiv wird) und die Schrift
    /// des Komplett-Designs (z. B. Consolas bei Matrix).
    /// </summary>
    private void ImDesign(Window w)
    {
        Rahmenfarben.Schreiben(MeinStil, w.Resources);
        w.SetResourceReference(BackgroundProperty, "LeisteHintergrund");
        w.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        w.FontFamily = Plan.FontFamily;
        w.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(w);
    }

    private static void FeldImDesign(TextBox t)
    {
        t.SetResourceReference(BackgroundProperty, "FeldHintergrund");
        t.SetResourceReference(ForegroundProperty, "LeisteSchrift");
        t.SetResourceReference(TextBoxBase.CaretBrushProperty, "LeisteSchrift");
        t.SetResourceReference(BorderBrushProperty, "KastenRand");
    }

    private record TrefferZeile(DateOnly Datum, string Tag, string Mitarbeiter, string ImPlaner, string Grund);
}
