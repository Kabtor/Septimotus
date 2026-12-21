// =====================================================================
//  HauptFenster.PoolMenue.cs – Rechtsklick auf einen Auftrag im Auftragspool (1.624)
// =====================================================================
//  Wunsch Anwender 21.12.2026:
//    * „Ordner öffnen“ (nur wenn es einen Ordner gibt)
//    * „Eingeplant am ▸“: alle Tage/Personen im Plan, Klick springt hin
//    * „Einplanen am ▸“: Kalender wie oben im Planer, daneben die Zeit,
//      darunter AV und Mitarbeiter. „Einplanen“ schreibt den Auftrag beim
//      AV ein (Org AV, Zeit) und nimmt die Mitarbeiter in seine Gruppe
//      (Org „Mitarbeit“, wie beim Wählen in der Spalte „Gruppe“).
//      Alles in EINER Handlung: Strg + Z nimmt alles zusammen zurück.
//  Der Plan springt beim Wählen eines Tages in dessen Woche, damit die
//  Listen AV/Mitarbeiter die Leute dieses Tages zeigen.
//  1.625 (Anwender 21.12.2026): Im Untermenü steht nur noch der Kalender
//  des Planers (mit KW und Feiertagen). Ein Klick auf den Tag öffnet ein
//  kleines Fenster im Planer-Stil, das mit dem Blindfischmodus wächst:
//  Zeit über den Zeit-Balken wie im Plan, AV aus einer Liste, Mitarbeiter
//  aus einer Liste hinzufügen und mit 🗑 wieder entfernen.
//  VBA-Vergleich: ein Kontextmenü (CommandBars("Cell")) mit Untermenüs,
//  das letzte enthält eine kleine UserForm.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Rechtsklick-Menü der Pool-Liste einrichten (aus PoolFensterZeigen).</summary>
    private void PoolMenueEinrichten(DataGrid liste, PlanerDatenbank db, TextBlock status)
    {
        var menue = new ContextMenu();
        liste.ContextMenu = menue;
        // Rechtsklick markiert die Zeile unter der Maus (wie in Excel)
        liste.PreviewMouseRightButtonDown += (_, e) =>
        {
            if (SucheEltern<DataGridRow>(e.OriginalSource as DependencyObject) is { } zeile) liste.SelectedItem = zeile.Item;
        };
        menue.Opened += (_, _) =>
        {
            menue.Items.Clear();
            MenueGroesse(menue);   // Blindfischmodus wie die anderen Rechtsklick-Menüs
            if (liste.SelectedItem is not PoolAuftrag a) { menue.IsOpen = false; return; }
            try { MenueFuellen(menue, a); }
            catch (Exception f)
            {
                Fehlerprotokoll.Schreiben("Pool-Rechtsklick", f);
                menue.Items.Add(new MenuItem { Header = "Menü konnte nicht aufgebaut werden", IsEnabled = false });
            }
        };

        void MenueFuellen(ContextMenu m, PoolAuftrag a)
        {
            // ---- Ordner öffnen ----
            if (a.OrdnerPfad is { } pfad && Directory.Exists(pfad))
            {
                var ordner = new MenuItem { Header = "Ordner öffnen" };
                ordner.Click += (_, _) =>
                {
                    try { Process.Start(new ProcessStartInfo(pfad) { UseShellExecute = true }); }
                    catch (Exception f) { status.Text = "Der Ordner ließ sich nicht öffnen: " + Fehlerprotokoll.VerstaendlichKurz(f); }
                };
                m.Items.Add(ordner);
            }

            // ---- Eingeplant am ▸ ----
            List<PlanerDatenbank.PoolPlanTag> tage;
            try { tage = a.PlanNummer == null ? new() : db.PoolHistorie(a).Tage; }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Pool-Rechtsklick: Historie", f); tage = new(); }
            if (tage.Count > 0)
            {
                var eingeplant = new MenuItem { Header = "Eingeplant am" };
                var de = new System.Globalization.CultureInfo("de-DE");
                foreach (var t in tage.OrderBy(t => t.Datum).ThenBy(t => t.Wer, StringComparer.CurrentCultureIgnoreCase))
                {
                    var punkt = new MenuItem
                    {
                        Header = $"{t.Datum.ToString("ddd dd.MM.yy", de)}  {t.Wer}" + (t.Status != null ? $"  [{t.Status}]" : ""),
                        ToolTip = "Im Plan zu diesem Eintrag springen",
                    };
                    var ziel = t;
                    punkt.Click += (_, _) => EintragZeigen(ziel.EinsatzId, ziel.Datum);
                    eingeplant.Items.Add(punkt);
                }
                m.Items.Add(eingeplant);
            }

            // ---- Einplanen am ▸ ----
            var einplanen = new MenuItem { Header = tage.Count > 0 ? "Noch einmal einplanen am" : "Einplanen am" };
            if (_db == null || Plan.IsReadOnly)
            {
                einplanen.IsEnabled = false;
                einplanen.ToolTip = "Nur mit Recht zum Planen";
            }
            else einplanen.Items.Add(new MenuItem { Header = EinplanenKalender(a, m, status), StaysOpenOnClick = true, Focusable = false });
            m.Items.Add(einplanen);
        }
    }

    /// <summary>Kalender des Planers im Untermenü; ein Klick auf einen Tag öffnet das Einplanen-Fenster.</summary>
    private FrameworkElement EinplanenKalender(PoolAuftrag a, ContextMenu menue, TextBlock status)
    {
        var kalender = new Monatskalender();
        if (_db is { } db) kalender.FeiertageLaden = (von, bis) => db.LadeFeiertage(von, bis);
        var heute = DateOnly.FromDateTime(DateTime.Today);
        kalender.Zeigen(heute, Datumshilfe.Montag(heute));
        kalender.TagGewaehlt += tag =>
        {
            menue.IsOpen = false;
            Mouse.Capture(null);
            // Plan in diese Woche, damit die Leute des Tages bekannt sind (und man gleich sieht, was dort los ist)
            ZeigeWoche(tag, zumTag: true);
            Dispatcher.BeginInvoke(() => EinplanenFensterZeigen(a, tag, status), System.Windows.Threading.DispatcherPriority.Input);
        };
        return kalender;
    }

    /// <summary>
    /// Kleines Fenster: Zeit (Zeit-Balken), AV, Mitarbeiter (Liste + 🗑), „Einplanen“.
    /// VBA-Vergleich: eine kleine UserForm mit zwei ComboBoxen und einer Liste, die sich beim Hinzufügen füllt.
    /// </summary>
    private void EinplanenFensterZeigen(PoolAuftrag a, DateOnly tag, TextBlock status)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var personen = PersonenAmTag(tag);

        var fenster = new Window
        {
            Title = "Einplanen am " + Datumshilfe.AnzeigeMitWochentag(tag), SizeToContent = SizeToContent.WidthAndHeight,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = false, Owner = Window.GetWindow(status) ?? this,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund"),
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        TextBlock Kopf(string text) => new() { Text = text, Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 10, 0, 3) };
        ComboBox Liste() => new() { Foreground = Brushes.Black, MinWidth = 260, DisplayMemberPath = nameof(Auswahlwert.Erklaerung), FontSize = 13 };

        var alles = new StackPanel { Margin = new Thickness(14), Width = 300 };
        alles.Children.Add(new TextBlock
        {
            Text = (a.PlanNummer ?? "") + (string.IsNullOrWhiteSpace(a.OrtText) ? "" : "  " + a.OrtText),
            Foreground = leise, TextWrapping = TextWrapping.Wrap,
        });

        // ---- Zeit: Zeit-Balken wie im Plan (Doppelklick auf die Zeit-Spalte) ----
        string zeit = "";
        alles.Children.Add(Kopf("Zeit"));
        var zeitKnopf = Knoepfe.Normal(new Button { Style = knopfStil, HorizontalAlignment = HorizontalAlignment.Left, MinWidth = 120,
                                                    ToolTip = "Zeit-Balken öffnen (wie Doppelklick auf die Zeit im Plan)" });
        void ZeitZeigen() => zeitKnopf.Content = zeit.Length == 0 ? "🕒  ohne Zeit" : "🕒  " + zeit;
        ZeitZeigen();
        alles.Children.Add(zeitKnopf);

        // ---- AV ----
        alles.Children.Add(Kopf("AV"));
        var av = Liste();
        av.ItemsSource = personen;
        alles.Children.Add(av);

        // ---- Mitarbeiter: aus der Liste wählen, landen darunter, 🗑 nimmt sie wieder raus ----
        var gewaehlt = new List<Auswahlwert>();
        alles.Children.Add(Kopf("Mitarbeiter"));
        var maListe = Liste();
        alles.Children.Add(maListe);
        var maZeilen = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
        alles.Children.Add(maZeilen);

        var hinweis = new TextBlock { Foreground = Brushes.Orange, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 8, 0, 0),
                                      Visibility = personen.Count == 0 ? Visibility.Visible : Visibility.Collapsed,
                                      Text = "An diesem Tag steht niemand im Plan." };
        alles.Children.Add(hinweis);

        var los = Knoepfe.Haupt(new Button { Content = "Einplanen", Style = knopfStil, IsDefault = true, IsEnabled = false });
        var abbrechen = Knoepfe.Normal(new Button { Content = "Abbrechen", Style = knopfStil, IsCancel = true, Margin = new Thickness(8, 0, 0, 0) });
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        knoepfe.Children.Add(los);
        knoepfe.Children.Add(abbrechen);
        alles.Children.Add(knoepfe);
        fenster.Content = alles;

        bool fuellt = false;
        void MitarbeiterZeigen()
        {
            int? avId = (av.SelectedItem as Auswahlwert)?.Id;
            gewaehlt.RemoveAll(p => p.Id == avId);   // wer AV ist, ist nicht zusätzlich Mitarbeiter
            fuellt = true;
            maListe.ItemsSource = personen.Where(p => p.Id != avId && gewaehlt.All(g => g.Id != p.Id)).ToList();
            maListe.SelectedIndex = -1;
            maListe.Text = "";
            fuellt = false;
            maListe.IsEnabled = maListe.Items.Count > 0;
            maZeilen.Children.Clear();
            foreach (var p in gewaehlt)
            {
                var zeile = new DockPanel { Margin = new Thickness(0, 1, 0, 1) };
                var weg = Knoepfe.Klein(new Button { Content = "🗑", Style = knopfStil, ToolTip = p.Text + " wieder entfernen", Focusable = false });
                var person = p;
                weg.Click += (_, _) => { gewaehlt.Remove(person); MitarbeiterZeigen(); };
                DockPanel.SetDock(weg, Dock.Right);
                zeile.Children.Add(weg);
                zeile.Children.Add(new TextBlock { Text = p.Text, Foreground = schrift, VerticalAlignment = VerticalAlignment.Center });
                maZeilen.Children.Add(zeile);
            }
            los.IsEnabled = avId != null;
        }
        av.SelectionChanged += (_, _) => MitarbeiterZeigen();
        maListe.SelectionChanged += (_, _) =>
        {
            if (fuellt || maListe.SelectedItem is not Auswahlwert p) return;
            gewaehlt.Add(p);
            Dispatcher.BeginInvoke(MitarbeiterZeigen);   // nicht mitten im SelectionChanged die Liste tauschen
        };
        MitarbeiterZeigen();

        zeitKnopf.Click += (_, _) =>
        {
            // schon verplante Zeiten des gewählten AV an dem Tag orange zeigen (wie im Plan)
            List<(TimeSpan Von, TimeSpan Bis, string Text)>? belegt = null;
            if (av.SelectedItem is Auswahlwert w
                && _alleZeilen.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == w.Id && z.Art == Zeilenart.Person) is { } avZeile)
                belegt = BelegteZeiten(_alleZeilen, avZeile);
            var balken = new ZeitBalken(zeit, "Zeit – Einplanen", belegt) { Owner = fenster };
            FensterGroesse.Anpassen(balken, BlindFaktor);
            balken.NebenSetzen(zeitKnopf);
            balken.Closed += (_, _) => { if (balken.Ergebnis is { } neu) { zeit = neu.Trim(); ZeitZeigen(); } };
            balken.Show();
        };

        los.Click += (_, _) =>
        {
            if (av.SelectedItem is not Auswahlwert avWahl) return;
            fenster.Close();
            if (PoolEinplanen(a, tag, zeit.Length == 0 ? null : zeit, avWahl, gewaehlt.ToList()) is { } meldung)
            {
                status.Text = meldung;
                PoolGeaendert?.Invoke();
            }
        };

        FensterGroesse.Anpassen(fenster, BlindFaktor);
        fenster.Loaded += (_, _) => av.Focus();
        fenster.Show();
    }

    /// <summary>Eigene Leute am Tag (aus der gezeigten Woche): AVs zuerst, dann der Rest, je nach ABC; ohne Abwesende.</summary>
    private List<Auswahlwert> PersonenAmTag(DateOnly tag) =>
        _alleZeilen.Where(z => z.Datum == tag && z.MitarbeiterId != null && z.Art == Zeilenart.Person
                               && z.FremdeAbteilung == null && !z.NameFremd)
                   .GroupBy(z => z.MitarbeiterId!.Value)
                   .Where(g => !g.Any(z => z.Abwesend))
                   .Select(g => (Zeile: g.First(), Av: g.Any(z => z.IstAv)))
                   .OrderBy(p => p.Av ? 0 : 1).ThenBy(p => p.Zeile.Name, StringComparer.CurrentCultureIgnoreCase)
                   .Select(p => new Auswahlwert(p.Zeile.MitarbeiterId!.Value, p.Zeile.Name, p.Av ? p.Zeile.Name + "  (heute AV)" : p.Zeile.Name))
                   .ToList();

    /// <summary>
    /// Auftrag am Tag beim AV eintragen und die Mitarbeiter in seine Gruppe nehmen. Eine freie Zeile (ohne Arbeit)
    /// wird genommen, sonst kommt eine neue dazu. Rückgabe: Text für die Statuszeile, null = nichts gespeichert.
    /// </summary>
    private string? PoolEinplanen(PoolAuftrag a, DateOnly tag, string? zeit, Auswahlwert avWahl, List<Auswahlwert> mitarbeiter)
    {
        if (_db == null || Plan.IsReadOnly) { Hinweis("Hier darfst du nichts eintragen."); return null; }
        int avId = avWahl.Id;
        // Zeilen des Tages (die Woche ist durch den Kalender schon gezeigt)
        if (Datumshilfe.Montag(tag) != _angezeigterMontag) ZeigeWoche(tag, zumTag: true);
        PlanZeile? FreieZeile(int id) =>
            _alleZeilen.Where(z => z.Datum == tag && z.MitarbeiterId == id && z.Art == Zeilenart.Person && z.FremdeAbteilung == null && !z.Abwesend)
                       .FirstOrDefault(z => !ZeileHatArbeit(z));
        var avZeile = FreieZeile(avId)
                      ?? _alleZeilen.FirstOrDefault(z => z.Datum == tag && z.MitarbeiterId == avId && z.Art == Zeilenart.Person);
        if (avZeile == null) { Hinweis($"{avWahl.Text} steht am {Datumshilfe.Anzeige(tag)} nicht im Plan."); return null; }

        // Plugins dürfen vorher prüfen (Firma: AuS-MS-Anfrage) und einen anderen Auftrag nehmen oder abbrechen
        if (Erweiterungen.Auftraege.VorEinplanen(a, avZeile) is not { } geprueft) return null;
        a = geprueft;

        int? avOrg;
        try { avOrg = _db.AvOrgId(); }
        catch (Exception f) { Fehlerprotokoll.Schreiben("AV-Org suchen", f); avOrg = null; }
        int? mitarbeitOrg = _orgs.FirstOrDefault(o => o.Text.Equals("Mitarbeit", StringComparison.OrdinalIgnoreCase))?.Id;

        var werte = PoolWerteBauen(a, null, Zeilenart.Person);
        werte.RemoveAll(w => w.Spalte is "org_id" or "av_mitarbeiter_id" or "zeit");
        if (avOrg != null) werte.Add(("org_id", avOrg));
        werte.Add(("av_mitarbeiter_id", avId));
        if (zeit != null) werte.Add(("zeit", zeit));
        if (_benutzer is { } ich)
        {
            werte.Add(("eingetragen_von_id", ich.Id));
            werte.Add(("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
        }

        int? avEinsatz = null;
        string was = $"Auftrag {a.PlanNummer ?? a.OrtText} am {Datumshilfe.Anzeige(tag)} bei {avWahl.Text}" +
                     (mitarbeiter.Count > 0 ? " mit " + string.Join(", ", mitarbeiter.Select(x => x.Text)) : "");
        try
        {
            var e = HandlungAusfuehren(h =>
            {
                // 1. AV: freie Zeile nehmen, sonst neue Zeile
                if (avZeile.EinsatzId is int frei && !ZeileHatArbeit(avZeile)) { h.Aendern(frei, avZeile.Version, werte.ToArray()); avEinsatz = frei; }
                else avEinsatz = h.Neu(tag, avId, null, werte.ToArray());

                // 2. Mitarbeiter in seine Gruppe (wie Spalte „Gruppe“; ohne Org bekommen sie „Mitarbeit“)
                foreach (var ma in mitarbeiter)
                {
                    var maWerte = new List<(string, object?)> { ("av_mitarbeiter_id", avId) };
                    if (zeit != null) maWerte.Add(("zeit", zeit));
                    var maZeile = FreieZeile(ma.Id);
                    if (maZeile?.EinsatzId is int maFrei)
                    {
                        if (string.IsNullOrWhiteSpace(maZeile.Org) && mitarbeitOrg != null) maWerte.Add(("org_id", mitarbeitOrg));
                        h.Aendern(maFrei, maZeile.Version, maWerte.ToArray());
                    }
                    else
                    {
                        if (mitarbeitOrg != null) maWerte.Add(("org_id", mitarbeitOrg));
                        h.Neu(tag, ma.Id, null, maWerte.ToArray());
                    }
                }
            });
            if (e == null) return null;   // jemand anderes war schneller: Meldung kam schon, Plan ist neu geladen
            ZustandMerken(was, tag, e);
        }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Aus dem Pool einplanen", fehler, vonHand: true);
            Meldung.Show("Einplanen hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Auftragspool",
                         MessageBoxButton.OK, MessageBoxImage.Warning);
            return null;
        }
        NeuLaden();
        if (avEinsatz is int neu)
        {
            _ausPoolEingeplant.Add(neu);
            EintragZeigen(neu, tag);
            // danach die Plugins (Firma: Auftragsordner anlegen, Bestelldokumente holen)
            var eingeplant = a;
            Dispatcher.BeginInvoke(new Action(() => Erweiterungen.Auftraege.NachEinplanen(eingeplant, neu)),
                                   System.Windows.Threading.DispatcherPriority.Background);
        }
        Statuszeile.Text = "Eingeplant: " + was;
        return "Eingeplant: " + was;
    }
}
