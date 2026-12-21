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
    /// <summary>Zeiten in der Auswahl neben dem Kalender (eintippen geht auch).</summary>
    private static readonly string[] PoolZeiten =
        Enumerable.Range(12, 25).Select(h => $"{h / 2:00}:{(h % 2) * 30:00}").ToArray();   // 06:00 … 18:00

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
            else einplanen.Items.Add(new MenuItem { Header = EinplanenFeld(a, m, status), StaysOpenOnClick = true, Focusable = false });
            m.Items.Add(einplanen);
        }
    }

    /// <summary>Kalender, Zeit, AV, Mitarbeiter und Knopf „Einplanen“ (Inhalt des Untermenüs).</summary>
    private FrameworkElement EinplanenFeld(PoolAuftrag a, ContextMenu menue, TextBlock status)
    {
        var raster = new Grid { Margin = new Thickness(2), Width = 430 };
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        raster.ColumnDefinitions.Add(new ColumnDefinition());
        for (int i = 0; i < 4; i++) raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        // Kalender wie oben im Planer (Montag zuerst)
        var heute = DateOnly.FromDateTime(DateTime.Today);
        var kalender = new Calendar
        {
            FirstDayOfWeek = DayOfWeek.Monday, IsTodayHighlighted = true, SelectionMode = CalendarSelectionMode.SingleDate,
            DisplayDate = DateTime.Today,
        };
        raster.Children.Add(kalender);

        var rechts = new StackPanel { Margin = new Thickness(10, 4, 0, 0) };
        Grid.SetColumn(rechts, 1);
        rechts.Children.Add(new TextBlock { Text = "Zeit (leer = ohne)" });
        var zeit = new ComboBox { IsEditable = true, ItemsSource = PoolZeiten, Margin = new Thickness(0, 2, 0, 10), Text = "" };
        rechts.Children.Add(zeit);
        var tagText = new TextBlock { Text = "Erst einen Tag wählen.", TextWrapping = TextWrapping.Wrap, Foreground = Brushes.Gray };
        rechts.Children.Add(tagText);
        raster.Children.Add(rechts);

        var av = new ComboBox { Margin = new Thickness(0, 2, 0, 8), IsEnabled = false, DisplayMemberPath = nameof(Auswahlwert.Erklaerung) };
        var avKopf = new TextBlock { Text = "AV", Margin = new Thickness(0, 6, 0, 0) };
        var avTeil = new StackPanel { Children = { avKopf, av } };
        Grid.SetRow(avTeil, 1); Grid.SetColumnSpan(avTeil, 2);
        raster.Children.Add(avTeil);

        var leute = new StackPanel();
        var leuteRollen = new ScrollViewer { Content = leute, MaxHeight = 170, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        var maTeil = new StackPanel { Children = { new TextBlock { Text = "Mitarbeiter hinzufügen" }, leuteRollen } };
        Grid.SetRow(maTeil, 2); Grid.SetColumnSpan(maTeil, 2);
        raster.Children.Add(maTeil);

        var los = new Button { Content = "Einplanen", Padding = new Thickness(14, 4, 14, 4), Margin = new Thickness(0, 10, 0, 2),
                               HorizontalAlignment = HorizontalAlignment.Right, IsEnabled = false };
        Grid.SetRow(los, 3); Grid.SetColumnSpan(los, 2);
        raster.Children.Add(los);

        List<Auswahlwert> personen = new();
        DateOnly? tag = null;
        void LeuteZeigen()
        {
            leute.Children.Clear();
            int? avId = (av.SelectedItem as Auswahlwert)?.Id;
            foreach (var p in personen.Where(p => p.Id != avId))
                leute.Children.Add(new CheckBox { Content = p.Erklaerung, Tag = p, Margin = new Thickness(0, 1, 0, 1) });
            los.IsEnabled = avId != null;
        }
        kalender.SelectedDatesChanged += (_, _) =>
        {
            if (kalender.SelectedDate is not { } d) return;
            tag = DateOnly.FromDateTime(d);
            // Plan in diese Woche, damit die Leute des Tages bekannt sind (und man gleich sieht, was dort los ist)
            ZeigeWoche(tag.Value, zumTag: true);
            personen = PersonenAmTag(tag.Value);
            av.ItemsSource = personen;
            av.IsEnabled = personen.Count > 0;
            tagText.Text = personen.Count == 0 ? $"{Datumshilfe.AnzeigeMitWochentag(tag.Value)}: niemand im Plan."
                                               : Datumshilfe.AnzeigeMitWochentag(tag.Value);
            tagText.Foreground = personen.Count == 0 ? Brushes.Firebrick : Brushes.Gray;
            LeuteZeigen();
            Mouse.Capture(null);   // der Kalender hält sonst die Maus fest, der nächste Klick ginge verloren
        };
        av.SelectionChanged += (_, _) => LeuteZeigen();
        los.Click += (_, _) =>
        {
            if (tag is not { } t || av.SelectedItem is not Auswahlwert avWahl) return;
            var mitarbeiter = leute.Children.OfType<CheckBox>().Where(c => c.IsChecked == true).Select(c => (Auswahlwert)c.Tag).ToList();
            string? z = string.IsNullOrWhiteSpace(zeit.Text) ? null : zeit.Text.Trim();
            menue.IsOpen = false;
            if (PoolEinplanen(a, t, z, avWahl, mitarbeiter) is { } meldung)
            {
                status.Text = meldung;
                PoolGeaendert?.Invoke();
            }
        };
        return raster;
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
