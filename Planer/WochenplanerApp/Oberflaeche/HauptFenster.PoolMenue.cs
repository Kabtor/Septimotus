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
//  1.627 (Anwender 21.12.2026): alles bleibt im Untermenü, kein weiteres
//  Fenster. Links der Kalender des Planers (KW, Feiertage), direkt daneben
//  der Zeit-Regler (ZeitRegler.cs, wie der Zeit-Balken im Plan), darunter
//  AV aus einer Liste und Mitarbeiter aus einer Liste (stehen dann darunter,
//  🗑 nimmt sie wieder heraus). Dunkel im Planer-Stil, wächst mit dem
//  Blindfischmodus.
//  VBA-Vergleich: ein Kontextmenü (CommandBars("Cell")) mit Untermenüs,
//  das letzte enthält eine kleine UserForm.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>
    /// 1.748 (Anwender 27.12.2026): Eine fremde Liste mit Aufträgen (z. B. aus dem Report) bekommt dasselbe wie der
    /// Auftragspool: Rechtsklick-Menü des Pools, Zeile in den Plan ziehen, Zoom und Rad-Klick-Rollen.
    /// auftragAus macht aus einer Zeile der Liste den Pool-Auftrag (null = keiner).
    /// VBA-Vergleich: dieselben Ereignis-Makros, die das Pool-Blatt hat, auch an ein anderes Blatt hängen.
    /// </summary>
    internal void PoolListeAnbinden(Window fenster, DataGrid liste, Func<object?, PoolAuftrag?> auftragAus, TextBlock status)
    {
        // 1.752 (Anwender 28.12.2026): „Auftrag bearbeiten …“ auch in Listen aus dem Report (dort z. B. ausblenden)
        Action<PoolAuftrag>? bearbeiten = _db is { NurLesen: false } db0
            ? a => { if (PoolBearbeiten(fenster, db0, a)) { PoolGeaendert?.Invoke(); status.Text = $"Gespeichert: {a.PlanNummer ?? a.OrtText}."; } }
            : null;
        PoolMenueEinrichten(liste, _db, status, bearbeiten, auftragAus);
        Point? start = null;
        PoolAuftrag? gezogen = null;
        liste.PreviewMouseLeftButtonDown += (_, e) =>
        {
            start = null;
            var d = e.OriginalSource as DependencyObject;
            if (SucheEltern<System.Windows.Controls.Primitives.ScrollBar>(d) != null || SucheEltern<DataGridRow>(d) is not { } zeile) return;
            if (auftragAus(zeile.Item) is not { } a) return;
            start = e.GetPosition(liste);
            gezogen = a;
        };
        liste.PreviewMouseLeftButtonUp += (_, _) => start = null;
        liste.PreviewMouseMove += (_, e) =>
        {
            if (start is not Point s || gezogen is not { } a) return;
            if (e.LeftButton != MouseButtonState.Pressed) { start = null; return; }
            var jetzt = e.GetPosition(liste);
            if (Math.Abs(jetzt.X - s.X) < SystemParameters.MinimumHorizontalDragDistance
                && Math.Abs(jetzt.Y - s.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            start = null;
            status.Text = "In eine Zeile im Plan ziehen und loslassen …";
            DragDrop.DoDragDrop(liste, new DataObject(PoolFormat, a), DragDropEffects.Copy);
        };
    }

    /// <summary>Rechtsklick-Menü der Pool-Liste einrichten (aus PoolFensterZeigen).</summary>
    private void PoolMenueEinrichten(DataGrid liste, PlanerDatenbank db, TextBlock status, Action<PoolAuftrag>? bearbeiten = null,
                                     Func<object?, PoolAuftrag?>? auftragAus = null)
    {
        var menue = new ContextMenu();
        liste.ContextMenu = menue;
        string? zellText = null;   // Text der Zelle unter der Maus (für „Kopieren“)
        // Rechtsklick markiert die Zeile unter der Maus (wie in Excel)
        liste.PreviewMouseRightButtonDown += (_, e) =>
        {
            var d = e.OriginalSource as DependencyObject;
            if (SucheEltern<DataGridRow>(d) is { } zeile) liste.SelectedItem = zeile.Item;
            zellText = SucheEltern<DataGridCell>(d)?.Content is TextBlock tb ? tb.Text : null;
        };
        menue.Opened += (_, _) =>
        {
            menue.Items.Clear();
            MenueGroesse(menue);   // Blindfischmodus wie die anderen Rechtsklick-Menüs
            if ((auftragAus != null ? auftragAus(liste.SelectedItem) : liste.SelectedItem as PoolAuftrag) is not PoolAuftrag a) { menue.IsOpen = false; return; }
            try { MenueFuellen(menue, a); }
            catch (Exception f)
            {
                Fehlerprotokoll.Schreiben("Pool-Rechtsklick", f);
                menue.Items.Add(new MenuItem { Header = "Menü konnte nicht aufgebaut werden", IsEnabled = false });
            }
        };

        void MenueFuellen(ContextMenu m, PoolAuftrag a)
        {
            // ---- 1.752 (Anwender 28.12.2026): Text aus der Liste kopieren ----
            // VBA-Vergleich: Range("B5").Copy – nur der Text der einen Zelle.
            if (!string.IsNullOrWhiteSpace(zellText))
            {
                string t = zellText.Trim();
                var kopieren = new MenuItem { Header = "Kopieren: „" + (t.Length > 40 ? t[..40] + " …" : t) + "“" };
                kopieren.Click += (_, _) =>
                {
                    try { Clipboard.SetText(t); status.Text = "Kopiert: " + t; }
                    catch (Exception f) { status.Text = "Kopieren ging nicht: " + Fehlerprotokoll.VerstaendlichKurz(f); }
                };
                m.Items.Add(kopieren);
                m.Items.Add(new Separator());
            }
            // ---- Bericht Bedienbarkeit Punkt 44 (Anwender 27.12.2026): bearbeiten auch ohne Doppelklick ----
            if (bearbeiten != null)
            {
                var bearb = new MenuItem { Header = "Auftrag bearbeiten …", InputGestureText = "Strg+Enter", FontWeight = FontWeights.SemiBold };
                bearb.Click += (_, _) => bearbeiten(a);
                m.Items.Add(bearb);
                m.Items.Add(new Separator());
            }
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

            // ---- 1.752 (Anwender 28.12.2026): ausblenden ohne Umweg über „Auftrag bearbeiten“ ----
            // Zurückholen: im Pool Status „Ausgeblendet“ (im Report „ausgeblendet / weg“) wählen, dann hier „Wieder anzeigen“.
            // Nur gespeicherte Aufträge (Id > 0): Zeilen nur aus einer externen Quelle würden sonst neu angelegt.
            if (!db.NurLesen && a.Id > 0)
            {
                bool war = a.Ausgeblendet;
                var aus = new MenuItem
                {
                    Header = war ? "Wieder im Auftragspool zeigen" : "Nicht mehr im Auftragspool zeigen",
                    ToolTip = war ? "Hebt das Ausblenden auf." : "Wie der Haken in „Auftrag bearbeiten“. Zurückholen: Status „Ausgeblendet“ wählen, dann Rechtsklick › „Wieder im Auftragspool zeigen“.",
                };
                aus.Click += (_, _) =>
                {
                    try
                    {
                        var n = a.Kopie();
                        n.Ausgeblendet = !war;
                        db.PoolSpeichern(n);
                        a.Ausgeblendet = n.Ausgeblendet;
                        PoolGeaendert?.Invoke();
                        status.Text = war ? $"{a.PlanNummer ?? a.OrtText} wird wieder angezeigt."
                                          : $"{a.PlanNummer ?? a.OrtText} ausgeblendet. Zurückholen: Status „Ausgeblendet“ wählen, Rechtsklick › „Wieder im Auftragspool zeigen“.";
                    }
                    catch (Exception f)
                    {
                        Fehlerprotokoll.Schreiben("Pool: ausblenden", f);
                        status.Text = "Konnte nicht gespeichert werden: " + Fehlerprotokoll.VerstaendlichKurz(f);
                    }
                };
                m.Items.Add(aus);
            }

            // ---- Punkte von Plugins (1.633, z. B. „Bestellportal“) ----
            foreach (var (text, sichtbar, aktion) in Erweiterungen.Auftraege.PoolMenuePunkte)
            {
                bool zeigen;
                try { zeigen = sichtbar(a); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Pool-Rechtsklick: " + text, f); zeigen = false; }
                if (!zeigen) continue;
                var punkt = new MenuItem { Header = text };
                punkt.Click += (_, _) =>
                {
                    try { aktion(a); }
                    catch (Exception f) { Fehlerprotokoll.Schreiben("Pool-Rechtsklick: " + text, f); status.Text = text + ": " + Fehlerprotokoll.VerstaendlichKurz(f); }
                };
                m.Items.Add(punkt);
            }
            // ---- 1.721: Untermenüs von Plugins (z. B. „Störung zuweisen ▸“) ----
            foreach (var (text, punkte) in Erweiterungen.Auftraege.PoolUntermenues)
            {
                IReadOnlyList<(string Text, string? Tipp, Action Aktion)>? liste;
                try { liste = punkte(a); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Pool-Rechtsklick: " + text, f); liste = null; }
                if (liste is not { Count: > 0 }) continue;
                var oben = new MenuItem { Header = text };
                foreach (var (t, tipp, aktion) in liste)
                {
                    var p = new MenuItem { Header = t, ToolTip = tipp };
                    p.Click += (_, _) =>
                    {
                        try { aktion(); }
                        catch (Exception f) { Fehlerprotokoll.Schreiben("Pool-Rechtsklick: " + text, f); status.Text = text + ": " + Fehlerprotokoll.VerstaendlichKurz(f); }
                    };
                    oben.Items.Add(p);
                }
                m.Items.Add(oben);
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

    /// <summary>Inhalt des Untermenüs „Einplanen am“: Kalender + Zeit-Regler, AV, Mitarbeiter, Knopf.</summary>
    private FrameworkElement EinplanenFeld(PoolAuftrag a, ContextMenu menue, TextBlock status)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        TextBlock Kopf(string text) => new() { Text = text, Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 8, 0, 2) };
        ComboBox Liste() => new() { Foreground = Brushes.Black, DisplayMemberPath = nameof(Auswahlwert.Erklaerung), IsEnabled = false };

        // ---- oben: Kalender, direkt daneben die Zeit ----
        var kalender = new Monatskalender();
        if (_db is { } db) kalender.FeiertageLaden = (von, bis) => db.LadeFeiertage(von, bis);
        var heute = Datumshilfe.Heute;
        kalender.Zeigen(heute, Datumshilfe.Montag(heute));
        var regler = new ZeitRegler(200) { Margin = new Thickness(10, 0, 0, 0) };
        var oben = new StackPanel { Orientation = Orientation.Horizontal, Children = { kalender, regler } };

        var tagText = new TextBlock { Text = "Erst einen Tag im Kalender wählen.", Foreground = leise, Margin = new Thickness(0, 6, 0, 0), TextWrapping = TextWrapping.Wrap };
        var av = Liste();
        var maListe = Liste();
        var maZeilen = new StackPanel { Margin = new Thickness(0, 4, 0, 0) };
        var los = Knoepfe.Haupt(new Button { Content = "Einplanen", Style = knopfStil, IsEnabled = false,
                                             HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 10, 0, 0) });

        var alles = new StackPanel { Children = { oben, tagText, Kopf("AV"), av, Kopf("Mitarbeiter"), maListe, maZeilen, los } };
        var rahmen = new Border { Child = alles, Padding = new Thickness(8), CornerRadius = new CornerRadius(4),
                                  Background = (Brush)Application.Current.FindResource("LeisteHintergrund") };
        TextElement.SetForeground(rahmen, schrift);

        List<Auswahlwert> personen = new();
        var gewaehlt = new List<Auswahlwert>();
        DateOnly? tag = null;
        bool fuellt = false;

        void MitarbeiterZeigen()
        {
            int? avId = (av.SelectedItem as Auswahlwert)?.Id;
            gewaehlt.RemoveAll(p => p.Id == avId);   // wer AV ist, ist nicht zusätzlich Mitarbeiter
            fuellt = true;
            maListe.ItemsSource = personen.Where(p => p.Id != avId && gewaehlt.All(g => g.Id != p.Id)).ToList();
            maListe.SelectedIndex = -1;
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

        kalender.TagGewaehlt += t =>
        {
            tag = t;
            kalender.GewaehlterTag = t;                   // Nachttest 28.12.2026: der Tag selbst in der Akzentfarbe
            kalender.Zeigen(t, Datumshilfe.Montag(t));   // gewählte Woche hinterlegt
            // Plan in diese Woche, damit die Leute des Tages bekannt sind (und man gleich sieht, was dort los ist)
            ZeigeWoche(t, zumTag: true);
            personen = PersonenAmTag(t);
            gewaehlt.Clear();
            av.ItemsSource = personen;
            av.IsEnabled = personen.Count > 0;
            tagText.Text = Datumshilfe.AnzeigeMitWochentag(t) + (personen.Count == 0 ? ": niemand im Plan." : "");
            tagText.Foreground = personen.Count == 0 ? Brushes.Orange : schrift;
            regler.Belegt(null);
            MitarbeiterZeigen();
        };
        av.SelectionChanged += (_, _) =>
        {
            // schon verplante Zeiten des AV an dem Tag orange im Regler (wie im Plan)
            // (alle Zeilen des AV an dem Tag; ganztägige gestreift)
            if (tag is { } t && av.SelectedItem is Auswahlwert w)
                regler.Belegt(BelegteZeiten(_alleZeilen, w.Id, t, null));
            else regler.Belegt(null);
            MitarbeiterZeigen();
        };
        maListe.SelectionChanged += (_, _) =>
        {
            if (fuellt || maListe.SelectedItem is not Auswahlwert p) return;
            gewaehlt.Add(p);
            Dispatcher.BeginInvoke(MitarbeiterZeigen);   // nicht mitten im SelectionChanged die Liste tauschen
        };
        los.Click += (_, _) =>
        {
            if (tag is not { } t || av.SelectedItem is not Auswahlwert avWahl) return;
            string? zeit = regler.Zeit is { } z ? Zeittext.Ersetzen(null, z.Von, z.Bis) : null;
            menue.IsOpen = false;
            if (PoolEinplanen(a, t, zeit, avWahl, gewaehlt.ToList()) is { } meldung)
            {
                status.Text = meldung;
                PoolGeaendert?.Invoke();
            }
        };
        return rahmen;
    }

    /// <summary>Eigene Leute am Tag (aus der gezeigten Woche): AVs zuerst, dann der Rest, je nach ABC; ohne Abwesende.</summary>
    private List<Auswahlwert> PersonenAmTag(DateOnly tag) =>
        _alleZeilen.Where(z => z.Datum == tag && z.MitarbeiterId != null && z.Art == Zeilenart.Person
                               && z.FremdeAbteilung == null && !z.NameFremd)
                   .GroupBy(z => z.MitarbeiterId!.Value)
                   .Where(g => !g.Any(z => z.Abwesend))
                   .Select(g => (Zeile: g.First(), Av: g.Any(z => z.IstAv)))
                   .OrderBy(p => p.Av ? 0 : 1).ThenBy(p => p.Zeile.Name, StringComparer.CurrentCultureIgnoreCase)
                   .Select(p => new Auswahlwert(p.Zeile.MitarbeiterId!.Value, p.Zeile.Name, p.Av ? p.Zeile.Name + "  (AV an dem Tag)" : p.Zeile.Name))   // Nachttest 28.12.: nicht „heute“, es ist der gewählte Tag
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

        // Plugins dürfen vorher prüfen (z. B. ob es schon eine Anfrage gibt) und einen anderen Auftrag nehmen oder abbrechen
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
