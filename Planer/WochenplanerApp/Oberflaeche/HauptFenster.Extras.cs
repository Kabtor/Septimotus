// =====================================================================
//  HauptFenster.Extras.cs – Hilfen beim Bearbeiten
// =====================================================================
//  Noch ein Teil des Hauptfensters ("partial class"):
//    * Listen (Org, Gruppe, Fahrzeug, Erledigt) gehen mit EINEM Klick auf
//    * Links bei Ort und Auftrag ändern (Strg + K)
//    * Fett, Kursiv, Schriftfarbe von Hand (Leiste oben im Rechtsklick-Menü,
//      Strg + Umschalt + F / K wie im deutschen Excel)
//    * kräftiger Rahmen um die Zeile, in der der Cursor steht
//    * Tagesmarkierung "Dienst" an/aus (Regeln dazu kommen aus Plugins)
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // =================================================================
    //  Listen mit einem Klick öffnen
    // =================================================================

    /// <summary>
    /// Klick in eine Zelle mit Auswahlliste: Die Tabelle markiert die Zelle wie immer
    /// (beim Drücken der Maustaste). Beim Loslassen auf DERSELBEN Zelle geht die Liste
    /// gleich auf; man braucht also nur einen Klick. Zieht man die Maus über mehrere
    /// Zellen (markieren), passiert nichts. Mit Umschalt oder Strg bleibt es beim Markieren.
    /// </summary>
    private (PlanZeile Zeile, DataGridColumn Spalte)? _klickZelle;

    private void Plan_MausGedrueckt(object sender, MouseButtonEventArgs e)
    {
        _klickZelle = null;
        var element = e.OriginalSource as DependencyObject;

        // Klick auf den Text eines Links (Ort, Auftrag): Link öffnen, wie in Excel – auch wenn
        // die Zelle schon markiert ist (sonst würde die Tabelle mit dem Bearbeiten anfangen).
        // Der Klick wird hier "vorab" abgefangen; die Zelle wird trotzdem markiert.
        // Bearbeiten geht weiter mit F2, Lostippen oder einem Klick neben den Text.
        // Klick auf einen Link MITTEN im Text (Hinweis, Tätigkeit ...): genauso öffnen
        if (e.ClickCount == 1 && Keyboard.Modifiers == ModifierKeys.None
            && SucheEltern<System.Windows.Documents.Hyperlink>(element) is { Tag: string textLink }
            && SucheEltern<DataGridCell>(element) is { IsEditing: false } textZelle
            && SucheEltern<DataGridRow>(element)?.Item is PlanZeile textZeile)
        {
            e.Handled = true;
            Plan.CommitEdit(DataGridEditingUnit.Row, true);
            ZelleAuswaehlen(textZeile, textZelle.Column);
            Plan.Focus();
            textZelle.Focus();
            LinkBeimLoslassen(textLink, textZelle);   // 1.805: erst beim Loslassen, wie in Excel
            return;
        }

        if (e.ClickCount == 1 && Keyboard.Modifiers == ModifierKeys.None
            && SucheEltern<TextBlock>(element) is { Tag: string link } && link.Length > 0
            && SucheEltern<DataGridCell>(element) is { IsEditing: false, Column: PlanSpalte { LinkFeld: not null } } linkZelle
            && SucheEltern<DataGridRow>(element)?.Item is PlanZeile linkZeile)
        {
            e.Handled = true;
            Plan.CommitEdit(DataGridEditingUnit.Row, true);   // falls woanders gerade getippt wird
            ZelleAuswaehlen(linkZeile, linkZelle.Column);
            // Tastatur gleich auf diese Zelle (sonst geht Entf ins Leere, weil der Klick
            // oben abgefangen wurde und der Browser beim Öffnen den Fokus holt)
            Plan.Focus();
            linkZelle.Focus();
            LinkBeimLoslassen(link, linkZelle);   // 1.805: erst beim Loslassen, wie in Excel
            return;
        }

        if (e.ClickCount != 1 || Keyboard.Modifiers != ModifierKeys.None) return;
        var zelle = SucheEltern<DataGridCell>(element);
        // 1.706 (Anwender 26.12.2026): Monteur (nur lesen) klickt in Erledigt der eigenen Zeile: statt der Liste das
        // kurze Menü wie beim Rechtsklick (HauptFenster.Rueckmeldung.cs)
        if (Plan.IsReadOnly)
        {
            if (zelle is { IsEditing: false } && SucheEltern<DataGridRow>(element)?.Item is PlanZeile eigene)
            {
                if (ErledigtMenueStattListe(eigene, zelle.Column)) _klickZelle = (eigene, zelle.Column);
                else if (zelle.Column is PlanSpalte { Feld: "Erledigt" }) Statuszeile.Text = ErledigtWarumNicht(eigene);
            }
            return;
        }
        if (zelle == null || zelle.IsEditing || zelle.Column is not PlanSpalte { Auswahl: not null }) return;
        if (SucheEltern<DataGridRow>(element)?.Item is PlanZeile { Art: not Zeilenart.Tageskopf } zeile)
            _klickZelle = (zeile, zelle.Column);
    }

    // =================================================================
    //  1.805 (Anwender 01.01.2027): Links wie in Excel
    // =================================================================
    //  * kurz klicken           -> Link öffnen (beim Loslassen)
    //  * Maustaste gedrückt halten -> nur markieren, Link bleibt zu
    //  * Doppelklick            -> bearbeiten (vorher ging schon beim ersten Klick der Link auf)
    //  Darum geht der Link erst auf, wenn die Doppelklick-Zeit vorbei ist und kein zweiter Klick kam.
    //  VBA-Vergleich: Excel selbst macht das so; in VBA gäbe es dafür nur Worksheet_FollowHyperlink.
    /// <summary>So lange (ms) gedrückt halten = nur markieren. Excel nimmt etwa eine Sekunde, hier etwas kürzer.</summary>
    internal const int LinkHalteZeit = 600;
    private (string Link, DataGridCell Zelle, long Gedrueckt)? _linkDruck;

    private void LinkBeimLoslassen(string link, DataGridCell zelle) => _linkDruck = (link, zelle, Environment.TickCount64);

    /// <summary>Aus Plan_MausLosgelassen: kurzer Klick auf denselben Link = öffnen (nach der Doppelklick-Zeit), gehalten = nur markiert.</summary>
    private void LinkNachKlickOeffnen(DataGridCell? zelle)
    {
        if (_linkDruck is not { } d) return;
        _linkDruck = null;
        if (zelle != d.Zelle) return;   // Maus woanders losgelassen: nichts öffnen
        if (!LinkKurzGeklickt(d.Gedrueckt, Environment.TickCount64))
        {
            Statuszeile.Text = "Zelle markiert, Link nicht geöffnet (Maus gehalten). Bearbeiten: F2, Lostippen oder Doppelklick.";
            return;
        }
        var takt = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(GetDoubleClickTime() + 30) };
        takt.Tick += (_, _) =>
        {
            takt.Stop();
            if (_letzterDoppelklick >= d.Gedrueckt) return;   // es war ein Doppelklick: bearbeiten statt öffnen
            PlanSpalte.LinkOeffnen(d.Link);
        };
        takt.Start();
    }

    /// <summary>Kurz geklickt (Link öffnen) oder gehalten (nur markieren)? Eigene Methode für den Test.</summary>
    internal static bool LinkKurzGeklickt(long gedrueckt, long losgelassen) => losgelassen - gedrueckt < LinkHalteZeit;

    /// <summary>Wird beim Loslassen der Maus aufgerufen (Plan_MausLosgelassen).</summary>
    private void ListeNachKlickOeffnen(DataGridCell? zelle)
    {
        if (_klickZelle is not { } ziel || zelle?.Column != ziel.Spalte) return;
        _klickZelle = null;
        // 1.706: nur lesen (Monteur, eigene Zeile in Erledigt) = Menü statt Liste
        void Oeffnen() { if (Plan.IsReadOnly) ErledigtMenueOeffnen(zelle); else Plan.BeginEdit(); }
        // 1.489: Hat die Zelle eine eigene Doppelklick-Aktion (z. B. Plugin: "Erledigt" -> Bestellportal),
        // die Liste erst nach der Doppelklick-Zeit öffnen. Sonst geht der zweite Klick in die offene Liste.
        if (ziel.Spalte is PlanSpalte sp && ziel.Zeile is PlanZeile pz && Erweiterungen.Auftraege.Doppelklick(sp.Feld, pz) != null)
        {
            long geklickt = Environment.TickCount64;
            var takt = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(GetDoubleClickTime() + 30) };
            takt.Tick += (_, _) =>
            {
                takt.Stop();
                if (_letzterDoppelklick >= geklickt) return;   // es war ein Doppelklick: keine Liste
                if (!_bearbeitetGerade && Plan.SelectedCells.Count == 1
                    && Plan.CurrentCell.Column == ziel.Spalte && Plan.CurrentCell.Item is PlanZeile { Art: not Zeilenart.Tageskopf })
                    Oeffnen();
            };
            takt.Start();
            return;
        }
        // Erst wenn die Tabelle mit dem Klick fertig ist (und evtl. gespeichert hat)
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            if (!_bearbeitetGerade && Plan.SelectedCells.Count == 1
                && Plan.CurrentCell.Column == ziel.Spalte && Plan.CurrentCell.Item is PlanZeile { Art: not Zeilenart.Tageskopf })
                Oeffnen();
        });
    }

    /// <summary>
    /// Die Liste war offen, und man hat woanders hingeklickt. Diesen Klick schluckt die
    /// Liste (sie klappt nur zu). Damit man nicht dreimal klicken muss, reichen wir ihn
    /// an die Zelle unter der Maus weiter: markieren und, wenn dort auch eine Liste ist, öffnen.
    /// </summary>
    private void KlickWeiterreichen()
    {
        Point pos = Mouse.GetPosition(Plan);
        if (pos.X < 0 || pos.Y < 0 || pos.X > Plan.ActualWidth || pos.Y > Plan.ActualHeight) return;
        var getroffen = Plan.InputHitTest(pos) as DependencyObject;
        if (SucheEltern<DataGridCell>(getroffen) is not { } zelle
            || SucheEltern<DataGridRow>(getroffen)?.Item is not PlanZeile zeile) return;

        ZelleAuswaehlen(zeile, zelle.Column);
        if (!Plan.IsReadOnly && zeile.Art != Zeilenart.Tageskopf && zelle.Column is PlanSpalte { Auswahl: not null })
            Dispatcher.BeginInvoke(DispatcherPriority.Background, () => { if (!_bearbeitetGerade) Plan.BeginEdit(); });
    }

    /// <summary>
    /// Sicherheitsnetz: Zellen, die noch blau "markiert" aussehen, aber gar nicht mehr
    /// markiert sind, wieder normal zeichnen. (Das passiert in WPF manchmal, wenn Zeilen
    /// beim Scrollen wiederverwendet werden.)
    /// </summary>
    private void MarkierungAufraeumen()
    {
        var markiert = Plan.SelectedCells.ToHashSet();
        foreach (var zelle in AlleZellen(Plan))
            if (zelle.IsSelected && !markiert.Contains(new DataGridCellInfo(zelle)))
                zelle.IsSelected = false;
    }

    private static IEnumerable<DataGridCell> AlleZellen(DependencyObject element)
    {
        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(element); i++)
        {
            var kind = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
            if (kind is DataGridCell zelle) { yield return zelle; continue; }   // in Zellen nicht weitersuchen
            foreach (var z in AlleZellen(kind)) yield return z;
        }
    }

    // =================================================================
    //  Links bei Ort und Auftrag
    // =================================================================

    /// <summary>Strg + K oder Rechtsklick: Link der markierten Ort- oder Auftragszelle ändern.</summary>
    private void LinkBearbeiten()
    {
        if (Plan.IsReadOnly || Plan.CurrentCell.Item is not PlanZeile zeile || zeile.Art == Zeilenart.Tageskopf) return;
        if (Plan.CurrentCell.Column is not PlanSpalte { LinkFeld: not null } spalte)
        {
            Statuszeile.Text = "Links gibt es bei Ort und Auftrag. Bitte dort eine Zelle markieren.";
            return;
        }
        string dbSpalte = spalte.LinkFeld == "OrtLink" ? "ort_link" : "auftrag_link";
        string? alterLink = Feldtext(zeile, spalte.LinkFeld);

        string? alterText = Feldtext(zeile, spalte.Feld);
        bool istOrt = spalte.LinkFeld == "OrtLink";   // nur beim Ort: Koordinaten -> Google Maps
        var fenster = new LinkFenster(Ueberschrift(spalte), alterText, alterLink, istOrt) { Owner = this };
        if (fenster.ShowDialog() != true) return;

        // Was hat sich geändert? (Das Fenster zeigt den Text einzeilig, darum so vergleichen.)
        string? alterTextEinzeilig = string.IsNullOrWhiteSpace(alterText)
            ? null : alterText.Replace("\r", "").Replace("\n", " ").Trim();
        var werte = new List<(string, object?)>();
        if (fenster.Text != alterTextEinzeilig) werte.Add((PlanerDatenbank.Spalten[spalte.Feld], fenster.Text));
        if (fenster.Link != alterLink) werte.Add((dbSpalte, fenster.Link));
        if (werte.Count == 0) return;

        Speichern(zeile, werte.ToArray(),
                  $"Link {Ueberschrift(spalte)} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})");
    }

    private void Menue_Link(object sender, RoutedEventArgs e) => LinkBearbeiten();

    // =================================================================
    //  Fett, Kursiv, Farbe von Hand (Tabelle einsatz_format)
    // =================================================================

    /// <summary>Die markierten Zellen, die man hervorheben kann (nur mit Eintrag, nur Spalten mit Format).</summary>
    private List<(PlanZeile Zeile, string Feld, Hervorhebung Jetzt)> FormatZellen() =>
        Plan.SelectedCells
            .Where(c => c.Item is PlanZeile { EinsatzId: not null } && c.Column is PlanSpalte s
                        && PlanerDatenbank.FormatFelder.ContainsKey(s.Feld))
            .Select(c =>
            {
                var zeile = (PlanZeile)c.Item;
                string feld = ((PlanSpalte)c.Column).Feld;
                var jetzt = typeof(PlanZeile).GetProperty(feld + "Format")?.GetValue(zeile) as Hervorhebung ?? Hervorhebung.Keine;
                return (zeile, feld, jetzt);
            })
            .ToList();

    /// <summary>
    /// Ändert die Hervorhebung aller markierten Zellen. "aendern" bekommt die alte
    /// Hervorhebung und liefert die neue. Strg + Z nimmt alles zusammen zurück.
    /// </summary>
    private void FormatAendern(string was, Func<Hervorhebung, Hervorhebung> aendern)
    {
        if (_db == null || Plan.IsReadOnly) return;
        var zellen = FormatZellen();
        if (zellen.Count == 0)
        {
            Statuszeile.Text = "Hervorheben geht nur in Zellen mit Eintrag (nicht bei Name, B, ID).";
            return;
        }
        try
        {
            // 1.185: alle Zellen in EINER Transaktion, mit Versionsprüfung je Eintrag
            var e = HandlungAusfuehren(h =>
            {
                foreach (var (zeile, feld, jetzt) in zellen)
                    h.Format(zeile.EinsatzId!.Value, zeile.Version, PlanerDatenbank.FormatFelder[feld], aendern(jetzt));
            });
            if (e == null) return;
            ZustandMerken($"{was} ({zellen.Count} Zelle(n))", zellen[0].Zeile.Datum, e);
            Statuszeile.Text = $"{was}: {zellen.Count} Zelle(n)";
        }
        catch (Exception fehler)
        {
            Meldung.Show("Hervorheben hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }

    /// <summary>Fett an/aus: Sind alle markierten schon fett, wird es ausgeschaltet, sonst eingeschaltet.</summary>
    private void FettUmschalten()
    {
        bool alleFett = FormatZellen() is { Count: > 0 } z && z.All(x => x.Jetzt.Fett);
        FormatAendern(alleFett ? "Fett aus" : "Fett", h => h with { Fett = !alleFett });
    }

    private void KursivUmschalten()
    {
        bool alleKursiv = FormatZellen() is { Count: > 0 } z && z.All(x => x.Jetzt.Kursiv);
        FormatAendern(alleKursiv ? "Kursiv aus" : "Kursiv", h => h with { Kursiv = !alleKursiv });
    }

    private void UnterstrichenUmschalten()
    {
        bool alle = FormatZellen() is { Count: > 0 } z && z.All(x => x.Jetzt.Unterstrichen);
        FormatAendern(alle ? "Unterstrichen aus" : "Unterstrichen", h => h with { Unterstrichen = !alle });
    }

    /// <summary>Schrift der ganzen Zelle größer/kleiner (Schritte von 2 Pixel, 8 bis 28; 12 = normal).</summary>
    private void GroesseAendern(int schritt)
    {
        FormatAendern(schritt > 0 ? "Schrift größer" : "Schrift kleiner", h =>
        {
            int neu = Math.Clamp((h.Groesse ?? (int)RichText.Grundgroesse) + schritt, 8, 28);
            return h with { Groesse = neu == (int)RichText.Grundgroesse ? null : neu };
        });
    }

    // Knöpfe in der Leiste oben im Rechtsklick-Menü
    private void Format_Unterstrichen(object sender, RoutedEventArgs e) { MenueSchliessen(); UnterstrichenUmschalten(); }
    private void Format_Groesser(object sender, RoutedEventArgs e) { MenueSchliessen(); GroesseAendern(+2); }
    private void Format_Kleiner(object sender, RoutedEventArgs e) { MenueSchliessen(); GroesseAendern(-2); }
    private void Format_Fett(object sender, RoutedEventArgs e) { MenueSchliessen(); FettUmschalten(); }
    private void Format_Kursiv(object sender, RoutedEventArgs e) { MenueSchliessen(); KursivUmschalten(); }
    private void Format_Entfernen(object sender, RoutedEventArgs e)
    {
        MenueSchliessen();
        FormatAendern("Hervorhebung entfernt", _ => Hervorhebung.Keine);
    }
    private void Format_Farbe(object sender, RoutedEventArgs e)
    {
        MenueSchliessen();
        // Die Farbe steht im Tag des Knopfs ("#FF0000"); leer = automatisch (schwarz)
        string? farbe = (sender as FrameworkElement)?.Tag as string;
        if (string.IsNullOrEmpty(farbe)) farbe = null;
        FormatAendern(farbe == null ? "Schriftfarbe automatisch" : "Schriftfarbe", h => h with { Schrift = farbe });
    }

    private void MenueSchliessen()
    {
        if (Plan.ContextMenu != null) Plan.ContextMenu.IsOpen = false;
    }

    // =================================================================
    //  Kräftiger Rahmen um die aktuelle Zeile
    // =================================================================

    private void Plan_CurrentCellChanged(object? sender, EventArgs e)
    {
        ZeilenRahmenSetzen();
        BandAktualisieren();   // 1.189: Menüband (HauptFenster.Menueband.cs)
    }

    /// <summary>
    /// Legt den Rahmen (ein Border über der Tabelle, Klicks gehen hindurch) genau
    /// über die Zeile mit dem Cursor. Wird beim Scrollen und nach dem Speichern nachgeführt.
    /// </summary>
    private void ZeilenRahmenSetzen()
    {
        if (ExcelMarkierungAn) ExcelRahmenSetzen();   // 1.101: Excel-Art, Zeilenrahmen nur wenn dazugeschaltet
        if ((ExcelMarkierungAn && Wirksam?.ZeilenRahmenDazu != true) || Plan.CurrentCell.Item is not PlanZeile zeile || zeile.Art == Zeilenart.Tageskopf
            || Plan.ItemContainerGenerator.ContainerFromItem(zeile) is not DataGridRow reihe || !reihe.IsVisible)
        {
            ZeilenRahmen.Visibility = Visibility.Collapsed;
            return;
        }

        double y = reihe.TranslatePoint(new Point(0, 0), Plan).Y;
        double h = reihe.ActualHeight;
        double kopf = Spaltenkopfhoehe();
        if (y + h <= kopf || y >= Plan.ActualHeight)
        {
            ZeilenRahmen.Visibility = Visibility.Collapsed;   // Zeile ist gerade nicht zu sehen
            return;
        }
        double oben = Math.Max(y - 1, kopf);
        ZeilenRahmen.Margin = new Thickness(0, oben, BreiteSenkrechteLeiste(), 0);
        ZeilenRahmen.Height = Math.Max(0, y + h + 1 - oben);
        ZeilenRahmen.Visibility = Visibility.Visible;
    }

    // =================================================================
    //  Tagesmarkierung "Dienst" an/aus (Umbau-Konzept Etappe 3)
    //    Seit 1.615 warnt der Planer selbst (fehlende Fähigkeit) und bietet
    //    Wochenende/Feiertage mit an (Dienst.StandardRegel). Plugins können
    //    über Dienst.RegelHinzufuegen weitere Regeln einhängen.
    // =================================================================

    private void DienstUmschalten(PlanZeile zeile)
    {
        if (_db == null || Plan.IsReadOnly || zeile.Art != Zeilenart.Person || zeile.MitarbeiterId is not int person) return;
        int? ich = _benutzer?.Id;
        DateOnly tag = zeile.Datum;
        string name = Erweiterungen.Dienst.Name;
        try
        {
            bool an = !_db.HatBereitschaft(tag, person);
            // Eingebaute Regel (1.615) und Plugins fragen: null = abbrechen, sonst alle Tage, die mit geändert werden
            if (Erweiterungen.Dienst.Tage(new Erweiterungen.DienstAenderung(tag, person, zeile.Name, an), _db,
                    (text, titel) => Meldung.Show(text, titel, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                is not { } tage) return;

            var geaendert = tage.Where(t => _db.SetzeBereitschaft(t, person, an, ich)).ToList();
            if (geaendert.Count > 0)
                Merken($"{name} {zeile.Name} {(an ? "an" : "aus")} ({TageText(geaendert)})", tag, () =>
                {
                    foreach (var t in geaendert) _db.SetzeBereitschaft(t, person, !an, ich);
                }, () =>
                {
                    foreach (var t in geaendert) _db.SetzeBereitschaft(t, person, an, ich);
                });
            Statuszeile.Text = $"{name} {zeile.Name} {(an ? "an" : "aus")}: {TageText(geaendert)}";
        }
        catch (Exception fehler)
        {
            Meldung.Show(name + " konnte nicht geändert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Wochenplaner",
                            MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        NeuLaden();
    }

    /// <summary>"Sa 28.11., So 29.11."</summary>
    private static string TageText(IEnumerable<DateOnly> tage) =>
        string.Join(", ", tage.Select(t => t.ToString("ddd dd.MM.", new System.Globalization.CultureInfo("de-DE"))));
}
