// =====================================================================
//  HauptFenster.Auftrag.cs – Nummer eintippen, der Rest füllt sich
// =====================================================================
//  Wie DoppelklickAuSTätigkeit und DoppelklickAVOrdner im alten Planer:
//
//    * eine Nummer, die ein Plugin kennt (Erweiterungen/Nachschlagen.cs, bei uns
//      eine Nummer wie "310-26" in einem Plugin) -> was das Plugin liefert
//    * eine Zahl ab 5 Ziffern (Teil der Auftragsnummer)
//        -> zuerst im Auftragspool, sonst Ordner in den Bereichsordnern:
//           Tätigkeit (und Ort, wenn ein Plugin das Namensmuster kennt),
//           Auftrag = ganze Nummer mit SharePoint-Link, Eingetragen von
//
//  Auslöser: Eintippen (Enter) in Auftrag oder Tätigkeit oder Doppelklick auf eine
//  solche Nummer (wie im VBA).
//  Passen mehrere Aufträge oder Ordner, kommt eine Auswahl.
//  Alles ist EIN Schritt für Strg + Z.
//
//  Die Suche selbst steht in Daten/Auftragsliste.cs; Pfade und Texte in der
//  Tabelle einstellung (auftragsliste_datei, auftragsordner_bereiche ...).
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Ab wie vielen Ziffern eine Zahl als Auftragsnummer gilt (Einstellung, sonst 5).</summary>
    private int MinZiffern(Dictionary<string, string?> e) =>
        int.TryParse(e.GetValueOrDefault("auftragsordner_min_ziffern"), out int n) && n > 0 ? n : 5;

    /// <summary>Ist das eine Nummer, die man nachschlagen kann?</summary>
    private bool IstNachschlagbar(string? text)
    {
        if (_db == null || string.IsNullOrWhiteSpace(text)) return false;
        if (Erweiterungen.Nachschlagen.Erkennt(text)) return true;   // ein Plugin kennt die Nummer (1.262)
        if (!text.Trim().All(char.IsAsciiDigit)) return false;   // schnell: normaler Text, ohne Datenbank
        try { return Auftragssuche.IstOrdnerNummer(text, MinZiffern(_db.LadeEinstellungswerte())); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
    }

    /// <summary>
    /// Schlägt die Nummer nach und schreibt alles in die Zeile.
    /// automatisch = gerade eingetippt: Findet die Ordnersuche nichts, gibt es keine
    /// Meldung (vielleicht war es einfach eine SAP-Nummer), nur einen Hinweis unten.
    /// Ergebnis: true = übernommen; false = nichts übernommen (dann speichert der
    /// Aufrufer den getippten Text ganz normal).
    /// </summary>
    private bool AuftragNachschlagen(PlanZeile zeile, string nummer, bool automatisch, bool taetigkeitFragen = true)
    {
        if (_db == null || Plan.IsReadOnly || zeile.Art == Zeilenart.Tageskopf) return false;
        nummer = nummer.Trim();
        if (NachschlagFinden(nummer, zeile.Datum, zeile.Name, zeile.Art, automatisch, zeile.Org) is not { } fund) return false;
        var werte = fund.Werte;

        // 1.720 (Wunsch 27.12.2026): steht schon eine andere Tätigkeit da, erst fragen statt still zu überschreiben.
        // false = abgebrochen: der Aufrufer trägt dann nur die getippte Nummer ein.
        if (taetigkeitFragen && !TaetigkeitKlaeren(zeile, nummer, werte)) return false;

        // Eingetragen von: eigener Name und Uhrzeit, wenn noch leer (wie DoppelklickNameDatum)
        if (_benutzer is { } ich && string.IsNullOrWhiteSpace(zeile.EingetragenVon))
        {
            werte.Add(("eingetragen_von_id", ich.Id));
            werte.Add(("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
        }

        string was = $"Auftrag {nummer} {fund.Quelle} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
        if (Speichern(zeile, werte.ToArray(), was) is not int neueId) return true;   // Fehler wurde schon gemeldet
        // Aus dem Pool oder Ordner: im offenen Pool-Fenster als eingeplant zeigen
        if (fund.WiePool && (_poolFenster != null || Application.Current.Windows.OfType<Window>().Any(w => w.Title == "Auftragspool")))
            _ausPoolEingeplant.Add(neueId);
        Statuszeile.Text = "Übernommen: " + was;
        return true;
    }

    /// <summary>
    /// 1.720: Nachschlagen will die Tätigkeit setzen, es steht aber schon ein anderer Text da.
    /// Auswahl: Überschreiben / Nur Neues ergänzen (nur Wörter, die noch fehlen) / Mit Datum ergänzen / Abbrechen.
    /// Gleicher Text oder leere Zelle: keine Frage. Ändert den Wert in werte; false = Abbrechen.
    /// VBA-Vergleich: wie eine MsgBox mit eigenen Knöpfen vor dem Range.Value = ...
    /// </summary>
    private bool TaetigkeitKlaeren(PlanZeile zeile, string nummer, List<(string Spalte, object? Wert)> werte)
    {
        int i = werte.FindIndex(w => w.Spalte == "taetigkeit");
        if (i < 0) return true;
        string neu = (werte[i].Wert as string ?? "").Trim();
        string alt = (zeile.Taetigkeit ?? "").Trim();
        if (neu.Length == 0) { werte.RemoveAt(i); return true; }                        // nichts Neues: alte bleibt
        if (alt.Length == 0 || alt == nummer || string.Equals(alt, neu, StringComparison.OrdinalIgnoreCase)) return true;
        if (alt.Contains(neu, StringComparison.OrdinalIgnoreCase)) { werte.RemoveAt(i); return true; }   // steht schon drin

        const string Ueber = "Überschreiben", Fehlend = "Nur Neues ergänzen", MitDatum = "Mit Datum ergänzen", Ab = "Abbrechen";
        string? wahl = WortWahl("Tätigkeit schon ausgefüllt",
            $"In der Tätigkeit steht schon:\n„{alt}“\n\nAuftrag {nummer} bringt:\n„{neu}“\n\nAbbrechen trägt nur die Nummer ein, die Tätigkeit bleibt.",
            new[] { Ueber, Fehlend, MitDatum, Ab });
        switch (wahl)
        {
            case Ueber: return true;
            case Fehlend:
                var fehlt = neu.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                               .Where(wort => !alt.Contains(wort.Trim(',', ';', '.'), StringComparison.OrdinalIgnoreCase)).ToList();
                if (fehlt.Count == 0) werte.RemoveAt(i);
                else werte[i] = ("taetigkeit", alt + " " + string.Join(" ", fehlt));
                return true;
            case MitDatum:
                werte[i] = ("taetigkeit", $"{alt}; {Datumshilfe.Heute:dd.MM.yy}: {neu}");
                return true;
            default: return false;   // Abbrechen oder Esc
        }
    }

    /// <summary>1.445: Was das Nachschlagen gefunden hat (Spalten der Tabelle einsatz), woher, und ob es ein Pool-/Ordnerauftrag ist.</summary>
    private sealed record NachschlagFund(List<(string Spalte, object? Wert)> Werte, string Quelle, bool WiePool);

    /// <summary>
    /// 1.445: Nur nachschlagen, nicht speichern: Plugin (z. B. AuS-MS-Nummer), dann Auftragspool, dann Auftragsordner.
    /// Mehrere Treffer: Auswahl. null = nichts gefunden oder abgebrochen (Meldung kam schon).
    /// Genutzt vom Plan (AuftragNachschlagen) und vom Terminfenster im My-Planer.
    /// VBA-Vergleich: eine Function, die die Werte zurückgibt, statt sie gleich in die Zellen zu schreiben.
    /// </summary>
    private NachschlagFund? NachschlagFinden(string nummer, DateOnly datum, string name, Zeilenart art, bool automatisch, string? orgJetzt = null)
    {
        if (_db == null) return null;
        nummer = nummer.Trim();
        Dictionary<string, string?> einst;
        try { einst = _db.LadeEinstellungswerte(); }
        catch (Exception fehler) { Hinweis("Einstellungen konnten nicht gelesen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler)); return null; }

        string benutzerordner = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        string Pfad(string? wert) => (wert ?? "").Trim().Replace("{USERPROFILE}", benutzerordner, StringComparison.OrdinalIgnoreCase);

        // ---- 1) Plugins: eigene Nummern (z. B. Listen-Nummer in einer Auftragsliste) ----
        (bool Zustaendig, NachschlagErgebnis? Ergebnis) plugin;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;   // VBA: Application.Cursor = xlWait
            plugin = Erweiterungen.Nachschlagen.Suchen(new NachschlagAnfrage(nummer, datum, name, automatisch));
        }
        catch (Exception fehler)
        {
            Hinweis("Beim Nachschlagen ist ein Fehler aufgetreten:\n\n" + Fehlerprotokoll.Verstaendlich(fehler));
            return null;
        }
        finally { Mouse.OverrideCursor = null; }

        if (plugin.Zustaendig)
        {
            if (plugin.Ergebnis is not { } ergebnis) return null;   // nicht gefunden oder abgebrochen (Meldung kam vom Plugin)
            var gefunden = ergebnis.Werte.Select(w => (w.Spalte, (object?)w.Wert)).ToList();
            // 1.733: Org nur in eine Zeile ohne Org (z. B. Auftrag eines Teams aus dessen Auftragsliste)
            if (ergebnis.OrgWennLeer is { } org && art == Zeilenart.Person && string.IsNullOrWhiteSpace(orgJetzt)
                && _orgs.FirstOrDefault(x => x.Text.Equals(org, StringComparison.OrdinalIgnoreCase))?.Id is int orgId)
                gefunden.Insert(0, ("org_id", orgId));
            return new NachschlagFund(gefunden, ergebnis.Quelle, false);
        }
        if (!Auftragssuche.IstOrdnerNummer(nummer, MinZiffern(einst))) return null;

        // ---- 1.204: Nummer steht im Auftragspool (als Auftrags- ODER Bestellnummer) ----
        // Dann gilt eine Bestellnummer genauso wie die Auftragsnummer, auch wenn der Ordner
        // nach der anderen Nummer benannt ist. Die getippte Nummer bleibt in der Zelle.
        if (PoolTreffer(nummer) is { } ausPool)
            return new NachschlagFund(PoolWerteBauen(ausPool, nummer, art, orgJetzt), "aus dem Pool", true);

        // ---- 2) Auftragsordner in den Bereichsordnern ---------------------
        var bereiche = (einst.GetValueOrDefault("auftragsordner_bereiche") ?? "")
                       .Split(';', StringSplitOptions.RemoveEmptyEntries).Select(Pfad)
                       .Select(b => OneDriveSuche.Finden(b, benutzerordner, ordner: true)).ToList();   // 1.182
        int tiefe = int.TryParse(einst.GetValueOrDefault("auftragsordner_tiefe"), out int t) && t > 0 ? t : 2;

        List<OrdnerTreffer> ordner;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            Statuszeile.Text = $"Suche Ordner mit {nummer} …";
            ordner = Auftragssuche.OrdnerSuchen(bereiche, nummer, tiefe);
        }
        finally { Mouse.OverrideCursor = null; }

        if (ordner.Count == 0)
        {
            string bereichNamen = string.Join(" oder ", bereiche.Select(Path.GetFileName));
            if (automatisch)
                Statuszeile.Text = $"Kein Auftragsordner mit {nummer} in {bereichNamen} gefunden; die Nummer wurde so gespeichert.";
            else
                Hinweis($"Kein Ordner mit der Nummer {nummer} in {bereichNamen} gefunden.");
            return null;
        }

        // Anzeige in der Auswahl: Pfad ab dem Bereich (z. B. "Bereich\Ort\...")
        string Anzeige(OrdnerTreffer o) =>
            bereiche.Select(b => Path.GetDirectoryName(b.TrimEnd('\\')) ?? b)
                    .FirstOrDefault(b => o.Pfad.StartsWith(b, StringComparison.OrdinalIgnoreCase)) is { } basis
                ? o.Pfad[basis.Length..].TrimStart('\\') : o.Pfad;

        var o = ordner.Count == 1 ? ordner[0]
              : Auswahl("Ordner auswählen", $"Mehrere Ordner mit {nummer} gefunden:", ordner, Anzeige);
        if (o == null) return null;

        // 1.263: Ort, Tätigkeit usw. aus dem Ordnernamen (Muster aus einem Plugin, sonst ganzer Name),
        // eingetragen wie ein Auftrag aus dem Pool (Plugins können z. B. eine Org dazugeben)
        var auftrag = Auftraege.OrdnerZerlegen(o.Name) ?? new PoolAuftrag { Taetigkeit = o.Name };
        auftrag.OrdnerName = o.Name;
        auftrag.OrdnerPfad = o.Pfad;
        auftrag.Quelle = "ordner";
        return new NachschlagFund(PoolWerteBauen(auftrag, o.VolleNummer, art, orgJetzt), "aus dem Auftragsordner", true);
    }

    /// <summary>
    /// 1.445 (Wunsch 06.12.2026): Für das Terminfenster im My-Planer: Nummer nachschlagen wie im Plan
    /// (Enter in Tätigkeit oder Auftrag) und die Werte zurückgeben, ohne zu speichern. null = nichts.
    /// </summary>
    internal List<(string Spalte, object? Wert)>? TerminNachschlagen(string text, DateOnly datum, string name, Zeilenart art, bool automatisch, string? orgJetzt = null)
    {
        if (!IstNachschlagbar(text)) return null;
        return NachschlagFinden(text, datum, name, art, automatisch, orgJetzt)?.Werte;
    }

    /// <summary>
    /// Ein Link wurde in "Auftrag" getippt oder eingefügt: in der Zelle steht dann die Nummer
    /// aus dem Link (mindestens 6 Ziffern, z. B. 2100382558), der Link selbst liegt dahinter.
    /// </summary>
    private static (string, object?)[] AuftragAusLink(string link) =>
        new (string, object?)[] { ("auftrag_nr", Auftragssuche.NummerAusLink(link)), ("auftrag_link", link.Trim()) };

    /// <summary>1.204: Auftrag im Pool zu dieser Nummer (bei mehreren: Auswahl). null = keiner oder abgebrochen.</summary>
    private PoolAuftrag? PoolTreffer(string nummer)
    {
        if (_db == null) return null;
        List<PoolAuftrag> treffer;
        try { treffer = _db.PoolMitNummer(nummer).Where(a => a.OrdnerPfad != null || a.SapLink != null).ToList(); }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben(fehler); return null; }   // ohne Pool: wie bisher Ordner suchen
        return treffer.Count switch
        {
            0 => null,
            1 => treffer[0],
            _ => Auswahl("Auftrag auswählen", $"Mehrere Aufträge im Pool mit {nummer}:", treffer,
                         t => $"{t.NummernText}   |   {t.OrtText}   |   {t.Taetigkeit}   |   {t.Bereich} {t.StatusText}")
        };
    }

    /// <summary>Meldung mit OK (Mauszeiger vorher zurück).</summary>
    private void Hinweis(string text)
    {
        Mouse.OverrideCursor = null;
        Meldung.Show(this, text, "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    /// <summary>
    /// Auswahl aus mehreren Treffern (statt der InputBox mit Nummern im VBA).
    /// Doppelklick oder Enter wählt, Esc bricht ab. Ergebnis null = abgebrochen.
    /// </summary>
    private T? Auswahl<T>(string titel, string text, List<T> eintraege, Func<T, string> anzeige) where T : class
    {
        T? ergebnis = null;
        var fenster = new Window
        {
            Title = titel, Owner = this, Width = 760, SizeToContent = SizeToContent.Height, MaxHeight = 600,
            ResizeMode = ResizeMode.CanResizeWithGrip, ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        var liste = new ListBox { MaxHeight = 420, FontSize = 13, Margin = new Thickness(0, 8, 0, 0) };
        foreach (var eintrag in eintraege) liste.Items.Add(anzeige(eintrag));
        liste.SelectedIndex = 0;

        void Nehmen()
        {
            if (liste.SelectedIndex < 0) return;
            ergebnis = eintraege[liste.SelectedIndex];
            fenster.Close();
        }
        liste.MouseDoubleClick += (_, _) => Nehmen();

        var ok = new Button { Content = "Übernehmen", IsDefault = true, Padding = new Thickness(14, 5, 14, 5),
                              Style = (Style)Application.Current.FindResource("DunklerKnopf") };
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Padding = new Thickness(14, 5, 14, 5),
                                     Margin = new Thickness(8, 0, 0, 0),
                                     Style = (Style)Application.Current.FindResource("DunklerKnopf") };
        ok.Click += (_, _) => Nehmen();

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 12, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);

        var inhalt = new StackPanel { Margin = new Thickness(16) };
        inhalt.Children.Add(new TextBlock { Text = text, FontSize = 13,
                                            Foreground = (Brush)Application.Current.FindResource("LeisteSchrift") });
        inhalt.Children.Add(liste);
        inhalt.Children.Add(knoepfe);
        fenster.Content = inhalt;
        fenster.Loaded += (_, _) => liste.Focus();
        fenster.ShowDialog();
        return ergebnis;
    }

    /// <summary>
    /// 1.439: Kurze Auswahl aus wenigen Wörtern als Knöpfe nebeneinander. Ein Klick wählt,
    /// Esc bricht ab (Ergebnis null). Tasten 1 bis 9 wählen das n-te Wort.
    /// VBA-Vergleich: wie eine kleine UserForm mit einem CommandButton je Wort.
    /// </summary>
    internal string? WortWahl(string titel, string text, IReadOnlyList<string> woerter)
    {
        string? ergebnis = null;
        var fenster = new Window
        {
            Title = titel, Owner = this, SizeToContent = SizeToContent.WidthAndHeight,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);

        var reihe = new WrapPanel { Margin = new Thickness(0, 10, 0, 0), MaxWidth = 700 };
        Button? erster = null;
        int nr = 0;
        foreach (var wort in woerter)
        {
            nr++;
            // 1.446 (Wunsch 06.12.2026): Ziffer vorne zeigt, dass Taste 1, 2, 3 ... das Wort wählt
            var inhaltKnopf = new TextBlock();
            if (nr <= 9) inhaltKnopf.Inlines.Add(new System.Windows.Documents.Run(nr + "  ") { FontWeight = FontWeights.Light });
            inhaltKnopf.Inlines.Add(new System.Windows.Documents.Run(wort));
            var knopf = new Button { Content = inhaltKnopf, MinWidth = 90, Padding = new Thickness(14, 6, 14, 6),
                                     Margin = new Thickness(0, 0, 8, 8), FontSize = 13,
                                     Style = (Style)Application.Current.FindResource("DunklerKnopf") };
            knopf.Click += (_, _) => { ergebnis = wort; fenster.Close(); };
            erster ??= knopf;
            reihe.Children.Add(knopf);
        }
        // Tasten 1 bis 9 sollen sofort gehen: das Fenster holt sich die Tastatur beim Öffnen
        fenster.ContentRendered += (_, _) => { fenster.Activate(); erster?.Focus(); Keyboard.Focus(erster); };
        fenster.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { e.Handled = true; fenster.Close(); return; }
            int n = e.Key >= Key.D1 && e.Key <= Key.D9 ? e.Key - Key.D1
                  : e.Key >= Key.NumPad1 && e.Key <= Key.NumPad9 ? e.Key - Key.NumPad1 : -1;
            if (n >= 0 && n < woerter.Count) { e.Handled = true; ergebnis = woerter[n]; fenster.Close(); }
        };

        var inhalt = new StackPanel { Margin = new Thickness(16, 14, 8, 8) };
        inhalt.Children.Add(new TextBlock { Text = text, FontSize = 13, Margin = new Thickness(0, 0, 8, 0),
                                            Foreground = (Brush)Application.Current.FindResource("LeisteSchrift") });
        inhalt.Children.Add(reihe);
        inhalt.Children.Add(new TextBlock { Text = "Klick oder Taste 1–" + Math.Min(woerter.Count, 9) + " wählt, Esc = ohne Angabe", FontSize = 11, Opacity = 0.7, Margin = new Thickness(0, 2, 8, 0),
                                            Foreground = (Brush)Application.Current.FindResource("LeisteSchrift") });
        fenster.Content = inhalt;
        fenster.Loaded += (_, _) => erster?.Focus();
        fenster.ShowDialog();
        return ergebnis;
    }
}
