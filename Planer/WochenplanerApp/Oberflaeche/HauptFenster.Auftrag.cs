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
    private bool AuftragNachschlagen(PlanZeile zeile, string nummer, bool automatisch)
    {
        if (_db == null || Plan.IsReadOnly || zeile.Art == Zeilenart.Tageskopf) return false;
        nummer = nummer.Trim();
        Dictionary<string, string?> einst;
        try { einst = _db.LadeEinstellungswerte(); }
        catch (Exception fehler) { Hinweis("Einstellungen konnten nicht gelesen werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler)); return false; }

        string benutzerordner = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        string Pfad(string? wert) => (wert ?? "").Trim().Replace("{USERPROFILE}", benutzerordner, StringComparison.OrdinalIgnoreCase);

        List<(string Spalte, object? Wert)> werte;
        string quelle;

        // ---- 1) Plugins: eigene Nummern (z. B. Listen-Nummer in einer Auftragsliste) ----
        (bool Zustaendig, NachschlagErgebnis? Ergebnis) plugin;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;   // VBA: Application.Cursor = xlWait
            plugin = Erweiterungen.Nachschlagen.Suchen(new NachschlagAnfrage(nummer, zeile.Datum, zeile.Name, automatisch));
        }
        catch (Exception fehler)
        {
            Hinweis("Beim Nachschlagen ist ein Fehler aufgetreten:\n\n" + Fehlerprotokoll.Verstaendlich(fehler));
            return false;
        }
        finally { Mouse.OverrideCursor = null; }

        if (plugin.Zustaendig)
        {
            if (plugin.Ergebnis is not { } ergebnis) return false;   // nicht gefunden oder abgebrochen (Meldung kam vom Plugin)
            werte = ergebnis.Werte.Select(w => (w.Spalte, (object?)w.Wert)).ToList();
            quelle = ergebnis.Quelle;
        }
        else if (Auftragssuche.IstOrdnerNummer(nummer, MinZiffern(einst)) && PoolTreffer(nummer) is { } ausPool)
        {
            // ---- 1.204: Nummer steht im Auftragspool (als Auftrags- ODER Bestellnummer) ----
            // Dann gilt eine Bestellnummer genauso wie die Auftragsnummer, auch wenn der Ordner
            // nach der anderen Nummer benannt ist. Die getippte Nummer bleibt in der Zelle.
            return PoolUebernehmen(ausPool, zeile, nummer.Trim(), fragen: false);
        }
        else if (Auftragssuche.IstOrdnerNummer(nummer, MinZiffern(einst)))
        {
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
                return false;
            }

            // Anzeige in der Auswahl: Pfad ab dem Bereich (z. B. "Bereich\Ort\...")
            string Anzeige(OrdnerTreffer o) =>
                bereiche.Select(b => Path.GetDirectoryName(b.TrimEnd('\\')) ?? b)
                        .FirstOrDefault(b => o.Pfad.StartsWith(b, StringComparison.OrdinalIgnoreCase)) is { } basis
                    ? o.Pfad[basis.Length..].TrimStart('\\') : o.Pfad;

            var o = ordner.Count == 1 ? ordner[0]
                  : Auswahl("Ordner auswählen", $"Mehrere Ordner mit {nummer} gefunden:", ordner, Anzeige);
            if (o == null) return false;

            // 1.263: Ort, Tätigkeit usw. aus dem Ordnernamen (Muster aus einem Plugin, sonst ganzer Name),
            // eingetragen wie ein Auftrag aus dem Pool (Plugins können z. B. eine Org dazugeben)
            var auftrag = Auftraege.OrdnerZerlegen(o.Name) ?? new PoolAuftrag { Taetigkeit = o.Name };
            auftrag.OrdnerName = o.Name;
            auftrag.OrdnerPfad = o.Pfad;
            auftrag.Quelle = "ordner";
            return PoolUebernehmen(auftrag, zeile, o.VolleNummer, fragen: false, quelle: "aus dem Auftragsordner");
        }
        else return false;

        // Eingetragen von: eigener Name und Uhrzeit, wenn noch leer (wie DoppelklickNameDatum)
        if (_benutzer is { } ich && string.IsNullOrWhiteSpace(zeile.EingetragenVon))
        {
            werte.Add(("eingetragen_von_id", ich.Id));
            werte.Add(("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
        }

        string was = $"Auftrag {nummer} {quelle} bei {zeile.Name} ({Datumshilfe.Anzeige(zeile.Datum)})";
        if (Speichern(zeile, werte.ToArray(), was) == null) return true;   // Fehler wurde schon gemeldet
        Statuszeile.Text = "Übernommen: " + was;
        return true;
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
}
