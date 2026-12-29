// =====================================================================
//  HauptFenster.Rueckmeldung.cs – Rückmeldung in der Spalte Erledigt (1.671)
// =====================================================================
//  Wunsch Anwender 24.12.2026 (Konzept „Aufmaß im Wochenplaner“):
//  * Fehlt ab dem nächsten Arbeitstag die Rückmeldung, wird die Zelle
//    Erledigt hellrot (alle sehen das). Beim Verantwortlichen kommt ein
//    roter Rand dazu und sie blinkt, jeden Tag schneller (XAML-Stil
//    „ZelleErledigt“, Rechnung in Daten/Rueckmeldung.cs).
//  * Rechtsklick in Erledigt zeigt ein kurzes Menü: die Stufen, „Grund
//    eingeben …“, Punkte der Plugins (z. B. „Aufmaß …“), Kopieren,
//    Einfügen, Rückgängig. Alles andere ist dort ausgeblendet.
//  * Wer nicht planen darf, setzt mit dem Recht „eigenen_status“ in der
//    EIGENEN Zeile ✔ oder ✕ und einen Grund.
//  * Knopf „Offene Aufträge“ neben „Urlaub“: roter Kreis mit der Anzahl
//    offener Rückmeldungen (plus was Plugins melden, z. B. nicht
//    Übertragenes). Klick zeigt die Liste.
//  VBA-Vergleich: bedingte Formatierung + eigenes Kontextmenü je Spalte
//  (Worksheet_BeforeRightClick mit Target.Column).
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    // -----------------------------------------------------------------
    //  Zellen markieren
    // -----------------------------------------------------------------

    /// <summary>
    /// Leere Erledigt-Zellen, deren Rückmeldung fällig ist, hellrot färben; beim Verantwortlichen
    /// zusätzlich Blinkstufe setzen. Nur Anzeige, gespeichert wird nichts.
    /// </summary>
    private List<PlanZeile> RueckmeldungMarkieren(List<PlanZeile> zeilen)
    {
        if (_db == null || _db.RueckmeldungAb() is not { } ab) return zeilen;
        var heute = Datumshilfe.Heute;
        int? ich = _benutzer?.Id;
        // 1.712 (Anwender 26.12.2026): das „!“ mit Anzahl sieht nur der Betroffene selbst, Steuerer (wer planen darf) bei allen
        var ueberfaellig = Ueberfaellige(ab, heute);
        bool alleSehen = !Plan.IsReadOnly;
        for (int i = 0; i < zeilen.Count; i++)
            if (zeilen[i].MitarbeiterId is int pm && zeilen[i].Art == Zeilenart.Person && (alleSehen || pm == ich)
                && ueberfaellig.TryGetValue(pm, out int anzahl))
                zeilen[i] = zeilen[i] with { NameWarnung = anzahl };
        for (int i = 0; i < zeilen.Count; i++)
        {
            var z = zeilen[i];
            if (z.Art != Zeilenart.Person || z.EinsatzId == null || z.IstOutlook || z.Abwesend) continue;
            // 1.680 (Anwender 24.12.2026): „Tag erledigt“, aber am nächsten Arbeitstag noch kein Aufmaß:
            // Haken hellrot und roter Rand für alle, Blinken beim Verantwortlichen
            string? zeichen = z.Erledigt?.Split('\n')[0].Trim();
            if (!string.IsNullOrWhiteSpace(z.Erledigt))
            {
                if (!Rueckmeldung.IstTagErledigt(zeichen) || !Erweiterungen.Rueckmeldungen.HatNachweis) continue;
                if (!Rueckmeldung.Pflicht(RueckDaten(z), ab)) continue;
                int st = Rueckmeldung.Stufe(z.Datum, heute, schonGemeldet: false);
                if (st == 0 || !Erweiterungen.Rueckmeldungen.NachweisFehlt(z)) continue;
                bool ichDran = ich != null && Rueckmeldung.Verantwortlich(z.MitarbeiterId, z.AvMitarbeiterId) == ich;
                zeilen[i] = z with
                {
                    // Anwender 28.12.2026 (Nachttest Punkt 46): „Rot auf hellerer Fläche“. Hellrot auf Grün/Gelb war kaum lesbar.
                    // Jetzt Haken dunkelrot, die Statusfläche aufgehellt. Designs ohne Füllung (dunkle Zeilen): helleres Rot.
                    ErledigtFarbe = z.ErledigtFarbe == null ? null : AufmassFehltFlaeche(z.ErledigtFarbe),
                    ErledigtSchrift = z.ErledigtFarbe == null ? "#FF6B6B" : "#C00000", RueckmeldungRand = true,
                    ErledigtTipp = "Tag erledigt, aber das Aufmaß fehlt noch." + (ichDran ? "\nDoppelklick hier: Aufmaß eintragen." : ""),
                    RueckmeldungStufe = st, RueckmeldungIch = ichDran
                };
                continue;
            }
            if (!Rueckmeldung.Pflicht(RueckDaten(z), ab)) continue;
            int stufe = Rueckmeldung.Stufe(z.Datum, heute, schonGemeldet: false);
            if (stufe == 0) continue;
            bool meins = ich != null && Rueckmeldung.Verantwortlich(z.MitarbeiterId, z.AvMitarbeiterId) == ich;
            zeilen[i] = z with
            {
                ErledigtFarbe = Rueckmeldung.FarbeFehlt, ErledigtSchrift = Rueckmeldung.SchriftFehlt,
                ErledigtTipp = Rueckmeldung.Hinweis(stufe, meins), RueckmeldungStufe = stufe, RueckmeldungIch = meins
            };
        }
        return zeilen;
    }

    /// <summary>
    /// Statusfläche heller machen, damit der dunkelrote Haken darauf lesbar ist (mindestens 5 : 1).
    /// Die beiden Werks-Farben bekommen feste Töne, eigene Farben aus den Grunddaten werden zu 75 % mit Weiß gemischt.
    /// VBA-Vergleich: RGB(r + (255 - r) * 0.75, …) – also „Farbe blasser“.
    /// </summary>
    private static string AufmassFehltFlaeche(string farbe)
    {
        switch (farbe.Trim().ToUpperInvariant())
        {
            case "#00AB4E": return "#C6EFCE";
            case "#FFFF00": return "#FFFFB0";
        }
        try
        {
            var c = (Color)ColorConverter.ConvertFromString(farbe);
            byte M(byte x) => (byte)Math.Round(x + (255 - x) * 0.75);
            return $"#{c.A:X2}{M(c.R):X2}{M(c.G):X2}{M(c.B):X2}";
        }
        catch { return farbe; }
    }

    // 1.710: wer hat eine Rückmeldung seit über 3 Arbeitstagen offen? (1 Minute gemerkt, NeuLaden kommt oft)
    // 1.757 (Tempo-Prüfung E7): gemerkt für alle Fenster zusammen (je Datenbank und Abteilung), vorher fragte jedes selbst
    private sealed class UeberfaelligGemerkt
    {
        public DateTime Stand;
        public DateOnly Heute, Ab;
        public Dictionary<int, int> Wer = new();
    }
    private static readonly Dictionary<string, UeberfaelligGemerkt> _ueberfaelligAlle = new();   // nur im Fenster-Thread benutzt

    private Dictionary<int, int> Ueberfaellige(DateOnly ab, DateOnly heute)
    {
        if (!_ueberfaelligAlle.TryGetValue(_db!.PoolSchluessel, out var g)) _ueberfaelligAlle[_db.PoolSchluessel] = g = new();
        if (DateTime.Now - g.Stand < TimeSpan.FromMinutes(1) && g.Heute == heute && g.Ab == ab) return g.Wer;
        g.Stand = DateTime.Now;
        g.Heute = heute;
        g.Ab = ab;
        try
        {
            if (Verbindungslage.Weg && !OfflineKopie.Modus) return g.Wer;   // nicht auf die tote Verbindung warten
            // 1.712 (Anwender 26.12.2026: „bei einem Kollegen sehe ich mindestens 3, es steht aber 1“): Das „!“ kommt weiter erst,
            // wenn eine Rückmeldung über 3 Arbeitstage offen ist. Die Zahl dahinter zählt aber ALLE fehlenden
            // (fällig ab dem nächsten Arbeitstag, also alles, was in der Spalte hellrot ist).
            // VBA-Vergleich: pro Person ein Zähler (Dictionary) und ein Merker „ist eine alte dabei?“.
            var bis = Rueckmeldung.UeberfaelligBis(heute);
            g.Wer = _db!.OffeneRueckmeldungenAlle(ab, heute.AddDays(-1))
                                .Where(d => Rueckmeldung.Pflicht(d, ab) && Rueckmeldung.Stufe(d.Datum, heute, false) > 0)
                                .Select(d => (Wer: Rueckmeldung.Verantwortlich(d.MitarbeiterId, d.AvMitarbeiterId), Alt: d.Datum <= bis))
                                .Where(x => x.Wer != null)
                                .GroupBy(x => x.Wer!.Value)
                                .Where(g => g.Any(x => x.Alt))
                                .ToDictionary(g => g.Key, g => g.Count());
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Rückmeldung überfällig", stillerFehler); }
        return g.Wer;
    }

    /// <summary>Nach dem Setzen eines Status gleich neu zählen (sonst bliebe das „!“ bis zu einer Minute stehen).</summary>
    private static void UeberfaelligVergessen()
    {
        foreach (var g in _ueberfaelligAlle.Values) g.Stand = DateTime.MinValue;
    }

    private static Rueckmeldung.PlanZeileDaten RueckDaten(PlanZeile z) =>
        new(z.Datum, z.MitarbeiterId, z.AvMitarbeiterId, z.Auftrag, z.Taetigkeit, z.Hinweis, z.Org);

    // -----------------------------------------------------------------
    //  Kurzes Menü in der Spalte Erledigt
    // -----------------------------------------------------------------

    /// <summary>1.680: Farben je Zeichen fürs Menü (null = beim nächsten Öffnen lesen).</summary>
    private Dictionary<string, (string? Farbe, string? Schrift, bool Fett)>? _erledigtFarben;

    /// <summary>1.681: Stichtag der Rückmeldung (beim Laden der Listen gelesen).</summary>
    private DateOnly? _rueckAb;

    /// <summary>true = das Rechtsklickmenü ist gerade das kurze Menü der Spalte Erledigt.</summary>
    private bool _kurzMenue;
    /// <summary>Die Punkte, die das kurze Menü oben eingefügt hat (beim nächsten Öffnen wieder weg).</summary>
    private readonly List<Control> _kurzPunkte = new();

    /// <summary>Welche festen Punkte im kurzen Menü bleiben.</summary>
    private bool KurzMenueErlaubt(MenuItem punkt) =>
        _kurzPunkte.Contains(punkt) || punkt == MenueKopieren || punkt == MenueEinfuegen || punkt == MenueRueckgaengig || punkt == MenueWiederholen;

    /// <summary>Darf der angemeldete Benutzer in dieser Zeile Status und Grund setzen? (planen, oder eigene Zeile mit Recht)</summary>
    private bool DarfStatusSetzen(PlanZeile z, out bool nurEigene)
    {
        nurEigene = false;
        if (z.IstOutlook || z.Art is not (Zeilenart.Person or Zeilenart.NichtImPlan) || z.EinsatzId == null || _db == null) return false;
        if (!Plan.IsReadOnly) return true;
        if (_db.NurLesen || OfflineKopie.Modus) return false;
        nurEigene = true;
        return _benutzer is { } ich && z.MitarbeiterId == ich.Id && _db.HatRechtHier(ich.Id, Rueckmeldung.RechtEigenerStatus);
    }

    /// <summary>1.710: Entf in Erledigt = Status entfernen (wie „(kein Status)“), nur wer hier Status setzen darf.</summary>
    private void StatusEntfernen(PlanZeile zeile)
    {
        if (string.IsNullOrWhiteSpace(zeile.Erledigt)) return;
        if (!DarfStatusSetzen(zeile, out bool nurEigene)) { Statuszeile.Text = "Den Status in dieser Zeile darfst du nicht ändern."; return; }
        string? jetzt = zeile.Erledigt?.Split('\n')[0].Trim();
        // wer nur die eigene Zeile darf, darf auch nur „seine“ Stufen wegnehmen (nicht Termin✓, nicht abgerechnet)
        if (nurEigene && jetzt != null && !Rueckmeldung.EigeneDarf(jetzt)) { Statuszeile.Text = $"„{jetzt}“ kann nur ein Steuerer entfernen."; return; }
        StatusSetzen(zeile, new (string, object?)[] { ("status_id", null) }, "");
    }

    /// <summary>
    /// 1.706 (Anwender 26.12.2026: „Monteure können bei Erledigt gar nichts machen“): Wer nur lesen darf, bekommt
    /// in der EIGENEN Zeile beim Klick in Erledigt das kurze Menü (das Dropdown geht ohne Schreibrecht nicht auf).
    /// VBA-Vergleich: statt Gültigkeitsliste ein eigenes Menü per Klick, nur in der eigenen Zeile.
    /// </summary>
    private bool ErledigtMenueStattListe(PlanZeile zeile, DataGridColumn spalte) =>
        spalte is PlanSpalte { Feld: "Erledigt" } && _db is { NurLesen: false } && !OfflineKopie.Modus
        && _benutzer is { } ich && zeile.MitarbeiterId == ich.Id && !zeile.IstOutlook
        && zeile.Art is Zeilenart.Person or Zeilenart.NichtImPlan;

    /// <summary>
    /// 1.712 (Anwender 26.12.2026: „als Monteur kann ich immer noch nichts in Erledigt verändern“): sagt in der
    /// Statuszeile, warum in dieser Erledigt-Zelle nichts geht. Reihenfolge wie die Prüfungen in DarfStatusSetzen.
    /// VBA-Vergleich: statt stillem Exit Sub ein Application.StatusBar = "…" mit dem Grund.
    /// </summary>
    private string ErledigtWarumNicht(PlanZeile z)
    {
        if (_db is not { } db) return "Keine Datenbank geöffnet.";
        if (db.NurLesen) return "Die Datenbank ist nur zum Lesen geöffnet, Erledigt kann hier niemand ändern.";
        if (OfflineKopie.Modus) return "Offline: Erledigt geht erst wieder mit Verbindung.";
        if (_benutzer is not { } ich) return "Das Programm weiß nicht, wer du bist (Windows-Kennung unbekannt), darum nur lesen.";
        if (z.IstOutlook || z.Art is not (Zeilenart.Person or Zeilenart.NichtImPlan)) return "In dieser Zeile gibt es keinen Status.";
        if (z.MitarbeiterId != ich.Id) return $"Erledigt ändern darfst du nur in deiner eigenen Zeile ({ich.Name}).";
        if (z.EinsatzId == null) return "Hier steht kein Eintrag, darum gibt es auch keinen Status.";
        if (!db.HatRechtHier(ich.Id, Rueckmeldung.RechtEigenerStatus))
            return "Deiner Rolle fehlt das Recht „eigenen_status“ (Grunddaten › Rollen und Rechte).";
        if (!Rueckmeldung.NeueAuswahlAm(z.Datum, _rueckAb))
            return _rueckAb is { } ab
                ? $"Vor dem Stichtag {Datumshilfe.Anzeige(ab)} setzt den Status nur ein Steuerer."
                : "Die Rückmeldung ist noch nicht eingeschaltet (Einstellung rueckmeldung_ab leer), den Status setzt nur ein Steuerer.";
        return "";
    }

    private void ErledigtMenueOeffnen(DataGridCell zelle)
    {
        if (Plan.ContextMenu is not { } menue) return;
        // 1.712: Geht für diese Zelle keine Stufe, den Grund zeigen (sonst sah der Monteur nur nichts)
        if (zelle.DataContext is PlanZeile pz && ErledigtWarumNicht(pz) is { Length: > 0 } grund)
        {
            Statuszeile.Text = grund;
            Meldung.Show(grund, "Erledigt", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        MenueVorbereiten(zelle);
        menue.PlacementTarget = zelle;
        menue.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
        // danach wieder normal an der Maus (Rechtsklick)
        void Zurueck(object? s, RoutedEventArgs e)
        {
            menue.Closed -= Zurueck;
            menue.ClearValue(ContextMenu.PlacementTargetProperty);
            menue.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;
        }
        menue.Closed += Zurueck;
        menue.IsOpen = true;
    }

    /// <summary>Aus MenueVorbereiten: Ist die Spalte Erledigt, oben die Stufen und Plugin-Punkte einfügen.</summary>
    private void ErledigtMenueVorbereiten(DataGridCell zelle, PlanZeile zeile)
    {
        if (Plan.ContextMenu is not { } menue) return;
        foreach (var alt in _kurzPunkte) menue.Items.Remove(alt);
        _kurzPunkte.Clear();
        _kurzMenue = zelle.Column is PlanSpalte { Feld: "Erledigt" } && zeile.Art is Zeilenart.Person or Zeilenart.NichtImPlan && !zeile.IstOutlook;
        if (!_kurzMenue) return;

        int stelle = 0;
        void Dazu(Control c) { menue.Items.Insert(stelle++, c); _kurzPunkte.Add(c); }

        // ---- Stufen ----
        bool darf = DarfStatusSetzen(zeile, out bool nurEigene);
        if (darf)
        {
            string? jetzt = zeile.Erledigt?.Split('\n')[0].Trim();
            // 1.680: ab dem Stichtag die neue Auswahl, davor die alte (Daten/Rueckmeldung.MenueOrdnung)
            int? letzteGruppe = null;
            foreach (var (platz, w) in ErledigtPlaetze(zeile))
            {
                string symbol = w.Text;
                // Wer nur die eigene Zeile darf: ✔/✔!, ✕/neu planen und ➽ Fertige (nicht Termin✓, nicht abgerechnet)
                if (nurEigene && !Rueckmeldung.EigeneDarf(symbol)) continue;
                if (letzteGruppe != null && platz.Gruppe != letzteGruppe) Dazu(new Separator());
                letzteGruppe = platz.Gruppe;
                string? grund = PlanerDatenbank.NeuPlanenGrundAus(w.Text);
                bool gewaehlt = grund == null ? string.Equals(w.Text, jetzt, StringComparison.OrdinalIgnoreCase)
                                              : jetzt == "neu planen" && zeile.ErledigtTipp?.EndsWith(grund) == true;
                // 1.681 (Anwender 25.12.2026): „Termin✓ – Aufgabe neu eingeplant am: …“, Klick springt dorthin
                string? erklaerung = platz.Erklaerung;
                (int EinsatzId, DateOnly Datum)? neuerTermin = null;
                if (w.Text == "Termin✓" && jetzt == "Termin✓")
                {
                    neuerTermin = _db!.NeuEingeplantAm(zeile.Auftrag, zeile.Datum);
                    if (neuerTermin is { } nt) erklaerung += " am: " + nt.Datum.ToString("dd.MM.yy") + "  (Klick: hinspringen)";
                }
                var punkt = new MenuItem
                {
                    Header = ErledigtKopf(platz.Zeichen, erklaerung, platz.Darunter),
                    IsCheckable = neuerTermin == null, MinHeight = platz.Darunter ? 26 : 30,
                    IsChecked = gewaehlt && neuerTermin == null,
                };
                // Der Kopf ist ein Kästchen plus Text: dem Bildschirmleser den Text als Namen geben
                // Nachttest 28.12.2026: „neu planen (ausgefallen) ausgefallen“ – steht die Erklärung schon im Zeichen, nur einmal
                System.Windows.Automation.AutomationProperties.SetName(punkt,
                    string.IsNullOrWhiteSpace(erklaerung) || symbol.Contains(erklaerung.Trim(), StringComparison.OrdinalIgnoreCase)
                        ? symbol : $"{symbol} {erklaerung}".Trim());
                var z = zeile;
                if (neuerTermin is { } ziel)
                    punkt.Click += (_, _) => EintragZeigen(ziel.EinsatzId, ziel.Datum, ausPool: false);
                else
                {
                    var werte = grund == null ? new (string, object?)[] { ("status_id", w.Id) }
                                              : new (string, object?)[] { ("status_id", w.Id), ("neu_planen_grund", grund) };
                    punkt.Click += (_, _) => StatusSetzen(z, werte, symbol);
                }
                Dazu(punkt);
            }
            if (!string.IsNullOrWhiteSpace(zeile.Erledigt))
            {
                var keiner = new MenuItem { Header = "(kein Status)", MinHeight = 30, ToolTip = "Status in dieser Zeile entfernen" };
                var z = zeile;
                keiner.Click += (_, _) => StatusSetzen(z, new (string, object?)[] { ("status_id", null) }, "");
                Dazu(keiner);
            }
            // 1.718 (Anwender 26.12.2026): „Grund (Spalte Gründe) …“ ist aus dem Menü raus. Der Grund wird weiter bei ✔!/✕
            // gefragt (GrundFragen), sonst direkt in die Spalte Gründe tippen.
            Dazu(new Separator());
        }

        // ---- Punkte der Plugins (z. B. Aufmaß …) ----
        bool pluginDa = false;
        foreach (var (text, tipp, fett, aktiv, aktion) in Erweiterungen.Rueckmeldungen.SpaltenMenue("Erledigt"))
        {
            bool an;
            try { an = aktiv(zeile); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + text, f); an = false; }
            if (!an) continue;
            if (!pluginDa && stelle > 0) Dazu(new Separator());
            pluginDa = true;
            var punkt = new MenuItem { Header = text, ToolTip = tipp, MinHeight = 30, FontWeight = fett ? FontWeights.Bold : FontWeights.Normal };
            var z = zeile;
            punkt.Click += (_, _) =>
            {
                try { aktion(z); }
                catch (Exception f)
                {
                    Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + text, f);
                    Meldung.Show("Der Menüpunkt „" + text + "“ eines Plugins hat einen Fehler gemeldet:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                                 "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            };
            Dazu(punkt);
        }
        if (stelle > 0) Dazu(new Separator());
    }

    /// <summary>
    /// 1.681: Die Stufen für diese Zeile in Menü-Reihenfolge (ab dem Stichtag die neue Auswahl, davor die alte),
    /// mit ihrem Listeneintrag. Rechtsklick-Menü und Dropdown der Zelle nehmen beide diese Liste.
    /// </summary>
    private List<(Rueckmeldung.MenuePlatz Platz, Auswahlwert Wert)> ErledigtPlaetze(PlanZeile zeile)
    {
        var stufen = _erledigt.Where(w => w.Id != 0).ToList();
        bool neueAuswahl = Rueckmeldung.NeueAuswahlAm(zeile.Datum, _rueckAb);
        return Rueckmeldung.MenueOrdnung(stufen.Select(w => (w.Text, w.Erklaerung)), neueAuswahl)
                           .Select(p => (p, stufen.First(s => s.Text == p.Text))).ToList();
    }

    /// <summary>1.681: Dropdown der Zelle Erledigt = dieselben Punkte wie im Rechtsklick, in den Farben der Spalte.</summary>
    private List<Auswahlwert> ErledigtAuswahl(PlanZeile zeile)
    {
        _erledigtFarben ??= _db?.LadeErledigtFarben() ?? new();
        var liste = _erledigt.Where(w => w.Id == 0).ToList();
        liste.AddRange(ErledigtPlaetze(zeile).Select(p => p.Wert with
        {
            Farbe = _erledigtFarben.TryGetValue(p.Platz.Zeichen, out var f) ? f.Farbe : null,
            Erklaerung = p.Platz.Erklaerung,
        }));
        // 1.681 (Anwender 25.12.2026): „Aufmaß …“ der Plugins (fette Menüpunkte) auch im Dropdown, ganz unten.
        // Negative Id = kein Status, sondern ein Befehl (siehe ErledigtBefehl).
        int n = 0;
        foreach (var (text, tipp, fett, aktiv, _) in Erweiterungen.Rueckmeldungen.SpaltenMenue("Erledigt"))
        {
            n++;
            if (!fett) continue;
            bool an;
            try { an = aktiv(zeile); } catch (Exception f) { Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + text, f); an = false; }
            if (an) liste.Add(new Auswahlwert(-n, text, tipp));
        }
        return liste;
    }

    /// <summary>1.681: Im Dropdown einen Befehl („Aufmaß …“) gewählt: ausführen statt speichern. true = war ein Befehl.</summary>
    private bool ErledigtBefehl(Auswahlwert? gewaehlt, PlanZeile zeile)
    {
        if (gewaehlt == null || gewaehlt.Id >= 0) return false;
        var punkt = Erweiterungen.Rueckmeldungen.SpaltenMenue("Erledigt").ElementAtOrDefault(-gewaehlt.Id - 1);
        if (punkt.Aktion == null) return true;
        Dispatcher.BeginInvoke(DispatcherPriority.Normal, () =>
        {
            try { punkt.Aktion(zeile); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + punkt.Text, f); }
        });
        return true;
    }

    /// <summary>
    /// 1.680/1.681: Kopf eines Menüpunkts: vorne ein Kästchen in den Farben der Spalte (wie in der Zelle),
    /// dahinter die Beschreibung; Unterpunkte eingerückt. VBA-Vergleich: kleine Zelle mit Hintergrundfarbe vor dem Text.
    /// </summary>
    private StackPanel ErledigtKopf(string zeichen, string? erklaerung, bool darunter)
    {
        _erledigtFarben ??= _db?.LadeErledigtFarben() ?? new();
        var kopf = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(darunter ? 22 : 0, 0, 0, 0) };
        var farbe = _erledigtFarben.TryGetValue(zeichen, out var f) ? f : (null, null, false);
        kopf.Children.Add(new Border
        {
            MinWidth = 86, Padding = new Thickness(6, 1, 6, 1), Margin = new Thickness(0, 0, 10, 0), VerticalAlignment = VerticalAlignment.Center,
            BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1),
            Background = farbe.Item1 is { Length: > 0 } hg ? Farbumwandler.Pinsel(hg) : Brushes.White,
            Child = new TextBlock
            {
                Text = zeichen, HorizontalAlignment = HorizontalAlignment.Center,
                Foreground = farbe.Item2 is { Length: > 0 } sf ? Farbumwandler.Pinsel(sf) : Brushes.Black,
                FontWeight = farbe.Item3 ? FontWeights.Bold : FontWeights.Normal,
            },
        });
        if (!string.IsNullOrWhiteSpace(erklaerung) && !string.Equals(erklaerung, zeichen, StringComparison.OrdinalIgnoreCase))
            kopf.Children.Add(new TextBlock { Text = erklaerung, VerticalAlignment = VerticalAlignment.Center });
        return kopf;
    }

    /// <summary>
    /// 1.681: Tooltip der Zelle Erledigt, erst beim Zeigen geladen: Hinweis der Zeile, wer den Status wann gesetzt hat
    /// und bei Termin✓ der neue Termin. (Vorher für jede Zelle zu laden wäre beim Blättern zu langsam.)
    /// </summary>
    private string? ErledigtTippLaden(PlanZeile z)
    {
        var teile = new List<string>();
        if (!string.IsNullOrWhiteSpace(z.ErledigtTipp)) teile.Add(z.ErledigtTipp);
        if (_db != null && z.EinsatzId is int id && !string.IsNullOrWhiteSpace(z.Erledigt))
        {
            string zeichen = z.Erledigt.Split('\n')[0].Trim();
            if (zeichen == "Termin✓" && _db.NeuEingeplantAm(z.Auftrag, z.Datum) is { } nt)
                teile.Add($"Aufgabe neu eingeplant am {Datumshilfe.Anzeige(nt.Datum)} (Rechtsklick: hinspringen)");
            if (_db.StatusGesetztVon(id) is { } von)
                teile.Add($"Status gesetzt von {von.Wer}" + (von.Wann == DateTime.MinValue ? "" : $" am {von.Wann:dd.MM.yyyy HH:mm}"));
        }
        return teile.Count == 0 ? null : string.Join("\n", teile);
    }

    /// <summary>
    /// 1.681 (Anwender 25.12.2026): bei „mit Problem“ (✔!) und „nicht möglich“ (✕) nach dem Grund fragen.
    /// Er wird in der Spalte Gründe ergänzt (steht schon etwas da, kommt er mit „; “ dahinter).
    /// </summary>
    private void GrundFragen(int? gespeichert, PlanZeile z, string symbol)
    {
        if (!Rueckmeldung.FragtNachGrund(symbol) || (gespeichert ?? z.EinsatzId) is not int eid) return;
        var frisch = _zeilen.FirstOrDefault(x => x.EinsatzId == eid) ?? z with { EinsatzId = eid, Version = null };
        string frage = symbol == "✕" ? "Warum war es nicht möglich?" : "Was war das Problem?";
        string? text = Eingabe.Frage(this, $"{frage}\n(kommt in die Spalte Gründe{(string.IsNullOrWhiteSpace(frisch.Gruende) ? "" : ", wird ergänzt")})",
                                     "Grund", "", 1000, "Grund speichern");
        if (!string.IsNullOrWhiteSpace(text))
            Speichern(frisch, new (string, object?)[] { ("gruende", Rueckmeldung.GrundErgaenzen(frisch.Gruende, text)) }, $"Grund bei {frisch.Name}");
    }

    /// <summary>Status speichern, dann Plugins benachrichtigen (z. B. Rückfrage bei ✕) und neu zählen.</summary>
    private void StatusSetzen(PlanZeile z, (string, object?)[] werte, string symbol)
    {
        UeberfaelligVergessen();   // 1.710
        int? gespeichert = Speichern(z, werte, $"Status bei {z.Name}");
        if (gespeichert == null && z.EinsatzId == null) return;
        GanzenAuftragMitziehen(z, werte, symbol);
        GrundFragen(gespeichert, z, symbol);
        if (symbol.Length > 0) Erweiterungen.Rueckmeldungen.StatusGesetzt(z, symbol);
        OffeneAuftraegeZaehlen(sofort: true);
    }

    /// <summary>
    /// 1.672 (Anwender 24.12.2026: „fertig und Aufmaß gilt für das ganze“): „fertig“, „abgerechnet“ und
    /// „➽ Fertige“ gelten für den ganzen Auftrag. Die anderen Einträge mit derselben Auftragsnummer am selben
    /// Tag (z. B. ein zweiter AV), deren Erledigt noch leer ist, bekommen denselben Status. Was dort schon
    /// steht (✔, ✕ …), bleibt.
    /// VBA-Vergleich: For Each über die Zeilen des Tages, If Auftrag = gleicher And Erledigt = "" Then setzen.
    /// </summary>
    private void GanzenAuftragMitziehen(PlanZeile z, (string, object?)[] werte, string symbol)
    {
        if (!Rueckmeldung.GiltFuerGanzenAuftrag(symbol) || string.IsNullOrWhiteSpace(z.Auftrag)) return;
        var andere = _zeilen.Where(x => x.EinsatzId != null && x.EinsatzId != z.EinsatzId && x.Datum == z.Datum && !x.IstOutlook
                                         && string.IsNullOrWhiteSpace(x.Erledigt) && Rueckmeldung.GleicherAuftrag(x.Auftrag, z.Auftrag)).ToList();
        foreach (var x in andere)
            Speichern(x, werte, $"Status bei {x.Name} (gleicher Auftrag)");
    }

    /// <summary>Schnittstelle 17: Status nach Zeichen setzen (z. B. „✔“ aus dem Aufmaß-Fenster), gleiche Rechte wie im Menü.</summary>
    internal bool StatusAusPlugin(PlanZeile zeile, string symbol)
    {
        // aktuelle Zeile (Version) aus dem Plan nehmen, falls die des Plugins veraltet ist
        var z = _zeilen.FirstOrDefault(x => x.EinsatzId == zeile.EinsatzId && zeile.EinsatzId != null) ?? zeile;
        if (!DarfStatusSetzen(z, out bool nurEigene)) return false;
        // eigene Zeile: nur was auch im Menü steht (✔/o, ✕/neu planen, ➽ Fertige)
        if (nurEigene && !Rueckmeldung.EigeneDarf(symbol)) return false;
        var w = _erledigt.FirstOrDefault(e => e.Id != 0 && string.Equals(e.Text, symbol, StringComparison.OrdinalIgnoreCase));
        if (w == null) return false;
        // 1.672: „neu planen (nicht fertig)“ speichert den Grund mit (wie im Menü)
        string? grund = PlanerDatenbank.NeuPlanenGrundAus(w.Text);
        var werte = grund == null ? new (string, object?)[] { ("status_id", w.Id) }
                                  : new (string, object?)[] { ("status_id", w.Id), ("neu_planen_grund", grund) };
        int? gespeichert = Speichern(z, werte, $"Status bei {z.Name}");
        if (gespeichert == null) return false;
        GanzenAuftragMitziehen(z, werte, w.Text);
        GrundFragen(gespeichert, z, w.Text);   // 1.681: auch aus dem Aufmaß-Fenster
        OffeneAuftraegeZaehlen(sofort: true);
        return true;
    }

    /// <summary>Grund als kurzen Freitext (Spalte Gründe) eingeben. Leer = Grund entfernen.</summary>
    private void GrundEingeben(PlanZeile z)
    {
        string? text = Eingabe.Frage(this, $"Grund für {z.Name} am {Datumshilfe.Anzeige(z.Datum)} (kurzer Freitext):", "Grund",
                                     z.Gruende ?? "", 1000, "Grund speichern");
        if (text == null) return;
        Speichern(z, new (string, object?)[] { ("gruende", string.IsNullOrWhiteSpace(text) ? null : text.Trim()) }, $"Grund bei {z.Name}");
    }

    // -----------------------------------------------------------------
    //  Knopf „Offene Aufträge“
    // -----------------------------------------------------------------

    private static DispatcherTimer? _offeneTimer;
    private DateTime _offeneGeprueft = DateTime.MinValue;
    private bool _offeneLaeuft, _offeneNochmal;

    /// <summary>
    /// Offene Rückmeldungen des Benutzers (im Hintergrund) zählen und den Knopf setzen.
    /// gemeinsam (1.757, Tempo-Prüfung E7): Beim Minuten-Takt zählen Fenster mit gleicher Abteilung, Person und
    /// gleichen Rechten nur einmal; das erste Fenster zählt, die anderen warten auf dasselbe Ergebnis.
    /// VBA-Vergleich: einmal rechnen und das Ergebnis in alle offenen UserForms schreiben.
    /// </summary>
    internal async void OffeneAuftraegeZaehlen(bool sofort = false, Dictionary<string, Task<(int Zahl, int Fertig, string? Tipp)>>? gemeinsam = null)
    {
        if (_offeneTimer == null)
        {
            _offeneTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(1) };
            _offeneTimer.Tick += (_, _) =>
            {
                var zusammen = new Dictionary<string, Task<(int Zahl, int Fertig, string? Tipp)>>();
                foreach (var f in AlleFenster.ToList()) if (f.IsVisible) f.OffeneAuftraegeZaehlen(sofort: true, zusammen);
            };
            _offeneTimer.Start();
        }
        var db = _db;
        if (db == null) { OffeneKnopfSetzen(0, 0, null, false); return; }
        // 1.738 (Anwender 27.12.2026: Knopf fehlte, kam erst nach Benutzerwechsel): läuft schon eine Zählung,
        // danach noch einmal zählen statt den Wunsch zu verlieren (die laufende kannte evtl. noch alte Rechte)
        if (_offeneLaeuft) { if (sofort) _offeneNochmal = true; return; }
        if (!sofort && DateTime.Now - _offeneGeprueft < TimeSpan.FromSeconds(10)) return;
        _offeneGeprueft = DateTime.Now;
        _offeneLaeuft = true;
        try
        {
            int? ich = _benutzer?.Id;
            bool alle = !Plan.IsReadOnly;   // 1.712: Steuerer (wer planen darf) sehen alle, sonst nur die eigenen
            string schluessel = $"{db.PoolSchluessel}|{ich}|{alle}";
            if (gemeinsam == null || !gemeinsam.TryGetValue(schluessel, out var zaehlen))
            {
                zaehlen = Task.Run(() => OffeneRechnen(db, ich, alle));
                if (gemeinsam != null) gemeinsam[schluessel] = zaehlen;
            }
            var (zahl, fertig, tipp) = await zaehlen;
            // 1.739 (Anwender 27.12.2026: nach Benutzerwechsel stand die Zahl des Monteurs da): Ergebnis nur zeigen,
            // wenn Person und Rechte noch dieselben sind wie beim Zählen, sonst zählt der Nachlauf neu
            if (_db == db && (_benutzer?.Id != ich || Plan.IsReadOnly == alle)) { _offeneNochmal = true; return; }
            if (_db == db) OffeneKnopfSetzen(zahl, fertig, tipp ?? (alle ? "Fehlende Rückmeldungen und Aufmaße: zurzeit keine. Klick zeigt die Liste." : null), alle);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        finally
        {
            _offeneLaeuft = false;
            if (_offeneNochmal) { _offeneNochmal = false; OffeneAuftraegeZaehlen(sofort: true); }
        }
    }

    /// <summary>Zahl und Text für den Knopf „Fehlende Rückmeldung“ (läuft im Hintergrund).</summary>
    private static (int Zahl, int Fertig, string? Tipp) OffeneRechnen(PlanerDatenbank db, int? ich, bool alle)
    {
        var f = OffeneLesen(db, ich, alle);
        int plugin = Erweiterungen.Rueckmeldungen.Offene().Count;
        var teile = new List<string>();
        if (f.Rueckmeldung.Count > 0) teile.Add($"{f.Rueckmeldung.Count} Rückmeldung{(f.Rueckmeldung.Count == 1 ? "" : "en")} fehlen");
        if (f.Aufmass.Count > 0) teile.Add($"{f.Aufmass.Count} Aufmaß{(f.Aufmass.Count == 1 ? "" : "e")} fehlen");
        if (plugin > 0) teile.Add($"{plugin} weitere Punkte (z. B. noch nicht übertragen)");
        string? tipp = teile.Count > 0 ? string.Join(", ", teile) + (alle ? " (alle Mitarbeiter)" : "") + "." : null;
        // 1.767: grüner Punkt = fertige Aufträge, die noch abgeschlossen werden müssen (nur Steuerer)
        if (f.Fertig.Count > 0)
            tipp = (tipp == null ? "" : tipp + "\n") + $"Grün: {f.Fertig.Count} Auftr{(f.Fertig.Count == 1 ? "ag" : "äge")} fertig, noch abzuschließen.";
        return (f.Rueckmeldung.Count + f.Aufmass.Count + plugin, f.Fertig.Count, tipp == null ? null : tipp + " Klick zeigt die Liste.");
    }

    /// <summary>Offene Rückmeldungen, bei denen ich dran bin (nach den Regeln aus Daten/Rueckmeldung.cs).</summary>
    /// <summary>1.712: was hinter dem Knopf steht: fehlende Rückmeldungen und „Tag erledigt“ ohne Aufmaß.</summary>
    private sealed record FehlendeListe(List<PlanerDatenbank.FehlenderEintrag> Rueckmeldung, List<PlanerDatenbank.FehlenderEintrag> Aufmass,
                                        List<PlanerDatenbank.FehlenderEintrag> Fertig);

    /// <summary>
    /// 1.712 (Anwender 26.12.2026): fehlende Rückmeldungen UND fehlende Aufmaße (Tag erledigt, aber das Plugin meldet,
    /// dass der Nachweis fehlt). alle = Steuerer: von allen Mitarbeitern, sonst nur, wo ich dran bin.
    /// Regeln wie in der Spalte (Daten/Rueckmeldung.cs): Pflicht und erst ab dem nächsten Arbeitstag.
    /// VBA-Vergleich: zwei Collections füllen, je nachdem, was in Erledigt steht.
    /// </summary>
    private static FehlendeListe OffeneLesen(PlanerDatenbank db, int? ich, bool alle)
    {
        var f = new FehlendeListe(new(), new(), new());
        if ((!alle && ich == null) || db.RueckmeldungAb() is not { } ab) return f;
        // 1.767: Steuerer sehen zusätzlich die fertigen Aufträge, die noch abgeschlossen werden müssen
        if (alle) f.Fertig.AddRange(db.FertigeOhneAbschluss(ab));
        var heute = Datumshilfe.Heute;
        foreach (var o in db.FehlendeEintraege(alle ? null : ich, ab, heute))
        {
            if (!Rueckmeldung.Pflicht(new Rueckmeldung.PlanZeileDaten(o.Datum, o.MitarbeiterId, o.AvMitarbeiterId, o.Auftrag, o.Taetigkeit, o.Hinweis, o.Org), ab)
                || Rueckmeldung.Stufe(o.Datum, heute, false) <= 0) continue;
            if (string.IsNullOrEmpty(o.Symbol)) { f.Rueckmeldung.Add(o); continue; }
            if (!Erweiterungen.Rueckmeldungen.HatNachweis) continue;
            var z = new PlanZeile
            {
                Art = Zeilenart.Person, EinsatzId = o.EinsatzId, MitarbeiterId = o.MitarbeiterId, AvMitarbeiterId = o.AvMitarbeiterId,
                Datum = o.Datum, Auftrag = o.Auftrag, Taetigkeit = o.Taetigkeit, Hinweis = o.Hinweis, Org = o.Org, Erledigt = o.Symbol,
            };
            if (Erweiterungen.Rueckmeldungen.NachweisFehlt(z)) f.Aufmass.Add(o);
        }
        return f;
    }

    /// <summary>1.777: Plan-Zeile zu einem Eintrag der Liste (für Plugin-Punkte, die eine Zeile erwarten).</summary>
    private static PlanZeile ZeileAus(PlanerDatenbank.FehlenderEintrag o) => new()
    {
        Art = Zeilenart.Person, EinsatzId = o.EinsatzId, MitarbeiterId = o.MitarbeiterId, AvMitarbeiterId = o.AvMitarbeiterId,
        Datum = o.Datum, Auftrag = o.Auftrag, Taetigkeit = o.Taetigkeit, Hinweis = o.Hinweis, Org = o.Org, Erledigt = o.Symbol,
    };

    private void OffeneKnopfSetzen(int anzahl, int fertig, string? tipp, bool immer)
    {
        // 1.738 (Anwender 27.12.2026): Wer planen darf (Steuerer), sieht den Knopf immer, auch bei 0 (Zahl dann ohne roten Kreis)
        KnopfOffene.Visibility = anzahl > 0 || fertig > 0 || immer ? Visibility.Visible : Visibility.Collapsed;
        if (OffeneZahl.Parent is Border kreis) kreis.Visibility = anzahl > 0 ? Visibility.Visible : Visibility.Collapsed;
        OffeneZahl.Text = anzahl > 999 ? "999+" : anzahl.ToString();
        // 1.767 (Anwender 28.12.2026): grüner Punkt daneben = fertig, Aufmaß noch abschließen; der Knopf wird von selbst breiter
        if (OffeneFertigZahl.Parent is Border gruen) gruen.Visibility = fertig > 0 ? Visibility.Visible : Visibility.Collapsed;
        OffeneFertigZahl.Text = fertig > 999 ? "999+" : fertig.ToString();
        KnopfOffene.ToolTip = tipp;
    }

    private async void Offene_Click(object sender, RoutedEventArgs e)
    {
        if (_db is not { } db) return;
        int? ich = _benutzer?.Id;
        bool alle = !Plan.IsReadOnly;
        FehlendeListe liste;
        List<Erweiterungen.OffenerPunkt> plugin;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            (liste, plugin) = await Task.Run(() => (OffeneLesen(db, ich, alle), Erweiterungen.Rueckmeldungen.Offene()));
        }
        catch (Exception f)
        {
            Meldung.Show(Fehlerprotokoll.Verstaendlich(f), "Fehlende Rückmeldung", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        finally { Mouse.OverrideCursor = null; }
        OffeneFensterZeigen(liste, plugin, alle);
    }

    /// <summary>
    /// Liste der offenen Punkte. Doppelklick/Enter: zum Eintrag springen und (wenn ein Plugin es kann)
    /// gleich das Aufmaß öffnen. Punkte der Plugins öffnen, was das Plugin dazu sagt.
    /// </summary>
    private void OffeneFensterZeigen(FehlendeListe liste, List<Erweiterungen.OffenerPunkt> plugin, bool alle)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var fenster = new Window
        {
            Title = "Fehlende Rückmeldung", Width = 860, Height = 480, MinWidth = 360, MinHeight = 240, Owner = this,
            WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund"),
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        var raster = new Grid { Margin = new Thickness(12) };
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        raster.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        raster.Children.Add(new TextBlock
        {
            Text = "Doppelklick oder Enter: zum Eintrag springen und zurückmelden." + (alle ? " Du siehst alle Mitarbeiter." : ""), Foreground = leise,
            TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 6)
        });
        // Die Liste bekommt den Hintergrund der Leiste, weil die Schrift auch von dort kommt (LeisteSchrift).
        // Ohne eigenen Hintergrund stand helle Schrift auf weißer Liste (Live-Test 27.12.2026: 1,1:1).
        var box = new ListBox
        {
            FontSize = 14, Foreground = schrift,
            Background = Application.Current.TryFindResource("LeisteHintergrund") as Brush ?? Brushes.White,
            BorderBrush = Application.Current.TryFindResource("KastenRand") as Brush ?? leise,
        };
        ScrollViewer.SetHorizontalScrollBarVisibility(box, ScrollBarVisibility.Disabled);   // 1.723: lange Zeilen umbrechen statt abschneiden
        Grid.SetRow(box, 1);
        // 1.712: drei Gruppen mit Überschrift (nur wenn etwas drin ist)
        void Ueberschrift(string text, int anzahl)
        {
            if (anzahl == 0) return;
            box.Items.Add(new ListBoxItem
            {
                Content = $"{text} ({anzahl})", Focusable = false, IsHitTestVisible = false, FontWeight = FontWeights.Bold, Foreground = schrift,
                Padding = new Thickness(2, box.Items.Count == 0 ? 0 : 10, 2, 2),
            });
        }
        var fehlt = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Rueckmeldung.FarbeFehlt));
        var fehltSchrift = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Rueckmeldung.SchriftFehlt));
        box.HorizontalContentAlignment = HorizontalAlignment.Stretch;
        // Nachttest 28.12.2026 (Punkt 59): Markieren füllte die Zeile mit der Systemfarbe, die dunkelrote Schrift blieb
        // (etwa 1,3 : 1). Jetzt bleiben Hintergrund und Schrift beim Markieren, es kommt nur ein Rahmen dazu
        // in der Schriftfarbe der Zeile (rot bei roten Zeilen, sonst die Design-Schrift). Rot auf Rosa: 5,9 : 1.
        var rand = new FrameworkElementFactory(typeof(Border));
        rand.SetValue(Border.BackgroundProperty, new TemplateBindingExtension(Control.BackgroundProperty));
        rand.SetValue(Border.BorderBrushProperty, new TemplateBindingExtension(Control.BorderBrushProperty));
        rand.SetValue(Border.BorderThicknessProperty, new TemplateBindingExtension(Control.BorderThicknessProperty));
        rand.SetValue(Border.PaddingProperty, new TemplateBindingExtension(Control.PaddingProperty));
        var inhalt = new FrameworkElementFactory(typeof(ContentPresenter));
        inhalt.SetValue(ContentPresenter.HorizontalAlignmentProperty, new TemplateBindingExtension(Control.HorizontalContentAlignmentProperty));
        rand.AppendChild(inhalt);
        var vorlage = new ControlTemplate(typeof(ListBoxItem)) { VisualTree = rand };
        var markiert = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
        markiert.Setters.Add(new Setter(Control.BorderBrushProperty, new System.Windows.Data.Binding(nameof(Control.Foreground))
                                                                    { RelativeSource = System.Windows.Data.RelativeSource.Self }));
        vorlage.Triggers.Add(markiert);
        var stil = new Style(typeof(ListBoxItem));
        stil.Setters.Add(new Setter(Control.TemplateProperty, vorlage));
        stil.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(2)));
        stil.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
        box.ItemContainerStyle = stil;
        // 1.723 (Bericht Bedienbarkeit, Punkt 24): Spalten Datum, Name, Auftrag, Tätigkeit, Ort; lange Texte umbrechen.
        // Rot nur, was mehr als 3 Arbeitstage offen ist (wie das „!“ hinter dem Namen).
        // VBA-Vergleich: eine ListBox mit ColumnCount und ColumnWidths statt eines zusammengeklebten Texts.
        Grid Spalten(string datum, string name, string auftrag, string taetigkeit, string ort, bool fett)
        {
            var g = new Grid();
            double[] breiten = { 110, alle ? 130 : 0, 120 };
            foreach (var b in breiten) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(b) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2, GridUnitType.Star) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            string[] texte = { datum, name, auftrag, taetigkeit, ort };
            for (int i = 0; i < texte.Length; i++)
            {
                if (i == 1 && !alle) continue;
                var t = new TextBlock { Text = texte[i], TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 10, 0),
                                        FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal };
                Grid.SetColumn(t, i);
                g.Children.Add(t);
            }
            return g;
        }
        var ueberfaelligBis = Rueckmeldung.UeberfaelligBis(Datumshilfe.Heute);
        bool kopfDa = false;
        void Eintraege(List<PlanerDatenbank.FehlenderEintrag> eintraege, bool aufmass)
        {
            if (eintraege.Count > 0 && !kopfDa)
            {
                kopfDa = true;
                box.Items.Insert(0, new ListBoxItem
                {
                    Content = Spalten("Datum", "Name", "Auftrag", "Tätigkeit", "Ort", fett: true), Focusable = false, IsHitTestVisible = false, Foreground = schrift,
                    Padding = new Thickness(6, 0, 6, 2),
                });
            }
            foreach (var o in eintraege)
            {
                int stufe = Rueckmeldung.Stufe(o.Datum, Datumshilfe.Heute, false);
                bool rot = o.Datum <= ueberfaelligBis;
                box.Items.Add(new ListBoxItem
                {
                    Content = Spalten(Datumshilfe.AnzeigeMitWochentag(o.Datum), o.Name, (aufmass ? o.Symbol + " " : "") + o.Auftrag, o.Taetigkeit, o.Ort, fett: false),
                    Tag = o, MinHeight = 32, Padding = new Thickness(6, 4, 6, 4),
                    ToolTip = aufmass ? "Tag erledigt, aber das Aufmaß fehlt noch." : Rueckmeldung.Hinweis(stufe, true),
                    Background = rot ? fehlt : Brushes.Transparent, Foreground = rot ? fehltSchrift : schrift,
                });
            }
        }
        Ueberschrift("Fehlende Rückmeldungen", liste.Rueckmeldung.Count);
        Eintraege(liste.Rueckmeldung, aufmass: false);
        Ueberschrift("Fehlende Aufmaße", liste.Aufmass.Count);
        Eintraege(liste.Aufmass, aufmass: true);
        // 1.767: fertige Aufträge zum Abschließen (nur Steuerer), grün wie der Punkt am Knopf
        Ueberschrift("Fertig, noch abzuschließen", liste.Fertig.Count);
        if (liste.Fertig.Count > 0 && !kopfDa)
        {
            kopfDa = true;
            box.Items.Insert(0, new ListBoxItem
            {
                Content = Spalten("Datum", "Name", "Auftrag", "Tätigkeit", "Ort", fett: true), Focusable = false, IsHitTestVisible = false, Foreground = schrift,
                Padding = new Thickness(6, 0, 6, 2),
            });
        }
        var fertigDoppelklick = Erweiterungen.Rueckmeldungen.FertigDoppelklick;
        var fertige = new HashSet<PlanerDatenbank.FehlenderEintrag>(liste.Fertig);
        foreach (var o in liste.Fertig)
            box.Items.Add(new ListBoxItem
            {
                Content = Spalten(Datumshilfe.AnzeigeMitWochentag(o.Datum), o.Name, o.Symbol + " " + o.Auftrag, o.Taetigkeit, o.Ort, fett: false),
                Tag = o, MinHeight = 32, Padding = new Thickness(6, 4, 6, 4),
                ToolTip = fertigDoppelklick is { } fd
                    ? "Fertig gemeldet, noch nicht abgerechnet. " + fd.Tipp + " Rechtsklick: dieselben Punkte wie in Erledigt."
                    : "Fertig gemeldet, noch nicht abgerechnet. Doppelklick: zum Eintrag springen, dort per Rechtsklick in Erledigt abschließen.",
                Background = new SolidColorBrush(Color.FromRgb(0xD8, 0xEF, 0xD8)), Foreground = new SolidColorBrush(Color.FromRgb(0x14, 0x5A, 0x14)),
            });
        Ueberschrift("Noch nicht übertragen und Weiteres", plugin.Count);
        foreach (var p in plugin)
            box.Items.Add(new ListBoxItem
            {
                Content = new TextBlock { Text = p.Text, TextWrapping = TextWrapping.Wrap }, ToolTip = p.Tipp, Tag = p, MinHeight = 32, Padding = new Thickness(6, 4, 6, 4),
                Background = p.Warnung ? new SolidColorBrush(Color.FromRgb(0xFF, 0xC0, 0x66)) : null,
                Foreground = p.Warnung ? Brushes.Black : schrift,
            });
        if (box.Items.Count == 0) box.Items.Add(new ListBoxItem { Content = "Nichts offen.", Focusable = false, IsHitTestVisible = false, Foreground = schrift });
        raster.Children.Add(box);

        void Oeffnen()
        {
            if (box.SelectedItem is not ListBoxItem { Tag: { } tag }) return;
            if (tag is Erweiterungen.OffenerPunkt p)
            {
                try { p.Oeffnen(); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Offene Aufträge (Plugin)", f); }
                return;
            }
            if (tag is not PlanerDatenbank.FehlenderEintrag o) return;
            // 1.777 (Anwender 29.12.2026): fertige Aufträge öffnet ein Plugin direkt (z. B. Gesamtansicht zum Abschließen)
            if (fertige.Contains(o) && fertigDoppelklick is { } fd)
            {
                try { fd.Aktion(ZeileAus(o)); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Fertig-Doppelklick (Plugin)", f); }
                return;
            }
            fenster.Close();
            EintragOeffnen(o.EinsatzId, o.Datum, "Erledigt");
        }
        box.MouseDoubleClick += (_, _) => Oeffnen();
        // 1.777 (Anwender 29.12.2026: „die Liste per Rechtsklick abarbeiten“): Rechtsklick auf einen Eintrag zeigt
        // „Zum Eintrag springen“ und die Plugin-Punkte aus dem Rechtsklick in Erledigt, die für diesen Eintrag gelten.
        // VBA-Vergleich: ein Kontextmenü (CommandBar), das beim Öffnen je nach markierter Zeile gefüllt wird.
        box.ContextMenu = new ContextMenu();
        box.ContextMenuOpening += (_, ev) =>
        {
            if (box.SelectedItem is not ListBoxItem { Tag: PlanerDatenbank.FehlenderEintrag o }) { ev.Handled = true; return; }
            var menue = box.ContextMenu!;
            menue.Items.Clear();
            var springen = new MenuItem { Header = "Zum Eintrag springen", MinHeight = 30 };
            springen.Click += (_, _) => { fenster.Close(); EintragOeffnen(o.EinsatzId, o.Datum, "Erledigt"); };
            menue.Items.Add(springen);
            var z = ZeileAus(o);
            bool trenner = false;
            foreach (var (text, tipp, fett, aktiv, aktion) in Erweiterungen.Rueckmeldungen.SpaltenMenue("Erledigt"))
            {
                bool an;
                try { an = aktiv(z); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + text, f); an = false; }
                if (!an) continue;
                if (!trenner) { menue.Items.Add(new Separator()); trenner = true; }
                var punkt = new MenuItem { Header = text, ToolTip = tipp, MinHeight = 30, FontWeight = fett ? FontWeights.Bold : FontWeights.Normal };
                punkt.Click += (_, _) =>
                {
                    try { aktion(z); }
                    catch (Exception f)
                    {
                        Fehlerprotokoll.Schreiben("Spalten-Menüpunkt " + text, f);
                        Meldung.Show("Der Menüpunkt „" + text + "“ eines Plugins hat einen Fehler gemeldet:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                                     "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                };
                menue.Items.Add(punkt);
            }
        };
        box.PreviewKeyDown += (_, ev) => { if (ev.Key == Key.Enter) { Oeffnen(); ev.Handled = true; } };

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 8, 0, 0) };
        Grid.SetRow(knoepfe, 2);
        var oeffnen = new Button { Content = "Öffnen", Style = knopfStil, MinWidth = 90, MinHeight = 36 };
        Knoepfe.Haupt(oeffnen);
        oeffnen.Click += (_, _) => Oeffnen();
        var zu = new Button { Content = "Schließen", Style = knopfStil, MinWidth = 90, MinHeight = 36, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(zu);
        zu.Click += (_, _) => fenster.Close();
        knoepfe.Children.Add(oeffnen);
        knoepfe.Children.Add(zu);
        raster.Children.Add(knoepfe);
        fenster.PreviewKeyDown += (_, ev) => { if (ev.Key == Key.Escape) { fenster.Close(); ev.Handled = true; } };
        fenster.Content = new Border { Child = raster };
        FensterGroesse.Anpassen(fenster, BlindFaktor);
        // 1.723 (Bericht Bedienbarkeit, Punkt 23): nur die Liste rollt, Erklärung oben und Knöpfe unten bleiben stehen
        if (fenster.Content is ScrollViewer rahmen) rahmen.VerticalScrollBarVisibility = ScrollBarVisibility.Disabled;
        fenster.Loaded += (_, _) =>
        {
            int erster = box.Items.Cast<ListBoxItem>().ToList().FindIndex(i => i.Focusable);
            if (erster >= 0) { box.SelectedIndex = erster; box.Focus(); }
        };
        fenster.Show();
    }
}
