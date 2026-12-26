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
        var ueberfaellig = Ueberfaellige(ab, heute);
        for (int i = 0; i < zeilen.Count; i++)
            if (zeilen[i].MitarbeiterId is int pm && zeilen[i].Art == Zeilenart.Person && ueberfaellig.Contains(pm))
                zeilen[i] = zeilen[i] with { NameWarnung = true };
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
                    ErledigtSchrift = Rueckmeldung.FarbeFehlt, RueckmeldungRand = true,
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

    // 1.710: wer hat eine Rückmeldung seit über 3 Arbeitstagen offen? (1 Minute gemerkt, NeuLaden kommt oft)
    private HashSet<int> _ueberfaellig = new();
    private DateTime _ueberfaelligStand;
    private DateOnly _ueberfaelligHeute;

    private HashSet<int> Ueberfaellige(DateOnly ab, DateOnly heute)
    {
        if (DateTime.Now - _ueberfaelligStand < TimeSpan.FromMinutes(1) && _ueberfaelligHeute == heute) return _ueberfaellig;
        _ueberfaelligStand = DateTime.Now;
        _ueberfaelligHeute = heute;
        try
        {
            if (Verbindungslage.Weg && !OfflineKopie.Modus) return _ueberfaellig;   // nicht auf die tote Verbindung warten
            var bis = Rueckmeldung.UeberfaelligBis(heute);
            _ueberfaellig = _db!.OffeneRueckmeldungenAlle(ab, bis)
                                .Where(d => Rueckmeldung.Pflicht(d, ab))
                                .Select(d => Rueckmeldung.Verantwortlich(d.MitarbeiterId, d.AvMitarbeiterId))
                                .OfType<int>().ToHashSet();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Rückmeldung überfällig", stillerFehler); }
        return _ueberfaellig;
    }

    /// <summary>Nach dem Setzen eines Status gleich neu zählen (sonst bliebe das „!“ bis zu einer Minute stehen).</summary>
    private void UeberfaelligVergessen() => _ueberfaelligStand = DateTime.MinValue;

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

    private void ErledigtMenueOeffnen(DataGridCell zelle)
    {
        if (Plan.ContextMenu is not { } menue) return;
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
            Dazu(new Separator());
            var grundPunkt = new MenuItem { Header = "Grund (Spalte Gründe) …", MinHeight = 30, ToolTip = "Kurzer Freitext in der Spalte Gründe rechts neben Erledigt" };
            var zg = zeile;
            grundPunkt.Click += (_, _) => GrundEingeben(zg);
            Dazu(grundPunkt);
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
                                     "Grund", "", 1000);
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
                                     z.Gruende ?? "", 1000);
        if (text == null) return;
        Speichern(z, new (string, object?)[] { ("gruende", string.IsNullOrWhiteSpace(text) ? null : text.Trim()) }, $"Grund bei {z.Name}");
    }

    // -----------------------------------------------------------------
    //  Knopf „Offene Aufträge“
    // -----------------------------------------------------------------

    private static DispatcherTimer? _offeneTimer;
    private DateTime _offeneGeprueft = DateTime.MinValue;
    private bool _offeneLaeuft;

    /// <summary>Offene Rückmeldungen des Benutzers (im Hintergrund) zählen und den Knopf setzen.</summary>
    internal async void OffeneAuftraegeZaehlen(bool sofort = false)
    {
        if (_offeneTimer == null)
        {
            _offeneTimer = new DispatcherTimer { Interval = TimeSpan.FromMinutes(1) };
            _offeneTimer.Tick += (_, _) => { foreach (var f in AlleFenster.ToList()) if (f.IsVisible) f.OffeneAuftraegeZaehlen(sofort: true); };
            _offeneTimer.Start();
        }
        var db = _db;
        if (db == null) { OffeneKnopfSetzen(0, null); return; }
        if (_offeneLaeuft || (!sofort && DateTime.Now - _offeneGeprueft < TimeSpan.FromSeconds(10))) return;
        _offeneGeprueft = DateTime.Now;
        _offeneLaeuft = true;
        try
        {
            int? ich = _benutzer?.Id;
            var (zahl, tipp) = await Task.Run(() =>
            {
                var liste = OffeneLesen(db, ich);
                int plugin = Erweiterungen.Rueckmeldungen.Offene().Count;
                return (liste.Count + plugin, liste.Count > 0 || plugin > 0
                    ? $"{liste.Count} Rückmeldung{(liste.Count == 1 ? "" : "en")} offen" + (plugin > 0 ? $", {plugin} weitere Punkte (z. B. noch nicht übertragen)" : "") +
                      ". Klick zeigt die Liste."
                    : null);
            });
            if (_db == db) OffeneKnopfSetzen(zahl, tipp);
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        finally { _offeneLaeuft = false; }
    }

    /// <summary>Offene Rückmeldungen, bei denen ich dran bin (nach den Regeln aus Daten/Rueckmeldung.cs).</summary>
    private static List<PlanerDatenbank.OffeneRueckmeldung> OffeneLesen(PlanerDatenbank db, int? ich)
    {
        if (ich is not int wer || db.RueckmeldungAb() is not { } ab) return new();
        var heute = Datumshilfe.Heute;
        return db.OffeneRueckmeldungen(wer, ab, heute)
                 .Where(o => Rueckmeldung.Pflicht(new Rueckmeldung.PlanZeileDaten(o.Datum, o.MitarbeiterId, null, o.Auftrag, o.Taetigkeit, o.Hinweis, o.Org), ab)
                             && Rueckmeldung.Stufe(o.Datum, heute, false) > 0)
                 .ToList();
    }

    private void OffeneKnopfSetzen(int anzahl, string? tipp)
    {
        KnopfOffene.Visibility = anzahl > 0 ? Visibility.Visible : Visibility.Collapsed;
        OffeneZahl.Text = anzahl > 99 ? "99+" : anzahl.ToString();
        KnopfOffene.ToolTip = tipp;
    }

    private async void Offene_Click(object sender, RoutedEventArgs e)
    {
        if (_db is not { } db) return;
        int? ich = _benutzer?.Id;
        List<PlanerDatenbank.OffeneRueckmeldung> liste;
        List<Erweiterungen.OffenerPunkt> plugin;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            (liste, plugin) = await Task.Run(() => (OffeneLesen(db, ich), Erweiterungen.Rueckmeldungen.Offene()));
        }
        catch (Exception f)
        {
            Meldung.Show(Fehlerprotokoll.Verstaendlich(f), "Offene Aufträge", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        finally { Mouse.OverrideCursor = null; }
        OffeneFensterZeigen(liste, plugin);
    }

    /// <summary>
    /// Liste der offenen Punkte. Doppelklick/Enter: zum Eintrag springen und (wenn ein Plugin es kann)
    /// gleich das Aufmaß öffnen. Punkte der Plugins öffnen, was das Plugin dazu sagt.
    /// </summary>
    private void OffeneFensterZeigen(List<PlanerDatenbank.OffeneRueckmeldung> liste, List<Erweiterungen.OffenerPunkt> plugin)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var fenster = new Window
        {
            Title = "Offene Aufträge", Width = 620, Height = 460, MinWidth = 360, MinHeight = 240, Owner = this,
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
            Text = "Doppelklick oder Enter: zum Eintrag springen und zurückmelden.", Foreground = leise,
            TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 6)
        });
        var box = new ListBox { FontSize = 14 };
        Grid.SetRow(box, 1);
        foreach (var p in plugin)
            box.Items.Add(new ListBoxItem
            {
                Content = p.Text, ToolTip = p.Tipp, Tag = p, MinHeight = 32, Padding = new Thickness(6, 4, 6, 4),
                Background = p.Warnung ? new SolidColorBrush(Color.FromRgb(0xFF, 0xC0, 0x66)) : null,
            });
        foreach (var o in liste)
        {
            int stufe = Rueckmeldung.Stufe(o.Datum, Datumshilfe.Heute, false);
            string text = $"{Datumshilfe.AnzeigeMitWochentag(o.Datum)}   {o.Auftrag}   {o.Taetigkeit}   {o.Ort}".Trim();
            box.Items.Add(new ListBoxItem
            {
                Content = text, Tag = o, MinHeight = 32, Padding = new Thickness(6, 4, 6, 4),
                ToolTip = Rueckmeldung.Hinweis(stufe, true),
                Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Rueckmeldung.FarbeFehlt)),
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Rueckmeldung.SchriftFehlt)),
            });
        }
        if (box.Items.Count == 0) box.Items.Add(new ListBoxItem { Content = "Nichts offen.", IsEnabled = false });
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
            if (tag is not PlanerDatenbank.OffeneRueckmeldung o) return;
            fenster.Close();
            if (!EintragZeigen(o.EinsatzId, o.Datum, ausPool: false)) return;
            if (SpalteVon("Erledigt") is { } spalte && _zeilen.FirstOrDefault(z => z.EinsatzId == o.EinsatzId) is { } zeile)
            {
                ZelleAuswaehlen(zeile, spalte);
                // Kann ein Plugin hier mehr (Aufmaß)? Dann gleich öffnen wie beim Doppelklick auf Erledigt.
                if (Erweiterungen.Auftraege.Doppelklick("Erledigt", zeile) is { } aktion) Dispatcher.BeginInvoke(aktion);
            }
        }
        box.MouseDoubleClick += (_, _) => Oeffnen();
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
        fenster.Loaded += (_, _) => { if (box.Items.Count > 0) { box.SelectedIndex = 0; box.Focus(); } };
        fenster.Show();
    }
}
