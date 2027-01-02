// =====================================================================
//  StammdatenFenster.Mitarbeiter.cs – Reiter "Mitarbeiter"
// =====================================================================
//  Oben die Grunddaten (Name, Kennung, Führerschein, Eintritt/Austritt),
//  darunter drei Abschnitte mit Zeiträumen:
//    * Standort: "Versetzen ab …" (dauerhaft) oder "Vorübergehend
//      abordnen …" (von–bis, z. B. Aushilfe in Nordhafen). Alte Wochen
//      bleiben dabei, wie sie waren.
//    * Rollen: Monteur, Steuerer, Ausbilder … auch befristet, z. B. eine
//      Woche Steuerer als Vertretung. Die Rolle entscheidet über die
//      Gruppe im Plan und die Rechte (nur mit Recht 'rollen_vergeben').
//    * Qualifikationen: Haken (Skill Tree). Die Team-Qualifikation (z. B. Team-Quali)
//      ist eine normale Qualifikation (Einstellung team_qualifikation).
//  Ausgeschieden: "Austritt …" trägt das Datum ein. Die Person bleibt
//  gespeichert, damit alte Einträge ihren Namen behalten; ab dem Tag
//  danach steht sie nicht mehr im Plan.
//  VBA-Vergleich: früher eine neue Zeile in den Grunddaten plus Blätter
//  umbauen; jetzt nur dieses Formular.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private FrameworkElement MitarbeiterBauen()
    {
        var waechter = NeuerWaechter("Mitarbeiter");   // "Änderungen speichern?" (1.75)
        var standorte = _db.LadeStandortWahl();
        var rollen = _db.LadeRollenWahl();
        var klassen = _db.LadeFuehrerscheinklassen();
        var qualis = _db.LadeQualifikationWahl();
        List<MitarbeiterDaten> alle = new();
        MitarbeiterDaten? aktuell = null;
        Button? kAustritt = null, kLoeschen = null;

        // ---- Grunddaten -----------------------------------------------
        var f = new Formular(this);
        var anzeigename = f.Zeile("Anzeigename", Textfeld(maxLaenge: 50),
            "So steht die Person im Plan. Muss eindeutig sein. Leer lassen = Vorschlag: Nachname, gibt es den schon „Nachname V.“, sonst „Nachname 2“.");
        var vorname = f.Zeile("Vorname", Textfeld(maxLaenge: 50));
        var nachname = f.Zeile("Nachname", Textfeld(maxLaenge: 50));
        var qs = f.Zeile("QS-Nummer (ID)", Textfeld(maxLaenge: 20), "Spalte „ID“ im Plan", 160);
        var windows = f.Zeile("Windows-Kennung", Textfeld(maxLaenge: 20),
            "z. B. MUSTERE. Damit erkennt das Programm, wer am Rechner sitzt (Rechte, „Eingetragen von“, Urlaub).", 160);
        var email = f.Zeile("E-Mail", Textfeld(maxLaenge: 200),
            "Dorthin geht die E-Mail, wenn über einen Urlaubsantrag entschieden ist.", 300);

        // 1.324 (Wunsch 04.12.2026): Windows-Kennung eingegeben -> Vorname, Nachname und E-Mail aus
        // Outlook/AD holen (nur leere Felder füllen), dann den Anzeigenamen vorschlagen:
        // Nachname, sonst "Nachname V.", sonst "Nachname 2" (Daten/AnzeigenameRegel.cs).
        // VBA-Vergleich: das Exit-Ereignis eines Textfelds im UserForm.
        string? zuletztGesucht = null;
        void AnzeigeVorschlagen()
        {
            if (anzeigename.Text.Trim().Length > 0) return;   // von Hand eingetragen: bleibt
            var andere = (Sicher(() => _db.LadeMitarbeiterStamm()) ?? new()).Select(m => m.Anzeigename);
            if (AnzeigenameRegel.Vorschlag(Wert(vorname), Wert(nachname), andere) is { } v) anzeigename.Text = v;
        }
        windows.LostFocus += (_, _) =>
        {
            if (Wert(windows) is not string kid || kid.Equals(zuletztGesucht, StringComparison.OrdinalIgnoreCase)) return;
            zuletztGesucht = kid;
            if (Wert(vorname) != null && Wert(nachname) != null && Wert(email) != null) { AnzeigeVorschlagen(); return; }
            AdressBuch.Person? p = null;
            Mouse.OverrideCursor = Cursors.Wait;
            try { p = AdressBuch.PersonSuchen(kid); }
            catch { /* kein Outlook/AD: dann eben von Hand */ }
            finally { Mouse.OverrideCursor = null; }
            if (p != null)
            {
                if (Wert(vorname) == null && p.Vorname != null) vorname.Text = p.Vorname;
                if (Wert(nachname) == null && p.Nachname != null) nachname.Text = p.Nachname;
                if (Wert(email) == null && p.Mail != null) email.Text = p.Mail;
            }
            AnzeigeVorschlagen();
        };
        nachname.LostFocus += (_, _) => AnzeigeVorschlagen();
        // 1.327 (Wunsch 05.12.2026): Enter in der Windows-Kennung springt ins nächste Feld und
        // löst damit die Suche aus (sonst musste man irgendwo hinklicken).
        // VBA-Vergleich: EnterKeyBehavior/TabKeyBehavior im UserForm, Enter wie Tab.
        windows.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Enter && e.Key != Key.Return) return;
            e.Handled = true;   // nicht den Standardknopf (Speichern) auslösen
            windows.MoveFocus(new TraversalRequest(FocusNavigationDirection.Next));
        };
        var fuehrerschein = f.Zeile("Führerschein", Liste(MitNichts(klassen)), "höchste Klasse; für die Warnung bei Fahrzeugen", 120);
        var eintritt = Textfeld();
        f.Zeile("Eintritt", Datumsfeld(eintritt), "leer = schon immer da", 190);
        var austritt = Textfeld();
        f.Zeile("Austritt", Datumsfeld(austritt), "leer = unbefristet. Letzter Arbeitstag; danach steht die Person nicht mehr im Plan.", 190);
        var temporaer = f.Zeile("", Haken("Temporär (z. B. Leiharbeiter, Aushilfe)"));
        var sortierung = f.Zeile("Sortierung", Textfeld(maxLaenge: 6), "Reihenfolge innerhalb der Gruppe im Plan (kleinere Zahl = weiter oben)", 120);
        var bemerkung = f.Zeile("Bemerkung", Textfeld(maxLaenge: 400, mehrzeilig: true));
        var info = Hinweis("");

        // Nur beim Anlegen: Standort und Rolle (ohne beide steht man nirgends im Plan)
        var neuFormular = new Formular(this);
        var neuStandort = neuFormular.Zeile("Standort", Liste(standorte), breite: 220);
        var neuRolle = neuFormular.Zeile("Rolle", Liste(rollen), breite: 220);
        if (neuStandort.Items.Count > 0) neuStandort.SelectedIndex = 0;
        neuRolle.SelectedItem = rollen.FirstOrDefault(r => r.Text == "Monteur") ?? rollen.FirstOrDefault();
        var neuTeil = new StackPanel();
        neuTeil.Children.Add(Ueberschrift("Standort und Rolle"));
        neuTeil.Children.Add(Hinweis("Gilt ab dem Eintritt. Später ändern: Versetzen, Rolle hinzufügen."));
        neuTeil.Children.Add(neuFormular.Gitter);

        // ---- Zeiträume ------------------------------------------------
        var standortListe = new StackPanel();
        Button? versetzenKnopf = null;   // heißt "Standort hinzufügen …", solange die Person keinen hat
        var rollenListe = new StackPanel();
        var qualiHaken = new Dictionary<int, CheckBox>();
        var qualiStufe = new Dictionary<int, TextBox>();
        var qualiGitter = new UniformGrid { Columns = 2 };
        foreach (var q in qualis)
        {
            // Haken und daneben ein kleines Feld für die Stufe (z. B. „mittel“, „nur F1 und F2“)
            var h = Haken(q.Text);
            h.Margin = new Thickness(0, 1, 6, 1);
            var stufe = Textfeld(maxLaenge: 100);
            stufe.Width = 110;
            stufe.FontSize = 12;
            stufe.Padding = new Thickness(2, 0, 2, 0);
            stufe.ToolTip = "Stufe (freiwillig), z. B. „mittel“ oder „nur F1 und F2“";
            stufe.IsEnabled = false;
            h.Click += (_, _) => stufe.IsEnabled = h.IsChecked == true;
            var zeile = new DockPanel { Margin = new Thickness(0, 0, 12, 0) };
            DockPanel.SetDock(stufe, Dock.Right);
            zeile.Children.Add(stufe);
            zeile.Children.Add(h);
            qualiHaken[q.Id] = h;
            qualiStufe[q.Id] = stufe;
            qualiGitter.Children.Add(zeile);
        }
        var bestehend = new StackPanel();   // alles, was es erst nach dem Anlegen gibt

        FrameworkElement ZeitraumZeile(Zeitraum z, bool standort)
        {
            var heute = _heute();
            bool gilt = z.GiltAm(heute);
            string art = standort ? (z.Prioritaet < 9 ? "vorübergehend" : "Stammstandort") : (z.Bemerkung ?? "");
            var text = new TextBlock { Foreground = gilt ? _schrift : _leise, FontSize = 13, VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap };
            text.Inlines.Add(new System.Windows.Documents.Run(z.Name) { FontWeight = FontWeights.SemiBold });
            text.Inlines.Add(new System.Windows.Documents.Run($"   {z.ZeitText}" + (art.Length > 0 ? $"  ({art})" : "") + (gilt ? "  ✓ heute" : "")));
            var beenden = Knopf("Ende …", () => ZeitraumBeenden(z, standort), "Letzten Tag eintragen (leer = wieder unbefristet)");
            var loeschen = Knopf("Löschen", () =>
            {
                // Letzter Standort bzw. letzte Rolle weg = die Person steht nirgends mehr im Plan (auch nicht in alten Wochen)
                bool letzter = aktuell is { } p && (standort ? (Sicher(() => _db.LadeStandortZeitraeume(p.Id)) ?? new()).Count
                                                             : (Sicher(() => _db.LadeRollenZeitraeume(p.Id)) ?? new()).Count) == 1;
                if (!FrageMit("Löschen", $"„{z.Name}  {z.ZeitText}“ löschen?\n\nNur für Fehleinträge. Wer wechselt, wird besser versetzt bzw. die Rolle beendet, " +
                           "damit alte Wochen richtig bleiben." +
                           (letzter ? $"\n\nAchtung: Das ist {(standort ? "der einzige Standort" : "die einzige Rolle")}. Danach steht die Person " +
                                      "nirgends mehr im Plan, auch nicht in alten Wochen." : ""))) return;
                if (Sicher(() => _db.ZeitraumLoeschen(standort, z.Id))) { Gespeichert(); ZeitraeumeFuellen(); }
            });
            beenden.Margin = loeschen.Margin = new Thickness(6, 0, 0, 0);
            beenden.Padding = loeschen.Padding = new Thickness(8, 2, 8, 2);
            beenden.IsEnabled = loeschen.IsEnabled = standort || (_darfRollen && (!IstAdminRolle(z.ZielId) || DarfAdmin()));
            var zeile = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
            DockPanel.SetDock(loeschen, Dock.Right);
            DockPanel.SetDock(beenden, Dock.Right);
            zeile.Children.Add(loeschen);
            zeile.Children.Add(beenden);
            zeile.Children.Add(text);
            return zeile;
        }

        void ZeitraeumeFuellen()
        {
            standortListe.Children.Clear();
            rollenListe.Children.Clear();
            if (aktuell == null) return;
            var st = Sicher(() => _db.LadeStandortZeitraeume(aktuell.Id)) ?? new();
            var ro = Sicher(() => _db.LadeRollenZeitraeume(aktuell.Id)) ?? new();
            if (st.Count == 0) standortListe.Children.Add(Hinweis("Kein Standort: die Person steht nirgends im Plan. Mit „Standort hinzufügen …“ wieder einen geben."));
            if (versetzenKnopf != null) versetzenKnopf.Content = st.Count == 0 ? "Standort hinzufügen …" : "Versetzen ab …";
            foreach (var z in st) standortListe.Children.Add(ZeitraumZeile(z, true));
            if (ro.Count == 0) rollenListe.Children.Add(Hinweis("Keine Rolle: die Person steht nirgends im Plan."));
            foreach (var z in ro) rollenListe.Children.Add(ZeitraumZeile(z, false));
        }

        void ZeitraumBeenden(Zeitraum z, bool standort)
        {
            var bis = Textfeld(z.Bis is { } b ? Datumshilfe.Anzeige(b) : Datumshilfe.Anzeige(_heute()));
            DateOnly? ende = null;
            if (!Dialog(standort ? "Standort beenden" : "Rolle beenden",
                        $"„{z.Name}“ ({z.ZeitText}): letzter Tag? Leer lassen = wieder unbefristet.",
                        new (string, FrameworkElement)[] { ("Letzter Tag", Datumsfeld(bis)) },
                        () =>
                        {
                            ende = DatumVon(bis, "Letzter Tag");
                            return ende is { } e && z.Von is { } v && e < v ? "Der letzte Tag liegt vor dem Beginn." : null;
                        })) return;
            if (Sicher(() => _db.ZeitraumBeenden(standort, z.Id, ende)))
            {
                Gespeichert();
                // 1.808: Plugins dürfen daran erinnern, was außerhalb des Planers an der Rolle hängt
                if (!standort && aktuell is { } p) RollenHinweiseZeigen(new(p.Id, p.Anzeigename, z.ZielId, z.Name, "beendet", z.Von, ende));
                ZeitraeumeFuellen(); Fuellen(aktuell?.Id);
            }
        }

        void Zeigen(MitarbeiterDaten? d) => waechter.Laden(() => ZeigenInnen(d));
        void ZeigenInnen(MitarbeiterDaten? d)
        {
            aktuell = d;
            anzeigename.Text = d?.Anzeigename ?? "";
            vorname.Text = d?.Vorname ?? "";
            nachname.Text = d?.Nachname ?? "";
            qs.Text = d?.QsNummer ?? "";
            windows.Text = d?.WindowsUser ?? "";
            email.Text = d?.Email ?? "";
            Waehle(fuehrerschein, d?.Fuehrerschein);
            eintritt.Text = d == null ? Datumshilfe.Anzeige(_heute()) : d.Eintritt is { } v ? Datumshilfe.Anzeige(v) : "";
            austritt.Text = d?.Austritt is { } b ? Datumshilfe.Anzeige(b) : "";
            temporaer.IsChecked = d?.Temporaer ?? false;
            sortierung.Text = d?.Sortierung.ToString() ?? "";
            bemerkung.Text = d?.Bemerkung ?? "";
            var q = d == null ? new Dictionary<int, string?>() : Sicher(() => _db.LadeMitarbeiterQualifikationen(d.Id)) ?? new();
            foreach (var (id, h) in qualiHaken)
            {
                h.IsChecked = q.ContainsKey(id);
                qualiStufe[id].Text = q.GetValueOrDefault(id) ?? "";
                qualiStufe[id].IsEnabled = h.IsChecked == true;
            }
            bool vorbei = d?.Austritt is { } a && a < _heute();
            info.Text = d == null ? "Neue Person. Mit Standort und Rolle steht sie ab dem Eintritt im Plan."
                      : vorbei ? $"AUSGESCHIEDEN am {Datumshilfe.Anzeige(d.Austritt!.Value)}. Steht nicht mehr im Plan, alte Einträge behalten den Namen."
                      : string.Join(" · ", new[] { d.Standort, d.Rollen }.Where(t => !string.IsNullOrEmpty(t)));
            neuTeil.Visibility = d == null ? Visibility.Visible : Visibility.Collapsed;
            bestehend.Visibility = d == null ? Visibility.Collapsed : Visibility.Visible;
            ZeitraeumeFuellen();
            KnoepfeSetzen();
        }

        MitarbeiterDaten AusFormular(int id) => new(
            id, anzeigename.Text.Trim(), Wert(qs), Wert(vorname), Wert(nachname), Wert(windows), TextVon(fuehrerschein),
            temporaer.IsChecked == true, DatumVon(eintritt, "Eintritt"), DatumVon(austritt, "Austritt"),
            GanzeZahl(sortierung, "Sortierung") ?? 0, Wert(bemerkung), Email: Wert(email));

        Dictionary<int, string?> QualisAusFormular() =>
            qualiHaken.Where(p => p.Value.IsChecked == true)
                      .ToDictionary(p => p.Key, p => Wert(qualiStufe[p.Key]));

        // ---- Liste ----------------------------------------------------
        var seite = new Seitenliste(this, "auch Ausgeschiedene zeigen");
        void Fuellen(int? waehlen = null)
        {
            alle = Sicher(() => _db.LadeMitarbeiterStamm()) ?? new();
            var heute = _heute();
            // 1.285: mehrere Abteilungen: nur die Leute der gezeigten Abteilung (null = alle)
            var hier = Sicher(() => _db.MitarbeiterDerAbteilung());
            seite.Box.Items.Clear();
            foreach (var d in alle)
            {
                if (hier != null && !hier.Contains(d.Id) && d.Id != waehlen) continue;
                bool vorbei = d.Austritt is { } a && a < heute;
                if (vorbei && seite.AuchAlte.IsChecked != true) continue;
                if (!seite.Passt(d.Anzeigename, d.Vorname, d.Nachname, d.WindowsUser, d.QsNummer, d.Standort, d.Rollen)) continue;
                string? spaeter = d.Eintritt is { } e && e > heute ? "ab " + Datumshilfe.Anzeige(e) : null;
                seite.Box.Items.Add(seite.Eintrag(this, d.Id, d.Anzeigename,
                    string.Join(" · ", new[] { d.Standort, d.Rollen, spaeter, d.Temporaer ? "temporär" : null }.Where(t => !string.IsNullOrEmpty(t))),
                    vorbei));
            }
            seite.Waehle(waehlen);
        }
        seite.Neu = () => Fuellen(seite.GewaehlteId);
        seite.Box.SelectionChanged += (_, _) =>
        {
            if (!waechter.Wechseln(seite)) return;
            if (seite.GewaehlteId is int id && alle.FirstOrDefault(d => d.Id == id) is { } d) Zeigen(d);
        };

        // ---- Knöpfe ---------------------------------------------------
        var (rechts, knoepfe, inhalt) = RechteSeite();
        waechter.Knoepfe = knoepfe;
        waechter.Beobachten(inhalt);
        void KnoepfeSetzen()
        {
            kAustritt!.IsEnabled = aktuell != null;
            kLoeschen!.IsEnabled = aktuell != null;
        }

        knoepfe.Children.Add(Knopf("＋ Neu", () => { if (!waechter.Fragen()) return; seite.Box.SelectedItem = null; Zeigen(null); anzeigename.Focus(); }, "Neue Person anlegen"));
        knoepfe.Children.Add(HauptKnopf("Speichern", () =>
        {
            int id = aktuell?.Id ?? 0;
            bool ok = Sicher(() =>
            {
                var daten = AusFormular(id);
                if (aktuell == null)
                {
                    if (neuStandort.SelectedItem is not Stammwahl s || neuRolle.SelectedItem is not Stammwahl r)
                        throw new InvalidOperationException("Bitte Standort und Rolle wählen.");
                    if (r.Text is "Steuerer" or "Ausbilder" or AdminRolle && !_darfRollen)
                        throw new InvalidOperationException("Die Rolle „" + r.Text + "“ darf nur vergeben, wer das Recht „Rollen vergeben“ hat.");
                    if ((r.Text == AdminRolle || IstAdminRolle(r.Id)) && !DarfAdmin())
                        throw new InvalidOperationException(NurAdminText());
                    id = _db.MitarbeiterAnlegen(daten, s.Id, r.Id);
                }
                else _db.MitarbeiterAendern(daten);
                _db.QualifikationenSetzen(id, QualisAusFormular());
            });
            if (!ok) return;
            // 1.80 (Wunsch 29.11.2026: „kann man das nicht automatisch machen?“):
            // Windows-Kennung da, aber keine E-Mail -> gleich im Adressbuch nachsehen und eintragen.
            if (Wert(email) == null && Wert(windows) is string kid)
            {
                Mouse.OverrideCursor = Cursors.Wait;
                try
                {
                    if (AdressBuch.Suchen(kid, out _) is string adresse)
                        Sicher(() => _db.EmailEintragenWennLeer(id, adresse));
                }
                catch { /* kein Outlook/AD: dann eben ohne, der Knopf bleibt */ }
                finally { Mouse.OverrideCursor = null; }
            }
            Gespeichert();
            Fuellen(id);
        }, "Grunddaten und Qualifikationen übernehmen. Fehlt die E-Mail, wird sie über die Windows-Kennung gesucht."));
        knoepfe.Children.Add(Knopf("E-Mail-Adressen holen …", () =>
        {
            if (AdressenHolen()) { Gespeichert(); Fuellen(aktuell?.Id); }
        }, "Sucht für alle ohne E-Mail die Adresse über die Windows-Kennung (Outlook-Adressbuch, sonst AD). " +
           "Eingetragene Adressen bleiben, wie sie sind."));
        kAustritt = Knopf("Austritt …", () =>
        {
            if (aktuell is not { } d) return;
            var tag = Textfeld(Datumshilfe.Anzeige(d.Austritt ?? _heute()));
            DateOnly? ende = null;
            if (!Dialog("Austritt", $"Letzter Arbeitstag von {d.Anzeigename}? Danach steht die Person nicht mehr im Plan; " +
                                    "alte Einträge behalten den Namen. Leer = doch nicht ausgeschieden.",
                        new (string, FrameworkElement)[] { ("Letzter Tag", Datumsfeld(tag)) },
                        () => { ende = DatumVon(tag, "Letzter Tag"); return null; })) return;
            if (!Sicher(() => _db.MitarbeiterAendern(d with { Austritt = ende }))) return;
            Gespeichert();
            // 1.808: je Rolle, die die Person bis dahin hat, dürfen Plugins erinnern (z. B. aus einer Gruppe austragen)
            if (ende is { } letzter)
                foreach (var r in Sicher(() => _db.LadeRollenZeitraeume(d.Id)) ?? new())
                    if (r.Bis is not { } rb || rb >= letzter) RollenHinweiseZeigen(new(d.Id, d.Anzeigename, r.ZielId, r.Name, "austritt", r.Von, letzter));
            if (ende is { } x && x < _heute()) seite.AuchAlte.IsChecked = true;
            Fuellen(d.Id);
        }, "Ausgeschieden: letzten Arbeitstag eintragen");
        kLoeschen = GefahrKnopf("Endgültig löschen", () =>
        {
            if (aktuell is not { } d || !FrageMit("Endgültig löschen", $"{d.Anzeigename} endgültig löschen? Das geht nicht rückgängig.")) return;
            bool ok = false;
            if (!Sicher(() => ok = _db.MitarbeiterLoeschen(d.Id))) return;
            if (!ok)
            {
                Meldung.Show(this, $"{d.Anzeigename} kommt schon in Einträgen, Serien, {Erweiterungen.Dienst.Mehrzahl}, Urlaub oder als Fahrer vor " +
                                   "und kann deshalb nicht gelöscht werden. Stattdessen „Austritt …“ eintragen.", "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            Gespeichert();
            Fuellen();
            Zeigen(null);
        }, "Nur für Fehleinträge: geht nur, wenn die Person nirgends vorkommt");
        knoepfe.Children.Add(kAustritt);
        knoepfe.Children.Add(kLoeschen);

        // ---- Aufbau ---------------------------------------------------
        inhalt.Children.Add(info);
        inhalt.Children.Add(f.Gitter);
        inhalt.Children.Add(neuTeil);

        bestehend.Children.Add(Ueberschrift("Standort"));
        bestehend.Children.Add(standortListe);
        var standortKnoepfe = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        versetzenKnopf = Knopf("Versetzen ab …", () => { if (aktuell is { } d && Versetzen(d, standorte)) { ZeitraeumeFuellen(); Fuellen(d.Id); } },
            "Dauerhaft an einen anderen Standort. Bis zum Vortag gilt der alte. Ohne Standort: einen Standort geben.");
        standortKnoepfe.Children.Add(versetzenKnopf);
        standortKnoepfe.Children.Add(Knopf("Vorübergehend abordnen …", () => { if (aktuell is { } d && Abordnen(d, standorte)) { ZeitraeumeFuellen(); Fuellen(d.Id); } },
            "Für einen Zeitraum an einem anderen Standort, danach wieder am Stammstandort"));
        bestehend.Children.Add(standortKnoepfe);

        bestehend.Children.Add(Ueberschrift("Rollen"));
        if (!_darfRollen) bestehend.Children.Add(Hinweis("Rollen ändern darf nur, wer das Recht „Rollen vergeben“ hat (z. B. Steuerer)."));
        bestehend.Children.Add(rollenListe);
        var rolleKnopf = Knopf("Rolle hinzufügen …", () => { if (aktuell is { } d && RolleDazu(d, rollen)) { ZeitraeumeFuellen(); Fuellen(d.Id); } },
            "Auch befristet, z. B. eine Woche Steuerer als Vertretung. Danach erlöschen die Rechte von selbst.");
        rolleKnopf.IsEnabled = _darfRollen;
        rolleKnopf.HorizontalAlignment = HorizontalAlignment.Left;
        rolleKnopf.Margin = new Thickness(0, 6, 0, 6);
        bestehend.Children.Add(rolleKnopf);
        inhalt.Children.Add(bestehend);

        inhalt.Children.Add(Ueberschrift("Qualifikationen"));
        inhalt.Children.Add(Hinweis("Werden mit „Speichern“ übernommen. Wer die Team-Qualifikation hat (Reiter „Einstellungen“, Team: Qualifikation), gehört zum Team. Neue Qualifikationen: Reiter „Einstellungen“."));
        inhalt.Children.Add(qualiGitter);

        Fuellen();
        if (_startMitarbeiter is int start && alle.FirstOrDefault(m => m.Id == start) is { } person)
        {
            if (person.Austritt is { } a && a < _heute()) { seite.AuchAlte.IsChecked = true; Fuellen(); }
            seite.Waehle(start);
            Zeigen(person);
        }
        else if (seite.Box.Items.Count > 0) seite.Box.SelectedIndex = 0; else Zeigen(null);
        _startMitarbeiter = null;
        _mitarbeiterWaehlen = id =>
        {
            if (seite.GewaehlteId == id) return;
            if (alle.FirstOrDefault(m => m.Id == id) is { } p && p.Austritt is { } a && a < _heute() && seite.AuchAlte.IsChecked != true)
            { seite.AuchAlte.IsChecked = true; Fuellen(seite.GewaehlteId); }
            seite.Waehle(id);   // fragt vorher wegen ungespeicherter Änderungen (Wächter)
        };
        return ZweiTeile(seite.Teil, rechts);
    }

    private bool Versetzen(MitarbeiterDaten d, List<Stammwahl> standorte)
    {
        // 1.281: Person ohne jeden Standort (z. B. versehentlich gelöscht): Standort geben, ab Eintritt (leer = schon immer)
        if ((Sicher(() => _db.LadeStandortZeitraeume(d.Id)) ?? new()).Count == 0) return StandortGeben(d, standorte);
        // 1.328 (Anwender 05.12.2026): auch in eine andere Abteilung, wenn man dort Rollen vergeben darf
        // (oder Administrator ist). Die Standorte der anderen Abteilung stehen unten mit „– Abteilung“ dahinter.
        var andere = AndereAbteilungen();
        var wahl = standorte.Where(s => s.Text != d.Standort).ToList();
        if (andere.Count > 0)
            wahl.AddRange((Sicher(() => _db.LadeStandorteDerAbteilungen(andere.Select(a => a.Id))) ?? new())
                .Select(s => new Stammwahl(s.Id, $"{s.Name} – {andere.First(a => a.Id == s.AbteilungId).Name}")));
        var ziel = Liste(wahl.Cast<object>());
        if (ziel.Items.Count > 0) ziel.SelectedIndex = 0;
        var ab = Textfeld(Datumshilfe.Anzeige(_heute()));
        var rollenMit = Haken("Rollen mitnehmen", true,
            "Nur beim Wechsel in eine andere Abteilung: die Rollen hier enden am Vortag und gelten ab dem Tag drüben.");
        DateOnly tag = _heute();
        var felder = new List<(string, FrameworkElement)> { ("Neuer Standort", ziel), ("Ab (erster Tag)", Datumsfeld(ab)) };
        if (andere.Count > 0) felder.Add(("Andere Abteilung", rollenMit));
        if (!Dialog("Versetzen", $"{d.Anzeigename} dauerhaft an einen anderen Standort. Bis zum Vortag gilt der bisherige, " +
                                 "alte Wochen bleiben so, wie sie waren." +
                                 (andere.Count > 0 ? " Standorte mit „– Name“ gehören zu einer anderen Abteilung; Einträge bleiben in ihrer Abteilung." : ""),
                    felder.ToArray(),
                    () =>
                    {
                        if (ziel.SelectedItem == null) return "Bitte einen Standort wählen.";
                        tag = DatumVon(ab, "Ab") ?? throw new InvalidOperationException("Bitte den ersten Tag eintragen.");
                        return null;
                    }, "Versetzen")) return false;
        var gewaehlt = (Stammwahl)ziel.SelectedItem;
        bool fremd = !standorte.Any(x => x.Id == gewaehlt.Id);
        if (!Sicher(() => _db.Versetzen(d.Id, gewaehlt.Id, tag, rollenMitnehmen: fremd && rollenMit.IsChecked == true))) return false;
        Gespeichert();
        return true;
    }

    private bool StandortGeben(MitarbeiterDaten d, List<Stammwahl> standorte)
    {
        var ziel = Liste(standorte.Cast<object>());
        if (ziel.Items.Count > 0) ziel.SelectedIndex = 0;
        var ab = Textfeld(d.Eintritt is { } e ? Datumshilfe.Anzeige(e) : "");
        DateOnly? tag = null;
        if (!Dialog("Standort hinzufügen", $"{d.Anzeigename} hat keinen Standort und steht deshalb nirgends im Plan. " +
                                           "„Ab“ leer = schon immer (dann stimmen auch alte Wochen wieder).",
                    new (string, FrameworkElement)[] { ("Standort", ziel), ("Ab (erster Tag)", Datumsfeld(ab)) },
                    () =>
                    {
                        if (ziel.SelectedItem == null) return "Bitte einen Standort wählen.";
                        tag = DatumVon(ab, "Ab");
                        return null;
                    }, "Hinzufügen")) return false;
        if (!Sicher(() => _db.StandortGeben(d.Id, ((Stammwahl)ziel.SelectedItem).Id, tag))) return false;
        Gespeichert();
        return true;
    }

    private bool Abordnen(MitarbeiterDaten d, List<Stammwahl> standorte)
    {
        var ziel = Liste(standorte.Where(s => s.Text != d.Standort).Cast<object>());
        if (ziel.Items.Count > 0) ziel.SelectedIndex = 0;
        var von = Textfeld(Datumshilfe.Anzeige(_heute()));
        var bis = Textfeld();
        DateOnly a = _heute(), b = _heute();
        if (!Dialog("Vorübergehend abordnen", $"{d.Anzeigename} steht in diesem Zeitraum beim anderen Standort, danach wieder beim Stammstandort.",
                    new (string, FrameworkElement)[] { ("Standort", ziel), ("Von", Datumsfeld(von)), ("Bis", Datumsfeld(bis)) },
                    () =>
                    {
                        if (ziel.SelectedItem == null) return "Bitte einen Standort wählen.";
                        a = DatumVon(von, "Von") ?? throw new InvalidOperationException("Bitte „Von“ eintragen.");
                        b = DatumVon(bis, "Bis") ?? a;
                        return b < a ? "„Bis“ liegt vor „Von“." : null;
                    }, "Abordnen")) return false;
        if (!Sicher(() => _db.Abordnen(d.Id, ((Stammwahl)ziel.SelectedItem).Id, a, b))) return false;
        Gespeichert();
        return true;
    }

    /// <summary>
    /// 1.328: Andere Abteilungen, in denen die angemeldete Person Rollen vergeben darf (oder Administrator ist).
    /// Leer bei nur einer Abteilung. VBA-Vergleich: eine Funktion, die eine gefilterte Liste zurückgibt.
    /// </summary>
    private List<AbteilungInfo> AndereAbteilungen()
    {
        if (BenutzerId is not int b || !_darfRollen || !_db.MehrereAbteilungen) return new();
        return (Sicher(() => _db.AbteilungenMitRecht(b, "rollen_vergeben")) ?? new()).Where(a => a.Id != _db.AbteilungId).ToList();
    }

    private bool RolleDazu(MitarbeiterDaten d, List<Stammwahl> rollen)
    {
        var rolle = Liste(rollen);
        if (rolle.Items.Count > 0) rolle.SelectedIndex = 0;
        var von = Textfeld(Datumshilfe.Anzeige(_heute()));
        var bis = Textfeld();
        var bemerkung = Textfeld(maxLaenge: 200);
        DateOnly? a = null, b = null;
        // 1.328 (Anwender 05.12.2026): Rolle auch für eine andere Abteilung, z. B. Hilfssteuerer in
        // Gersthofen für einen Steuerer aus M3. Die Person bleibt EIN Mitarbeiter (nicht doppelt anlegen),
        // steht dann auch in den Grunddaten der anderen Abteilung und hat dort die Rechte der Rolle.
        var andere = AndereAbteilungen();
        var hier = new Stammwahl(_db.AbteilungId, Sicher(() => _db.AbteilungName()) ?? "diese Abteilung");
        var abteilung = Liste(new[] { hier }.Concat(andere.Select(x => new Stammwahl(x.Id, x.Name))).Cast<object>());
        abteilung.SelectedIndex = 0;
        var felder = new List<(string, FrameworkElement)> { ("Rolle", rolle) };
        if (andere.Count > 0) felder.Add(("Abteilung", abteilung));
        felder.AddRange(new (string, FrameworkElement)[] { ("Von", Datumsfeld(von)), ("Bis", Datumsfeld(bis)), ("Bemerkung", bemerkung) });
        if (!Dialog("Rolle hinzufügen", $"Neue Rolle für {d.Anzeigename}. Bis leer = unbefristet. " +
                                        "Bei einer Rolle mit eigener Gruppe (Steuerung, SB, Ausbildung) steht die Person in dieser Zeit dort." +
                                        (andere.Count > 0 ? " Die Rolle gilt nur in der gewählten Abteilung." : ""),
                    felder.ToArray(),
                    () =>
                    {
                        a = DatumVon(von, "Von");
                        b = DatumVon(bis, "Bis");
                        return a is { } x && b is { } y && y < x ? "„Bis“ liegt vor „Von“." : null;
                    }, "Hinzufügen")) return false;
        if (((Stammwahl)rolle.SelectedItem) is var gewaehlt && (gewaehlt.Text == AdminRolle || IstAdminRolle(gewaehlt.Id)) && !DarfAdmin())
        {
            Meldung.Show(this, NurAdminText(), "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
        int abteilungId = ((Stammwahl)abteilung.SelectedItem).Id;
        if (!Sicher(() => _db.RolleHinzufuegen(d.Id, ((Stammwahl)rolle.SelectedItem).Id, a, b, Wert(bemerkung), abteilungId))) return false;
        Gespeichert();
        var gw = (Stammwahl)rolle.SelectedItem;
        RollenHinweiseZeigen(new(d.Id, d.Anzeigename, gw.Id, gw.Text, "neu", a, b));   // 1.808
        return true;
    }

    /// <summary>
    /// 1.808: Hinweise der Plugins zu einer Rollenänderung zeigen (Erweiterungen/RollenHinweise.cs). Mit Adresse gibt es
    /// einen Knopf, der sie im Browser öffnet. VBA-Vergleich: MsgBox mit „Jetzt öffnen“ und FollowHyperlink.
    /// </summary>
    private void RollenHinweiseZeigen(Erweiterungen.RollenAenderung aenderung)
    {
        foreach (var h in Erweiterungen.RollenHinweise.Fuer(aenderung))
        {
            if (h.Adresse is { Length: > 0 } adresse && h.KnopfText is { Length: > 0 } knopf)
            {
                if (Meldung.Show(this, h.Text, "Rolle", MessageBoxButton.YesNo, MessageBoxImage.Information, new[] { knopf, "OK" }) == MessageBoxResult.Yes)
                    try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(adresse) { UseShellExecute = true })?.Dispose(); }
                    catch (Exception f) { Fehlerprotokoll.Schreiben("Rollen-Hinweis: Adresse öffnen", f); }
            }
            else Meldung.Show(this, h.Text, "Rolle", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }
}
