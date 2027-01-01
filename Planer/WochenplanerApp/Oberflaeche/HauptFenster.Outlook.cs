// =====================================================================
//  HauptFenster.Outlook.cs – meine Outlook-Termine im Plan (1.161, beta)
// =====================================================================
//  Wunsch 30.11.2026: "aus meinem Outlookkalender meine Termine in der
//  Listenansicht anzeigen": unter meiner letzten Zeile des Tages eine
//  zusätzliche Zeile mit Org "Outlook", in der Tätigkeit alle Termine des
//  Tages (Uhrzeit, Betreff, Ort).
//  * Nur Anzeige: die Zeile steht NICHT in der Datenbank, man kann sie
//    nicht bearbeiten, ziehen oder löschen.
//  * Nur ich sehe sie: sie kommt aus dem Outlook auf diesem Rechner.
//  * Ein/aus: Rechtsklick › "Outlook-Termine (beta)" unter der
//    Me-Markierung, je Fenster gemerkt (planer.ansicht.json).
//  Gelesen wird wie bei den Urlaubsmails über Outlook selbst (late binding,
//  kein Paket). VBA-Vergleich: CreateObject("Outlook.Application"),
//  GetNamespace("MAPI").GetDefaultFolder(olFolderCalendar).Items.Restrict(...).
//  Die Termine einer Woche werden 5 Minuten gemerkt, damit nicht jedes
//  Speichern Outlook fragt.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private bool _outlookTermine;
    private readonly Dictionary<DateOnly, (DateTime Gelesen, List<OutlookTermin> Termine)> _outlookSpeicher = new();
    /// <summary>1.163: Ergebnis des letzten Lesens (für Meldung und Statuszeile).</summary>
    private string _outlookStand = "";
    private bool _outlookFehler;

    private sealed record OutlookTermin(DateTime Start, DateTime Ende, bool Ganztag, string Betreff, string Ort, string Id = "")
    {
        /// <summary>Text für die Spalte Zeit, z. B. "08:00–09:30" oder "ganztägig".</summary>
        public string ZeitText => Ganztag ? "ganztägig" : $"{Start:HH:mm}–{Ende:HH:mm}";
    }

    /// <summary>1.164: die Termine je Tag, wie sie in der Outlook-Zeile stehen (zum Übernehmen per Doppelklick).</summary>
    private readonly Dictionary<DateOnly, List<OutlookTermin>> _outlookAmTag = new();

    /// <summary>Rechtsklick › "Outlook-Termine (beta)" ein/aus.</summary>
    private void Menue_OutlookTermine(object sender, RoutedEventArgs e)
    {
        _outlookTermine = MenueOutlook.IsChecked;
        if (_outlookTermine) { _outlookSpeicher.Clear(); _outlookMelden = true; }   // frisch lesen, danach melden
        _outlookStand = "";
        ModusGeaendert();   // speichert die Ansicht und lädt neu (Outlook antwortet im Hintergrund)
    }

    private void Menue_OutlookEintragen(object sender, RoutedEventArgs e)
    {
        if (ZeileAmCursor is { IstOutlook: true } z) OutlookUebernehmen(z);
    }

    /// <summary>1.163: Rechtsklick › "Outlook-Termine neu lesen": sofort frisch aus Outlook holen.</summary>
    private void Menue_OutlookNeu(object sender, RoutedEventArgs e)
    {
        if (!_outlookTermine) { _outlookTermine = true; MenueOutlook.IsChecked = true; AnsichtSpeichern(); }
        _outlookSpeicher.Clear();   // eigener Kalender und Gerätekalender frisch
        _outlookStand = "";
        _outlookMelden = true;     // 1.167: Meldung, sobald Outlook geantwortet hat
        Statuszeile.Text = "Outlook wird gefragt …";
        OutlookImHintergrund(_angezeigterMontag);
    }

    /// <summary>1.163: Nach Einschalten/Neu lesen sagen, was herauskam (Anzahl oder Fehler mit Grund).</summary>
    private void OutlookErgebnisMelden()
    {
        string text = _benutzer == null
            ? "Das Programm weiß nicht, wer du bist (kein Benutzer angemeldet). Ohne das gibt es keine Outlook-Zeile."
            : _outlookStand == "" ? "Outlook wurde nicht gefragt." : _outlookStand;
        if (_geraeteStand != "") text += "\n\n" + _geraeteStand;
        if (_outlookFehler)
            text += "\n\nHäufige Gründe: Es läuft nur das „neue Outlook“ (das hat keine Schnittstelle für Programme), " +
                    "Outlook ist gerade mit einem Dialog beschäftigt, oder die Firma sperrt den Zugriff.";
        Meldung.Show(this, text, "Outlook-Termine (beta)", MessageBoxButton.OK,
                     _outlookFehler ? MessageBoxImage.Warning : MessageBoxImage.Information);
    }

    /// <summary>Hängt je Tag unter meine letzte Zeile die Outlook-Zeile an (wenn eingeschaltet).</summary>
    private List<PlanZeile> MitOutlook(List<PlanZeile> zeilen)
    {
        if (!_outlookTermine || Uebungsmodus.Aktiv || Testmodus.Aktiv || _benutzer is not { } ich) return zeilen;   // 1.475: Übung ohne Outlook
        var montag = zeilen.FirstOrDefault(z => z.Art == Zeilenart.Tageskopf)?.Datum;
        if (montag == null) return zeilen;
        var termine = OutlookTermineDerWoche(Datumshilfe.Montag(montag.Value));
        if (termine == null || termine.Count == 0) return zeilen;

        _outlookAmTag.Clear();
        var neu = new List<PlanZeile>(zeilen.Count + 7);
        int lauf = -1000;
        for (int i = 0; i < zeilen.Count; i++)
        {
            var z = zeilen[i];
            neu.Add(z);
            // Ist das meine letzte Zeile an diesem Tag?
            if (z.MitarbeiterId != ich.Id || z.Art is not (Zeilenart.Person or Zeilenart.NichtImPlan)) continue;
            bool letzte = !zeilen.Skip(i + 1).Any(x => x.Datum == z.Datum && x.MitarbeiterId == ich.Id && x.Art is Zeilenart.Person or Zeilenart.NichtImPlan);
            if (!letzte) continue;
            var tag = z.Datum.ToDateTime(TimeOnly.MinValue);
            // 1.164: schon in den Plan übernommene Termine (gleiche Tätigkeit und Zeit bei mir) nicht nochmal zeigen
            var meine = zeilen.Where(x => x.Datum == z.Datum && x.MitarbeiterId == ich.Id && x.EinsatzId != null).ToList();
            var amTag = termine.Where(t => t.Start < tag.AddDays(1) && (t.Ende > tag || t.Start >= tag))
                               .Where(t => !meine.Any(x => (x.Taetigkeit ?? "").Trim() == t.Betreff && (x.Zeit ?? "").Trim() == t.ZeitText))
                               .OrderBy(t => !t.Ganztag).ThenBy(t => t.Start).ToList();
            if (amTag.Count == 0) continue;
            _outlookAmTag[z.Datum] = amTag;
            // 1.164 (Wunsch): Zeit in "Zeit", Betreff in "Tätigkeit", Ort in "Ort", je Termin eine Zeile
            string zeit = string.Join("\n", amTag.Select(t => t.ZeitText));
            string text = string.Join("\n", amTag.Select(t => t.Betreff));
            string ort = amTag.Any(t => t.Ort != "") ? string.Join("\n", amTag.Select(t => t.Ort)) : "";
            neu.Add(z with
            {
                Laufnummer = lauf--, IstOutlook = true,
                EinsatzId = null, Version = null, SerienterminId = null, UrlaubsantragId = null, UrlaubBeantragt = false,
                Abwesend = false, IstAv = false, Bereitschaft = "",
                Org = "Outlook", OrgFarbe = "#0078D4", OrgSchrift = "#FFFFFF", OrgFett = false,
                Gruppe = null, AvMitarbeiterId = null, OhneAv = false, GruppeName = null, TeamTipp = null, AvGruppeTipp = null,
                Fahrzeug = null, FahrzeugFarbe = null, FahrzeugSchrift = null, FahrzeugHinweis = null, FahrzeugWarnung = false, FahrzeugDoppelt = false,
                Taetigkeit = text, Ort = ort == "" ? null : ort, OrtLink = null, Hinweis = null, Zeit = zeit,
                Auftrag = null, AuftragLink = null, Produkt = null, EingetragenVon = null,
                Erledigt = null, ErledigtFarbe = null, ErledigtSchrift = null, ErledigtFett = false, ErledigtTipp = null, Gruende = null,
                OrgFormat = Hervorhebung.Keine, GruppeFormat = Hervorhebung.Keine, FahrzeugFormat = Hervorhebung.Keine,
                TaetigkeitFormat = Hervorhebung.Keine, OrtFormat = Hervorhebung.Keine, HinweisFormat = Hervorhebung.Keine,
                ZeitFormat = Hervorhebung.Keine, AuftragFormat = Hervorhebung.Keine, ProduktFormat = Hervorhebung.Keine,
                EingetragenVonFormat = Hervorhebung.Keine, GruendeFormat = Hervorhebung.Keine
            });
        }
        return neu;
    }

    /// <summary>
    /// 1.608: Darf ich diesen Outlook-Termin in den Plan übernehmen? Wer planen darf: immer.
    /// Sonst mit Recht "outlook_eintragen", aber nur in die EIGENE Zeile.
    /// VBA-Vergleich: If DarfPlanen Or (HatRecht("outlook_eintragen") And Zeile = MeineZeile) Then ...
    /// </summary>
    private bool DarfOutlookEintragen(PlanZeile zeile)
    {
        if (_db == null || _db.NurLesen || OfflineKopie.Modus) return false;
        if (!Plan.IsReadOnly) return true;
        if (_benutzer is not { } ich || zeile.MitarbeiterId != ich.Id) return false;
        try { return _db.HatRechtHier(ich.Id, "outlook_eintragen"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
    }

    /// <summary>1.164: Doppelklick auf die Outlook-Zeile: Termin für alle sichtbar in den Plan eintragen
    /// (bei mehreren Terminen am Tag auswählen, welcher). Tätigkeit = Betreff, Ort, Zeit.</summary>
    private void OutlookUebernehmen(PlanZeile zeile)
    {
        if (!DarfOutlookEintragen(zeile))
        {
            Statuszeile.Text = "Zum Eintragen fehlt das Recht (planen oder „eigene Outlook-Termine eintragen“).";
            return;
        }
        if (!_outlookAmTag.TryGetValue(zeile.Datum, out var termine) || termine.Count == 0) return;
        var termin = termine.Count == 1 ? termine[0]
            : Auswahl("Outlook-Termin eintragen", $"Welcher Termin vom {Datumshilfe.Anzeige(zeile.Datum)} soll für alle sichtbar in den Plan?",
                      termine, t => t.ZeitText + "   " + t.Betreff + (t.Ort == "" ? "" : "   (" + t.Ort + ")"));
        if (termin == null) return;
        if (termine.Count == 1 && Meldung.Show(this,
                $"„{termin.Betreff}“ ({termin.ZeitText}) für alle sichtbar in den Plan eintragen?", "Outlook-Termin eintragen",
                MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
        // Leere Zeile von mir an dem Tag (sonst eine Kopie meiner Zeile ohne Eintrag): neuer Eintrag
        var ziel = _alleZeilen.FirstOrDefault(x => x.Datum == zeile.Datum && x.MitarbeiterId == zeile.MitarbeiterId && x.EinsatzId == null && !x.IstOutlook
                                                   && x.Art is Zeilenart.Person or Zeilenart.NichtImPlan)
                   ?? zeile with { IstOutlook = false, Org = null, Taetigkeit = null, Ort = null, Zeit = null };
        var werte = new List<(string, object?)> { ("taetigkeit", termin.Betreff), ("zeit", termin.ZeitText) };
        // 1.165 (Wunsch): "Eingetragen von" auch beim Übernehmen füllen (ich, jetzt)
        if (_benutzer is { } ich)
        {
            werte.Add(("eingetragen_von_id", ich.Id));
            werte.Add(("eingetragen_am", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")));
        }
        if (termin.Ort != "") werte.Add(("ort", termin.Ort));
        // 1.608: Merker "aus eigenem Outlook" -> "Eingetragen von" zeigt "Name (OUTL)"
        if (_db!.HatOutlookId) werte.Add(("outlook_id", PlanerDatenbank.EigenerOutlookSchluessel));
        Speichern(ziel, werte.ToArray(), $"Outlook-Termin „{termin.Betreff}“ ({Datumshilfe.Anzeige(zeile.Datum)})");
    }

    /// <summary>
    /// Termine Montag bis Sonntag aus dem eigenen Outlook-Kalender (5 Minuten gemerkt).
    /// 1.167: Outlook wird im Hintergrund gefragt (Wunsch: Wochenwechsel dauerte 1–1,8 s statt 0,2–0,4 s).
    /// Ist nichts Frisches gemerkt, kommt sofort das Alte (oder nichts), und wenn Outlook
    /// geantwortet hat, lädt der Plan von selbst neu. Gerätekalender werden dabei mitgelesen.
    /// </summary>
    private List<OutlookTermin>? OutlookTermineDerWoche(DateOnly montag)
    {
        _outlookSpeicher.TryGetValue(montag, out var g);
        if (g.Termine == null || DateTime.Now - g.Gelesen >= TimeSpan.FromMinutes(5)) OutlookImHintergrund(montag);
        return g.Termine;
    }

    /// <summary>Wochen, für die Outlook gerade gefragt wird (nicht doppelt anstoßen).</summary>
    private readonly HashSet<DateOnly> _outlookLaeuft = new();
    /// <summary>Nach dem nächsten Lesen die Meldung zeigen ("neu lesen", Einschalten).</summary>
    private bool _outlookMelden;

    private async void OutlookImHintergrund(DateOnly montag)
    {
        if (!_outlookLaeuft.Add(montag)) return;
        try
        {
            // 1.250: Datenbank im Hintergrund (auf dem Netzlaufwerk hielt das sonst die Oberfläche an)
            bool planGesperrt = Plan.IsReadOnly;
            var geraete = await Task.Run(() => GeraeteVorbereiten(planGesperrt));
            var von = montag.ToDateTime(TimeOnly.MinValue);
            bool vonHand = _outlookMelden;   // 1.800: "Outlook-Termine neu lesen"/Einschalten
            var ergebnis = await ImStaThread(() =>
            {
                _outlookSelbstStarten = vonHand;
                // eigener Kalender
                List<OutlookTermin>? eigene = null; string? fehler = null;
                try { eigene = OutlookLesen(von, von.AddDays(7)); }
                catch (Exception f) { fehler = InnersteMeldung(f); }
                // Gerätekalender
                var geraeteTermine = new List<(GeraetZiel Ziel, List<OutlookTermin>? Termine, List<string> Protokoll, string? Fehler)>();
                foreach (var z in geraete)
                {
                    var protokoll = new List<string>();
                    try { geraeteTermine.Add((z, OutlookLesen(von, von.AddDays(7), z.Adresse, protokoll), protokoll, null)); }
                    catch (Exception f) { geraeteTermine.Add((z, null, protokoll, InnersteMeldung(f))); }
                }
                return (eigene, fehler, geraeteTermine);
            });

            // zurück auf dem Fenster-Thread
            _outlookSpeicher.TryGetValue(montag, out var alt);
            var liste = ergebnis.eigene ?? new List<OutlookTermin>();   // Fehler auch 5 Min. merken, sonst fragt jedes Laden wieder
            _outlookSpeicher[montag] = (DateTime.Now, liste);
            _outlookFehler = ergebnis.fehler != null;
            _outlookStand = ergebnis.fehler != null
                ? "Outlook antwortet gerade nicht. Bitte Outlook öffnen und noch einmal versuchen.\n\nEinzelheiten: " + ergebnis.fehler
                : $"Aus Outlook gelesen: {liste.Count} Termin(e) in der Woche ab {Datumshilfe.Anzeige(montag)}."
                  + (liste.Count == 0 ? "\n\nIn deinem Standard-Kalender steht in dieser Woche nichts." : "");
            // 1.168 (Wunsch): die Statuszeile zeigt beim Blättern die Ladezeit, Outlook schreibt nur bei Fehler hinein
            // 1.723 (Bericht Bedienbarkeit, Punkt 11): verständlicher Satz, der Originaltext als Tooltip
            if (ergebnis.fehler != null)
                StatusFehler("Outlook antwortet gerade nicht. Bitte Outlook öffnen und noch einmal versuchen.",
                             new InvalidOperationException(ergebnis.fehler), "Outlook-Termine laden", protokoll: false);
            bool eigeneNeu = alt.Termine == null ? liste.Count > 0 : !alt.Termine.SequenceEqual(liste);
            var geraeteTermine = ergebnis.geraeteTermine;
            bool dbGeaendert = geraeteTermine.Count > 0 && await Task.Run(() => GeraeteEinarbeiten(montag, geraeteTermine));   // 1.250: im Hintergrund
            if (montag == _angezeigterMontag && (eigeneNeu || dbGeaendert))
            {
                // 1.250: nicht mehr NeuLaden (das hielt die Oberfläche auf dem Netzlaufwerk 2–4 s an):
                //   nur eigene Outlook-Termine neu -> die Woche ist schon geladen, nur die Outlook-Zeilen neu setzen;
                //   Gerätekalender hat die Datenbank geändert -> im Hintergrund laden und austauschen.
                if (dbGeaendert) { AndereFensterAuffrischen(); WocheImHintergrundAuffrischen(montag); }
                else if (GemerkteWoche(montag) is { } gemerkt) AuffrischenAnwenden(gemerkt, null, _auffrischNummer);
                else WocheImHintergrundAuffrischen(montag);
            }
            // 04.12.2026: Der My-Planer zeigt auch andere Wochen; deren Outlook-Termine dort nachzeichnen
            if (eigeneNeu && _sicht == "MyPlaner") _myPlaner?.OutlookDa(montag);
            if (_outlookMelden) { _outlookMelden = false; OutlookErgebnisMelden(); }
        }
        finally { _outlookLaeuft.Remove(montag); }
    }

    private static string InnersteMeldung(Exception f)
    {
        while (f.InnerException != null) f = f.InnerException;
        return f.Message;
    }

    /// <summary>Führt arbeit auf einem eigenen STA-Thread aus (Outlook ist ein COM-Programm wie in VBA).</summary>
    private static Task<T> ImStaThread<T>(Func<T> arbeit)
    {
        var fertig = new TaskCompletionSource<T>();
        var thread = new System.Threading.Thread(() =>
        {
            try { fertig.SetResult(arbeit()); }
            catch (Exception f) { fertig.SetException(f); }
        }) { IsBackground = true };
        thread.SetApartmentState(System.Threading.ApartmentState.STA);
        thread.Start();
        return fertig.Task;
    }

    /// <summary>Liest den Standardkalender (olFolderCalendar = 9) mit Serienterminen.
    /// 1.165: mit "freigegeben" (E-Mail-Adresse) stattdessen den freigegebenen Kalender dieses Postfachs
    /// (VBA: Session.GetSharedDefaultFolder(Session.CreateRecipient(adresse), olFolderCalendar)).</summary>
    /// <summary>1.800: true nur auf dem Outlook-Faden, wenn jemand von Hand liest (darf Outlook starten).</summary>
    [ThreadStatic] private static bool _outlookSelbstStarten;

    private static List<OutlookTermin> OutlookLesen(DateTime von, DateTime bis, string? freigegeben = null)
        => OutlookLesen(von, bis, freigegeben, new List<string>());

    /// <summary>1.166: wie oben; protokoll sammelt, welche Kalender gefunden/gelesen wurden (für die Meldung).</summary>
    private static List<OutlookTermin> OutlookLesen(DateTime von, DateTime bis, string? freigegeben, List<string> protokoll)
    {
        using var messung = Leistungsprotokoll.Messen("Outlook lesen" + (freigegeben == null ? "" : " (Gerät)"));   // 1.210
        var typ = Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException("Outlook ist nicht installiert.");
        // 1.596/1.604: Outlook erst 3 Minuten nach dem Windows-Start selbst starten
        // 1.596/1.801: im Hintergrund erst 3 Minuten nach dem Windows-Start und nach dem Aufwachen; "neu lesen" darf sofort
        if (!_outlookSelbstStarten && !OutlookOrdnerMerker.OutlookDarfStarten()) throw new InvalidOperationException("Outlook ist noch nicht bereit (kurz nach dem Start oder Aufwachen).");
        dynamic app = Activator.CreateInstance(typ)!;
        dynamic ns = app.GetNamespace("MAPI");
        if (freigegeben == null) return TermineAus(ns.GetDefaultFolder(9), von, bis);

        // 1.166: freigegebenen Kalender suchen. Erst in den Kalendern, die links in Outlook
        // stehen (Name oder Pfad enthält "raupenbuehne"), dann über die Adresse.
        // 1.167: mehrere Angaben mit | möglich, z. B. "Hebebühne|hebebuehne@example.org":
        // Name des Kalenders links in Outlook und/oder Adresse des Postfachs
        var ordner = new List<(string Name, dynamic Ordner)>();
        var angaben = freigegeben.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var suchen = angaben.Select(x => Vereinfacht(x.Split('@')[0])).Where(x => x.Length >= 3).ToList();
        var adressen = angaben.Where(x => x.Contains('@')).ToList();
        var alle = new List<string>();
        try
        {
            dynamic? explorer = app.ActiveExplorer();
            if (explorer != null)
            {
                dynamic modul = explorer.NavigationPane.Modules.GetNavigationModule(1);   // olModuleCalendar
                foreach (dynamic gruppe in modul.NavigationGroups)
                    foreach (dynamic nf in gruppe.NavigationFolders)
                    {
                        string name = "";
                        try { name = (string)nf.DisplayName; } catch { }
                        string pfad = "";
                        try { pfad = (string)nf.Folder.FolderPath; } catch { }
                        alle.Add(name + (pfad == "" ? "" : "  (" + pfad + ")"));
                        // Name des Kalenders, bei Postfach-Kalendern auch der Pfad (\\raupenbuehne@...\Kalender)
                        string text = Vereinfacht(name + " " + pfad);
                        if (suchen.Any(x => Vereinfacht(name).Contains(x)) || adressen.Any(a => text.Contains(a.ToLowerInvariant())))
                            try { ordner.Add((name + " (" + pfad + ")", nf.Folder)); } catch { }
                    }
            }
            else protokoll.Add("Outlook-Fenster nicht offen: Kalenderliste links nicht durchsucht.");
        }
        catch (Exception f) { protokoll.Add("Kalenderliste links nicht lesbar: " + f.Message); }

        if (ordner.Count == 0)
            foreach (var adr in adressen)
            {
                try
                {
                    // 1.595: gemerkte Kennung zuerst (keine Outlook-Sicherheitsfrage), Adresse auflösen
                    // erst 10 Minuten nach dem Windows-Start
                    dynamic? gemerkt = OutlookOrdnerMerker.Gemerkt(ns, "kalender:" + adr);
                    if (gemerkt != null) { ordner.Add(("freigegebener Standardkalender von " + adr, gemerkt)); break; }
                    if (!OutlookOrdnerMerker.AdressenAufloesenOk)
                    {
                        protokoll.Add($"Adresse „{adr}“ wird erst 10 Minuten nach dem Windows-Start gesucht.");
                        continue;
                    }
                    dynamic empfaenger = ns.CreateRecipient(adr);
                    empfaenger.Resolve();
                    if ((bool)empfaenger.Resolved)
                    {
                        dynamic k = ns.GetSharedDefaultFolder(empfaenger, 9);
                        OutlookOrdnerMerker.Merken("kalender:" + adr, k);
                        ordner.Add(("freigegebener Standardkalender von " + adr, k));
                        break;
                    }
                    protokoll.Add($"Outlook kennt die Adresse „{adr}“ nicht.");
                }
                catch (Exception f) { protokoll.Add($"Freigegebener Kalender über {adr} ging nicht: " + f.Message); }
            }
        if (ordner.Count == 0)
        {
            protokoll.Add("Kein passender Kalender gefunden. Kalender links in Outlook:" +
                          (alle.Count == 0 ? " (keine)" : "\n  • " + string.Join("\n  • ", alle.Take(30))));
            throw new InvalidOperationException("Kalender nicht gefunden.");
        }
        var liste = new List<OutlookTermin>();
        foreach (var (name, k) in ordner)
        {
            List<OutlookTermin> neu = TermineAus(k, von, bis);
            int ohneBetreff = neu.Count(t => t.Betreff == "");
            protokoll.Add($"Gelesen: {name}: {neu.Count} Termin(e)" + (ohneBetreff > 0 ? $", davon {ohneBetreff} ohne Betreff (nur frei/gebucht freigegeben?)" : ""));
            // derselbe Kalender kann zweimal gefunden werden: nach ID und Zeit nur einmal
            liste.AddRange(neu.Where(t => !liste.Any(x => x.Id == t.Id && x.Start == t.Start)));
        }
        return liste;
    }

    /// <summary>Für den Namensvergleich: klein, ü→ue usw.</summary>
    private static string Vereinfacht(string text) => text.ToLowerInvariant()
        .Replace("ü", "ue").Replace("ä", "ae").Replace("ö", "oe").Replace("ß", "ss");

    /// <summary>Termine eines Kalenderordners im Zeitraum (mit Serien).</summary>
    private static List<OutlookTermin> TermineAus(dynamic kalender, DateTime von, DateTime bis)
    {
        dynamic eintraege = kalender.Items;
        eintraege.IncludeRecurrences = true;   // Serien in einzelne Termine auflösen (dafür vorher sortieren)
        eintraege.Sort("[Start]");
        // Filter in der Schreibweise des Rechners (deutsch: "30.11.2026 00:00")
        string filter = $"[Start] < '{bis.ToString("g")}' AND [End] > '{von.ToString("g")}'";
        dynamic gefunden = eintraege.Restrict(filter);
        var liste = new List<OutlookTermin>();
        dynamic t = gefunden.GetFirst();
        while (t != null && liste.Count < 500)
        {
            dynamic termin = t!;   // nach der Prüfung auf null sicher vorhanden
            try
            {
                int status = 0;
                try { status = (int)termin.MeetingStatus; } catch { }
                // 1.304: Termine, die der Planer selbst in den Kalender geschrieben hat (Kategorie
                // "Wochenplaner"), nicht noch einmal als Outlook-Termin zeigen
                string kategorien = "";
                try { kategorien = (string?)termin.Categories ?? ""; } catch { }
                bool vomPlaner = kategorien.Split(new[] { ',', ';' }).Any(k => k.Trim().Equals(OutlookKalender.Kategorie, StringComparison.OrdinalIgnoreCase));
                if (status is not (5 or 7) && !vomPlaner)   // abgesagte Besprechungen weglassen
                {
                    string id = "";
                    try { id = (string)termin.EntryID ?? ""; } catch { }
                    liste.Add(new OutlookTermin((DateTime)termin.Start, (DateTime)termin.End, (bool)termin.AllDayEvent,
                                                ((string?)termin.Subject ?? "").Trim(), ((string?)termin.Location ?? "").Trim(), id));
                }
            }
            catch { /* einzelner kaputter Termin: überspringen */ }
            ComFreigeben(termin);   // 1.765: sofort zurückgeben, sonst gehen Outlook die Ressourcen aus
            t = gefunden.GetNext();
        }
        ComFreigeben(gefunden); ComFreigeben(eintraege);
        return liste;
    }
}
