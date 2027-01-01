// =====================================================================
//  HauptFenster.OutlookKalender.cs – Planer-Termine in die Outlook-
//  Kalender der Mitarbeiter schreiben (1.303)
// =====================================================================
//  Wunsch 04.12.2026: Wer will, bekommt seine Planer-Termine in seinen
//  Outlook-Kalender. Das entscheidet jeder SELBST (Rechtsklick ›
//  "Meine Termine in meinen Outlook-Kalender"), nicht der Admin.
//  Ablauf alle 3 Minuten im Hintergrund (ein Rechner je Kalender, Ticket
//  in der Datenbank, siehe PlanerDatenbank.OutlookKalender.cs):
//   * Der eigene Planer schreibt in den EIGENEN Kalender (keine Rechte
//     nötig).
//   * Planer von Leuten mit Planrecht (Steuerer) schreiben auch in die
//     Kalender der anderen, die es eingeschaltet haben, über den
//     freigegebenen Kalender (der Mitarbeiter muss den Steuerern in
//     Outlook "Bearbeiten" geben). So stimmt der Kalender auch, wenn der
//     Rechner des Mitarbeiters aus ist. Geht das nicht, bleibt es still
//     (steht nur im Fehlerprotokoll).
//   * Was gilt und was zu tun ist, rechnet Plan/OutlookKalender.cs aus.
//  VBA-Vergleich: Application.OnTime alle 3 Minuten, darin
//  CreateObject("Outlook.Application") und Items.Add / Item.Save.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Ein Abgleich je Programm (nicht je Fenster).</summary>
    private static bool _kalenderLaeuft;
    private static DispatcherTimer? _kalenderUhr;
    private static string _kalenderStand = "";
    /// <summary>Gemerkt fürs Rechtsklickmenü: habe ich es eingeschaltet? (null = noch nicht gelesen)</summary>
    private bool? _meinKalenderAn;
    /// <summary>1.608/1.609: Erinnerung in meinen Outlook-Terminen, Minuten vorher (null = ohne, Standard).</summary>
    private int? _meineErinnerung;

    private static readonly TimeSpan KalenderTakt = TimeSpan.FromMinutes(3);
    private static readonly TimeSpan KalenderFrist = TimeSpan.FromMinutes(10);

    /// <summary>Beim Laden des Fensters: Uhr für den Abgleich starten (einmal je Programm).</summary>
    private void OutlookKalenderStarten()
    {
        if (_kalenderUhr != null || Uebungsmodus.Aktiv || Testmodus.Aktiv) return;   // 1.475: Übung schreibt nichts nach Outlook
        _kalenderUhr = new DispatcherTimer(DispatcherPriority.Background, Dispatcher) { Interval = KalenderTakt };
        _kalenderUhr.Tick += (_, _) => KalenderFensterSuchen()?.OutlookKalenderAbgleichen();
        _kalenderUhr.Start();
        // erster Abgleich kurz nach dem Start (nicht mitten ins Starten hinein)
        var erst = new DispatcherTimer(DispatcherPriority.Background, Dispatcher) { Interval = TimeSpan.FromSeconds(45) };
        erst.Tick += (_, _) => { erst.Stop(); KalenderFensterSuchen()?.OutlookKalenderAbgleichen(); };
        erst.Start();
    }

    /// <summary>Irgendein offenes Planer-Fenster mit Datenbank (das erste reicht).</summary>
    private static HauptFenster? KalenderFensterSuchen() =>
        Application.Current?.Windows.OfType<HauptFenster>().FirstOrDefault(f => f._db != null && f.IsLoaded);

    private async void OutlookKalenderAbgleichen()
    {
        if (_kalenderLaeuft || _db == null || _db.NurLesen || Verbindungslage.Weg) return;
        _kalenderLaeuft = true;
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        try
        {
            // 1.596/1.801: Outlook erst 3 Minuten nach dem Windows-Start und nach dem Aufwachen selbst starten; nächster Takt
            if (!OutlookOrdnerMerker.OutlookDarfStarten()) { _kalenderStand = $"{DateTime.Now:HH:mm}: Outlook kurz nach dem Start oder Aufwachen noch nicht angefragt, später wieder."; return; }
            var db = _db;
            int? ich = _benutzer?.Id;
            bool darfAndere = !Plan.IsReadOnly;
            string wer = $"{Environment.MachineName}|{Environment.UserName}";

            // 1) Datenbank (im Hintergrund): wer will, welche Tickets bekomme ich, was soll drinstehen?
            var arbeit = await Task.Run(() =>
            {
                var personen = db.OutlookKalenderPersonen();
                _meinKalenderAnStatisch = ich is int i0 && personen.Any(p => p.Id == i0);
                _meineErinnerungStatisch = personen.FirstOrDefault(p => p.Id == ich).Erinnerung;
                var meine = personen.Where(p => p.Id == ich || (darfAndere && !string.IsNullOrWhiteSpace(p.Mail))).ToList();
                if (meine.Count == 0) return new List<(int Id, string? Mail, bool Eigener, List<KalenderSoll> Soll)>();
                var heute = DateOnly.FromDateTime(DateTime.Today);
                var bis = heute.AddDays(db.OutlookKalenderTage() - 1);
                // Zeilen ohne Urlaubsrecht laden: Urlaub/Krank stehen dann als "Abwesend" drin
                var zeilen = new List<PlanZeile>();
                for (var m = Datumshilfe.Montag(heute); m <= bis; m = m.AddDays(7))
                    zeilen.AddRange(Wochenplan.Laden(db, m, null, new UrlaubSicht(null, false), null).Zeilen);
                var liste = new List<(int, string?, bool, List<KalenderSoll>)>();
                foreach (var p in meine)
                {
                    // Steht die Person in diesem Plan gar nicht (andere Abteilung)? Dann ihren Kalender nicht anfassen
                    if (!zeilen.Any(z => z.MitarbeiterId == p.Id && z.Art == Zeilenart.Person && !z.NameFremd)) continue;
                    // Fremder Kalender ging vor Kurzem nicht (z. B. keine Rechte): eine Weile in Ruhe lassen
                    lock (KalenderFehler) if (KalenderFehler.TryGetValue(p.Id, out var bis2) && bis2 > DateTime.Now) continue;
                    if (!db.OutlookKalenderTicket(p.Id, wer, KalenderFrist, vorrang: p.Id == ich)) continue;   // macht gerade ein anderer Rechner
                    liste.Add((p.Id, p.Mail, p.Id == ich, OutlookKalender.SollAus(zeilen, p.Id, heute, bis, p.Erinnerung)));
                }
                return liste;
            });
            _meinKalenderAn = _meinKalenderAnStatisch;
            _meineErinnerung = _meineErinnerungStatisch;
            if (arbeit.Count == 0) return;

            // 2) Outlook (eigener STA-Thread wie in VBA)
            var ergebnis = await ImStaThread(() =>
            {
                var meldungen = new List<string>();
                dynamic? app = null, ns = null;
                foreach (var (id, mail, eigener, soll) in arbeit)
                {
                    try
                    {
                        if (app == null)
                        {
                            var typ = Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException("Outlook ist nicht installiert.");
                            app = Activator.CreateInstance(typ)!;
                            ns = app.GetNamespace("MAPI");
                        }
                        dynamic? ordner = eigener ? ns!.GetDefaultFolder(9) : FreigegebenerKalender(ns!, mail!);
                        if (ordner == null) continue;   // 1.595: kurz nach dem Windows-Start, später nachholen
                        (int neu, int geaendert, int weg) = ((int, int, int))KalenderAbgleichen(ordner, soll);
                        if (neu + geaendert + weg > 0) meldungen.Add($"Nr. {id}: {neu} neu, {geaendert} geändert, {weg} gelöscht");
                    }
                    catch (Exception f)
                    {
                        meldungen.Add($"Nr. {id}: {InnersteMeldung(f)}");
                        if (!eigener) lock (KalenderFehler) KalenderFehler[id] = DateTime.Now.AddMinutes(30);
                        Fehlerprotokoll.Schreiben("Outlook-Kalender Nr. " + id, f);
                    }
                }
                return meldungen;
            });
            _kalenderStand = $"{DateTime.Now:HH:mm}: {arbeit.Count} Kalender abgeglichen ({uhr.ElapsedMilliseconds} ms)"
                             + (ergebnis.Count > 0 ? "\n" + string.Join("\n", ergebnis) : ", nichts zu ändern.");
        }
        catch (Exception f)
        {
            _kalenderStand = $"{DateTime.Now:HH:mm}: Abgleich ging nicht: {InnersteMeldung(f)}";
            Verbindungslage.Melden(f);   // 1.607: Netz weg -> Planer still auf "nur lesen", nächster Abgleich später
            Fehlerprotokoll.Schreiben("Outlook-Kalender", f);
        }
        finally { _kalenderLaeuft = false; }
    }

    private static bool _meinKalenderAnStatisch;
    private static int? _meineErinnerungStatisch;

    /// <summary>Fremde Kalender, die zuletzt nicht gingen: bis wann nicht mehr versuchen (keine Fehlerflut alle 3 Minuten).</summary>
    private static readonly Dictionary<int, DateTime> KalenderFehler = new();

    /// <summary>Freigegebener Standardkalender eines Postfachs (VBA: GetSharedDefaultFolder(CreateRecipient(adresse), 9)).
    /// 1.595: erst über die gemerkte Kennung (fragt nie), Adresse auflösen erst 10 Minuten nach dem
    /// Windows-Start (sonst kommt die Outlook-Sicherheitsfrage), dann Kennung merken.
    /// null = jetzt noch nicht, beim nächsten Takt wieder.</summary>
    private static dynamic? FreigegebenerKalender(dynamic ns, string adresse)
    {
        string schluessel = "kalender:" + adresse;
        dynamic? gemerkt = OutlookOrdnerMerker.Gemerkt(ns, schluessel);
        if (gemerkt != null) return gemerkt;
        if (!OutlookOrdnerMerker.AdressenAufloesenOk) return null;
        dynamic empfaenger = ns.CreateRecipient(adresse);
        empfaenger.Resolve();
        if (!(bool)empfaenger.Resolved) throw new InvalidOperationException($"Outlook kennt die Adresse „{adresse}“ nicht.");
        dynamic ordner = ns.GetSharedDefaultFolder(empfaenger, 9);
        OutlookOrdnerMerker.Merken(schluessel, ordner);
        return ordner;
    }

    /// <summary>Planer-Termine (Kategorie Wochenplaner) ab heute aus einem Kalender lesen.</summary>
    private static List<(KalenderIst Ist, dynamic Termin)> KalenderLesen(dynamic ordner)
    {
        var liste = new List<(KalenderIst, dynamic)>();
        dynamic eintraege = ordner.Items;
        string ab = DateTime.Today.ToString("g");
        // 1.761 (fehler.log eines Kollegen, 28.12.2026): bei manchen freigegebenen Kalendern meldet Outlook beim Filter
        // „Die End-Eigenschaft ist unbekannt“. Dann nur nach der Kategorie filtern und das Ende hier selbst prüfen.
        // VBA-Vergleich: On Error Resume Next um Items.Restrict, danach einfacherer Filter + If im Schleifenrumpf.
        bool endeSelbst = false;
        dynamic gefunden;
        try { gefunden = eintraege.Restrict($"[Categories] = '{OutlookKalender.Kategorie}' AND [End] > '{ab}'"); }
        catch (System.Runtime.InteropServices.COMException)
        {
            gefunden = eintraege.Restrict($"[Categories] = '{OutlookKalender.Kategorie}'");
            endeSelbst = true;
        }
        dynamic? t = gefunden.GetFirst();
        for (; t != null; t = gefunden.GetNext())
        {
            try
            {
                if (endeSelbst && (DateTime)t.End <= DateTime.Today) { ComFreigeben(t); continue; }
                int? id = int.TryParse(Eigenschaft(t, "WochenplanerId"), out int n) ? n : null;
                liste.Add((new KalenderIst((string)t.EntryID, id, Eigenschaft(t, "WochenplanerStand"), (DateTime)t.Start, (DateTime)t.End,
                                           (bool)t.AllDayEvent, ((string?)t.Subject ?? "").Trim(), ((string?)t.Location ?? "").Trim()), t));
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); ComFreigeben(t); }
            if (liste.Count > 2000) break;
        }
        ComFreigeben(gefunden); ComFreigeben(eintraege);
        return liste;
    }

    private static string? Eigenschaft(dynamic termin, string name)
    {
        dynamic felder = termin.UserProperties;
        dynamic? e = felder.Find(name);
        try { return e == null ? null : Convert.ToString(e.Value); }
        finally { ComFreigeben(e); ComFreigeben(felder); }
    }

    /// <summary>
    /// 1.765 (Anwender 28.12.2026: Outlook meldete „Outlook hat alle freigegebenen Ressourcen verbraucht“):
    /// Jedes Outlook-Objekt, das der Planer anfasst (Termin, Feld, Liste), bleibt offen, bis .NET irgendwann
    /// aufräumt. Bei Exchange darf ein Programm aber nur eine begrenzte Zahl (etwa 250) gleichzeitig offen
    /// haben. Darum jedes Objekt gleich nach Gebrauch zurückgeben.
    /// VBA-Vergleich: Set t = Nothing in jeder Schleifenrunde – in VBA passiert das beim Verlassen von selbst,
    /// in C# muss man es mit Marshal.ReleaseComObject ausdrücklich tun.
    /// </summary>
    internal static void ComFreigeben(object? o)
    {
        try { if (o != null && System.Runtime.InteropServices.Marshal.IsComObject(o)) System.Runtime.InteropServices.Marshal.ReleaseComObject(o); }
        catch (Exception) { /* schon freigegeben */ }
    }

    /// <summary>Ein Kalender: lesen, vergleichen, neu/ändern/löschen. Ergebnis: Anzahl je Art.</summary>
    private static (int Neu, int Geaendert, int Weg) KalenderAbgleichen(dynamic ordner, List<KalenderSoll> soll)
    {
        List<(KalenderIst Ist, dynamic Termin)> gelesen = KalenderLesen(ordner);
        var termine = new Dictionary<string, dynamic>();
        foreach (var (ist, t) in gelesen) termine[ist.EntryId] = t;
        int neu = 0, geaendert = 0, weg = 0;
        try
        {
            var schritte = OutlookKalender.Abgleichen(soll, gelesen.Select(g => g.Ist).ToList());
            foreach (var s in schritte)
            {
                switch (s.Art)
                {
                    case KalenderArt.Neu:
                        dynamic liste = ordner.Items;
                        dynamic neuer = liste.Add(1);   // 1 = olAppointmentItem
                        try { TerminFuellen(neuer, s.Soll!); }
                        finally { ComFreigeben(neuer); ComFreigeben(liste); }
                        neu++;
                        break;
                    case KalenderArt.Aendern:
                        TerminFuellen(termine[s.EntryId!], s.Soll!);
                        geaendert++;
                        break;
                    case KalenderArt.Loeschen:
                        termine[s.EntryId!].Delete();
                        weg++;
                        break;
                }
            }
        }
        finally
        {
            // 1.765: alle gelesenen Termine zurückgeben (siehe ComFreigeben)
            foreach (var (_, t) in gelesen) ComFreigeben(t);
        }
        return (neu, geaendert, weg);
    }

    /// <summary>Felder setzen und speichern. Abwesend = "Abwesend" (olOutOfOffice), sonst "Gebucht".</summary>
    private static void TerminFuellen(dynamic t, KalenderSoll s)
    {
        t.Subject = s.Betreff;
        t.Location = s.Ort;
        t.Body = s.Text;
        if (s.Ganztag)
        {
            t.AllDayEvent = true;
            t.Start = s.Start;
            t.End = s.Ende;
        }
        else
        {
            t.AllDayEvent = false;
            t.Start = s.Start;
            t.End = s.Ende;
        }
        t.BusyStatus = s.Abwesend ? 3 : 2;   // 3 = abwesend, 2 = gebucht
        // 1.608/1.609: Erinnerung nur, wenn die Person "mit Erinnerung" gewählt hat (Standard ohne),
        // dann so viele Minuten vorher, wie sie gewählt hat (Standard 18 Stunden), für alle Termine gleich.
        t.ReminderSet = s.Erinnerung != null;
        if (s.Erinnerung is int min) t.ReminderMinutesBeforeStart = min;
        t.Categories = OutlookKalender.Kategorie;
        EigenschaftSetzen(t, "WochenplanerId", s.EinsatzId.ToString());
        EigenschaftSetzen(t, "WochenplanerStand", s.Stand);
        t.Save();
    }

    private static void EigenschaftSetzen(dynamic t, string name, string wert)
    {
        dynamic? e = t.UserProperties.Find(name);
        e ??= t.UserProperties.Add(name, 1, false);   // 1 = olText, nicht als Spalte im Ordner
        e.Value = wert;
    }

    // =================================================================
    //  Rechtsklick › "Meine Termine in meinen Outlook-Kalender"
    // =================================================================

    private void Menue_OutlookKalender(object sender, RoutedEventArgs e)
    {
        if (_db == null || _benutzer is not { } ich) return;
        bool an = MenueOutlookKalender.IsChecked;
        int? erinnerung = null;
        if (an)
        {
            // 1.610 (Wunsch 18.12.2026): Erinnerung gleich im Einschalt-Fenster wählen, danach ist das Menü zu
            var wahl = ErinnerungFenster(
                "Der Planer schreibt deine Termine ab heute (die nächsten Wochen) in deinen Outlook-Kalender, " +
                "mit der Kategorie „Wochenplaner“. Urlaub und Krank stehen dort nur als „Abwesend“.\n\n" +
                "Der Plan gewinnt: Wird so ein Termin in Outlook verschoben oder geändert, stellt der Planer ihn " +
                "beim nächsten Abgleich (alle paar Minuten) wieder her.\n\n" +
                "Dein eigener Planer trägt ein, solange er läuft. Damit es auch klappt, wenn dein Rechner aus ist, " +
                "gib den Steuerern in Outlook das Recht „Bearbeiten“ auf deinen Kalender.",
                _meineErinnerung, mitVorgewaehlt: _meineErinnerung != null, knopf: "Einschalten");
            if (!wahl.Ok)
            {
                MenueOutlookKalender.IsChecked = false;
                return;
            }
            erinnerung = wahl.Minuten;
        }
        try
        {
            _db.OutlookKalenderSetzen(ich.Id, an, erinnerung);
            _meinKalenderAn = _meinKalenderAnStatisch = an;
            _meineErinnerung = _meineErinnerungStatisch = erinnerung;
        }
        catch (Exception f)
        {
            MenueOutlookKalender.IsChecked = !an;
            Meldung.Show(this, "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Outlook-Kalender", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        if (an)
        {
            Statuszeile.Text = "Outlook-Kalender: wird gleich gefüllt (läuft im Hintergrund).";
            OutlookKalenderAbgleichen();
        }
        else OutlookKalenderLeeren();
    }

    /// <summary>Ausgeschaltet: die künftigen Planer-Termine aus dem eigenen Kalender nehmen (die vergangenen bleiben).</summary>
    private async void OutlookKalenderLeeren()
    {
        try
        {
            int weg = await ImStaThread(() =>
            {
                var typ = Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException("Outlook ist nicht installiert.");
                dynamic app = Activator.CreateInstance(typ)!;
                dynamic ordner = app.GetNamespace("MAPI").GetDefaultFolder(9);
                int n = 0;
                List<(KalenderIst Ist, dynamic Termin)> gelesen = KalenderLesen(ordner);
                foreach (var g in gelesen) { g.Termin.Delete(); n++; }
                return n;
            });
            Statuszeile.Text = $"Outlook-Kalender: aus. {weg} künftige Planer-Termine aus deinem Kalender genommen.";
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Outlook-Kalender leeren", f);
            Statuszeile.Text = "Outlook-Kalender: aus. Die Termine konnten nicht entfernt werden: " + InnersteMeldung(f);
        }
    }

    /// <summary>
    /// 1.608/1.609: Rechtsklick › Outlook-Einstellungen › "ohne Erinnerung" / "mit Erinnerung …".
    /// "mit" öffnet ein kleines Fenster: Bestätigung + Auswahlliste wie in Outlook (Standard 18 Stunden).
    /// </summary>
    private void Menue_OutlookErinnerung(object sender, RoutedEventArgs e)
    {
        bool mit = sender == MenueOutlookMitErinnerung;
        int? neu = null;
        if (mit)
        {
            var wahl = ErinnerungFenster(null, _meineErinnerung, mitVorgewaehlt: true, knopf: "Übernehmen");   // 1.723 (Punkt 11)
            if (!wahl.Ok) { ErinnerungHakenSetzen(); return; }   // abgebrochen: alles bleibt
            neu = wahl.Minuten;
        }
        ErinnerungHakenSetzen(neu);
        if (_db == null || _benutzer is not { } ich || _meinKalenderAn != true || neu == _meineErinnerung) return;
        try
        {
            _db.OutlookKalenderSetzen(ich.Id, true, neu);
            _meineErinnerung = _meineErinnerungStatisch = neu;
        }
        catch (Exception f)
        {
            ErinnerungHakenSetzen();
            Meldung.Show(this, "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Outlook-Kalender", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        Statuszeile.Text = neu is int min
            ? $"Outlook-Kalender: deine Planer-Termine bekommen eine Erinnerung {OutlookKalender.ErinnerungText(min)} vorher (beim nächsten Abgleich)."
            : "Outlook-Kalender: deine Planer-Termine ohne Erinnerung (beim nächsten Abgleich).";
        OutlookKalenderAbgleichen();
    }

    /// <summary>Haken bei "ohne"/"mit" wie Optionsfelder setzen; Text von "mit" nennt die Zeit.</summary>
    private void ErinnerungHakenSetzen(int? erinnerung = -1)
    {
        int? wert = erinnerung == -1 ? _meineErinnerung : erinnerung;
        MenueOutlookOhneErinnerung.IsChecked = wert == null;
        MenueOutlookMitErinnerung.IsChecked = wert != null;
        MenueOutlookMitErinnerung.Header = wert is int min
            ? $"      mit Erinnerung ({OutlookKalender.ErinnerungText(min)} vorher) …"
            : "      mit Erinnerung …";
    }

    /// <summary>
    /// 1.609/1.610: Fenster für die Outlook-Erinnerung. Oben (beim Einschalten) die Erklärung,
    /// darunter "ohne Erinnerung" / "mit Erinnerung" und die Auswahlliste wie in Outlook (Standard 18 Stunden).
    /// Wählt man "mit", erscheint "Deine Termine werden mit Erinnerung eingetragen."
    /// Ergebnis: Ok = false bei Abbrechen, Minuten = null bei "ohne".
    /// VBA-Vergleich: kleine UserForm mit zwei OptionButtons, ComboBox und OK/Abbrechen.
    /// </summary>
    private (bool Ok, int? Minuten) ErinnerungFenster(string? einleitung, int? vorher, bool mitVorgewaehlt, string knopf)
    {
        (bool, int?) ergebnis = (false, null);
        var fenster = new Window
        {
            Title = "Outlook-Kalender", Owner = this, SizeToContent = SizeToContent.WidthAndHeight,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");

        var ohne = new RadioButton { Content = "ohne Erinnerung", GroupName = "erinnerung", FontSize = 13, Foreground = schrift,
                                     Margin = new Thickness(0, 0, 0, 6), IsChecked = !mitVorgewaehlt };
        var mit = new RadioButton { Content = "mit Erinnerung", GroupName = "erinnerung", FontSize = 13, Foreground = schrift,
                                    VerticalAlignment = VerticalAlignment.Center, IsChecked = mitVorgewaehlt };
        var liste = new ComboBox { Width = 140, FontSize = 13, Margin = new Thickness(10, 0, 0, 0) };
        foreach (var (_, text) in OutlookKalender.ErinnerungsListe) liste.Items.Add(text);
        var alle = OutlookKalender.ErinnerungsListe.ToList();
        int index = alle.FindIndex(x => x.Minuten == (vorher ?? OutlookKalender.ErinnerungStandard));
        liste.SelectedIndex = index >= 0 ? index : alle.FindIndex(x => x.Minuten == OutlookKalender.ErinnerungStandard);
        var vorJedem = new TextBlock { Text = "vor jedem Termin", FontSize = 13, Foreground = schrift,
                                       Margin = new Thickness(10, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center };
        var hinweis = new TextBlock { Text = "Deine Termine werden mit Erinnerung eingetragen.", FontSize = 13,
                                      FontWeight = FontWeights.SemiBold, Foreground = schrift, Margin = new Thickness(0, 10, 0, 0) };
        void Anpassen()
        {
            bool m = mit.IsChecked == true;
            // 1.611: Liste bleibt anklickbar (nur blasser), ein Klick darauf wählt "mit Erinnerung"
            liste.Opacity = vorJedem.Opacity = m ? 1 : 0.5;
            hinweis.Visibility = m ? Visibility.Visible : Visibility.Hidden;   // Hidden: Fenster springt nicht
        }
        ohne.Checked += (_, _) => Anpassen();
        mit.Checked += (_, _) => Anpassen();
        liste.DropDownOpened += (_, _) => mit.IsChecked = true;
        liste.SelectionChanged += (_, _) => { if (liste.IsLoaded) mit.IsChecked = true; };   // auch per Tastatur/Mausrad
        Anpassen();

        var mitZeile = new StackPanel { Orientation = Orientation.Horizontal };
        mitZeile.Children.Add(mit);
        mitZeile.Children.Add(liste);
        mitZeile.Children.Add(vorJedem);

        var ok = new Button { Content = knopf, IsDefault = true, MinWidth = 90, Padding = new Thickness(14, 5, 14, 5),
                              Style = (Style)Application.Current.FindResource("DunklerKnopf") };
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, MinWidth = 90, Padding = new Thickness(14, 5, 14, 5),
                                     Margin = new Thickness(8, 0, 0, 0), Style = (Style)Application.Current.FindResource("DunklerKnopf") };
        ok.Click += (_, _) =>
        {
            int? minuten = mit.IsChecked == true && liste.SelectedIndex >= 0 ? alle[liste.SelectedIndex].Minuten : null;
            ergebnis = (true, minuten);
            fenster.Close();
        };
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 18, 0, 0) };
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);

        var inhalt = new StackPanel { Margin = new Thickness(18), MaxWidth = 560 };
        if (einleitung != null)
            inhalt.Children.Add(new TextBlock { Text = einleitung, FontSize = 13, Foreground = schrift, TextWrapping = TextWrapping.Wrap,
                                                Margin = new Thickness(0, 0, 0, 14) });
        inhalt.Children.Add(new TextBlock { Text = "Erinnerung in Outlook:", FontSize = 13, FontWeight = FontWeights.SemiBold,
                                            Foreground = schrift, Margin = new Thickness(0, 0, 0, 8) });
        inhalt.Children.Add(ohne);
        inhalt.Children.Add(mitZeile);
        inhalt.Children.Add(hinweis);
        inhalt.Children.Add(knoepfe);
        fenster.Content = inhalt;
        fenster.Loaded += (_, _) => ok.Focus();
        fenster.ShowDialog();
        return ergebnis;
    }

    /// <summary>Für das Rechtsklickmenü: Haken richtig setzen, Stand des letzten Abgleichs als Tipp.</summary>
    private void OutlookKalenderMenueVorbereiten()
    {
        MenueOutlookKalender.IsEnabled = _db != null && _benutzer != null && !_db.NurLesen;
        if (_meinKalenderAn == null && _db != null && _benutzer is { } ich)
        {
            try
            {
                int stufe = _db.OutlookKalenderStufe(ich.Id);
                _meinKalenderAn = stufe >= 1;
                _meineErinnerung = OutlookKalender.ErinnerungAusStufe(stufe);
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        MenueOutlookKalender.IsChecked = _meinKalenderAn == true;
        // 1.608: "ohne/mit Erinnerung" nur zeigen, wenn der Abgleich an ist
        var sicht = _meinKalenderAn == true ? Visibility.Visible : Visibility.Collapsed;
        MenueOutlookOhneErinnerung.Visibility = MenueOutlookMitErinnerung.Visibility = sicht;
        ErinnerungHakenSetzen();
        MenueOutlookOhneErinnerung.IsEnabled = MenueOutlookMitErinnerung.IsEnabled = MenueOutlookKalender.IsEnabled;
        MenueOutlookKalender.ToolTip = "Deine Planer-Termine erscheinen in deinem Outlook-Kalender (das entscheidest du selbst)."
                                       + (_kalenderStand == "" ? "" : "\n\nLetzter Abgleich auf diesem Rechner:\n" + _kalenderStand);
    }
}
