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

    private static readonly TimeSpan KalenderTakt = TimeSpan.FromMinutes(3);
    private static readonly TimeSpan KalenderFrist = TimeSpan.FromMinutes(10);

    /// <summary>Beim Laden des Fensters: Uhr für den Abgleich starten (einmal je Programm).</summary>
    private void OutlookKalenderStarten()
    {
        if (_kalenderUhr != null || Uebungsmodus.Aktiv) return;   // 1.475: Übung schreibt nichts nach Outlook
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
            var db = _db;
            int? ich = _benutzer?.Id;
            bool darfAndere = !Plan.IsReadOnly;
            string wer = $"{Environment.MachineName}|{Environment.UserName}";

            // 1) Datenbank (im Hintergrund): wer will, welche Tickets bekomme ich, was soll drinstehen?
            var arbeit = await Task.Run(() =>
            {
                var personen = db.OutlookKalenderPersonen();
                _meinKalenderAnStatisch = ich is int i0 && personen.Any(p => p.Id == i0);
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
                    liste.Add((p.Id, p.Mail, p.Id == ich, OutlookKalender.SollAus(zeilen, p.Id, heute, bis)));
                }
                return liste;
            });
            _meinKalenderAn = _meinKalenderAnStatisch;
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
                        dynamic ordner = eigener ? ns!.GetDefaultFolder(9) : FreigegebenerKalender(ns!, mail!);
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
            Fehlerprotokoll.Schreiben("Outlook-Kalender", f);
        }
        finally { _kalenderLaeuft = false; }
    }

    private static bool _meinKalenderAnStatisch;

    /// <summary>Fremde Kalender, die zuletzt nicht gingen: bis wann nicht mehr versuchen (keine Fehlerflut alle 3 Minuten).</summary>
    private static readonly Dictionary<int, DateTime> KalenderFehler = new();

    /// <summary>Freigegebener Standardkalender eines Postfachs (VBA: GetSharedDefaultFolder(CreateRecipient(adresse), 9)).</summary>
    private static dynamic FreigegebenerKalender(dynamic ns, string adresse)
    {
        dynamic empfaenger = ns.CreateRecipient(adresse);
        empfaenger.Resolve();
        if (!(bool)empfaenger.Resolved) throw new InvalidOperationException($"Outlook kennt die Adresse „{adresse}“ nicht.");
        return ns.GetSharedDefaultFolder(empfaenger, 9);
    }

    /// <summary>Planer-Termine (Kategorie Wochenplaner) ab heute aus einem Kalender lesen.</summary>
    private static List<(KalenderIst Ist, dynamic Termin)> KalenderLesen(dynamic ordner)
    {
        var liste = new List<(KalenderIst, dynamic)>();
        dynamic eintraege = ordner.Items;
        string ab = DateTime.Today.ToString("g");
        dynamic gefunden = eintraege.Restrict($"[Categories] = '{OutlookKalender.Kategorie}' AND [End] > '{ab}'");
        dynamic? t = gefunden.GetFirst();
        for (; t != null; t = gefunden.GetNext())
        {
            try
            {
                int? id = int.TryParse(Eigenschaft(t, "WochenplanerId"), out int n) ? n : null;
                liste.Add((new KalenderIst((string)t.EntryID, id, Eigenschaft(t, "WochenplanerStand"), (DateTime)t.Start, (DateTime)t.End,
                                           (bool)t.AllDayEvent, ((string?)t.Subject ?? "").Trim(), ((string?)t.Location ?? "").Trim()), t));
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
            if (liste.Count > 2000) break;
        }
        return liste;
    }

    private static string? Eigenschaft(dynamic termin, string name)
    {
        dynamic? e = termin.UserProperties.Find(name);
        return e == null ? null : Convert.ToString(e.Value);
    }

    /// <summary>Ein Kalender: lesen, vergleichen, neu/ändern/löschen. Ergebnis: Anzahl je Art.</summary>
    private static (int Neu, int Geaendert, int Weg) KalenderAbgleichen(dynamic ordner, List<KalenderSoll> soll)
    {
        List<(KalenderIst Ist, dynamic Termin)> gelesen = KalenderLesen(ordner);
        var termine = new Dictionary<string, dynamic>();
        foreach (var (ist, t) in gelesen) termine[ist.EntryId] = t;
        var schritte = OutlookKalender.Abgleichen(soll, gelesen.Select(g => g.Ist).ToList());
        int neu = 0, geaendert = 0, weg = 0;
        foreach (var s in schritte)
        {
            switch (s.Art)
            {
                case KalenderArt.Neu:
                    TerminFuellen(ordner.Items.Add(1), s.Soll!);   // 1 = olAppointmentItem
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
        return (neu, geaendert, weg);
    }

    /// <summary>Felder setzen und speichern. Abwesend = "Abwesend" (olOutOfOffice), sonst "Gebucht"; keine Erinnerung.</summary>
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
        t.ReminderSet = false;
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
        if (an && Meldung.Show(this,
                "Der Planer schreibt deine Termine ab heute (die nächsten Wochen) in deinen Outlook-Kalender, " +
                "mit der Kategorie „Wochenplaner“. Urlaub und Krank stehen dort nur als „Abwesend“.\n\n" +
                "Der Plan gewinnt: Wird so ein Termin in Outlook verschoben oder geändert, stellt der Planer ihn " +
                "beim nächsten Abgleich (alle paar Minuten) wieder her.\n\n" +
                "Dein eigener Planer trägt ein, solange er läuft. Damit es auch klappt, wenn dein Rechner aus ist, " +
                "gib den Steuerern in Outlook das Recht „Bearbeiten“ auf deinen Kalender.\n\nEinschalten?",
                "Outlook-Kalender", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK)
        {
            MenueOutlookKalender.IsChecked = false;
            return;
        }
        try
        {
            _db.OutlookKalenderSetzen(ich.Id, an);
            _meinKalenderAn = _meinKalenderAnStatisch = an;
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

    /// <summary>Für das Rechtsklickmenü: Haken richtig setzen, Stand des letzten Abgleichs als Tipp.</summary>
    private void OutlookKalenderMenueVorbereiten()
    {
        MenueOutlookKalender.IsEnabled = _db != null && _benutzer != null && !_db.NurLesen;
        if (_meinKalenderAn == null && _db != null && _benutzer is { } ich)
        {
            try { _meinKalenderAn = _db.OutlookKalenderAn(ich.Id); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }
        MenueOutlookKalender.IsChecked = _meinKalenderAn == true;
        MenueOutlookKalender.ToolTip = "Deine Planer-Termine erscheinen in deinem Outlook-Kalender (das entscheidest du selbst)."
                                       + (_kalenderStand == "" ? "" : "\n\nLetzter Abgleich auf diesem Rechner:\n" + _kalenderStand);
    }
}
