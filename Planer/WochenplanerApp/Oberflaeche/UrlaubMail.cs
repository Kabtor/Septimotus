// =====================================================================
//  UrlaubMail.cs – Mail an den Antragsteller, wenn über Urlaub entschieden ist
// =====================================================================
//  Wunsch (28.11.2026):
//   * Wird ein Urlaubsantrag genehmigt oder abgelehnt, bekommt der
//     Antragsteller eine Mail, was passiert ist.
//   * Hat jemand mehrere Anträge offen, geht die Mail erst raus, wenn über
//     ALLE entschieden ist (eine Mail statt fünf) – spätestens aber, wenn
//     der Abwesenheitsplaner bzw. das Programm geschlossen wird.
//   * Zum Testen (Strg + X, Fenster "Benutzer wechseln") einstellbar:
//       aus        = keine Mail
//       echt       = an die Adresse aus den Grunddaten (Mitarbeiter › E-Mail)
//       anzeigen   = nichts verschicken, nur den Text zeigen
//       test       = alles an die Testadresse (Betreff mit [TEST] und echtem Empfänger)
//
//  Verschickt wird über Outlook auf diesem Rechner (wie in VBA mit
//  CreateObject("Outlook.Application")). Dafür braucht es kein Paket und
//  kein Kennwort: die Mail geht vom eigenen Postfach aus.
//  Klappt das nicht (kein Outlook, Fehler), zeigt das Programm den Text an,
//  dann kann man ihn kopieren und selbst schicken.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public static class UrlaubMail
{
    public const string Aus = "aus", Echt = "echt", Anzeigen = "anzeigen", Test = "test";

    /// <summary>Wohin die Mails gehen (Strg + X, gemerkt in planer.ansicht.json).</summary>
    public static string Modus { get; set; } = Test;

    /// <summary>Testadresse (Modus "test").</summary>
    public static string TestAdresse { get; set; } = "";

    /// <summary>Eine Entscheidung, die noch auf ihre Mail wartet.</summary>
    private sealed record Wartend(int AntragId, int MitarbeiterId, string Name, bool Genehmigt,
                                  List<DateOnly> Tage, string? Entscheider);

    private static readonly List<Wartend> _warten = new();

    /// <summary>
    /// Nach dem Genehmigen/Ablehnen aufrufen. Hat die Person keine offenen Anträge mehr,
    /// geht die Mail gleich raus, sonst wartet sie auf die übrigen.
    /// </summary>
    public static void Entschieden(PlanerDatenbank db, Window? besitzer, int antragId, int mitarbeiterId, string name,
                                   bool genehmigt, IEnumerable<DateOnly> tage, string? entscheider)
    {
        if (Modus == Aus || Uebungsmodus.Aktiv || Testmodus.Aktiv) return;   // 1.671: Testmodus auch nicht   // 1.475: aus der Übung gehen keine Mails raus
        _warten.RemoveAll(w => w.AntragId == antragId);   // Strg + Y: nicht doppelt
        _warten.Add(new Wartend(antragId, mitarbeiterId, name, genehmigt, tage.OrderBy(t => t).ToList(), entscheider));
        bool nochOffen;
        try { nochOffen = db.HatOffeneAntraege(mitarbeiterId); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); nochOffen = false; }
        if (!nochOffen) Senden(db, besitzer, mitarbeiterId);
    }

    /// <summary>Strg + Z: die Entscheidung gilt nicht mehr, also auch keine Mail dazu (falls noch nicht weg).</summary>
    public static void Zurueckgenommen(int antragId) => _warten.RemoveAll(w => w.AntragId == antragId);

    /// <summary>Abwesenheitsplaner oder Programm wird geschlossen: alles Wartende jetzt verschicken.</summary>
    public static void AlleSenden(PlanerDatenbank? db, Window? besitzer)
    {
        if (db == null) return;
        foreach (int person in _warten.Select(w => w.MitarbeiterId).Distinct().ToList())
            Senden(db, besitzer, person);
    }

    // -----------------------------------------------------------------
    //  Text bauen und verschicken
    // -----------------------------------------------------------------

    private static void Senden(PlanerDatenbank db, Window? besitzer, int mitarbeiterId)
    {
        var meine = _warten.Where(w => w.MitarbeiterId == mitarbeiterId).ToList();
        if (meine.Count == 0) return;
        _warten.RemoveAll(w => w.MitarbeiterId == mitarbeiterId);
        if (Modus == Aus) return;

        (string? vorname, string? email) = (null, null);
        try { (vorname, email) = db.MailDaten(mitarbeiterId); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ohne Adresse: Text zeigen */ }
        // Keine Adresse eingetragen? Dann über die Windows-Kennung im Firmenverzeichnis suchen
        // (Outlook-Adressbuch, sonst AD) und gleich in die Grunddaten schreiben.
        if (email == null && Modus != Aus)
        {
            try
            {
                if (db.WindowsKennung(mitarbeiterId) is { } kid && AdressBuch.Suchen(kid, out _) is { } gefunden)
                {
                    email = gefunden;
                    db.EmailEintragenWennLeer(mitarbeiterId, gefunden);
                }
            }
            catch { /* nicht gefunden: wie bisher */ }
        }
        // 1.525 (Regel 4.5): Bereitschaft in den Wochen des genehmigten Urlaubs? Dann ein roter Absatz.
        string? rot = null;
        try
        {
            var genehmigt = meine.Where(w => w.Genehmigt).SelectMany(w => w.Tage).Distinct().ToList();
            var dienst = genehmigt.Count > 0 ? db.DienstInUrlaubswochen(mitarbeiterId, genehmigt) : new();
            if (dienst.Count > 0)
                rot = $"ACHTUNG: Du hast in dieser Zeit {Erweiterungen.Dienst.Name} ({PlanerDatenbank.Zeitspanne(dienst)}). " +
                      "Bitte kümmere dich selbst um einen Ersatz und teile den Ersatz den Einteilern mit. " +
                      $"Bis dahin bleibt die {Erweiterungen.Dienst.Name} bei dir eingetragen.";
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var (betreff, text) = TextBauen(meine, vorname ?? meine[0].Name, rot);
        string name = meine[0].Name;

        switch (Modus)
        {
            case Anzeigen:
                TextZeigen(besitzer, $"E-Mail an {name} <{email ?? "keine Adresse in den Grunddaten"}> (nur angezeigt, nicht verschickt)",
                           betreff, text);
                break;
            case Test:
                if (string.IsNullOrWhiteSpace(TestAdresse))
                {
                    TextZeigen(besitzer, "Keine Testadresse eingetragen (Strg + X). Die E-Mail wäre:", betreff, text);
                    break;
                }
                Verschicken(besitzer, TestAdresse.Trim(), "[TEST] " + betreff,
                            $"(Test: Diese E-Mail ginge an {name} <{email ?? "keine Adresse in den Grunddaten"}>.)\n\n" + text, rot);
                break;
            default:   // echt
                if (email == null)
                {
                    TextZeigen(besitzer, $"Bei {name} ist keine E-Mail-Adresse eingetragen (Grunddaten › Mitarbeiter › E-Mail). " +
                                         "Die E-Mail wurde deshalb nicht verschickt:", betreff, text);
                    break;
                }
                Verschicken(besitzer, email, betreff, text, rot);
                break;
        }
    }

    private static (string Betreff, string Text) TextBauen(List<Wartend> meine, string anrede, string? rot = null)
    {
        var ja = meine.Where(w => w.Genehmigt).SelectMany(w => w.Tage).Distinct().OrderBy(t => t).ToList();
        var nein = meine.Where(w => !w.Genehmigt).SelectMany(w => w.Tage).Distinct().OrderBy(t => t).ToList();
        string betreff = nein.Count == 0 ? "Urlaubsantrag genehmigt"
                       : ja.Count == 0 ? "Urlaubsantrag abgelehnt"
                       : "Urlaubsantrag teilweise genehmigt";

        var text = new System.Text.StringBuilder();
        text.Append($"Hallo {anrede},\n\nüber deinen Urlaubsantrag wurde entschieden.\n");
        if (ja.Count > 0)
        {
            text.Append("\nGenehmigt:\n");
            foreach (var z in Zeitraeume(ja)) text.Append("   • " + z + "\n");
        }
        if (nein.Count > 0)
        {
            text.Append("\nAbgelehnt:\n");
            foreach (var z in Zeitraeume(nein)) text.Append("   • " + z + "\n");
        }
        if (rot != null) text.Append("\n" + rot + "\n");
        var wer = meine.Select(w => w.Entscheider).Where(w => !string.IsNullOrWhiteSpace(w)).Distinct().ToList();
        text.Append("\nBei Fragen melde dich bitte bei den Steuerern" + (wer.Count > 0 ? $" (entschieden hat: {string.Join(", ", wer)})" : "") + ".\n");
        text.Append("\nDiese Nachricht hat der Wochenplaner automatisch erstellt.");
        return (betreff, text.ToString());
    }

    /// <summary>
    /// Tage zu Zeiträumen zusammenfassen: "Mo 01.12.2026 bis Fr 05.12.2026 (5 Tage)".
    /// Liegt dazwischen nur ein Wochenende, gehört es noch zum selben Zeitraum.
    /// </summary>
    private static IEnumerable<string> Zeitraeume(List<DateOnly> tage)
    {
        int i = 0;
        while (i < tage.Count)
        {
            int j = i;
            while (j + 1 < tage.Count && NurWochenendeDazwischen(tage[j], tage[j + 1])) j++;
            int anzahl = j - i + 1;
            string von = $"{Datumshilfe.Wochentag(tage[i])[..2]} {Datumshilfe.Anzeige(tage[i])}";
            string bis = $"{Datumshilfe.Wochentag(tage[j])[..2]} {Datumshilfe.Anzeige(tage[j])}";
            yield return (i == j ? von : $"{von} bis {bis}") + $" ({anzahl} Tag{(anzahl == 1 ? "" : "e")})";
            i = j + 1;
        }
    }

    private static bool NurWochenendeDazwischen(DateOnly a, DateOnly b)
    {
        for (var t = a.AddDays(1); t < b; t = t.AddDays(1))
            if (t.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday)) return false;
        return true;
    }

    /// <summary>
    /// Über Outlook verschicken (late binding wie in VBA: CreateObject("Outlook.Application")).
    /// "dynamic" heißt: welche Befehle es gibt, prüft erst Outlook beim Ausführen.
    /// </summary>
    /// <param name="rot">1.525: dieser Absatz (steht auch in text) erscheint in der Mail rot und fett.
    /// Dann geht die Mail als HTML raus (wie in VBA mail.HTMLBody statt mail.Body).</param>
    private static void Verschicken(Window? besitzer, string an, string betreff, string text, string? rot = null)
    {
        if (Testmodus.Aktiv)
        {
            // 1.671: Testmodus verschickt nie etwas, zeigt die Mail nur
            TextZeigen(besitzer, $"TESTMODUS: Diese E-Mail an {an} wäre jetzt verschickt worden:", betreff, text);
            return;
        }
        try
        {
            var typ = Type.GetTypeFromProgID("Outlook.Application")
                      ?? throw new InvalidOperationException("Outlook ist auf diesem Rechner nicht installiert.");
            dynamic outlook = Activator.CreateInstance(typ)!;
            dynamic mail = outlook.CreateItem(0);   // 0 = olMailItem
            mail.To = an;
            mail.Subject = betreff;
            if (rot == null) mail.Body = text;
            else mail.HTMLBody = AlsHtml(text, rot);
            mail.Send();
            if (besitzer is HauptFenster h) h.StatusMelden($"E-Mail an {an} verschickt: {betreff}");
        }
        catch (Exception fehler)
        {
            TextZeigen(besitzer, $"Die E-Mail an {an} konnte nicht verschickt werden ({Fehlerprotokoll.VerstaendlichKurz(fehler)}). " +
                                 "Hier der Text zum Kopieren:", betreff, text);
        }
    }

    /// <summary>Text als einfaches HTML; der Absatz "rot" wird rot und fett.</summary>
    private static string AlsHtml(string text, string rot)
    {
        static string Html(string t) => System.Net.WebUtility.HtmlEncode(t).Replace("\n", "<br>");
        string koerper = Html(text).Replace(Html(rot), $"<span style=\"color:#C00000;font-weight:bold\">{Html(rot)}</span>");
        return $"<html><body style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt\">{koerper}</body></html>";
    }

    /// <summary>Kleines Fenster mit Betreff und Text (markierbar, mit Knopf zum Kopieren).</summary>
    private static void TextZeigen(Window? besitzer, string hinweis, string betreff, string text)
    {
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var fenster = new Window
        {
            Title = "E-Mail zum Urlaubsantrag", Width = 560, SizeToContent = SizeToContent.Height,
            WindowStartupLocation = besitzer != null ? WindowStartupLocation.CenterOwner : WindowStartupLocation.CenterScreen,
            Owner = besitzer, ShowInTaskbar = false,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        var inhalt = new StackPanel { Margin = new Thickness(14) };
        inhalt.Children.Add(new TextBlock { Text = hinweis, Foreground = schrift, TextWrapping = TextWrapping.Wrap,
                                            Margin = new Thickness(0, 0, 0, 8) });
        var feld = new TextBox
        {
            Text = "Betreff: " + betreff + "\n\n" + text, IsReadOnly = true, TextWrapping = TextWrapping.Wrap,
            AcceptsReturn = true, MaxHeight = 420, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            FontSize = 13, Padding = new Thickness(4)
        };
        inhalt.Children.Add(feld);
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 10, 0, 0) };
        var kopieren = new Button { Content = "Text kopieren", Style = knopfStil, MinWidth = 110 };
        Knoepfe.Normal(kopieren);
        kopieren.Click += (_, _) => { try { Clipboard.SetText(text); } catch { /* Zwischenablage belegt */ } };
        var ok = new Button { Content = "OK", Style = knopfStil, MinWidth = 90, IsDefault = true, IsCancel = true,
                              Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Haupt(ok);
        ok.Click += (_, _) => fenster.Close();
        knoepfe.Children.Add(kopieren);
        knoepfe.Children.Add(ok);
        inhalt.Children.Add(knoepfe);
        fenster.Content = inhalt;
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        fenster.ShowDialog();
    }
}
