// =====================================================================
//  Hilfe.cs – Inhalt des Hilfe-Fensters (F1)
//
//  Was steht im Hilfe-Fenster? Seit 1.775 eine richtige Hilfe wie ein
//  Handbuch: links der Inhaltsbaum, rechts das Kapitel, oben die Suche.
//  Den Handbuch-Text bringt ein Plugin mit (HilfeBuch, z. B. ein
//  Benutzerhandbuch der Abteilung). Der Planer hängt selbst die Seiten
//  „Bedienung im Programm“ an: was in jeder Spalte geht und alle Tasten,
//  auch die Zeilen und Tastenkürzel der Plugins. F1 springt zum Kapitel,
//  das zur markierten Spalte passt, und zeigt oben einen Kasten mit dem,
//  was in dieser Spalte geht.
//
//  Ohne eingebauten Browser (WebView2) gibt es weiter die einfache Liste
//  von vorher (HauptFenster.Hilfe.cs, HilfeListeZeigen).
//
//  VBA-Vergleich: wie eine .chm-Hilfe mit Inhalt und Suche, die
//  Application.Help mit einer Themennummer an der richtigen Stelle öffnet.
// =====================================================================

using System.Net;
using System.Text;
using System.Text.Json;

namespace Wochenplaner.Erweiterungen;

/// <summary>
/// Eine Zeile der Hilfe: wo (Spalte oder Bereich), welche Bedienung, was passiert.
/// Kapitel (1.780) = Anker eines Kapitels im Handbuch (id im HTML des Plugins); dann steht hinter der Wirkung
/// ein Link „Ausführlich: …“ dorthin. Fehlt das Kapitel im Buch, bleibt der Link weg.
/// </summary>
public sealed record HilfeZeile(string Wo, string Bedienung, string Wirkung, string? Plugin = null)
{
    public string? Kapitel { get; init; }
}

public static class Hilfe
{
    private const string LinkBedienung = "Zelle bearbeiten, Text markieren, Strg + K oder Rechtsklick › Link einfügen …";
    private const string LinkWirkung = "Link auf den markierten Text: Webseite, Telefon oder E-Mail (Telefonnummer und Mail erkennt der Planer selbst). Zum Ändern oder Entfernen den Link genauso wieder öffnen. Kurzer Klick auf den blauen Text öffnet ihn, gedrückt halten markiert nur, Doppelklick bearbeitet; Maus darüber zeigt einen QR-Code fürs Handy (Steuerer)";

    /// <summary>
    /// 1.780: kurzer Erklärsatz je Spalte, steht unter der Überschrift der Spalte (und im Kasten bei F1).
    /// Ein Plugin kann ihn ersetzen (SpalteErklaeren), z. B. mit den Begriffen der eigenen Abteilung.
    /// VBA-Vergleich: wie der Kommentar (Notiz) an einer Spaltenüberschrift.
    /// </summary>
    private static readonly Dictionary<string, string> ErklaerungEingebaut = new()
    {
        ["Bereitschaft"] = "Markiert, wer an diesem Tag Dienst hat.",
        ["Name"] = "Die Person dieser Zeile. Eine Person kann an einem Tag mehrere Zeilen haben.",
        ["IdNummer"] = "Die Nummer der Person.",
        ["Org"] = "Die Art dieses geplanten Auftrags, z. B. AV, Mitarbeit, Abwesend oder Kurs. Sie bestimmt Farbe, Gruppe und was gezählt wird.",
        ["Gruppe"] = "Zu welchem AV (Arbeitsverantwortlichen) die Person an diesem Tag gehört.",
        ["Fahrzeug"] = "Das Fahrzeug, mit dem die Person fährt; angehängte Anhänger und Geräte stehen darunter.",
        ["Taetigkeit"] = "Was gemacht wird. Eine Auftragsnummer hier füllt die Zeile aus.",
        ["Ort"] = "Wo gearbeitet wird, gern als Link zur Karte.",
        ["Hinweis"] = "Freier Text für alles Weitere, z. B. Ansprechpartner oder Material.",
        ["Zeit"] = "Von wann bis wann, wenn es nicht der ganze Tag ist.",
        ["Auftrag"] = "Auftrags- oder Bestellnummer, mit Link zum Auftragsordner.",
        ["Produkt"] = "Das Produkt des Auftrags, kommt beim Nachschlagen aus der Auftragsliste.",
        ["EingetragenVon"] = "Wer die Zeile zuletzt geändert hat und wann.",
        ["Erledigt"] = "Die Rückmeldung zum Tag: ✔ erledigt, ✕ nicht möglich, neu planen oder ➽ Fertige. Fehlt sie, wird die Zelle rot.",
        ["Gruende"] = "Warum etwas nicht erledigt werden konnte (✕) oder welche Probleme es beim Erledigen gab (✔!).",
    };

    private static readonly Dictionary<string, string> _erklaerungPlugin = new();

    /// <summary>1.780: Plugin ersetzt den Erklärsatz einer Spalte (Feldname). Leerer Text = Satz ausblenden.</summary>
    public static void SpalteErklaeren(string feld, string text)
    {
        lock (_plugin) _erklaerungPlugin[feld] = text ?? "";
    }

    /// <summary>Erklärsatz der Spalte: erst der des Plugins, sonst der eingebaute. null = keiner.</summary>
    public static string? Erklaerung(string feld)
    {
        lock (_plugin)
            if (_erklaerungPlugin.TryGetValue(feld, out var p)) return p.Length > 0 ? p : null;
        return ErklaerungEingebaut.TryGetValue(feld, out var e) ? e : null;
    }

    /// <summary>Was in jeder Spalte des Plans geht (Feldname wie in PlanSpalte.Feld).</summary>
    private static readonly HilfeZeile[] SpaltenEingebaut =
    {
        new("*", "F2, Lostippen", "Zelle bearbeiten; Enter speichert, Esc verwirft, Alt + Enter = neue Zeile in der Zelle"),
        new("*", "Strg + Enter", "wie ein Doppelklick auf die markierte Zelle"),
        new("*", "Entf", "Zelle leeren"),
        new("*", "Rechtsklick, Kontextmenü-Taste oder Umschalt + F10", "Menü zur Zelle"),
        new("*", "Strg + Z / Strg + Y", "rückgängig / wiederholen"),
        new("*", "Rechtsklick › Format-Leiste oben im Menü", "ganze Zelle fett, kursiv, unterstrichen, Schrift größer oder kleiner, Farben; ✕ nimmt das Format wieder weg (Steuerer)"),
        new("*", "Zelle bearbeiten, Wort markieren, dann Rechtsklick oder Strg + Umschalt + F / K / U", "nur dieses Wort formatieren (Steuerer)"),
        new("Bereitschaft", "Doppelklick", "Dienst an diesem Tag an- oder ausschalten"),
        new("Name", "Doppelklick", "weitere Zeile für diese Person (auf einer Infozeile: weitere Infozeile) (Steuerer)"),
        new("Name", "Ziehen", "Eintrag in eine andere Zeile, an einen anderen Tag oder in ein anderes Fenster ziehen; mit Umschalt oder Strg = kopieren (Steuerer)"),
        new("Name", "Rechtsklick", "Grunddaten der Person öffnen und bearbeiten (Steuerer)"),
        new("IdNummer", "Doppelklick", "Skill Tree der Person (Führerschein, Fahrzeuge, Qualifikationen); Qualifikationen, primäres Fahrzeug und Führerschein dort auch ändern (Steuerer)"),
        new("Org", "Lostippen oder Klick", "Auswahlliste der Org-Werte"),
        new("Org", "Doppelklick auf „U-beantragt“", "Urlaubsantrag genehmigen oder ablehnen (Steuerer), eigenen Antrag ändern"),
        new("Gruppe", "Lostippen oder Klick", "Auswahlliste der Gruppen"),
        new("Fahrzeug", "Lostippen oder Klick", "Auswahlliste der Fahrzeuge"),
        new("Fahrzeug", "Rechtsklick", "Anhänger oder Gerät dazu"),
        new("Fahrzeug", "Rechtsklick auf ein Fahrzeug in der aufgeklappten Auswahl", "Grunddaten des Fahrzeugs öffnen und bearbeiten (Steuerer, Datenerfasser); bei einem Fahrzeug einer anderen Abteilung nur ansehen: Bild, Daten und wo es diese Woche steht"),
        new("Fahrzeug", "Maus über die Auswahl", "Kennzeichen, Führerschein, primärer Fahrer, Merkmale; schon verplante haben einen dicken Strich (Tooltip: bei wem), nicht verfügbare sind dunkelrot"),
        new("Fahrzeug", "Rote Zelle, ⚠ hinter dem Fahrzeug", "Warnung, sie sperrt nichts: Fahrzeug am Tag doppelt belegt, Führerschein, Kran-/Bühnenschein oder Fähigkeit fehlt, Anhänger passt nicht oder Fahrzeug ist nicht verfügbar. Maus darüber zeigt den Grund"),
        new("Taetigkeit", "Nummer tippen + Enter", "Auftrag nachschlagen und die Zeile ausfüllen"),
        new("Taetigkeit", "Doppelklick auf eine Nummer", "Auftrag nachschlagen"),
        new("Taetigkeit", LinkBedienung, LinkWirkung),
        new("Ort", "Klick auf den blauen Text", "Link öffnen (gedrückt halten = nur markieren, Doppelklick = bearbeiten)"),
        new("Ort", "Strg + K", "Link einfügen, ändern oder entfernen (Webseite, Telefon, E-Mail oder Koordinaten für die Karte); Doppelklick auf ein leeres Feld ebenso (Steuerer)"),
        new("Hinweis", "Strg + Umschalt + F / K / U", "fett, kursiv, unterstrichen"),
        new("Hinweis", LinkBedienung, LinkWirkung),
        new("Zeit", "Doppelklick", "Zeit-Balken: Ränder ziehen, Enter übernimmt, Esc bricht ab"),
        new("Auftrag", "Nummer tippen + Enter", "Auftrag nachschlagen und die Zeile ausfüllen"),
        new("Auftrag", "Klick auf den blauen Text", "Link öffnen (gedrückt halten = nur markieren, Doppelklick = bearbeiten); Strg + K = Link einfügen, ändern oder entfernen (Steuerer)"),
        new("Produkt", "Doppelklick", "Auftragsordner öffnen"),
        new("EingetragenVon", "Doppelklick", "in der leeren Zelle: dein Name und die Uhrzeit (Entf macht sie wieder leer); auf einem vorhandenen Namen: Fenster mit allen Änderungen der Zeile"),
        new("EingetragenVon", "Maus darüber", "ganze Geschichte der Zeile"),
        new("Erledigt", "Rechtsklick oder Klick", "Stufen der Rückmeldung wählen, Grund eingeben"),
        new("Gruende", "Lostippen", "Grund als Text"),
    };

    /// <summary>Alle Tasten, nach Bereich.</summary>
    private static readonly HilfeZeile[] TastenEingebaut =
    {
        new("Hilfe", "F1", "dieses Fenster"),
        new("Plan", "Strg + Bild auf / ab, Alt + Pfeil links / rechts", "Woche zurück / vor"),
        new("Plan", "Pfeil links / rechts (ohne markierte Zelle)", "Woche zurück / vor"),
        new("Plan", "Strg + H oder Strg + Pos1", "heute"),
        new("Plan", "F5", "neu laden"),
        new("Plan", "Pfeiltasten, Tab", "von Zelle zu Zelle"),
        new("Plan", "F2", "Zelle bearbeiten"),
        new("Plan", "Strg + Enter", "wie Doppelklick auf die markierte Zelle"),
        new("Plan", "Esc", "Markierung aufheben, Ziehen abbrechen"),
        new("Plan", "Strg + C / X / V", "kopieren, ausschneiden, einfügen"),
        new("Plan", "Strg + Z / Y", "rückgängig / wiederholen (auch Maus-Seitentasten)"),
        new("Plan", "Strg + K", "Link bearbeiten"),
        new("Plan", "Strg + S", "Serientermin"),
        new("Plan", "Strg + Umschalt + F / K / U", "fett, kursiv, unterstrichen"),
        new("Plan", "Strg + Umschalt + . / ,", "Schrift größer / kleiner"),
        new("Plan", "Strg + F, F3, Umschalt + F3", "suchen, weiter, zurück"),
        new("Plan", "Strg + Mausrad, Strg + Plus / Minus", "Zoom; Strg + 0 = 100 %"),
        new("Plan", "Umschalt + Mausrad, Mausrad kippen", "seitlich rollen"),
        new("Plan", "Strg + N", "neues Fenster"),
        new("Plan", "Strg + Q", "nächstes Design"),
        new("Rechtsklick-Menü", "Pfeiltasten", "Größe und Kontrast: Pfeil links / rechts wählt, Enter schaltet"),
        new("My-Planer", "Pfeiltasten", "Monat / 3 Wochen: Tag wählen, im Tag mit Pfeil hoch / runter den Termin; Enter öffnet"),
        new("My-Planer", "Enter oder Doppelklick", "neuer Termin bzw. gewählten Termin öffnen"),
        new("My-Planer", "Strg + Mausrad, Strg + Pfeil links / rechts", "Zoom, strecken; Strg + 0 = ab Werk"),
        new("Terminfenster", "Strg + Enter oder Strg + S", "speichern"),
        new("Terminfenster", "Esc", "schließen; wurde etwas eingegeben, kommt die Frage Speichern / Verwerfen / Abbrechen"),
        new("Fenster und Listen", "Strg + Mausrad", "Größe ändern; Strg + Mausrad-Klick = normal"),
    };

    private static readonly List<HilfeZeile> _plugin = new();

    /// <summary>Knopf fürs Handbuch (nur wenn ein Plugin eines anmeldet).</summary>
    public static (string Text, Action Oeffnen)? Handbuch { get; private set; }

    /// <summary>Plugin gibt eine Zeile dazu. wo = Feldname der Spalte (z. B. "Erledigt") oder ein Bereich (z. B. "Auftragspool").</summary>
    public static void ZeileHinzufuegen(string plugin, string wo, string bedienung, string wirkung)
        => ZeileHinzufuegen(plugin, wo, bedienung, wirkung, null);

    /// <summary>1.780: wie oben, kapitel = Anker eines Kapitels im Handbuch (Link „Ausführlich: …“ hinter der Wirkung).</summary>
    public static void ZeileHinzufuegen(string plugin, string wo, string bedienung, string wirkung, string? kapitel)
    {
        lock (_plugin)
        {
            _plugin.RemoveAll(z => z.Wo == wo && z.Bedienung == bedienung);
            _plugin.Add(new HilfeZeile(wo, bedienung, wirkung, plugin) { Kapitel = string.IsNullOrWhiteSpace(kapitel) ? null : kapitel.Trim().TrimStart('#') });
        }
    }

    public static void HandbuchSetzen(string text, Action oeffnen) => Handbuch = (text, oeffnen);

    /// <summary>Handbuch-Text fürs Hilfe-Fenster (nur wenn ein Plugin eines anmeldet). Html wird erst beim ersten F1 geholt.</summary>
    public static (string Titel, Func<string> Html)? Buch { get; private set; }

    public static void BuchSetzen(string titel, Func<string> html) => Buch = (titel, html);

    // ---------------------------------------------------------------
    //  Seite fürs Hilfe-Fenster zusammenbauen
    // ---------------------------------------------------------------

    /// <summary>
    /// Die Seiten „Bedienung im Programm“ als HTML: was in jeder Spalte geht und alle Tasten (mit Plugins).
    /// Dazu als JSON (id "hilfe-programm") je Stelle die Zeilen für den Kasten oben, wenn F1 dorthin springt.
    /// spalten = Feldnamen der Plan-Spalten in der Reihenfolge im Plan.
    /// </summary>
    public static string ProgrammHtml(IReadOnlyList<string> spalten, Func<string, string> spaltenName)
    {
        // Nur die HTML-Zeichen maskieren (WebUtility.HtmlEncode machte aus „ö“ ein &#246;)
        static string H(string t) => t.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        static string Anker(string t) => new(t.Select(c => char.IsLetterOrDigit(c) ? c : '-').ToArray());
        List<HilfeZeile> plugin;
        lock (_plugin) plugin = _plugin.ToList();

        var sb = new StringBuilder();
        void Tabelle(IEnumerable<HilfeZeile> zeilen)
        {
            sb.Append("<table><tbody>");
            foreach (var z in zeilen)
                sb.Append("<tr><td>").Append(H(z.Bedienung)).Append("</td><td>").Append(H(z.Wirkung))
                  .Append(z.Plugin != null ? $" <span class=\"plugin\">({H(z.Plugin)})</span>" : "")
                  // Link ins Handbuch: den Text („Ausführlich: Kapitel …“) setzt die Seite selbst, fehlt das Kapitel, fällt er weg
                  .Append(z.Kapitel != null ? $" <a class=\"kapitel-link\" href=\"#{H(z.Kapitel)}\">Ausführlich im Handbuch</a>" : "")
                  .Append("</td></tr>");
            sb.Append("</tbody></table>\n");
        }

        sb.Append("<h1 id=\"prog\">Bedienung im Programm</h1>\n")
          .Append("<p>Diese Seiten stellt das Programm selbst zusammen. Sie zeigen alle Tasten und Mausgriffe, auch die der gerade eingeschalteten Erweiterungen.</p>\n");

        // Was geht in welcher Spalte
        sb.Append("<h2 id=\"prog-spalten\">Was geht in welcher Spalte</h2>\n<p>Erst was in jeder Zelle geht, darunter je Spalte. F1 in einer Zelle springt direkt zur passenden Stelle.</p>\n");
        sb.Append("<h3 id=\"prog-spalte-alle\">In jeder Zelle</h3>\n");
        Tabelle(SpaltenEingebaut.Where(z => z.Wo == "*"));
        var felder = spalten.Where(f => SpaltenEingebaut.Any(z => z.Wo == f) || plugin.Any(z => z.Wo == f)).ToList();
        felder.AddRange(SpaltenEingebaut.Select(z => z.Wo).Concat(plugin.Select(z => z.Wo))
                        .Where(f => f != "*" && !felder.Contains(f) && SpaltenEingebaut.Any(z => z.Wo == f)).Distinct());
        var kasten = new Dictionary<string, object>();
        foreach (var f in felder)
        {
            var zeilen = SpaltenEingebaut.Where(z => z.Wo == f).Concat(plugin.Where(z => z.Wo == f)).ToList();
            if (zeilen.Count == 0) continue;
            string anker = "prog-spalte-" + Anker(f);
            sb.Append($"<h3 id=\"{anker}\">{H(spaltenName(f))}</h3>\n");
            string? erkl = Erklaerung(f);
            if (erkl != null) sb.Append($"<p class=\"spalte-erkl\"><i>{H(erkl)}</i></p>\n");
            Tabelle(zeilen);
            kasten["spalte:" + f] = new
            {
                titel = $"In der Spalte „{spaltenName(f)}“",
                erklaerung = erkl,
                // je Zeile: Bedienung, Wirkung, Kapitel-Anker (leer = keiner)
                zeilen = zeilen.Select(z => new[] { z.Bedienung, z.Wirkung + (z.Plugin != null ? $" ({z.Plugin})" : ""), z.Kapitel ?? "" }),
                anker,
            };
        }

        // Alle Tasten, nach Bereich (eingebaute, Bereiche der Plugins, Tastenkürzel der Plugins)
        sb.Append("<h2 id=\"prog-tasten\">Alle Tasten</h2>\n");
        var bereiche = TastenEingebaut.ToList();
        bereiche.AddRange(plugin.Where(z => !SpaltenEingebaut.Any(s => s.Wo == z.Wo)));
        foreach (var k in Tastenkuerzel.Alle)
            bereiche.Add(new HilfeZeile("Plugin " + k.Plugin, k.Kuerzel.ToString(), k.Beschreibung, k.Plugin));
        foreach (var gruppe in bereiche.GroupBy(z => z.Wo))
        {
            string anker = "prog-tasten-" + Anker(gruppe.Key.ToLowerInvariant());
            sb.Append($"<h3 id=\"{anker}\">{H(gruppe.Key)}</h3>\n");
            Tabelle(gruppe);
        }
        var my = bereiche.Where(z => z.Wo is "My-Planer" or "Terminfenster").ToList();
        kasten["MyPlaner"] = new { titel = "Im My-Planer", zeilen = my.Select(z => new[] { z.Bedienung, z.Wirkung }), anker = "prog-tasten-my-planer" };
        kasten["plan"] = new { titel = "In jeder Zelle", zeilen = SpaltenEingebaut.Where(z => z.Wo == "*").Select(z => new[] { z.Bedienung, z.Wirkung }), anker = "prog-spalte-alle" };

        // JSON in einem <script>: "</" darf darin nicht vorkommen (würde das Skript beenden)
        string json = JsonSerializer.Serialize(kasten).Replace("</", "<\\/");
        sb.Append("<script type=\"application/json\" id=\"hilfe-programm\">").Append(json).Append("</script>\n");
        return sb.ToString();
    }

    /// <summary>
    /// Die ganze Seite: Vorlage (Leiste, Inhaltsbaum, Suche) + Handbuch-Text (darf fehlen) + Seiten aus dem Programm.
    /// farben = CSS-Variablen aus dem aktuellen Design. Die &lt;style&gt;-Blöcke des Buchs wandern in den Kopf.
    /// </summary>
    public static string SeiteBauen(string vorlage, string? buch, string programm, string farben, bool mitPdf, string titelVorgabe)
    {
        string stil = "", titel = titelVorgabe;
        if (!string.IsNullOrEmpty(buch))
        {
            var sb = new StringBuilder();
            buch = System.Text.RegularExpressions.Regex.Replace(buch, @"<style[^>]*>(.*?)</style>", m => { sb.Append(m.Groups[1].Value).Append('\n'); return ""; },
                System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            stil = sb.ToString();
            var t = System.Text.RegularExpressions.Regex.Match(buch, "<meta name=\"hilfe-titel\" content=\"([^\"]*)\"");
            if (t.Success) titel = WebUtility.HtmlDecode(t.Groups[1].Value);
        }
        // Reihenfolge wichtig: erst die Platzhalter der Vorlage, das Buch zuletzt (sein Text könnte zufällig "__TITEL__" enthalten)
        return vorlage
            .Replace("/*FARBEN*/", farben)
            .Replace("__TITEL__", WebUtility.HtmlEncode(titel))
            .Replace("__PDF__", mitPdf ? "" : "hidden")
            .Replace("/*BUCH_STIL*/", stil.Replace("</style", "<\\/style", StringComparison.OrdinalIgnoreCase))
            .Replace("<!--PROGRAMM-->", programm)
            .Replace("<!--BUCH-->", buch ?? "");
    }

    /// <summary>Zeilen zur Spalte (Feldname): erst die eigenen der Spalte, dann die der Plugins, zuletzt die für alle Spalten.</summary>
    public static IReadOnlyList<HilfeZeile> ZurSpalte(string? feld)
    {
        var liste = new List<HilfeZeile>();
        if (!string.IsNullOrEmpty(feld))
        {
            liste.AddRange(SpaltenEingebaut.Where(z => z.Wo == feld));
            lock (_plugin) liste.AddRange(_plugin.Where(z => z.Wo == feld));
        }
        liste.AddRange(SpaltenEingebaut.Where(z => z.Wo == "*"));
        return liste;
    }

    /// <summary>Alle Tasten: eingebaute, Zeilen der Plugins für Bereiche, Tastenkürzel der Plugins.</summary>
    public static IReadOnlyList<HilfeZeile> AlleTasten(Func<string, string> spaltenName)
    {
        var liste = new List<HilfeZeile>(TastenEingebaut);
        foreach (var z in SpaltenEingebaut.Where(z => z.Wo != "*"))
            liste.Add(z with { Wo = "Spalte " + spaltenName(z.Wo) });
        lock (_plugin)
            foreach (var z in _plugin)
                liste.Add(z with { Wo = SpaltenEingebaut.Any(s => s.Wo == z.Wo) ? "Spalte " + spaltenName(z.Wo) : z.Wo });
        foreach (var k in Tastenkuerzel.Alle)
            liste.Add(new HilfeZeile("Plugin " + k.Plugin, k.Kuerzel.ToString(), k.Beschreibung, k.Plugin));
        return liste;
    }

    /// <summary>Passt die Zeile zur Suche? Alle Wörter müssen irgendwo vorkommen (Groß/klein egal).</summary>
    public static bool Passt(HilfeZeile z, string? suche)
    {
        if (string.IsNullOrWhiteSpace(suche)) return true;
        string alles = $"{z.Wo} {z.Bedienung} {z.Wirkung}";
        return suche.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                    .All(w => alles.Contains(w, StringComparison.CurrentCultureIgnoreCase));
    }

    /// <summary>Für Tests: Plugin-Zeilen und Handbuch vergessen.</summary>
    public static void Leeren()
    {
        lock (_plugin) { _plugin.Clear(); _erklaerungPlugin.Clear(); }
        Handbuch = null;
        Buch = null;
    }
}
