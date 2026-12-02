// =====================================================================
//  Textformat.cs – einzelne Wörter fett, kursiv, unterstrichen, farbig, groß
// =====================================================================
//  In Excel kann man in einer Zelle ein einzelnes Wort fett machen.
//  Hier wird so ein Text als einfaches HTML gespeichert, z. B.
//      Kran <b>ab 7 Uhr</b>, <span style="color:#C00000">Schlüssel</span> holen
//  in der Spalte einsatz_format.text_html. Der reine Text steht weiter
//  in der normalen Spalte (einsatz.hinweis ...), damit Suche, Export und
//  alles andere unverändert funktionieren. Die Power App kann das HTML mit
//  ihrem Feld "HTML-Text" anzeigen.
//
//  Erlaubt sind nur wenige Zeichen-Befehle ("Tags"):
//      <b> fett   <i> kursiv   <u> unterstrichen   <br> neue Zeile
//      <span style="color:#RRGGBB; font-size:14px"> Farbe und Größe
//      <a href="..."> Link, aber nur https:, http:, tel: und mailto:
//  Alles andere wird beim Lesen als normaler Text behandelt. So kann aus
//  der Datenbank nie etwas Gefährliches in die Anzeige gelangen.
//
//  Diese Datei kennt kein WPF; sie zerlegt HTML in "Abschnitte" (Stücke
//  Text mit gleichem Aussehen) und setzt Abschnitte wieder zu HTML zusammen.
//  VBA-Vergleich: Characters(Start, Länge).Font.Bold = True, nur als Text gespeichert.
// =====================================================================

using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ein Stück Text, das überall gleich aussieht.</summary>
public record Abschnitt(string Text, bool Fett = false, bool Kursiv = false, bool Unterstrichen = false,
                        string? Farbe = null, int? Groesse = null, string? Link = null)
{
    /// <summary>Hat dieses Stück irgendeine Formatierung (oder einen Link)?</summary>
    public bool IstFormatiert => Fett || Kursiv || Unterstrichen || Farbe != null || Groesse != null || Link != null;

    /// <summary>Gleiches Aussehen wie ein anderes Stück (dann kann man sie zusammenlegen)?</summary>
    public bool GleichesAussehen(Abschnitt b) =>
        Fett == b.Fett && Kursiv == b.Kursiv && Unterstrichen == b.Unterstrichen && Farbe == b.Farbe && Groesse == b.Groesse
        && Link == b.Link;
}

public static class Textformat
{
    // Ein Tag: <b>, </b>, <br>, <br/>, <span style="...">, </span> ...
    private static readonly Regex TagMuster = new(@"<(/?)([a-zA-Z]+)([^>]*)>", RegexOptions.Compiled);
    private static readonly Regex FarbMuster = new(@"color\s*:\s*(#[0-9a-fA-F]{6})", RegexOptions.Compiled);
    private static readonly Regex GroesseMuster = new(@"font-size\s*:\s*(\d{1,2})px", RegexOptions.Compiled);
    private static readonly Regex HrefMuster = new(@"href\s*=\s*""([^""]*)""", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>
    /// Ist das eine erlaubte Link-Adresse? Nur Webseiten (https, http), Telefon (tel)
    /// und E-Mail (mailto). Alles andere (z. B. file: oder javascript:) wird nie ein Link.
    /// </summary>
    public static bool LinkErlaubt(string? adresse) =>
        !string.IsNullOrWhiteSpace(adresse)
        && Uri.TryCreate(adresse.Trim(), UriKind.Absolute, out var uri)
        && uri.Scheme is "https" or "http" or "tel" or "mailto";

    private static readonly Regex TelefonMuster = new(@"^\+?[\d\s/()\-.]{6,}$", RegexOptions.Compiled);
    private static readonly Regex MailMuster = new(@"^[^@\s]+@[^@\s]+\.[a-zA-Z]{2,}$", RegexOptions.Compiled);
    private static readonly Regex WebMuster = new(@"^(www\.)?[a-zA-Z0-9\-]+(\.[a-zA-Z0-9\-]+)*\.[a-zA-Z]{2,}(/\S*)?$", RegexOptions.Compiled);

    /// <summary>
    /// Schlägt zu einem markierten Text eine Adresse vor:
    ///   "08331 12345-6"  -> "tel:+498331123456" (0 vorne = deutsche Vorwahl)
    ///   "max@firma.de"   -> "mailto:max@firma.de"
    ///   "www.firma.de"   -> "https://www.firma.de"
    /// Sonst leer (dann tippt man die Adresse selbst).
    /// </summary>
    public static string LinkVorschlag(string? markiert)
    {
        string t = (markiert ?? "").Trim();
        if (t.Length == 0) return "";
        if (LinkErlaubt(t)) return t;                                  // schon eine Adresse
        if (MailMuster.IsMatch(t)) return "mailto:" + t;
        if (TelefonMuster.IsMatch(t) && t.Count(char.IsDigit) >= 6)
        {
            // "(0)" wie in "+49 (0)8331 ..." gehört nicht zur Nummer
            string ziffern = new(t.Replace("(0)", "").Where(char.IsDigit).ToArray());
            if (t.StartsWith('+')) return "tel:+" + ziffern;
            if (ziffern.StartsWith("00")) return "tel:+" + ziffern[2..];
            if (ziffern.StartsWith('0')) return "tel:+49" + ziffern[1..];   // deutsche Vorwahl
            return "tel:" + ziffern;
        }
        if (WebMuster.IsMatch(t)) return "https://" + t;
        return "";
    }

    /// <summary>Zerlegt HTML in Abschnitte. Zeilenumbrüche (br) werden zu "\n".</summary>
    public static List<Abschnitt> Lesen(string? html)
    {
        var abschnitte = new List<Abschnitt>();
        if (string.IsNullOrEmpty(html)) return abschnitte;

        // Aktuelles Aussehen; jedes öffnende Tag legt sich auf einen Stapel, das schließende nimmt es weg
        var stapel = new Stack<(string Tag, Abschnitt Vorher)>();
        var jetzt = new Abschnitt("");
        int pos = 0;

        void TextAnhaengen(string roh)
        {
            if (roh.Length == 0) return;
            string text = WebUtility.HtmlDecode(roh).Replace("\r", "").Replace("\n", "");   // echte Umbrüche nur über <br>
            if (text.Length > 0) abschnitte.Add(jetzt with { Text = text });
        }

        foreach (Match m in TagMuster.Matches(html))
        {
            TextAnhaengen(html[pos..m.Index]);
            pos = m.Index + m.Length;
            bool schliessend = m.Groups[1].Value == "/";
            string tag = m.Groups[2].Value.ToLowerInvariant();

            if (tag == "br") { abschnitte.Add(jetzt with { Text = "\n" }); continue; }
            if (tag is not ("b" or "strong" or "i" or "em" or "u" or "span" or "a"))
            {
                TextAnhaengen(m.Value);   // unbekanntes Tag: als Text zeigen
                continue;
            }

            if (schliessend)
            {
                // Bis zum passenden öffnenden Tag zurück (falsch verschachteltes HTML verzeihen)
                while (stapel.Count > 0)
                {
                    var (offen, vorher) = stapel.Pop();
                    jetzt = vorher;
                    if (offen == tag) break;
                }
                continue;
            }

            stapel.Push((tag, jetzt));
            jetzt = tag switch
            {
                "b" or "strong" => jetzt with { Fett = true },
                "i" or "em" => jetzt with { Kursiv = true },
                "u" => jetzt with { Unterstrichen = true },
                "a" => jetzt with
                {
                    Link = HrefMuster.Match(m.Groups[3].Value) is { Success: true } h
                           && WebUtility.HtmlDecode(h.Groups[1].Value) is var adresse && LinkErlaubt(adresse)
                           ? adresse.Trim() : jetzt.Link
                },
                _ => jetzt with
                {
                    Farbe = FarbMuster.Match(m.Groups[3].Value) is { Success: true } f ? f.Groups[1].Value.ToUpperInvariant() : jetzt.Farbe,
                    Groesse = GroesseMuster.Match(m.Groups[3].Value) is { Success: true } g && int.TryParse(g.Groups[1].Value, out int px)
                              && px is >= 6 and <= 40 ? px : jetzt.Groesse
                }
            };
        }
        TextAnhaengen(html[pos..]);
        return Zusammenlegen(abschnitte);
    }

    /// <summary>
    /// Setzt Abschnitte zu HTML zusammen. Ist nichts formatiert, kommt null heraus
    /// (dann braucht es kein HTML, der reine Text genügt).
    /// </summary>
    public static string? Schreiben(IEnumerable<Abschnitt> abschnitte)
    {
        // Verbotene Links (z. B. file:) gar nicht erst speichern
        var liste = Zusammenlegen(abschnitte.Select(a => a.Link != null && !LinkErlaubt(a.Link) ? a with { Link = null } : a));
        if (!liste.Any(a => a.IstFormatiert)) return null;

        var sb = new StringBuilder();
        foreach (var a in liste)
        {
            // Text Zeile für Zeile, dazwischen <br>
            var zeilen = a.Text.Split('\n');
            for (int i = 0; i < zeilen.Length; i++)
            {
                if (i > 0) sb.Append("<br>");
                if (zeilen[i].Length == 0) continue;
                string inhalt = WebUtility.HtmlEncode(zeilen[i]);
                if (a.Farbe != null || a.Groesse != null)
                {
                    var stil = new List<string>();
                    if (a.Farbe != null) stil.Add("color:" + a.Farbe);
                    if (a.Groesse != null) stil.Add($"font-size:{a.Groesse}px");
                    inhalt = $"<span style=\"{string.Join(";", stil)}\">{inhalt}</span>";
                }
                if (a.Unterstrichen) inhalt = $"<u>{inhalt}</u>";
                if (a.Kursiv) inhalt = $"<i>{inhalt}</i>";
                if (a.Fett) inhalt = $"<b>{inhalt}</b>";
                if (a.Link != null && LinkErlaubt(a.Link))
                    inhalt = $"<a href=\"{WebUtility.HtmlEncode(a.Link)}\">{inhalt}</a>";
                sb.Append(inhalt);
            }
        }
        return sb.ToString();
    }

    /// <summary>Nur der Text, ohne Formatierung ("\n" für neue Zeilen).</summary>
    public static string ZuText(string? html) => string.Concat(Lesen(html).Select(a => a.Text));

    /// <summary>Nachbar-Stücke mit gleichem Aussehen zu einem zusammenlegen (kürzeres HTML).</summary>
    private static List<Abschnitt> Zusammenlegen(IEnumerable<Abschnitt> abschnitte)
    {
        var ergebnis = new List<Abschnitt>();
        foreach (var a in abschnitte)
        {
            if (a.Text.Length == 0) continue;
            if (ergebnis.Count > 0 && ergebnis[^1].GleichesAussehen(a))
                ergebnis[^1] = ergebnis[^1] with { Text = ergebnis[^1].Text + a.Text };
            else
                ergebnis.Add(a);
        }
        return ergebnis;
    }
}
