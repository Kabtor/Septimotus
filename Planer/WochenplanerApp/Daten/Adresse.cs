// =====================================================================
//  Adresse.cs – Adresse im Ort-Feld erkennen und Karten-Link bauen (1.641)
// =====================================================================
//  Im Ort-Feld stehen oft Adressen in der Form „Ort, Straße Hausnummer“:
//      Musterdorf, Musterweg Str. 14
//      Neustadt, Am Feldrain 1
//      Beispielhausen, Poststr. 2A
//  Hat der Eintrag keinen eigenen Ort-Link, macht der Planer daraus beim
//  Laden einen Google-Maps-Link (Suche nach der Adresse). Gespeichert wird
//  nichts; ein von Hand gesetzter Link geht immer vor.
//  Google braucht dafür keinen Schlüssel (offizielle „Maps URLs“). Echte
//  Koordinaten bekommt man so nicht, Google sucht die Adresse beim Öffnen.
//  Seit 1.781 auch ohne Hausnummer („Musterdorf, Hauptstraße“), aber nur,
//  wenn der zweite Teil wie eine Straße aussieht (endet auf -straße, -str.,
//  -weg, -gasse, -platz … oder beginnt mit „Am“, „Im“, „Zur“ …). Sonst würde
//  aus „Musterdorf, Umspannwerk“ ein Link. Die Karte zeigt dann nur grob die
//  Straße, nicht das Haus.
//  Zusatz (Einstellung adresse_link_zusatz, z. B. ein Bundesland): wird
//  hinten angehängt, damit Google bei gleichnamigen Orten richtig sucht.
//  VBA-Vergleich: eine Function mit Like-Mustern, die einen Hyperlink-Text
//  zusammenbaut.
// =====================================================================

using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

public static class Adresse
{
    // Ort (Buchstaben, Leerzeichen, Bindestrich, Punkt), Komma, Straße (mit Buchstaben),
    // Leerzeichen, Hausnummer (Ziffern, evtl. Buchstabe oder -/ Bereich wie 3-5, 12a)
    private static readonly Regex Muster = new(
        @"^\s*(?<ort>[\p{L}][\p{L} .\-]{1,40}?)\s*,\s*(?<strasse>[\p{L}][\p{L}0-9 .\-ß]{1,50}?)\s+(?<nr>\d{1,4}\s?[a-zA-Z]?(\s?[-/]\s?\d{1,4}\s?[a-zA-Z]?)?)\s*$",
        RegexOptions.CultureInvariant);

    // 1.781: „Ort, Straße“ ohne Hausnummer. Der zweite Teil muss nach Straße klingen (VBA: Like "*straße" Or Like "Am *").
    private static readonly Regex OhneNummer = new(
        @"^\s*(?<ort>[\p{L}][\p{L} .\-]{1,40}?)\s*,\s*(?<strasse>[\p{L}][\p{L} .\-ß]{1,50}?)\s*$",
        RegexOptions.CultureInvariant);
    private static readonly Regex StrassenWort = new(
        @"^(?:(?:am|an der|an den|im|in der|in den|auf der|auf dem|auf den|zum|zur|beim|hinter der|unter der|ob der)\s+\p{L}.*"
        + @"|.*(?:stra(?:ß|ss)e|str\.?|weg|gasse|gässle|platz|ring|allee|steig|damm|ufer|anger|halde|leite|graben|steige|pfad|zeile|markt))$",
        RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

    /// <summary>Ist der Text (erste Zeile) eine Adresse „Ort, Straße Nr“ (seit 1.781 auch „Ort, Straße“)? Dann (Ort, Straße, Nr), Nr leer ohne Hausnummer, sonst null.</summary>
    public static (string Ort, string Strasse, string Nr)? Erkennen(string? text)
    {
        string? zeile = Texte.ErsteZeile(text);
        if (string.IsNullOrWhiteSpace(zeile)) return null;
        var m = Muster.Match(zeile);
        if (m.Success) return (m.Groups["ort"].Value.Trim(), m.Groups["strasse"].Value.Trim(), m.Groups["nr"].Value.Replace(" ", ""));
        m = OhneNummer.Match(zeile);
        if (m.Success && StrassenWort.IsMatch(m.Groups["strasse"].Value.Trim()))
            return (m.Groups["ort"].Value.Trim(), m.Groups["strasse"].Value.Trim(), "");
        return null;
    }

    /// <summary>Google-Maps-Link zur Adresse im Text, null = keine Adresse erkannt.</summary>
    public static string? KartenLink(string? text, string? zusatz = null)
    {
        if (Erkennen(text) is not { } a) return null;
        string suche = (a.Nr.Length > 0 ? $"{a.Strasse} {a.Nr}" : a.Strasse) + $", {a.Ort}" + (string.IsNullOrWhiteSpace(zusatz) ? "" : ", " + zusatz.Trim());
        return "https://www.google.com/maps/search/?api=1&query=" + Uri.EscapeDataString(suche);
    }
}
