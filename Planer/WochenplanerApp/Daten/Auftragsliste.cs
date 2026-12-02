// =====================================================================
//  Auftragsliste.cs – Auftragsnummer eintippen: Ordner suchen
// =====================================================================
//  Eine reine Zahl mit mindestens 5 Ziffern (Einstellung
//  auftragsordner_min_ziffern) gilt als (Teil einer) Auftragsnummer.
//  Gesucht wird ein Ordner, dessen Name die Zahl enthält, in den
//  Bereichsordnern (Einstellung auftragsordner_bereiche, lokal
//  synchronisierter OneDrive-Ordner oder Netzlaufwerk).
//  Wie der Ordnername zerlegt wird (Ort, Tätigkeit ...), steht seit 1.263
//  in Erweiterungen/Auftraege.cs: ohne Plugin wird der ganze Name die
//  Tätigkeit, ein Plugin kann ein eigenes Namensmuster liefern.
//  Eigene Nummernarten (z. B. "310-26" aus einer Excel-Liste) hängen
//  Plugins über Erweiterungen/Nachschlagen.cs ein.
//
//  Diese Datei kennt kein WPF. VBA-Vergleich: ein Modul mit Functions.
// =====================================================================

using System.IO;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ein gefundener Auftragsordner: Pfad, Name und die ganze Nummer im Namen.</summary>
public record OrdnerTreffer(string Pfad, string Name, string VolleNummer);

public static class Auftragssuche
{
    // -----------------------------------------------------------------
    //  Welche Art Nummer ist das?
    // -----------------------------------------------------------------

    /// <summary>Teil einer Auftragsnummer: nur Ziffern, mindestens minZiffern Stück.</summary>
    public static bool IstOrdnerNummer(string? text, int minZiffern) =>
        text != null && text.Trim().Length >= minZiffern && text.Trim().All(char.IsAsciiDigit);

    /// <summary>Ist das eine Web-Adresse (http/https)?</summary>
    public static bool IstLink(string? text) =>
        text != null && Uri.TryCreate(text.Trim(), UriKind.Absolute, out var u)
        && (u.Scheme == Uri.UriSchemeHttps || u.Scheme == Uri.UriSchemeHttp);

    /// <summary>
    /// Text für einen eingefügten Auftragslink: die (letzte) Nummer mit mindestens 6 Ziffern
    /// (minZiffern), z. B. aus ".../184-25M Markt Rettenbach 2100382558?d=..."
    /// -> "2100382558". Ohne solche Nummer: der Name des Ordners (letzter Teil).
    /// Die Zusatzangaben hinter dem ? werden nicht durchsucht (dort steht Zeichensalat).
    /// </summary>
    public static string NummerAusLink(string link, int minZiffern = 6)
    {
        string l = link.Trim();
        int frage = l.IndexOf('?');
        if (frage >= 0) l = l[..frage];
        try { l = Uri.UnescapeDataString(l); } catch { /* kaputtes %: so lassen */ }
        l = l.TrimEnd('/');

        var treffer = Regex.Matches(l, @"(?<!\d)\d{" + minZiffern + @",}(?!\d)");
        if (treffer.Count > 0) return treffer[^1].Value;
        string letzter = l[(l.LastIndexOf('/') + 1)..];
        return letzter.Length > 0 ? letzter : link.Trim();
    }

    // -----------------------------------------------------------------
    //  Auftragsordner suchen
    // -----------------------------------------------------------------

    /// <summary>
    /// Sucht in den Bereichsordnern Ordner, deren Name die Nummer
    /// enthält. Ein Treffer wird nicht weiter durchsucht; sonst geht es bis maxTiefe
    /// Ebenen nach unten (DAVSucheOrdner). Ordner ohne Zugriff werden übersprungen.
    /// </summary>
    public static List<OrdnerTreffer> OrdnerSuchen(IEnumerable<string> bereiche, string nummer, int maxTiefe)
    {
        string nr = nummer.Trim();
        var gefunden = new List<string>();

        void Suche(string pfad, int tiefe)
        {
            if (tiefe > maxTiefe) return;
            IEnumerable<string> unterordner;
            try { unterordner = Directory.EnumerateDirectories(pfad).ToList(); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return; }   // kein Zugriff: überspringen (VBA: On Error Resume Next)
            foreach (var ordner in unterordner)
            {
                if (Path.GetFileName(ordner).Contains(nr, StringComparison.Ordinal)) gefunden.Add(ordner);
                else Suche(ordner, tiefe + 1);
            }
        }

        foreach (var bereich in bereiche)
            if (Directory.Exists(bereich)) Suche(bereich, 1);
        return gefunden.Select(p => OrdnerZerlegen(p, nr)).ToList();
    }

    /// <summary>
    /// Ordner mit der ganzen Nummer, in der die eingegebene Nummer steckt
    /// (von der Fundstelle nach links und rechts, solange Ziffern kommen).
    /// Ort und Tätigkeit macht seit 1.263 Erweiterungen/Auftraege.cs (Muster aus einem Plugin).
    /// </summary>
    public static OrdnerTreffer OrdnerZerlegen(string pfad, string nummer)
    {
        string name = Path.GetFileName(pfad.TrimEnd('\\', '/'));
        string volleNr = nummer;
        int von = name.IndexOf(nummer, StringComparison.Ordinal);
        if (von >= 0)
        {
            int bis = von + nummer.Length - 1;
            while (von > 0 && char.IsAsciiDigit(name[von - 1])) von--;
            while (bis < name.Length - 1 && char.IsAsciiDigit(name[bis + 1])) bis++;
            volleNr = name[von..(bis + 1)];
        }
        return new OrdnerTreffer(pfad, name, volleNr);
    }

    /// <summary>
    /// SharePoint-Link zu einem lokalen Ordner (umgekehrt zu OneDrivePfad):
    /// lokaler Anfang -> SharePoint-Anfang, "\" -> "/", Leerzeichen -> %20.
    /// null, wenn der Ordner zu keiner Zuordnung passt.
    /// </summary>
    public static string? OrdnerLink(string pfad, List<(string SharePoint, string Lokal)> zuordnungen)
    {
        foreach (var (sharePoint, lokal) in zuordnungen)
        {
            string anfang = lokal.TrimEnd('\\') + "\\";
            if (!pfad.StartsWith(anfang, StringComparison.OrdinalIgnoreCase)) continue;
            string link = sharePoint.TrimEnd('/') + "/" + pfad[anfang.Length..];
            return link.Replace('\\', '/').Replace(" ", "%20");
        }
        return null;
    }
}
