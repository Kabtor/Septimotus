// =====================================================================
//  OneDrivePfad.cs – macht aus einem SharePoint-Link den lokalen Ordner
// =====================================================================
//  Im alten Planer öffnete ein Doppelklick auf "Produkt" den Auftrags-
//  ordner im Explorer (DoppelklickAuftragLink). Dazu wurde der SharePoint-
//  Link aus der Spalte "Auftrag" in den Pfad des lokal synchronisierten
//  OneDrive-Ordners umgebaut. Genau das macht diese Klasse.
//
//  Beispiel:
//    https://firma.sharepoint.com/:f:/r/sites/team/Shared%20Documents/Ablage/123
//    -> C:\Users\name\Firma\Team - Dokumente\Ablage\123
//
//  Welcher Link-Anfang zu welchem Ordner gehört, steht in der Tabelle
//  einstellung (onedrive_sharepoint_1 / onedrive_lokal_1, _2 ...). So kann
//  der Einteiler neue Bibliotheken ergänzen, ohne den Code zu ändern.
//
//  Wo ein fertiger Auftrag stattdessen liegen kann (Ausweichorte), bringt
//  ein Plugin mit (AusweichortHinzufuegen); der Kern kennt keine Ordnernamen.
//
//  Diese Klasse kennt kein WPF und schaut nicht selbst auf die Festplatte.
//  Sie liefert nur die möglichen Pfade; ob es sie gibt, prüft das Fenster.
//  VBA-Vergleich: wie eine Function, die nur mit Texten rechnet (Replace,
//  Split, InStr) und den fertigen Pfad zurückgibt.
// =====================================================================

namespace Wochenplaner.Daten;

public static class OneDrivePfad
{
    /// <summary>
    /// 1.269: Ausweichorte aus Plugins: bekommen den Ordner, liefern weitere Orte, an denen
    /// der Auftrag liegen kann (z. B. bei den fertigen Aufträgen). Reihenfolge = Probierreihenfolge.
    /// </summary>
    private static readonly List<Func<string, IEnumerable<string>>> _ausweichorte = new();
    public static void AusweichortHinzufuegen(Func<string, IEnumerable<string>> regel)
    {
        lock (_ausweichorte) _ausweichorte.Add(regel);
    }

    /// <summary>
    /// Liest die Paare "SharePoint-Anfang -> lokaler Ordner" aus den Einstellungswerten.
    /// {USERPROFILE} wird durch den Benutzerordner ersetzt (z. B. C:\Users\name).
    /// </summary>
    public static List<(string SharePoint, string Lokal)> Zuordnungen(
        Dictionary<string, string?> einstellungen, string benutzerordner)
    {
        var liste = new List<(string, string)>();
        for (int nr = 1; nr <= 20; nr++)
        {
            if (!einstellungen.TryGetValue($"onedrive_sharepoint_{nr}", out var sp) || string.IsNullOrWhiteSpace(sp)) continue;
            if (!einstellungen.TryGetValue($"onedrive_lokal_{nr}", out var lokal) || string.IsNullOrWhiteSpace(lokal)) continue;
            liste.Add((sp.Trim(), lokal.Trim().Replace("{USERPROFILE}", benutzerordner, StringComparison.OrdinalIgnoreCase)));
        }
        return liste;
    }

    /// <summary>
    /// Macht den Link "sauber": absolute Adresse, ohne "?…" am Ende,
    /// %20 -> Leerzeichen, %C3%A4 -> ä usw.
    /// </summary>
    /// <param name="server">z. B. "https://firma.sharepoint.com" (aus der ersten Zuordnung); leer = aus dem Link selbst.</param>
    public static string LinkBereinigen(string link, string server = "")
    {
        string l = link.Trim();
        if (server == "" && Uri.TryCreate(l, UriKind.Absolute, out var u)) server = u.GetLeftPart(UriPartial.Authority);

        // Relative Links wie im alten Planer ("../../../sites/...")
        if (l.StartsWith("../../../") && server != "") l = server + "/" + l[9..];

        // Manche Links haben einen doppelten Anfang, z. B.
        // ".../sites/team-Planer/:f:/r/sites/team/...". Ab ":f:/r/" neu aufbauen.
        int fr = l.IndexOf("/:f:/r/", StringComparison.Ordinal);
        if (fr > 0 && server != "") l = server + l[fr..];

        // Alles hinter dem ? weg (Zusatzangaben von SharePoint)
        int frage = l.IndexOf('?');
        if (frage >= 0) l = l[..frage];

        // %20, %C3%A4 ... zurück in normale Zeichen (wie die Replace-Kette im VBA)
        return Uri.UnescapeDataString(l);
    }

    /// <summary>
    /// Liefert die Ordner, in denen der Auftrag liegen kann, in der Reihenfolge,
    /// in der sie probiert werden: zuerst der eigentliche Ordner, dann der Ordner
    /// bei den fertigen Aufträgen. Leere Liste = Link passt zu keiner Zuordnung.
    /// </summary>
    public static List<string> MoeglicheOrdner(string link, List<(string SharePoint, string Lokal)> zuordnungen)
    {
        var ergebnis = new List<string>();
        string server = zuordnungen.Count > 0 && Uri.TryCreate(zuordnungen[0].SharePoint, UriKind.Absolute, out var u)
            ? u.GetLeftPart(UriPartial.Authority) : "";
        string sauber = LinkBereinigen(link, server);

        foreach (var (sharePoint, lokal) in zuordnungen)
        {
            if (!sauber.StartsWith(sharePoint, StringComparison.OrdinalIgnoreCase)) continue;

            // Anfang ersetzen, / -> \, abschließenden \ entfernen
            string pfad = (lokal + sauber[sharePoint.Length..]).Replace('/', '\\').TrimEnd('\\');
            ergebnis.Add(pfad);

            // Ausweichorte aus Plugins (z. B. der Auftrag ist inzwischen fertig und liegt woanders)
            List<Func<string, IEnumerable<string>>> regeln;
            lock (_ausweichorte) regeln = _ausweichorte.ToList();
            foreach (var regel in regeln)
            {
                try { ergebnis.AddRange(regel(pfad).Where(x => !ergebnis.Contains(x, StringComparer.OrdinalIgnoreCase))); }
                catch (Exception f) { Fehlerprotokoll.Schreiben("Ausweichort aus Plugin", f); }
            }

            break;   // erste passende Zuordnung gewinnt
        }
        return ergebnis;
    }
    /// <summary>
    /// 1.636: Rückweg für den QR-Code fürs Handy: lokaler Ordner -> Web-Adresse in SharePoint.
    /// Die Zuordnung mit dem längsten passenden lokalen Anfang gewinnt; der Rest wird mit /
    /// angehängt, Leerzeichen und Umlaute als %20, %C3%A4 usw. null = kein passender Anfang.
    /// Beispiel: C:\Users\name\Firma\Team - Dokumente\Ablage\123
    ///        -> https://firma.sharepoint.com/:f:/r/sites/team/Shared%20Documents/Ablage/123
    /// VBA-Vergleich: Replace(pfad, lokal, sharepoint) und danach "\" durch "/" ersetzen.
    /// </summary>
    public static string? WebAdresse(string lokalerOrdner, List<(string SharePoint, string Lokal)> zuordnungen)
    {
        string ordner = lokalerOrdner.TrimEnd('\\');
        (string SharePoint, string Lokal)? beste = null;
        foreach (var z in zuordnungen)
        {
            string lokal = z.Lokal.TrimEnd('\\');
            bool passt = ordner.Equals(lokal, StringComparison.OrdinalIgnoreCase)
                         || ordner.StartsWith(lokal + "\\", StringComparison.OrdinalIgnoreCase);
            if (passt && (beste == null || lokal.Length > beste.Value.Lokal.TrimEnd('\\').Length)) beste = z;
        }
        if (beste is not { } b) return null;
        string rest = ordner[b.Lokal.TrimEnd('\\').Length..].Replace('\\', '/');
        return AdresseKodieren(b.SharePoint.TrimEnd('/') + rest);
    }

    /// <summary>Zeichen, die in einer Web-Adresse nicht stehen dürfen (Leerzeichen, Umlaute, #, %), als %xx schreiben.</summary>
    private static string AdresseKodieren(string adresse)
    {
        var sb = new System.Text.StringBuilder();
        foreach (char c in adresse)
        {
            if (c < 128 && (char.IsLetterOrDigit(c) || "-._~/:!$&'()*+,;=@".Contains(c))) { sb.Append(c); continue; }
            foreach (byte b in System.Text.Encoding.UTF8.GetBytes(c.ToString())) sb.Append('%').Append(b.ToString("X2"));
        }
        return sb.ToString();
    }
}
