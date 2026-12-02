// =====================================================================
//  OneDriveSuche.cs – den synchronisierten OneDrive-Ordner finden, auch
//  wenn er bei einem Kollegen anders heißt (1.182)
// =====================================================================
//  Wunsch 30.11.2026: Bei einem Kollegen ging die Auftragsliste nicht,
//  weil sein OneDrive-Pfad anders ist. Je nachdem, WAS man synchronisiert
//  hat, heißt der Ordner unter C:\Users\<name> verschieden:
//    nur den Ordner "General":   Firma\Team Aufträge - General\Aufträge\...
//    die ganze Bibliothek:       Firma\Team Aufträge - Dokumente\General\Aufträge\...
//    englisches Windows:         Firma\Team Aufträge - Documents\General\...
//    "Verknüpfung zu OneDrive":  OneDrive - Firma\General\Aufträge\...
//    nur einen Unterordner:      Firma\Team Aufträge - Liste\...
//  Steht der Pfad aus der Einstellung nicht auf der Festplatte, probiert
//  diese Klasse solche Varianten durch (nur Ordnernamen vergleichen, nichts
//  wird heruntergeladen) und merkt sich den Treffer bis zum Programmende.
//  VBA-Vergleich: wie eine Function, die mit Dir() mehrere Pfade ausprobiert.
// =====================================================================

using System.IO;

namespace Wochenplaner.Daten;

public static class OneDriveSuche
{
    private static readonly Dictionary<string, string?> Gemerkt = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Den Pfad so, wie er auf DIESEM Rechner wirklich liegt (Datei oder Ordner).
    /// Gibt es ihn genau so, kommt er unverändert zurück; findet sich keine Variante, auch.
    /// </summary>
    public static string Finden(string pfad, string benutzerordner, bool ordner)
    {
        pfad = pfad.Trim();
        if (pfad == "") return pfad;
        bool Da(string p) => ordner ? Directory.Exists(p) : File.Exists(p);
        try { if (Da(pfad)) return pfad; } catch { return pfad; }
        string schluessel = (ordner ? "D|" : "F|") + pfad;
        lock (Gemerkt) if (Gemerkt.TryGetValue(schluessel, out var g)) return g ?? pfad;
        string? treffer = null;
        try { treffer = Varianten(pfad, benutzerordner).FirstOrDefault(Da); } catch { }
        lock (Gemerkt) Gemerkt[schluessel] = treffer;
        return treffer ?? pfad;
    }

    /// <summary>Mögliche andere Orte, in der Reihenfolge, in der sie probiert werden.</summary>
    internal static IEnumerable<string> Varianten(string pfad, string benutzerordner)
    {
        string basis = benutzerordner.TrimEnd('\\', '/');
        if (!pfad.StartsWith(basis + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
            && !pfad.StartsWith(basis + "\\", StringComparison.OrdinalIgnoreCase)) yield break;
        // Teile nach dem Benutzerordner: [0] = "Firma", [1] = "Team Aufträge - General", [2..] = Rest
        var teile = pfad[(basis.Length + 1)..].Split('\\', '/').Where(t => t != "").ToArray();
        if (teile.Length < 2) yield break;
        string bibliothek = teile[1];
        var rest = teile[2..];
        int strich = bibliothek.LastIndexOf(" - ", StringComparison.Ordinal);
        string site = strich > 0 ? bibliothek[..strich] : bibliothek;          // "Team Aufträge"
        string unterordner = strich > 0 ? bibliothek[(strich + 3)..] : "";     // "General" oder "Dokumente"
        bool istBibliothek = unterordner is "Dokumente" or "Documents" or "Freigegebene Dokumente" or "Shared Documents";

        // Wurzeln: der Firmenordner aus dem Pfad ("Firma" oder "OneDrive - Firma"), dann alle
        // OneDrive-Ordner und Ordner mit dem Firmennamen im Benutzerordner
        var wurzeln = new List<string> { Path.Combine(basis, teile[0]) };
        string firma = teile[0].StartsWith("OneDrive - ", StringComparison.OrdinalIgnoreCase) ? teile[0][11..] : teile[0];
        try
        {
            foreach (var d in Directory.EnumerateDirectories(basis))
            {
                string n = Path.GetFileName(d);
                if ((n.StartsWith(firma, StringComparison.OrdinalIgnoreCase) || n.StartsWith("OneDrive", StringComparison.OrdinalIgnoreCase))
                    && !wurzeln.Contains(d, StringComparer.OrdinalIgnoreCase)) wurzeln.Add(d);
            }
        }
        catch { }

        string Pfad(string wurzel, params string[] teil) => Path.Combine(new[] { wurzel }.Concat(teil).ToArray());

        foreach (var w in wurzeln)
        {
            // 1. ganze Bibliothek synchronisiert: "<Site> - Dokumente\General\Rest"
            if (!istBibliothek && unterordner != "")
                foreach (var b in new[] { "Dokumente", "Documents", "Freigegebene Dokumente", "Shared Documents" })
                    yield return Pfad(w, new[] { $"{site} - {b}", unterordner }.Concat(rest).ToArray());
            // 2. andere Sprache der Bibliothek
            if (istBibliothek)
                foreach (var b in new[] { "Dokumente", "Documents", "Freigegebene Dokumente", "Shared Documents" })
                    yield return Pfad(w, new[] { $"{site} - {b}" }.Concat(rest).ToArray());
            // 3. nur einen tieferen Ordner synchronisiert: "<Site> - <Ordner>\Rest ab da"
            for (int i = 0; i < rest.Length - 1; i++)
                yield return Pfad(w, new[] { $"{site} - {rest[i]}" }.Concat(rest[(i + 1)..]).ToArray());
            // 4. als Verknüpfung (OneDrive - Firma\General\Rest oder OneDrive - Firma\<Ordner>\Rest)
            if (unterordner != "" && !istBibliothek) yield return Pfad(w, new[] { unterordner }.Concat(rest).ToArray());
            for (int i = 0; i < rest.Length - 1; i++)
                yield return Pfad(w, rest[i..]);
            // 5. dieselbe Bibliothek unter einer anderen Wurzel
            yield return Pfad(w, teile[1..]);
        }
    }

    /// <summary>Zuordnungen SharePoint -> lokal auf die Ordner umstellen, die es hier wirklich gibt.</summary>
    public static List<(string SharePoint, string Lokal)> VorOrt(List<(string SharePoint, string Lokal)> liste, string benutzerordner) =>
        liste.Select(z =>
        {
            string ohne = z.Lokal.TrimEnd('\\', '/');
            string gefunden = Finden(ohne, benutzerordner, ordner: true);
            return (z.SharePoint, gefunden == ohne ? z.Lokal : gefunden + (z.Lokal.EndsWith('\\') ? "\\" : ""));
        }).ToList();
}
