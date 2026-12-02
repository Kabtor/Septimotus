// =====================================================================
//  Arbeitsmappe.cs – Excel-Datei lesen, ohne Excel und ohne Zusatzpaket
// =====================================================================
//  Bis 1.262 Teil von Auftragsliste.cs. Seit 1.263 eigene Datei, damit
//  Plugins Excel-Listen lesen können (z. B. eine Auftragsliste).
//  Nur Text und Links, keine Formate. VBA-Vergleich: Workbooks.Open ohne
//  Excel – die .xlsx ist eine Zip-Datei mit XML-Dateien darin.
// =====================================================================

using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Wochenplaner.Daten;

// =====================================================================
//  Arbeitsmappe: liest eine .xlsx/.xlsm-Datei, nur Text und Links
// =====================================================================
//  Aufbau einer solchen Datei (Zip):
//    xl/workbook.xml            Liste der Blätter
//    xl/_rels/workbook.xml.rels welches Blatt in welcher Datei steht
//    xl/sharedStrings.xml       alle Texte (Zellen verweisen per Nummer darauf)
//    xl/worksheets/sheet1.xml   die Zellen eines Blatts
//    xl/worksheets/_rels/...    die Adressen der Links eines Blatts
// =====================================================================

public sealed class Arbeitsmappe : IDisposable
{
    private static readonly XNamespace Haupt = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Bez = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PaketBez = "http://schemas.openxmlformats.org/package/2006/relationships";

    private readonly ZipArchive _zip;
    private readonly List<string> _texte = new();
    private readonly List<(string Name, string Datei)> _blaetter = new();

    public Arbeitsmappe(string datei)
    {
        // FileShare.ReadWrite: auch lesen, wenn jemand die Liste gerade in Excel offen hat
        var strom = new FileStream(datei, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        try { _zip = new ZipArchive(strom, ZipArchiveMode.Read); }
        catch (InvalidDataException)
        {
            strom.Dispose();
            throw new InvalidDataException("Die Datei ist keine .xlsx/.xlsm-Datei (oder beschädigt): " + datei);
        }

        // Gemeinsame Texte
        if (Lade("xl/sharedStrings.xml") is { } texte)
            foreach (var si in texte.Root!.Elements(Haupt + "si"))
                _texte.Add(ZellText(si));

        // Blätter und ihre Dateien
        var bez = Lade("xl/_rels/workbook.xml.rels")?.Root?.Elements(PaketBez + "Relationship")
                  .ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!) ?? new();
        foreach (var blatt in Lade("xl/workbook.xml")?.Root?.Element(Haupt + "sheets")?.Elements(Haupt + "sheet") ?? [])
            if (bez.TryGetValue((string?)blatt.Attribute(Bez + "id") ?? "", out var ziel))
                _blaetter.Add(((string)blatt.Attribute("name")!, Pfad("xl/", ziel)));
    }

    public IEnumerable<string> Blaetter => _blaetter.Select(b => b.Name);

    public Tabellenblatt Blatt(string name)
    {
        string datei = _blaetter.First(b => b.Name == name).Datei;
        string relsDatei = Path.GetDirectoryName(datei)!.Replace('\\', '/') + "/_rels/" + Path.GetFileName(datei) + ".rels";
        var links = Lade(relsDatei)?.Root?.Elements(PaketBez + "Relationship")
                    .ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!) ?? new();
        return new Tabellenblatt(Lade(datei) ?? new XDocument(new XElement(Haupt + "worksheet")), _texte, links);
    }

    /// <summary>Text eines &lt;si&gt;- oder &lt;is&gt;-Elements (auch bei teilweise formatiertem Text).</summary>
    internal static string ZellText(XElement e) =>
        string.Concat(e.Descendants(Haupt + "t").Where(t => t.Parent?.Name.LocalName != "rPh").Select(t => t.Value));

    private XDocument? Lade(string name)
    {
        var eintrag = _zip.GetEntry(name);
        if (eintrag == null) return null;
        using var s = eintrag.Open();
        return XDocument.Load(s);
    }

    /// <summary>Ziel aus einer .rels-Datei zu einem Pfad im Zip ("/xl/..." oder "worksheets/...").</summary>
    private static string Pfad(string ordner, string ziel) =>
        ziel.StartsWith('/') ? ziel.TrimStart('/') : ordner + ziel;

    public void Dispose() => _zip.Dispose();

    // =================================================================
    //  Ein Tabellenblatt
    // =================================================================
    public sealed class Tabellenblatt
    {
        private readonly Dictionary<(int Zeile, int Spalte), (string Text, string? Formel)> _zellen = new();
        private readonly Dictionary<(int, int), string> _links = new();
        public int LetzteZeile { get; private set; }

        public Tabellenblatt(XDocument xml, List<string> texte, Dictionary<string, string> linkZiele)
        {
            // Geteilte Formeln (in Excel "nach unten gezogen"): nur die erste Zelle hat den Text
            var geteilt = new Dictionary<string, (int Zeile, int Spalte, string Formel)>();

            foreach (var c in xml.Descendants(Haupt + "c"))
            {
                if (!Adresse((string?)c.Attribute("r") ?? "", out int z, out int s)) continue;
                string typ = (string?)c.Attribute("t") ?? "n";
                string? v = c.Element(Haupt + "v")?.Value;
                string text = typ switch
                {
                    "s" => int.TryParse(v, out int i) && i >= 0 && i < texte.Count ? texte[i] : "",
                    "inlineStr" => c.Element(Haupt + "is") is { } inl ? ZellText(inl) : "",
                    "b" => v == "1" ? "WAHR" : "FALSCH",
                    "e" => "",
                    "str" => v ?? "",
                    _ => Zahl(v)
                };

                string? formel = null;
                if (c.Element(Haupt + "f") is { } f)
                {
                    string? si = (string?)f.Attribute("si");
                    if ((string?)f.Attribute("t") == "shared" && si != null)
                    {
                        if (f.Value.Length > 0) { geteilt[si] = (z, s, f.Value); formel = f.Value; }
                        else if (geteilt.TryGetValue(si, out var m)) formel = Verschieben(m.Formel, z - m.Zeile, s - m.Spalte);
                    }
                    else formel = f.Value;
                }

                if (text.Length == 0 && formel == null) continue;
                _zellen[(z, s)] = (text, formel);
                if (z > LetzteZeile) LetzteZeile = z;
            }

            // Echte Links (Einfügen > Link in Excel)
            foreach (var h in xml.Descendants(Haupt + "hyperlink"))
            {
                string? id = (string?)h.Attribute(Bez + "id");
                if (id == null || !linkZiele.TryGetValue(id, out var ziel)) continue;
                string bereich = (string?)h.Attribute("ref") ?? "";
                var teile = bereich.Split(':');
                if (!Adresse(teile[0], out int z1, out int s1)) continue;
                int z2 = z1, s2 = s1;
                if (teile.Length > 1) Adresse(teile[1], out z2, out s2);
                for (int z = z1; z <= z2; z++)
                    for (int s = s1; s <= s2; s++)
                        _links[(z, s)] = ziel;
            }
        }

        /// <summary>1.199: alle gefüllten Zellen einer Zeile (Spalte, Text), von links nach rechts.</summary>
        public List<(int Spalte, string Text)> ZeileTexte(int zeile) =>
            _zellen.Where(z => z.Key.Zeile == zeile && z.Value.Text.Trim().Length > 0)
                   .OrderBy(z => z.Key.Spalte).Select(z => (z.Key.Spalte, z.Value.Text.Trim())).ToList();

        /// <summary>Angezeigter Text einer Zelle ("" wenn leer).</summary>
        public string Text(int zeile, int spalte) => _zellen.TryGetValue((zeile, spalte), out var z) ? z.Text : "";

        /// <summary>Link einer Zelle: echter Link oder erstes Argument einer HYPERLINK-Formel.</summary>
        public string? Link(int zeile, int spalte)
        {
            if (_links.TryGetValue((zeile, spalte), out var link)) return link;
            if (_zellen.TryGetValue((zeile, spalte), out var z) && z.Formel != null) return HyperlinkAdresse(z.Formel);
            return null;
        }

        /// <summary>Spalte mit dieser Überschrift (Leerzeichen, Punkte, Bindestriche egal), sonst 0.</summary>
        public int SpalteMitKopf(int zeile, string kopf)
        {
            string gesucht = Normiert(kopf);
            foreach (var ((z, s), inhalt) in _zellen)
                if (z == zeile && Normiert(inhalt.Text) == gesucht) return s;
            return 0;
        }

        private static string Normiert(string s) =>
            new(s.ToLowerInvariant().Where(c => c is not (' ' or '-' or '.' or '\n' or '\r' or ' ')).ToArray());

        /// <summary>Zahl so, wie Excel sie meist zeigt: ganze Zahlen ohne Komma (SAP-Nummern!).</summary>
        private static string Zahl(string? v)
        {
            if (string.IsNullOrEmpty(v)) return "";
            if (!double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double d)) return v;
            if (Math.Abs(d) < 1e15 && d == Math.Floor(d)) return ((long)d).ToString(CultureInfo.InvariantCulture);
            return d.ToString(CultureInfo.GetCultureInfo("de-DE"));
        }

        // -------------------------------------------------------------
        //  HYPERLINK("https://..." & A5; "Text") auswerten
        // -------------------------------------------------------------
        //  Excel würde die Formel ausrechnen. Wir können einfache Fälle selbst:
        //  Texte in "..." und Zellen derselben Zeile, verbunden mit &.
        //  Alles Kompliziertere (andere Funktionen) ergibt keinen Link.
        private string? HyperlinkAdresse(string formel)
        {
            int pos = formel.IndexOf("HYPERLINK(", StringComparison.OrdinalIgnoreCase);
            if (pos < 0) return null;
            pos += "HYPERLINK(".Length;

            // Ende des ersten Arguments: Komma auf oberster Ebene oder schließende Klammer
            int tiefe = 0, ende = pos;
            bool inText = false;
            for (; ende < formel.Length; ende++)
            {
                char c = formel[ende];
                if (c == '"') inText = !inText;
                else if (inText) continue;
                else if (c == '(') tiefe++;
                else if (c == ')') { if (tiefe == 0) break; tiefe--; }
                else if (c == ',' && tiefe == 0) break;
            }
            return Ausrechnen(formel[pos..ende]);
        }

        private string? Ausrechnen(string ausdruck)
        {
            var ergebnis = new StringBuilder();
            foreach (var teil in TeileAmUnd(ausdruck))
            {
                string t = teil.Trim();
                if (t.Length >= 2 && t[0] == '"' && t[^1] == '"')
                    ergebnis.Append(t[1..^1].Replace("\"\"", "\""));
                else if (Adresse(t.Replace("$", ""), out int z, out int s))
                    ergebnis.Append(Text(z, s));
                else return null;   // zu kompliziert
            }
            return ergebnis.Length > 0 ? ergebnis.ToString() : null;
        }

        /// <summary>Teilt am &amp; auf, aber nicht innerhalb von "...".</summary>
        private static List<string> TeileAmUnd(string ausdruck)
        {
            var teile = new List<string>();
            var aktuell = new StringBuilder();
            bool inText = false;
            foreach (char c in ausdruck)
            {
                if (c == '"') inText = !inText;
                if (c == '&' && !inText) { teile.Add(aktuell.ToString()); aktuell.Clear(); }
                else aktuell.Append(c);
            }
            teile.Add(aktuell.ToString());
            return teile;
        }

        /// <summary>Geteilte Formel auf eine andere Zelle übertragen: relative Bezüge (ohne $) verschieben.</summary>
        private static readonly Regex Bezug = new(@"(?<![A-Za-z0-9_!.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])", RegexOptions.Compiled);

        internal static string Verschieben(string formel, int zeilen, int spalten)
        {
            // Nur außerhalb von "..." ersetzen: an den Anführungszeichen aufteilen, jeder zweite Teil ist Text
            var teile = formel.Split('"');
            for (int i = 0; i < teile.Length; i += 2)
                teile[i] = Bezug.Replace(teile[i], m =>
                {
                    int sp = SpalteNr(m.Groups[2].Value), ze = int.Parse(m.Groups[4].Value);
                    if (m.Groups[1].Value != "$") sp += spalten;
                    if (m.Groups[3].Value != "$") ze += zeilen;
                    return m.Groups[1].Value + SpalteName(sp) + m.Groups[3].Value + ze;
                });
            return string.Join("\"", teile);
        }

        /// <summary>"C12" -> Zeile 12, Spalte 3.</summary>
        internal static bool Adresse(string a, out int zeile, out int spalte)
        {
            zeile = spalte = 0;
            var m = Regex.Match(a.Trim(), @"^([A-Za-z]{1,3})(\d+)$");
            if (!m.Success) return false;
            spalte = SpalteNr(m.Groups[1].Value.ToUpperInvariant());
            zeile = int.Parse(m.Groups[2].Value);
            return true;
        }

        private static int SpalteNr(string buchstaben) => buchstaben.Aggregate(0, (n, c) => n * 26 + (c - 'A' + 1));

        private static string SpalteName(int nr)
        {
            string s = "";
            for (; nr > 0; nr = (nr - 1) / 26) s = (char)('A' + (nr - 1) % 26) + s;
            return s;
        }
    }
}
