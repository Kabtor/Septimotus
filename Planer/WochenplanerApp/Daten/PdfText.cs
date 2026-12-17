// =====================================================================
//  PdfText.cs – Text aus einem PDF lesen, ohne Zusatzpaket (1.199)
// =====================================================================
//  Für den Auftragspool und Plugins: z. B. ein Arbeitsauftrag als
//  echtes Text-PDF (kein Scan). Ein PDF ist innen eine Liste von "Objekten";
//  die Seiten enthalten kleine Zeichenbefehle wie
//      74.9 694.9 Td (Baustellenanschrift:) Tj
//  = "gehe an Stelle x/y und schreibe diesen Text". Diese Datei liest
//  genau diese Befehle und liefert jedes Textstück mit Seite, x, y und
//  ob die Schrift fett ist. Gepackte Teile entpackt .NET selbst
//  (ZLibStream, wie eine Zip-Datei).
//
//  Was NICHT geht (und für Formular-PDFs meist nicht nötig ist):
//  verschlüsselte PDFs, Text in Bildern (Fotos, Scans), exotische
//  Schriftkodierungen. Dann kommt einfach weniger oder kein Text.
//
//  Außerdem: Ankreuzfelder des Formulars (AcroForm) mit Seite und Lage.
//
//  VBA-Vergleich: wie eine Textdatei mit Open ... For Binary lesen und
//  mit InStr/Mid zerlegen, nur mit etwas mehr Regeln.
// =====================================================================

using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ein Stück Text im PDF. Seite ab 1, y wächst nach oben (PDF-Art). Nr = Reihenfolge im PDF.</summary>
public record PdfStueck(int Seite, double X, double Y, string Text, bool Fett, int Nr);

/// <summary>Ein Formularfeld (Ankreuzfeld oder Textfeld) mit Lage auf der Seite.</summary>
public record PdfFeld(int Seite, double X, double Y, string Wert, bool IstKreuz);

public sealed class PdfText
{
    public List<PdfStueck> Stuecke { get; } = new();
    public List<PdfFeld> Felder { get; } = new();
    /// <summary>Notizen/Kommentare im PDF (z. B. rote Textfelder im Orientierungsplan), mit Seite.</summary>
    public List<(int Seite, string Text)> Notizen { get; } = new();
    public int Seiten { get; private set; }
    /// <summary>Objektnummern der Seiten in Seitenreihenfolge (für PdfVermerk.cs: Kommentare an eine Seite hängen).</summary>
    public IReadOnlyList<int> SeitenObjekte { get; private set; } = Array.Empty<int>();
    /// <summary>Wörterbuch eines Objekts als Text, z. B. "&lt;&lt; /Type /Page ... &gt;&gt;" (für PdfVermerk.cs).</summary>
    public string ObjektText(int nr) => Kopf(nr);

    // ---- Objekte -------------------------------------------------------
    private readonly byte[] _b;
    private readonly Dictionary<int, (int Start, int Ende)> _obj = new();   // Inhalt zwischen "obj" und "endobj"
    private static readonly Encoding Latin1 = Encoding.Latin1;

    private PdfText(byte[] daten) { _b = daten; }

    /// <summary>PDF-Datei lesen. Wirft bei kaputten Dateien eine Ausnahme.</summary>
    public static PdfText Lesen(string datei) => Lesen(File.ReadAllBytes(datei));

    public static PdfText Lesen(byte[] daten)
    {
        var p = new PdfText(daten);
        p.ObjekteFinden();
        p.SeitenLesen();
        return p;
    }

    /// <summary>Alle Objekte "12 0 obj ... endobj" merken (auch in Objekt-Strömen).</summary>
    private void ObjekteFinden()
    {
        string s = Latin1.GetString(_b);
        foreach (Match m in Regex.Matches(s, @"(?<![\d])(\d+)\s+(\d+)\s+obj\b"))
        {
            int nr = int.Parse(m.Groups[1].Value);
            int start = m.Index + m.Length;
            int ende = s.IndexOf("endobj", start, StringComparison.Ordinal);
            if (ende < 0) ende = s.Length;
            _obj[nr] = (start, ende);   // spätere Fassung (Nachträge) gewinnt
        }
        // Objekt-Ströme (PDF 1.5+): viele kleine Objekte gepackt in einem Strom
        foreach (int nr in _obj.Keys.ToList())
        {
            string kopf = Kopf(nr);
            if (!kopf.Contains("/ObjStm")) continue;
            var inhalt = StromDaten(nr);
            if (inhalt == null) continue;
            int n = ZahlWert(kopf, "/N") ?? 0, first = ZahlWert(kopf, "/First") ?? 0;
            string t = Latin1.GetString(inhalt);
            var zahlen = Regex.Matches(t[..Math.Min(first, t.Length)], @"\d+").Select(z => int.Parse(z.Value)).ToList();
            for (int i = 0; i + 1 < zahlen.Count && i / 2 < n; i += 2)
            {
                int von = first + zahlen[i + 1];
                int bis = i + 3 < zahlen.Count ? first + zahlen[i + 3] : t.Length;
                if (!_obj.ContainsKey(zahlen[i])) _gepackt[zahlen[i]] = t[von..Math.Min(bis, t.Length)];
            }
        }
    }
    private readonly Dictionary<int, string> _gepackt = new();

    /// <summary>Text eines Objekts bis "stream" (das Wörterbuch).</summary>
    private string Kopf(int nr)
    {
        if (_gepackt.TryGetValue(nr, out var g)) return g;
        if (!_obj.TryGetValue(nr, out var o)) return "";
        string s = Latin1.GetString(_b, o.Start, o.Ende - o.Start);
        int st = s.IndexOf("stream", StringComparison.Ordinal);
        return st >= 0 ? s[..st] : s;
    }

    /// <summary>Daten eines Stroms, entpackt (FlateDecode). null = keiner oder unbekannt gepackt.</summary>
    private byte[]? StromDaten(int nr)
    {
        if (!_obj.TryGetValue(nr, out var o)) return null;
        string kopf = Kopf(nr);
        int st = Suche(_b, "stream", o.Start, o.Ende);
        if (st < 0) return null;
        int start = st + 6;
        if (start < _b.Length && _b[start] == '\r') start++;
        if (start < _b.Length && _b[start] == '\n') start++;
        int laenge = -1;
        var lm = Regex.Match(kopf, @"/Length\s+(\d+)(\s+\d+\s+R)?");
        if (lm.Success)
        {
            laenge = int.Parse(lm.Groups[1].Value);
            if (lm.Groups[2].Success) laenge = int.TryParse(Kopf(laenge).Trim(), out int l2) ? l2 : -1;
        }
        if (laenge < 0 || start + laenge > _b.Length)
        {
            int ende = Suche(_b, "endstream", start, _b.Length);
            laenge = (ende < 0 ? o.Ende : ende) - start;
        }
        var roh = _b.AsSpan(start, laenge).ToArray();
        if (kopf.Contains("/FlateDecode") || kopf.Contains("/Fl "))
        {
            try
            {
                using var ein = new ZLibStream(new MemoryStream(roh), CompressionMode.Decompress);
                using var aus = new MemoryStream();
                ein.CopyTo(aus);
                return aus.ToArray();
            }
            catch (Exception) { return null; }   // kaputt oder anderes Verfahren
        }
        if (Regex.IsMatch(kopf, @"/Filter")) return null;   // andere Packverfahren können wir nicht
        return roh;
    }

    private static int Suche(byte[] b, string was, int von, int bis)
    {
        var w = Encoding.ASCII.GetBytes(was);
        int i = b.AsSpan(von, Math.Max(0, Math.Min(bis, b.Length) - von)).IndexOf(w);
        return i < 0 ? -1 : von + i;
    }

    private static int? ZahlWert(string kopf, string schluessel)
    {
        var m = Regex.Match(kopf, Regex.Escape(schluessel) + @"\s+(\d+)");
        return m.Success ? int.Parse(m.Groups[1].Value) : null;
    }

    /// <summary>Verweis "12 0 R" hinter einem Schlüssel; null = keiner.</summary>
    private static int? Verweis(string kopf, string schluessel)
    {
        var m = Regex.Match(kopf, Regex.Escape(schluessel) + @"\s+(\d+)\s+\d+\s+R");
        return m.Success ? int.Parse(m.Groups[1].Value) : null;
    }

    /// <summary>Wörterbuch hinter einem Schlüssel: direkt "&lt;&lt;...&gt;&gt;" oder über einen Verweis.</summary>
    private string Unterwoerterbuch(string kopf, string schluessel)
    {
        int i = kopf.IndexOf(schluessel, StringComparison.Ordinal);
        while (i >= 0 && i + schluessel.Length < kopf.Length && char.IsLetterOrDigit(kopf[i + schluessel.Length]))
            i = kopf.IndexOf(schluessel, i + 1, StringComparison.Ordinal);   // "/Font" nicht in "/FontFile" finden
        if (i < 0) return "";
        int j = i + schluessel.Length;
        while (j < kopf.Length && char.IsWhiteSpace(kopf[j])) j++;
        if (j + 1 < kopf.Length && kopf[j] == '<' && kopf[j + 1] == '<')
        {
            int tiefe = 0;
            for (int k = j; k + 1 < kopf.Length; k++)
            {
                if (kopf[k] == '<' && kopf[k + 1] == '<') { tiefe++; k++; }
                else if (kopf[k] == '>' && kopf[k + 1] == '>') { tiefe--; k++; if (tiefe == 0) return kopf[j..(k + 1)]; }
            }
            return kopf[j..];
        }
        var m = Regex.Match(kopf[j..], @"^(\d+)\s+\d+\s+R");
        return m.Success ? Kopf(int.Parse(m.Groups[1].Value)) : "";
    }

    // ---- Seiten --------------------------------------------------------

    private void SeitenLesen()
    {
        // Wurzel: /Root -> /Pages -> /Kids (Reihenfolge der Seiten)
        var seiten = new List<int>();
        int? wurzel = null;
        foreach (var nr in _obj.Keys.Concat(_gepackt.Keys))
        {
            string k = Kopf(nr);
            if (Regex.IsMatch(k, @"/Type\s*/Pages\b") && !k.Contains("/Parent")) { wurzel = nr; break; }
        }
        void Kinder(int nr, int tiefe)
        {
            if (tiefe > 30) return;
            string k = Kopf(nr);
            if (Regex.IsMatch(k, @"/Type\s*/Page\b")) { seiten.Add(nr); return; }
            var kids = Regex.Match(k, @"/Kids\s*\[([^\]]*)\]");
            if (!kids.Success) return;
            foreach (Match r in Regex.Matches(kids.Groups[1].Value, @"(\d+)\s+\d+\s+R")) Kinder(int.Parse(r.Groups[1].Value), tiefe + 1);
        }
        if (wurzel != null) Kinder(wurzel.Value, 0);
        if (seiten.Count == 0)   // Notlösung: Seiten in Dateireihenfolge
            seiten = _obj.Keys.Where(n => Regex.IsMatch(Kopf(n), @"/Type\s*/Page\b")).OrderBy(n => _obj[n].Start).ToList();
        Seiten = seiten.Count;
        SeitenObjekte = seiten;

        int laufNr = 0;
        for (int i = 0; i < seiten.Count; i++)
        {
            string kopf = Kopf(seiten[i]);
            var schriften = SchriftenLesen(kopf);
            var inhalt = new MemoryStream();
            var inh = Regex.Match(kopf, @"/Contents\s*(\[([^\]]*)\]|(\d+)\s+\d+\s+R)");
            if (inh.Success)
            {
                var nummern = inh.Groups[3].Success
                    ? new List<int> { int.Parse(inh.Groups[3].Value) }
                    : Regex.Matches(inh.Groups[2].Value, @"(\d+)\s+\d+\s+R").Select(r => int.Parse(r.Groups[1].Value)).ToList();
                foreach (int n in nummern)
                    if (StromDaten(n) is { } d) { inhalt.Write(d); inhalt.WriteByte((byte)'\n'); }
            }
            InhaltLesen(inhalt.ToArray(), i + 1, schriften, ref laufNr);
            FelderLesen(kopf, i + 1);
        }
    }

    // ---- Schriften -----------------------------------------------------

    private sealed class Schrift
    {
        public bool Fett;
        public bool ZweiByte;                                 // Type0 / Identity-H
        public bool Standard;                                 // Adobe StandardEncoding (ß = 0xFB ...)
        public Dictionary<int, string> Zeichen = new();      // aus /ToUnicode
    }

    private Dictionary<string, Schrift> SchriftenLesen(string seitenKopf)
    {
        var ergebnis = new Dictionary<string, Schrift>();
        string res = Unterwoerterbuch(seitenKopf, "/Resources");
        if (res.Length == 0)   // Ressourcen von der Eltern-Seite erben
            if (Verweis(seitenKopf, "/Parent") is { } eltern) res = Unterwoerterbuch(Kopf(eltern), "/Resources");
        string fonts = Unterwoerterbuch(res, "/Font");
        foreach (Match m in Regex.Matches(fonts, @"/([^\s/<>\[\]()]+)\s+(\d+)\s+\d+\s+R"))
        {
            string k = Kopf(int.Parse(m.Groups[2].Value));
            var s = new Schrift
            {
                Fett = Regex.IsMatch(k, @"/BaseFont\s*/[^\s/]*(Bold|Halbfett|Black|Heavy|Semibold)", RegexOptions.IgnoreCase),
                ZweiByte = k.Contains("/Type0"),
                // Ohne Angabe nutzen Type1-Schriften ihre eingebaute (meist Standard-)Kodierung
                Standard = !k.Contains("/Type0") && !k.Contains("WinAnsiEncoding") && !k.Contains("MacRomanEncoding")
                           && !k.Contains("/TrueType")
            };
            // /Differences: einzelne Codes mit Glyphennamen (z. B. 252 /udieresis)
            var enc = Unterwoerterbuch(k, "/Encoding");
            var diff = Regex.Match(enc, @"/Differences\s*\[([^\]]*)\]");
            if (diff.Success)
            {
                int code = 0;
                foreach (Match t in Regex.Matches(diff.Groups[1].Value, @"(\d+)|/([^\s/\[\]]+)"))
                {
                    if (t.Groups[1].Success) { code = int.Parse(t.Groups[1].Value); continue; }
                    if (Glyphe(t.Groups[2].Value) is { } g) s.Zeichen[code] = g;
                    code++;
                }
            }
            if (Verweis(k, "/ToUnicode") is { } tu && StromDaten(tu) is { } cmap)
                foreach (var (code, zeichen) in CMapLesen(Latin1.GetString(cmap))) s.Zeichen[code] = zeichen;
            ergebnis[m.Groups[1].Value] = s;
        }
        return ergebnis;
    }

    /// <summary>ToUnicode-Tabelle: welcher Code welches Zeichen ist.</summary>
    private static Dictionary<int, string> CMapLesen(string t)
    {
        var z = new Dictionary<int, string>();
        static string Uni(string hex)
        {
            var sb = new StringBuilder();
            for (int i = 0; i + 3 < hex.Length + 0 && i + 4 <= hex.Length; i += 4)
                sb.Append((char)Convert.ToInt32(hex.Substring(i, 4), 16));
            if (hex.Length == 2) sb.Append((char)Convert.ToInt32(hex, 16));
            return sb.ToString();
        }
        foreach (Match blk in Regex.Matches(t, @"beginbfchar(.*?)endbfchar", RegexOptions.Singleline))
            foreach (Match m in Regex.Matches(blk.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>"))
                z[Convert.ToInt32(m.Groups[1].Value, 16)] = Uni(m.Groups[2].Value);
        foreach (Match blk in Regex.Matches(t, @"beginbfrange(.*?)endbfrange", RegexOptions.Singleline))
        {
            foreach (Match m in Regex.Matches(blk.Groups[1].Value, @"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<([0-9A-Fa-f]+)>|\[([^\]]*)\])"))
            {
                int von = Convert.ToInt32(m.Groups[1].Value, 16), bis = Convert.ToInt32(m.Groups[2].Value, 16);
                if (bis - von > 5000) continue;
                if (m.Groups[4].Success)
                {
                    string start = Uni(m.Groups[4].Value);
                    if (start.Length == 0) continue;
                    for (int c = von; c <= bis; c++)
                        z[c] = start[..^1] + (char)(start[^1] + (c - von));
                }
                else
                {
                    var liste = Regex.Matches(m.Groups[5].Value, @"<([0-9A-Fa-f]*)>").Select(x => Uni(x.Groups[1].Value)).ToList();
                    for (int c = von; c <= bis && c - von < liste.Count; c++) z[c] = liste[c - von];
                }
            }
        }
        return z;
    }

    private static string Entschluesseln(byte[] roh, Schrift? s)
    {
        var sb = new StringBuilder();
        if (s is { ZweiByte: true })
        {
            for (int i = 0; i + 1 < roh.Length; i += 2)
            {
                int c = roh[i] << 8 | roh[i + 1];
                if (s.Zeichen.TryGetValue(c, out var u)) sb.Append(u);
                else if (c >= 32 && c < 0xFFFF) sb.Append((char)c);
            }
            return sb.ToString();
        }
        foreach (byte b in roh)
        {
            if (s != null && s.Zeichen.TryGetValue(b, out var u)) sb.Append(u);
            else sb.Append(s?.Standard == true ? StandardZeichen(b) : WinAnsi(b));
        }
        return sb.ToString();
    }

    /// <summary>Ein Byte als Zeichen (Windows-1252, deckt Standard- und WinAnsi-Kodierung für Deutsch ab).</summary>
    private static char WinAnsi(byte b) => b switch
    {
        0x80 => '€', 0x84 => '„', 0x93 => '“', 0x94 => '”', 0x91 => '‘', 0x92 => '’', 0x96 => '–', 0x97 => '—',
        0x95 => '•', 0x85 => '…', _ => (char)b
    };

    /// <summary>Adobe StandardEncoding: weicht oberhalb 127 (und bei ' `) von Windows ab.</summary>
    private static char StandardZeichen(byte b) => b switch
    {
        0x27 => '’', 0x60 => '‘', 0xA4 => '⁄', 0xA6 => 'ƒ', 0xA8 => '¤', 0xA9 => '\'', 0xAA => '“', 0xAC => '‹', 0xAD => '›',
        0xAE => 'ﬁ', 0xAF => 'ﬂ', 0xB1 => '–', 0xB2 => '†', 0xB3 => '‡', 0xB4 => '·', 0xB7 => '•', 0xB8 => '‚', 0xB9 => '„',
        0xBA => '”', 0xBC => '…', 0xBD => '‰', 0xC1 => '`', 0xC2 => '´', 0xC3 => 'ˆ', 0xC4 => '˜', 0xC5 => '¯', 0xC8 => '¨',
        0xD0 => '—', 0xE1 => 'Æ', 0xE3 => 'ª', 0xE8 => 'Ł', 0xE9 => 'Ø', 0xEA => 'Œ', 0xEB => 'º', 0xF1 => 'æ', 0xF5 => 'ı',
        0xF8 => 'ł', 0xF9 => 'ø', 0xFA => 'œ', 0xFB => 'ß', _ => (char)b
    };

    /// <summary>Die gängigen Glyphennamen für /Differences (Umlaute, ß, Satzzeichen).</summary>
    private static string? Glyphe(string name) => name switch
    {
        "adieresis" => "ä", "odieresis" => "ö", "udieresis" => "ü", "Adieresis" => "Ä", "Odieresis" => "Ö", "Udieresis" => "Ü",
        "germandbls" => "ß", "space" => " ", "endash" => "–", "emdash" => "—", "quotedblbase" => "„", "quotedblleft" => "“",
        "quotedblright" => "”", "quoteright" => "’", "quoteleft" => "‘", "bullet" => "•", "Euro" => "€", "section" => "§",
        "degree" => "°", "eacute" => "é", "egrave" => "è", "agrave" => "à", "ellipsis" => "…", "periodcentered" => "·",
        _ when name.Length == 1 => name,
        _ when name.StartsWith("uni") && name.Length == 7 && int.TryParse(name[3..], NumberStyles.HexNumber, null, out int u) => ((char)u).ToString(),
        _ => null
    };

    // ---- Seiteninhalt: die Zeichenbefehle ------------------------------

    private void InhaltLesen(byte[] inhalt, int seite, Dictionary<string, Schrift> schriften, ref int laufNr)
    {
        var stapel = new List<object>();      // Werte vor dem Befehl (Zahlen, Namen, Texte, Listen)
        double[] tm = { 1, 0, 0, 1, 0, 0 }, tlm = { 1, 0, 0, 1, 0, 0 }, ctm = { 1, 0, 0, 1, 0, 0 };
        var ctmStapel = new Stack<double[]>();
        double leading = 0, groesse = 1;
        Schrift? schrift = null;

        int i = 0, n = inhalt.Length;
        while (i < n)
        {
            byte c = inhalt[i];
            if (c is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t' or 0 or 12) { i++; continue; }
            if (c == '%') { while (i < n && inhalt[i] != '\n' && inhalt[i] != '\r') i++; continue; }
            if (c == '(') { stapel.Add(KlammerText(inhalt, ref i)); continue; }
            if (c == '<' && i + 1 < n && inhalt[i + 1] == '<')
            {   // Wörterbuch (z. B. bei BDC) überspringen
                int tiefe = 0;
                while (i + 1 < n) { if (inhalt[i] == '<' && inhalt[i + 1] == '<') { tiefe++; i += 2; } else if (inhalt[i] == '>' && inhalt[i + 1] == '>') { tiefe--; i += 2; if (tiefe == 0) break; } else i++; }
                stapel.Add("<<>>"); continue;
            }
            if (c == '<') { stapel.Add(HexText(inhalt, ref i)); continue; }
            if (c == '[') { stapel.Add(new List<object>()); i++; continue; }
            if (c == ']')
            {   // Liste schließen: alles seit dem letzten "[" hinein
                int start = stapel.FindLastIndex(o => o is List<object> l && l.Count == 0 && !_geschlossen.Contains(l));
                if (start >= 0)
                {
                    var liste = (List<object>)stapel[start];
                    liste.AddRange(stapel.Skip(start + 1));
                    stapel.RemoveRange(start + 1, stapel.Count - start - 1);
                    _geschlossen.Add(liste);
                }
                i++; continue;
            }
            if (c == '/')
            {
                int s0 = ++i;
                while (i < n && !Trenner(inhalt[i])) i++;
                stapel.Add("/" + Latin1.GetString(inhalt, s0, i - s0));
                continue;
            }
            if (c is (byte)'-' or (byte)'+' or (byte)'.' || (c >= '0' && c <= '9'))
            {
                int s0 = i++;
                while (i < n && (inhalt[i] is (byte)'.' or (byte)'-' || (inhalt[i] >= '0' && inhalt[i] <= '9'))) i++;
                double.TryParse(Latin1.GetString(inhalt, s0, i - s0), NumberStyles.Float, CultureInfo.InvariantCulture, out double z);
                stapel.Add(z);
                continue;
            }
            // Befehl
            int b0 = i;
            while (i < n && !Trenner(inhalt[i])) i++;
            if (i == b0) { i++; continue; }
            string befehl = Latin1.GetString(inhalt, b0, i - b0);
            if (befehl == "BI")
            {   // eingebettetes Bild überspringen
                int ei = Suche(inhalt, "EI", i, n);
                i = ei < 0 ? n : ei + 2;
                stapel.Clear(); continue;
            }

            double Z(int vonHinten) => stapel.Count >= vonHinten && stapel[^vonHinten] is double d ? d : 0;
            switch (befehl)
            {
                case "q": ctmStapel.Push((double[])ctm.Clone()); break;
                case "Q": if (ctmStapel.Count > 0) ctm = ctmStapel.Pop(); break;
                case "cm": ctm = Mal(new[] { Z(6), Z(5), Z(4), Z(3), Z(2), Z(1) }, ctm); break;
                case "BT": tm = new double[] { 1, 0, 0, 1, 0, 0 }; tlm = (double[])tm.Clone(); break;
                case "Tf":
                    groesse = Z(1);
                    schrift = stapel.Count >= 2 && stapel[^2] is string name && name.StartsWith('/') && schriften.TryGetValue(name[1..], out var sf) ? sf : null;
                    break;
                case "TL": leading = Z(1); break;
                case "Td": tlm = Mal(new double[] { 1, 0, 0, 1, Z(2), Z(1) }, tlm); tm = (double[])tlm.Clone(); break;
                case "TD": leading = -Z(1); goto case "Td";
                case "Tm": tlm = new[] { Z(6), Z(5), Z(4), Z(3), Z(2), Z(1) }; tm = (double[])tlm.Clone(); break;
                case "T*": tlm = Mal(new double[] { 1, 0, 0, 1, 0, -leading }, tlm); tm = (double[])tlm.Clone(); break;
                case "Tj": case "'": case "\"": case "TJ":
                {
                    if (befehl is "'" or "\"") { tlm = Mal(new double[] { 1, 0, 0, 1, 0, -leading }, tlm); tm = (double[])tlm.Clone(); }
                    var sb = new StringBuilder();
                    if (befehl == "TJ" && stapel.Count > 0 && stapel[^1] is List<object> teile)
                    {
                        foreach (var t in teile)
                        {
                            if (t is byte[] roh) sb.Append(Entschluesseln(roh, schrift));
                            else if (t is double abstand && abstand < -250) sb.Append(' ');   // großer Abstand = Leerzeichen
                        }
                    }
                    else if (stapel.Count > 0 && stapel[^1] is byte[] roh) sb.Append(Entschluesseln(roh, schrift));
                    string text = sb.ToString();
                    if (text.Length > 0)
                    {
                        var pos = Mal(tm, ctm);
                        Stuecke.Add(new PdfStueck(seite, Math.Round(pos[4], 2), Math.Round(pos[5], 2), text, schrift?.Fett == true, laufNr++));
                        // Breite kennen wir nicht: grob weiterrücken, damit Folgetext ohne Td dahinter liegt
                        tm[4] += 0.0001;
                    }
                    break;
                }
            }
            stapel.Clear();
            _geschlossen.Clear();
        }
    }
    private readonly HashSet<List<object>> _geschlossen = new(ReferenceEqualityComparer.Instance);

    private static bool Trenner(byte b) =>
        b is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t' or 0 or 12 or (byte)'(' or (byte)')' or (byte)'<' or (byte)'>'
          or (byte)'[' or (byte)']' or (byte)'{' or (byte)'}' or (byte)'/' or (byte)'%';

    private static double[] Mal(double[] a, double[] b) => new[]
    {
        a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]
    };

    /// <summary>Text in runden Klammern: (Hallo \(Welt\)) mit Escape-Zeichen.</summary>
    private static byte[] KlammerText(byte[] d, ref int i)
    {
        var aus = new List<byte>();
        int tiefe = 0;
        i++;   // "("
        while (i < d.Length)
        {
            byte c = d[i++];
            if (c == '\\' && i < d.Length)
            {
                byte e = d[i++];
                switch (e)
                {
                    case (byte)'n': aus.Add((byte)'\n'); break;
                    case (byte)'r': aus.Add((byte)'\r'); break;
                    case (byte)'t': aus.Add((byte)'\t'); break;
                    case (byte)'b': case (byte)'f': break;
                    case (byte)'\r': if (i < d.Length && d[i] == '\n') i++; break;
                    case (byte)'\n': break;
                    default:
                        if (e >= '0' && e <= '7')
                        {
                            int wert = e - '0';
                            for (int k = 0; k < 2 && i < d.Length && d[i] >= '0' && d[i] <= '7'; k++) wert = wert * 8 + (d[i++] - '0');
                            aus.Add((byte)wert);
                        }
                        else aus.Add(e);
                        break;
                }
                continue;
            }
            if (c == '(') tiefe++;
            else if (c == ')') { if (tiefe == 0) break; tiefe--; }
            aus.Add(c);
        }
        return aus.ToArray();
    }

    private static byte[] HexText(byte[] d, ref int i)
    {
        i++;
        var sb = new StringBuilder();
        while (i < d.Length && d[i] != '>') { if (Uri.IsHexDigit((char)d[i])) sb.Append((char)d[i]); i++; }
        i++;
        if (sb.Length % 2 == 1) sb.Append('0');
        return Convert.FromHexString(sb.ToString());
    }

    // ---- Formularfelder -------------------------------------------------

    private void FelderLesen(string seitenKopf, int seite)
    {
        var annots = Regex.Match(seitenKopf, @"/Annots\s*(\[([^\]]*)\]|(\d+)\s+\d+\s+R)");
        if (!annots.Success) return;
        string liste = annots.Groups[2].Success ? annots.Groups[2].Value : Kopf(int.Parse(annots.Groups[3].Value));
        foreach (Match r in Regex.Matches(liste, @"(\d+)\s+\d+\s+R"))
        {
            string k = Kopf(int.Parse(r.Groups[1].Value));
            if (Regex.IsMatch(k, @"/Subtype\s*/(FreeText|Text|Square|Circle|Callout|Highlight)\b"))
            {
                if (TextWert(k, "/Contents") is { Length: > 0 } notiz) Notizen.Add((seite, notiz));
                continue;
            }
            if (!k.Contains("/Widget")) continue;
            var rect = Regex.Match(k, @"/Rect\s*\[\s*([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)");
            if (!rect.Success) continue;
            double D(int g) => double.Parse(rect.Groups[g].Value, CultureInfo.InvariantCulture);
            // Art und Wert stehen am Widget oder am Eltern-Feld
            string feld = k;
            if (!feld.Contains("/FT") && Verweis(k, "/Parent") is { } el) feld = Kopf(el) + k;
            bool kreuz = Regex.IsMatch(feld, @"/FT\s*/Btn");
            string wert;
            if (kreuz)
            {
                var v = Regex.Match(feld, @"/(V|AS)\s*/([^\s/>]+)");
                wert = v.Success && v.Groups[2].Value != "Off" ? "X" : "";
            }
            else
            {
                var v = Regex.Match(feld, @"/V\s*\(((?:\\.|[^\\)])*)\)");
                wert = v.Success ? Regex.Unescape(v.Groups[1].Value.Replace("\\(", "(").Replace("\\)", ")")) : "";
            }
            Felder.Add(new PdfFeld(seite, Math.Min(D(1), D(3)), (D(2) + D(4)) / 2, wert, kreuz));
        }
    }

    /// <summary>Text hinter einem Schlüssel: (Text) oder &lt;FEFF...&gt; (UTF-16).</summary>
    private static string? TextWert(string kopf, string schluessel)
    {
        int i = kopf.IndexOf(schluessel, StringComparison.Ordinal);
        if (i < 0) return null;
        int j = i + schluessel.Length;
        while (j < kopf.Length && char.IsWhiteSpace(kopf[j])) j++;
        if (j >= kopf.Length || (kopf[j] != '(' && kopf[j] != '<')) return null;
        var bytes = Latin1.GetBytes(kopf[j..]);
        int k = 0;
        byte[] roh = bytes[0] == '(' ? KlammerText(bytes, ref k) : HexText(bytes, ref k);
        string t = roh.Length >= 2 && roh[0] == 0xFE && roh[1] == 0xFF
            ? Encoding.BigEndianUnicode.GetString(roh, 2, roh.Length - 2)
            : new string(roh.Select(WinAnsi).ToArray());
        return Regex.Replace(t.Replace("\r", "\n").Replace("\r\n", "\n"), @"[ \t]+", " ").Trim();
    }

    // ---- Auswerten -------------------------------------------------------

    /// <summary>Alle Textstücke einer Seite als Zeilen (oben nach unten, links nach rechts).</summary>
    public List<string> Zeilen(int seite)
    {
        var zeilen = new List<string>();
        var stuecke = Stuecke.Where(s => s.Seite == seite).OrderByDescending(s => s.Y).ThenBy(s => s.X).ThenBy(s => s.Nr).ToList();
        var akt = new List<PdfStueck>();
        void Raus()
        {
            if (akt.Count == 0) return;
            zeilen.Add(Verbinden(akt.OrderBy(s => Math.Round(s.X)).ThenBy(s => s.Nr)));
            akt.Clear();
        }
        foreach (var s in stuecke)
        {
            if (akt.Count > 0 && Math.Abs(akt[0].Y - s.Y) > 3) Raus();
            akt.Add(s);
        }
        Raus();
        return zeilen;
    }

    /// <summary>Ganzer Text aller Seiten (für die Suche im Pool).</summary>
    public string Volltext() =>
        string.Join("\n\n", Enumerable.Range(1, Seiten).Select(s => string.Join("\n", Zeilen(s)))).Trim();

    /// <summary>Stücke aneinanderhängen: gleicher Startpunkt = direkt dahinter (z. B. "R" + "ö" + "derer"), sonst Leerzeichen.</summary>
    private static string Verbinden(IEnumerable<PdfStueck> teile)
    {
        var sb = new StringBuilder();
        PdfStueck? vorher = null;
        foreach (var t in teile)
        {
            if (vorher != null && !(Math.Abs(vorher.X - t.X) < 0.5 && t.Nr == vorher.Nr + 1)
                && sb.Length > 0 && sb[^1] != ' ' && !t.Text.StartsWith(' '))
                sb.Append(' ');
            sb.Append(t.Text);
            vorher = t;
        }
        return Regex.Replace(sb.ToString(), @"\s+", " ").Trim();
    }

    private static string Norm(string s) => Regex.Replace(s, @"\s+", "").TrimEnd(':').ToLowerInvariant();

    /// <summary>
    /// Alle Stellen einer fetten Beschriftung. Beschriftungen können aus mehreren Stücken bestehen
    /// ("Ausf" + "ü" + "hrungszeitraum:"); das erste Stück steht für die Stelle.
    /// </summary>
    private List<PdfStueck> Beschriftungen(string beschriftung, bool nurFett = true)
    {
        string ziel = Norm(beschriftung);
        var kandidaten = Stuecke.Where(s => s.Fett || !nurFett).OrderBy(s => s.Nr).ToList();
        var gefunden = new List<PdfStueck>();
        for (int i = 0; i < kandidaten.Count; i++)
        {
            var sb = new StringBuilder();
            for (int j = i; j < kandidaten.Count && j < i + 6; j++)
            {
                if (j > i && (kandidaten[j].Seite != kandidaten[i].Seite || Math.Abs(kandidaten[j].Y - kandidaten[i].Y) > 3)) break;
                sb.Append(kandidaten[j].Text);
                string n = Norm(sb.ToString());
                if (n == ziel) { gefunden.Add(kandidaten[i]); break; }
                if (!ziel.StartsWith(n)) break;
            }
        }
        return gefunden;
    }

    /// <summary>
    /// Wert neben einer fetten Beschriftung (Formulartabelle): alle normalen Textstücke rechts davon
    /// in derselben Zeile bis zur nächsten Beschriftung, dazu Folgezeilen darunter (bis 2 Zeilen),
    /// solange dort keine neue Beschriftung steht. null = Beschriftung nicht gefunden.
    /// </summary>
    public string? Wert(string beschriftung, int? seite = null)
    {
        var label = Beschriftungen(beschriftung).FirstOrDefault(l => seite == null || l.Seite == seite);
        return label == null ? null : WertBei(label, beschriftung);
    }

    /// <summary>Wert einer Beschriftung, die mehrmals vorkommt ("Tel. Nr."): die in der Zeile einer anderen Beschriftung.</summary>
    public string? WertInZeile(string beschriftung, string zeilenBeschriftung)
    {
        var zeile = Beschriftungen(zeilenBeschriftung).FirstOrDefault();
        if (zeile == null) return null;
        var label = Beschriftungen(beschriftung).FirstOrDefault(l => l.Seite == zeile.Seite && Math.Abs(l.Y - zeile.Y) <= 3 && l.X > zeile.X);
        return label == null ? null : WertBei(label, beschriftung) is { Length: > 0 } w ? w : null;
    }

    private string WertBei(PdfStueck label, string beschriftung)
    {
        var aufSeite = Stuecke.Where(s => s.Seite == label.Seite).ToList();
        // nächste fette Beschriftung rechts in derselben Zeile = Ende des Werts
        double ende = aufSeite.Where(s => s.Fett && Math.Abs(s.Y - label.Y) <= 3 && s.X > label.X + 20
                                         && !Norm(beschriftung).StartsWith(Norm(s.Text)))
                              .Select(s => s.X).DefaultIfEmpty(double.MaxValue).Min();
        var werte = new List<PdfStueck>();
        werte.AddRange(aufSeite.Where(s => !s.Fett && Math.Abs(s.Y - label.Y) <= 3 && s.X > label.X && s.X < ende));
        // Folgezeilen (mehrzeilige Zelle)
        foreach (double y in aufSeite.Where(s => s.Y < label.Y - 3 && s.Y > label.Y - 30).Select(s => Math.Round(s.Y)).Distinct().OrderByDescending(y => y))
        {
            var zeile = aufSeite.Where(s => Math.Abs(s.Y - y) <= 1.5).ToList();
            if (zeile.Any(s => s.Fett && s.X < ende)) break;
            werte.AddRange(zeile.Where(s => !s.Fett && s.X > label.X && s.X < ende));
        }
        if (werte.Count == 0) return "";
        // Spaltenweise (x grob), darin von oben nach unten
        var sortiert = werte.OrderBy(s => Math.Round(s.X / 25)).ThenByDescending(s => Math.Round(s.Y)).ThenBy(s => s.Nr);
        return Verbinden(sortiert);
    }

    /// <summary>Text eines Formular-Textfelds rechts neben (oder in Höhe) einer Beschriftung; null = keins oder leer.</summary>
    public string? FeldNeben(string beschriftung)
    {
        foreach (var label in Beschriftungen(beschriftung, nurFett: false))
        {
            var feld = Felder.Where(f => !f.IstKreuz && f.Seite == label.Seite && f.X > label.X && Math.Abs(f.Y - label.Y) < 14)
                             .OrderBy(f => f.X).FirstOrDefault();
            if (feld != null) return feld.Wert.Trim() is { Length: > 0 } w ? w : null;
        }
        return null;
    }

    /// <summary>Beschriftung links neben einem Ankreuzfeld (Text in derselben Höhe).</summary>
    public string BeschriftungLinks(PdfFeld feld) =>
        Verbinden(Stuecke.Where(s => s.Seite == feld.Seite && s.X < feld.X && Math.Abs(s.Y - feld.Y) < 7)
                         .OrderBy(s => Math.Round(s.X)).ThenBy(s => s.Nr));
}
