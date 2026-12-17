// =====================================================================
//  PdfVermerk.cs  –  Kleine Vermerke (Kommentare) in ein PDF schreiben
// =====================================================================
//  Für Plugins, z. B. um in einem Aufmaß-PDF abzuhaken, was übertragen
//  wurde (grün), und zu markieren, wo es Probleme gab (rot).
//
//  Es wird NICHTS am vorhandenen Inhalt geändert. Das PDF bekommt hinten
//  einen "Nachtrag" angehängt (so speichern auch Acrobat und PDF-XChange
//  Kommentare): neue Kommentar-Objekte, die betroffenen Seiten mit einer
//  erweiterten Kommentarliste (/Annots) und ein neues Verzeichnis (xref),
//  je nach Original klassisch ("xref"-Tabelle) oder als xref-Strom.
//  Die Kommentare sind normale "FreeText"-Kommentare und lassen sich in
//  jedem PDF-Programm ansehen, verschieben oder löschen.
//
//  Ohne zusätzliches Paket, wie PdfText.cs.
//  VBA-Vergleich: wie ein Kommentar an einer Excel-Zelle: der Zellinhalt
//  bleibt, oben drauf liegt ein Zettel.
// =====================================================================

using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ein Vermerk: Seite (ab 1), Rechteck in PDF-Punkten (links, unten, rechts, oben), Text, ok = grün, sonst rot.</summary>
public sealed record PdfNotiz(int Seite, double X1, double Y1, double X2, double Y2, string Text, bool Ok);

public static class PdfVermerk
{
    private static readonly Encoding Latin1 = Encoding.Latin1;
    private static string Z(double d) => d.ToString("0.##", CultureInfo.InvariantCulture);

    /// <summary>
    /// Vermerke an die Datei anhängen. Eine Sicherung ist nicht nötig: der alte Inhalt bleibt im
    /// Nachtrag-Verfahren unverändert vorne in der Datei. autor = Name, der im PDF-Programm als
    /// Verfasser des Kommentars steht.
    /// </summary>
    public static void Anhaengen(string datei, IReadOnlyList<PdfNotiz> notizen, string autor = "Wochenplaner")
    {
        if (notizen.Count == 0) return;
        byte[] alt = File.ReadAllBytes(datei);
        byte[] neu = Nachtrag(alt, notizen, autor);
        // Erst in eine Hilfsdatei schreiben, dann ersetzen (falls mittendrin etwas schiefgeht)
        string tmp = datei + ".tmp";
        File.WriteAllBytes(tmp, neu);
        File.Move(tmp, datei, overwrite: true);
    }

    /// <summary>Die Datei mit Nachtrag als Bytes (zum Testen ohne Datei).</summary>
    public static byte[] Nachtrag(byte[] alt, IReadOnlyList<PdfNotiz> notizen, string autor = "Wochenplaner")
    {
        var pdf = PdfText.Lesen(alt);
        string text = Latin1.GetString(alt);

        // --- letztes Verzeichnis finden: "startxref <zahl>" am Ende ---
        var sx = Regex.Matches(text, @"startxref\s+(\d+)");
        if (sx.Count == 0) throw new InvalidDataException("Im PDF fehlt das Verzeichnis (startxref).");
        int altXref = int.Parse(sx[^1].Groups[1].Value);
        bool klassisch = text.AsSpan(altXref).TrimStart().StartsWith("xref");
        string trailer;
        if (klassisch)
        {
            int t = text.IndexOf("trailer", altXref, StringComparison.Ordinal);
            trailer = t < 0 ? "" : text[t..Math.Min(text.Length, t + 2000)];
        }
        else
        {
            int ende = text.IndexOf("stream", altXref, StringComparison.Ordinal);
            trailer = ende < 0 ? "" : text[altXref..ende];
        }
        int size = int.Parse(Regex.Match(trailer, @"/Size\s+(\d+)").Groups[1].Value);
        string root = Regex.Match(trailer, @"/Root\s+\d+\s+\d+\s+R").Value;
        string info = Regex.Match(trailer, @"/Info\s+\d+\s+\d+\s+R").Value;
        string id = Regex.Match(trailer, @"/ID\s*\[[^\]]*\]").Value;
        if (root.Length == 0) throw new InvalidDataException("Im PDF fehlt der Verweis auf den Katalog (/Root).");

        var aus = new MemoryStream();
        aus.Write(alt);
        if (alt.Length > 0 && alt[^1] != '\n') aus.WriteByte((byte)'\n');
        var versatz = new SortedDictionary<int, long>();   // Objektnummer -> Position in der Datei
        void Obj(int nr, string inhalt, byte[]? strom = null)
        {
            versatz[nr] = aus.Position;
            var kopf = Latin1.GetBytes($"{nr} 0 obj\n{inhalt}\n");
            aus.Write(kopf);
            if (strom != null)
            {
                aus.Write(Latin1.GetBytes("stream\n"));
                aus.Write(strom);
                aus.Write(Latin1.GetBytes("\nendstream\n"));
            }
            aus.Write(Latin1.GetBytes("endobj\n"));
        }

        int naechste = size;
        // Schrift für die Ansicht (einmal für alle Kommentare)
        int helv = naechste++, zapf = naechste++;
        Obj(helv, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
        Obj(zapf, "<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>");

        foreach (var gruppe in notizen.GroupBy(n => n.Seite))
        {
            if (gruppe.Key < 1 || gruppe.Key > pdf.SeitenObjekte.Count) continue;
            int seitenNr = pdf.SeitenObjekte[gruppe.Key - 1];
            var neueKommentare = new List<int>();
            foreach (var n in gruppe)
            {
                string farbe = n.Ok ? "0 0.45 0" : "0.8 0 0";
                double b = n.X2 - n.X1, h = n.Y2 - n.Y1;
                // Ansicht (Appearance): Rahmen, Häkchen/Kreuz (ZapfDingbats 4 = ✔, 8 = ✘) und Text
                string zeichen = n.Ok ? "4" : "8";
                string ap = $"q 1 1 0.85 rg 0 0 {Z(b)} {Z(h)} re f Q q {farbe} RG 0.6 w 0.3 0.3 {Z(b - 0.6)} {Z(h - 0.6)} re S Q\n" +
                            $"BT {farbe} rg /ZaDb 8 Tf 2 {Z(h / 2 - 3)} Td ({zeichen}) Tj ET\n" +
                            $"BT {farbe} rg /Helv 7.5 Tf 12 {Z(h / 2 - 2.6)} Td ({PdfString(n.Text)}) Tj ET";
                byte[] apDaten = Latin1.GetBytes(ap);
                int apNr = naechste++;
                Obj(apNr, $"<< /Type /XObject /Subtype /Form /BBox [0 0 {Z(b)} {Z(h)}] /Resources << /Font << /Helv {helv} 0 R /ZaDb {zapf} 0 R >> >> /Length {apDaten.Length} >>", apDaten);
                int anNr = naechste++;
                Obj(anNr, $"<< /Type /Annot /Subtype /FreeText /Rect [{Z(n.X1)} {Z(n.Y1)} {Z(n.X2)} {Z(n.Y2)}] " +
                          $"/Contents {Utf16((n.Ok ? "✓ " : "✗ ") + n.Text)} /T {Utf16(autor)} /F 4 " +
                          $"/DA (/Helv 7.5 Tf {farbe} rg) /C [{farbe}] /P {seitenNr} 0 R /M (D:{DateTime.Now:yyyyMMddHHmmss}) " +
                          $"/AP << /N {apNr} 0 R >> >>");
                neueKommentare.Add(anNr);
            }

            // Seite neu schreiben: gleiche Nummer, alte Kommentare + neue
            string seite = pdf.ObjektText(seitenNr).Trim();
            string refs = string.Join(" ", neueKommentare.Select(k => $"{k} 0 R"));
            var annDirekt = Regex.Match(seite, @"/Annots\s*\[([^\]]*)\]");
            var annVerweis = Regex.Match(seite, @"/Annots\s+(\d+)\s+\d+\s+R");
            if (annDirekt.Success)
                seite = seite[..annDirekt.Index] + $"/Annots [{annDirekt.Groups[1].Value.Trim()} {refs}]" + seite[(annDirekt.Index + annDirekt.Length)..];
            else if (annVerweis.Success)
            {
                string liste = pdf.ObjektText(int.Parse(annVerweis.Groups[1].Value)).Trim().Trim('[', ']');
                seite = seite[..annVerweis.Index] + $"/Annots [{liste} {refs}]" + seite[(annVerweis.Index + annVerweis.Length)..];
            }
            else
            {
                int ende = seite.LastIndexOf(">>", StringComparison.Ordinal);
                if (ende < 0) throw new InvalidDataException("Seite im PDF nicht lesbar.");
                seite = seite[..ende] + $" /Annots [{refs}] " + seite[ende..];
            }
            Obj(seitenNr, seite);
        }

        // --- neues Verzeichnis ---
        long xrefPos;
        if (klassisch)
        {
            xrefPos = aus.Position;
            var sb = new StringBuilder("xref\n");
            foreach (var (start, anzahl) in Bloecke(versatz.Keys))
            {
                sb.Append($"{start} {anzahl}\n");
                for (int i = start; i < start + anzahl; i++) sb.Append($"{versatz[i]:D10} 00000 n\r\n");
            }
            sb.Append($"trailer\n<< /Size {naechste} {root} {info} {id} /Prev {altXref} >>\nstartxref\n{xrefPos}\n%%EOF\n");
            aus.Write(Latin1.GetBytes(sb.ToString()));
        }
        else
        {
            // Verzeichnis als Strom (wie im Original). Es bekommt selbst auch eine Nummer.
            int xrefNr = naechste++;
            xrefPos = aus.Position;
            versatz[xrefNr] = xrefPos;
            var daten = new MemoryStream();
            foreach (var (nr, pos) in versatz)
            {
                daten.WriteByte(1);
                daten.WriteByte((byte)(pos >> 24)); daten.WriteByte((byte)(pos >> 16)); daten.WriteByte((byte)(pos >> 8)); daten.WriteByte((byte)pos);
                daten.WriteByte(0); daten.WriteByte(0);
            }
            string index = string.Join(" ", Bloecke(versatz.Keys).Select(b => $"{b.Start} {b.Anzahl}"));
            var d = daten.ToArray();
            aus.Write(Latin1.GetBytes($"{xrefNr} 0 obj\n<< /Type /XRef /Size {naechste} {root} {info} {id} /Prev {altXref} /W [1 4 2] /Index [{index}] /Length {d.Length} >>\nstream\n"));
            aus.Write(d);
            aus.Write(Latin1.GetBytes($"\nendstream\nendobj\nstartxref\n{xrefPos}\n%%EOF\n"));
        }
        return aus.ToArray();
    }

    /// <summary>Fortlaufende Nummern zu Blöcken zusammenfassen: 5,6,7,12 -> (5,3),(12,1).</summary>
    private static IEnumerable<(int Start, int Anzahl)> Bloecke(IEnumerable<int> nummern)
    {
        int start = -1, anzahl = 0;
        foreach (int n in nummern)
        {
            if (start >= 0 && n == start + anzahl) { anzahl++; continue; }
            if (start >= 0) yield return (start, anzahl);
            start = n; anzahl = 1;
        }
        if (start >= 0) yield return (start, anzahl);
    }

    /// <summary>Text für einen PDF-Textbefehl (WinAnsi), Klammern und \ maskiert, unbekannte Zeichen als "?".</summary>
    private static string PdfString(string t)
    {
        var sb = new StringBuilder();
        foreach (char c in t)
        {
            if (c is '(' or ')' or '\\') sb.Append('\\').Append(c);
            else if (c < 256) sb.Append(c);
            else sb.Append(c switch { '–' => '-', '„' or '“' or '”' => '"', '’' => '\'', '€' => '?', _ => '?' });
        }
        return sb.ToString();
    }

    /// <summary>Text als UTF-16 mit BOM in Hex-Schreibweise (für /Contents, damit ✓ und Umlaute stimmen).</summary>
    private static string Utf16(string t) =>
        "<FEFF" + string.Concat(Encoding.BigEndianUnicode.GetBytes(t).Select(b => b.ToString("X2"))) + ">";
}
