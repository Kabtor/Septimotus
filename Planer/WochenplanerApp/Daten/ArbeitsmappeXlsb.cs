// =====================================================================
//  ArbeitsmappeXlsb.cs – Excel-Binärdatei (.xlsb) lesen, ohne Excel (1.475)
// =====================================================================
//  Die .xlsb ist wie die .xlsx eine Zip-Datei, nur stehen darin statt
//  XML-Dateien kleine Binärdateien (Format "BIFF12"). Jede besteht aus
//  lauter "Datensätzen" (Records): erst eine Nummer (was ist das?), dann
//  die Länge, dann die Daten. Wir lesen nur die wenigen Sorten, die für
//  Werte und Links nötig sind, alles andere wird übersprungen.
//    xl/workbook.bin            Liste der Blätter (Record 156)
//    xl/_rels/workbook.bin.rels welches Blatt in welcher Datei steht (XML)
//    xl/sharedStrings.bin       alle Texte (Record 19), Zellen verweisen per Nummer
//    xl/worksheets/sheetN.bin   Zeilen (Record 0) und Zellen (Records 1 bis 11)
//    xl/worksheets/_rels/...    Ziele der Links (XML), Links selbst: Record 494
//  Ergebnis sind dieselben Tabellenblätter wie bei Arbeitsmappe (.xlsx):
//  Text, Wert (Zahl/Datum als double) und Link je Zelle, Zeilen und
//  Spalten ab 1 wie in Excel. Formate (fett, Farben) werden nicht gelesen.
//  VBA-Vergleich: wie Open ... For Binary und Get #1, , wert – Byte für
//  Byte lesen, statt die Datei in Excel zu öffnen.
// =====================================================================

using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Wochenplaner.Daten;

public sealed class ArbeitsmappeXlsb : IArbeitsmappe
{
    private static readonly XNamespace PaketBez = "http://schemas.openxmlformats.org/package/2006/relationships";

    private readonly ZipArchive _zip;
    private readonly List<string> _texte = new();
    private readonly List<(string Name, string Datei)> _blaetter = new();

    public ArbeitsmappeXlsb(string datei)
    {
        // FileShare.ReadWrite: auch lesen, wenn jemand die Datei gerade in Excel offen hat
        var strom = new FileStream(datei, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        try { _zip = new ZipArchive(strom, ZipArchiveMode.Read); }
        catch (InvalidDataException)
        {
            strom.Dispose();
            throw new InvalidDataException("Die Datei ist keine .xlsb-Datei (oder beschädigt): " + datei);
        }
        if (_zip.GetEntry("xl/workbook.bin") == null)
        {
            _zip.Dispose();
            throw new InvalidDataException("Die Datei ist keine .xlsb-Datei (xl/workbook.bin fehlt): " + datei);
        }

        // Gemeinsame Texte (BrtSSTItem = 19): je ein Text, in der Reihenfolge der Nummern
        if (Bytes("xl/sharedStrings.bin") is { } sst)
            foreach (var (typ, daten) in Records(sst))
                if (typ == 19) _texte.Add(RichText(daten));

        // Blätter (BrtBundleSh = 156) und ihre Dateien
        var bez = Beziehungen("xl/_rels/workbook.bin.rels");
        foreach (var (typ, daten) in Records(Bytes("xl/workbook.bin")!))
        {
            if (typ != 156) continue;
            int pos = 8;                                  // hsState (4) + iTabID (4)
            string? relId = NullbarerText(daten, ref pos);
            string name = Text(daten, ref pos) ?? "";
            if (relId != null && bez.TryGetValue(relId, out var ziel))
                _blaetter.Add((name, Pfad("xl/", ziel)));
        }
    }

    public IEnumerable<string> Blaetter => _blaetter.Select(b => b.Name);

    public Arbeitsmappe.Tabellenblatt Blatt(string name)
    {
        string datei = _blaetter.First(b => b.Name == name).Datei;
        var werte = new Dictionary<(int Zeile, int Spalte), object>();
        var links = new Dictionary<(int, int), string>();
        var daten = Bytes(datei);
        if (daten == null) return new Arbeitsmappe.Tabellenblatt(werte, links);
        string relsDatei = Path.GetDirectoryName(datei)!.Replace('\\', '/') + "/_rels/" + Path.GetFileName(datei) + ".rels";
        var linkZiele = Beziehungen(relsDatei);

        int zeile = -1;   // BIFF12 zählt ab 0, Excel ab 1
        foreach (var (typ, d) in Records(daten))
        {
            switch (typ)
            {
                case 0:   // BrtRowHdr: neue Zeile
                    if (d.Length >= 4) zeile = BitConverter.ToInt32(d, 0);
                    break;
                case >= 1 and <= 11 or 62 when zeile >= 0 && d.Length >= 8:
                    int spalte = BitConverter.ToInt32(d, 0);   // danach 4 Bytes Formatnummer, Wert ab Byte 8
                    object? wert = ZellWert(typ, d);
                    if (wert != null) werte[(zeile + 1, spalte + 1)] = wert;
                    break;
                case 494:   // BrtHLink: Bereich + Beziehungs-Nummer (Ziel steht in der .rels-Datei)
                    if (d.Length < 16) break;
                    int z1 = BitConverter.ToInt32(d, 0), z2 = BitConverter.ToInt32(d, 4);
                    int s1 = BitConverter.ToInt32(d, 8), s2 = BitConverter.ToInt32(d, 12);
                    int pos = 16;
                    string? rel = NullbarerText(d, ref pos);
                    if (rel == null || !linkZiele.TryGetValue(rel, out var ziel)) break;
                    for (int z = z1; z <= z2 && z - z1 < 10000; z++)
                        for (int s = s1; s <= s2 && s - s1 < 1000; s++)
                            links[(z + 1, s + 1)] = ziel;
                    break;
            }
        }
        return new Arbeitsmappe.Tabellenblatt(werte, links);
    }

    /// <summary>Wert einer Zelle je nach Record-Sorte (null = leer).</summary>
    private object? ZellWert(int typ, byte[] d)
    {
        int pos = 8;
        switch (typ)
        {
            case 1: return null;                                              // BrtCellBlank: nur Format
            case 2: return d.Length >= 12 ? Rk(BitConverter.ToInt32(d, 8)) : null;   // BrtCellRk: Kurzzahl
            case 3: case 11: return d.Length > 8 ? new Arbeitsmappe.Tabellenblatt.Fehlerwert(FehlerText(d[8])) : null;   // Fehler
            case 4: case 10: return d.Length > 8 ? d[8] != 0 : null;          // BrtCellBool / BrtFmlaBool
            case 5: case 9: return d.Length >= 16 ? BitConverter.ToDouble(d, 8) : null;   // BrtCellReal / BrtFmlaNum
            case 6: case 8: return Text(d, ref pos);                         // BrtCellSt / BrtFmlaString
            case 7:                                                           // BrtCellIsst: Nummer des gemeinsamen Texts
                int i = d.Length >= 12 ? BitConverter.ToInt32(d, 8) : -1;
                return i >= 0 && i < _texte.Count ? _texte[i] : null;
            case 62: return RichText(d[8..]);                                 // BrtCellRString: Text mit Formatierung
            default: return null;
        }
    }

    /// <summary>
    /// RK-Zahl (platzsparende Zahl): Bit 0 = durch 100 teilen, Bit 1 = ganze Zahl (die oberen 30 Bit),
    /// sonst die oberen 30 Bit einer Kommazahl (double), Rest Nullen.
    /// </summary>
    internal static double Rk(int rk)
    {
        double wert = (rk & 2) != 0
            ? rk >> 2
            : BitConverter.Int64BitsToDouble((long)(uint)(rk & unchecked((int)0xFFFFFFFC)) << 32);
        return (rk & 1) != 0 ? wert / 100 : wert;
    }

    /// <summary>Fehlercode -> Text wie in Excel (englisch).</summary>
    internal static string FehlerText(byte code) => code switch
    {
        0x00 => "#NULL!", 0x07 => "#DIV/0!", 0x0F => "#VALUE!", 0x17 => "#REF!",
        0x1D => "#NAME?", 0x24 => "#NUM!", 0x2A => "#N/A", 0x2B => "#GETTING_DATA",
        _ => "#ERR" + code
    };

    // -----------------------------------------------------------------
    //  Records lesen
    // -----------------------------------------------------------------
    /// <summary>
    /// Alle Records einer Binärdatei: Nummer (1–2 Bytes) und Länge (1–4 Bytes), je 7 Bit pro Byte,
    /// das oberste Bit sagt "es kommt noch ein Byte". Danach die Daten.
    /// </summary>
    internal static IEnumerable<(int Typ, byte[] Daten)> Records(byte[] b)
    {
        int pos = 0;
        while (pos < b.Length)
        {
            int typ = 0;
            for (int i = 0; i < 2 && pos < b.Length; i++)
            {
                byte x = b[pos++];
                typ |= (x & 0x7F) << (7 * i);
                if ((x & 0x80) == 0) break;
            }
            int laenge = 0;
            for (int i = 0; i < 4 && pos < b.Length; i++)
            {
                byte x = b[pos++];
                laenge |= (x & 0x7F) << (7 * i);
                if ((x & 0x80) == 0) break;
            }
            if (laenge < 0 || pos + laenge > b.Length) yield break;   // abgeschnittene Datei: aufhören statt abstürzen
            var daten = new byte[laenge];
            Buffer.BlockCopy(b, pos, daten, 0, laenge);
            pos += laenge;
            yield return (typ, daten);
        }
    }

    /// <summary>XLWideString: Anzahl Zeichen (4 Bytes), dann UTF-16. null, wenn die Daten nicht reichen.</summary>
    private static string? Text(byte[] d, ref int pos)
    {
        if (pos + 4 > d.Length) return null;
        int n = BitConverter.ToInt32(d, pos);
        pos += 4;
        if (n < 0 || pos + 2L * n > d.Length) return null;
        string s = Encoding.Unicode.GetString(d, pos, 2 * n);
        pos += 2 * n;
        return s;
    }

    /// <summary>XLNullableWideString: wie Text, aber 0xFFFFFFFF = "kein Text".</summary>
    private static string? NullbarerText(byte[] d, ref int pos)
    {
        if (pos + 4 <= d.Length && BitConverter.ToUInt32(d, pos) == 0xFFFFFFFF) { pos += 4; return null; }
        return Text(d, ref pos);
    }

    /// <summary>RichStr (gemeinsamer Text): 1 Byte Kennzeichen, dann der Text (Formatierung danach wird ignoriert).</summary>
    private static string RichText(byte[] d)
    {
        int pos = 1;
        return Text(d, ref pos) ?? "";
    }

    // -----------------------------------------------------------------
    //  Zip und Beziehungen
    // -----------------------------------------------------------------
    private byte[]? Bytes(string name)
    {
        var eintrag = _zip.GetEntry(name);
        if (eintrag == null) return null;
        using var s = eintrag.Open();
        using var m = new MemoryStream();
        s.CopyTo(m);
        return m.ToArray();
    }

    /// <summary>Id -> Ziel aus einer .rels-Datei (XML wie bei der .xlsx).</summary>
    private Dictionary<string, string> Beziehungen(string name)
    {
        var eintrag = _zip.GetEntry(name);
        if (eintrag == null) return new();
        using var s = eintrag.Open();
        return XDocument.Load(s).Root?.Elements(PaketBez + "Relationship")
                   .Where(r => r.Attribute("Id") != null && r.Attribute("Target") != null)
                   .GroupBy(r => (string)r.Attribute("Id")!)
                   .ToDictionary(g => g.Key, g => (string)g.First().Attribute("Target")!) ?? new();
    }

    /// <summary>Ziel aus einer .rels-Datei zu einem Pfad im Zip ("/xl/..." oder "worksheets/...").</summary>
    private static string Pfad(string ordner, string ziel) =>
        ziel.StartsWith('/') ? ziel.TrimStart('/') : ordner + ziel;

    public void Dispose() => _zip.Dispose();
}
