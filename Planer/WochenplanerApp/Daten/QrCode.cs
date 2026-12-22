// =====================================================================
//  QrCode.cs – QR-Code selbst erzeugen, ohne Zusatzpaket (1.636)
// =====================================================================
//  Anwender 22.12.2026: Beim Darüberfahren über einen Link soll im
//  Tooltip ein QR-Code fürs Handy stehen (Web-Adresse, Telefon „tel:“,
//  E-Mail „mailto:“). Zusatzpakete sollen vermieden werden, darum
//  erzeugt der Planer den Code selbst nach dem QR-Standard (ISO 18004):
//    * Byte-Modus (UTF-8), Fehlerkorrektur M (15 % darf beschädigt sein),
//    * Versionen 1 bis 20 (bis 666 Bytes, reicht für lange SharePoint-Links),
//    * Reed-Solomon-Prüfwörter, alle 8 Masken, die beste wird genommen.
//  Ergebnis: ein Feld aus Ja/Nein (true = schwarzes Quadrat), ohne Rand.
//  VBA-Vergleich: wie ein Boolean-Array (Größe x Größe), das man danach
//  Zelle für Zelle schwarz einfärbt.
// =====================================================================

using System.Text;

namespace Wochenplaner.Daten;

public static class QrCode
{
    // Je Version (Fehlerkorrektur M): Prüfwörter je Block, Blöcke Gruppe 1, Datenwörter je Block Gruppe 1, Blöcke Gruppe 2 (je ein Datenwort mehr)
    private static readonly (int Ec, int B1, int D1, int B2)[] TabelleM =
    {
        (0, 0, 0, 0),
        (10, 1, 16, 0), (16, 1, 28, 0), (26, 1, 44, 0), (18, 2, 32, 0), (24, 2, 43, 0),
        (16, 4, 27, 0), (18, 4, 31, 0), (22, 2, 38, 2), (22, 3, 36, 2), (26, 4, 43, 1),
        (30, 1, 50, 4), (22, 6, 36, 2), (22, 8, 37, 1), (24, 4, 40, 5), (24, 5, 41, 5),
        (28, 7, 45, 3), (28, 10, 46, 1), (26, 9, 43, 4), (26, 3, 44, 11), (26, 3, 41, 13),
    };

    // Lage der Ausrichtungsmuster je Version
    private static readonly int[][] Ausrichtung =
    {
        Array.Empty<int>(), Array.Empty<int>(),
        new[] { 6, 18 }, new[] { 6, 22 }, new[] { 6, 26 }, new[] { 6, 30 }, new[] { 6, 34 },
        new[] { 6, 22, 38 }, new[] { 6, 24, 42 }, new[] { 6, 26, 46 }, new[] { 6, 28, 50 },
        new[] { 6, 30, 54 }, new[] { 6, 32, 58 }, new[] { 6, 34, 62 },
        new[] { 6, 26, 46, 66 }, new[] { 6, 26, 48, 70 }, new[] { 6, 26, 50, 74 },
        new[] { 6, 30, 54, 78 }, new[] { 6, 30, 56, 82 }, new[] { 6, 30, 58, 86 }, new[] { 6, 34, 62, 90 },
    };

    public const int HoechsteVersion = 20;

    /// <summary>Wie viele Datenwörter (Bytes) passen in diese Version?</summary>
    private static int Datenwoerter(int v) { var t = TabelleM[v]; return t.B1 * t.D1 + t.B2 * (t.D1 + 1); }

    /// <summary>
    /// QR-Code für einen Text. null = zu lang (über Version 20).
    /// maske: nur für Tests (0–7), sonst wählt das Programm die beste.
    /// </summary>
    public static bool[,]? Erzeugen(string text, int? maske = null)
    {
        byte[] daten = Encoding.UTF8.GetBytes(text);
        int version = 0;
        for (int v = 1; v <= HoechsteVersion; v++)
        {
            int bits = 4 + (v < 10 ? 8 : 16) + daten.Length * 8;
            if (bits <= Datenwoerter(v) * 8) { version = v; break; }
        }
        if (version == 0) return null;

        byte[] woerter = Bitstrom(daten, version);
        byte[] alles = MitPruefwoertern(woerter, version);

        int groesse = version * 4 + 17;
        var feld = new bool[groesse, groesse];          // [Zeile, Spalte]
        var fest = new bool[groesse, groesse];          // Funktionsmuster (nicht maskieren)
        FunktionsmusterZeichnen(feld, fest, version);
        DatenPlatzieren(feld, fest, alles);

        int beste = maske ?? -1;
        if (beste < 0)
        {
            int kleinste = int.MaxValue;
            for (int m = 0; m < 8; m++)
            {
                var probe = (bool[,])feld.Clone();
                Maskieren(probe, fest, m);
                FormatSchreiben(probe, fest, m);
                int p = Strafpunkte(probe);
                if (p < kleinste) { kleinste = p; beste = m; }
            }
        }
        Maskieren(feld, fest, beste);
        FormatSchreiben(feld, fest, beste);
        return feld;
    }

    // ---------------------------------------------------------------
    //  Bitstrom: Modus, Länge, Daten, Ende, Füllbytes
    // ---------------------------------------------------------------
    private static byte[] Bitstrom(byte[] daten, int version)
    {
        var bits = new List<bool>();
        void Anhaengen(int wert, int anzahl) { for (int i = anzahl - 1; i >= 0; i--) bits.Add(((wert >> i) & 1) != 0); }
        Anhaengen(0b0100, 4);                                   // Byte-Modus
        Anhaengen(daten.Length, version < 10 ? 8 : 16);         // Länge
        foreach (byte b in daten) Anhaengen(b, 8);
        int kapazitaet = Datenwoerter(version) * 8;
        Anhaengen(0, Math.Min(4, kapazitaet - bits.Count));     // Endekennung
        while (bits.Count % 8 != 0) bits.Add(false);
        var ergebnis = new List<byte>();
        for (int i = 0; i < bits.Count; i += 8)
        {
            int b = 0;
            for (int j = 0; j < 8; j++) b = (b << 1) | (bits[i + j] ? 1 : 0);
            ergebnis.Add((byte)b);
        }
        for (bool wechsel = true; ergebnis.Count < Datenwoerter(version); wechsel = !wechsel)
            ergebnis.Add(wechsel ? (byte)0xEC : (byte)0x11);
        return ergebnis.ToArray();
    }

    // ---------------------------------------------------------------
    //  Reed-Solomon: Blöcke bilden, Prüfwörter anhängen, verschränken
    // ---------------------------------------------------------------
    private static byte[] MitPruefwoertern(byte[] daten, int version)
    {
        var (ec, b1, d1, b2) = TabelleM[version];
        var bloecke = new List<byte[]>();
        int pos = 0;
        for (int i = 0; i < b1 + b2; i++)
        {
            int laenge = i < b1 ? d1 : d1 + 1;
            bloecke.Add(daten[pos..(pos + laenge)]);
            pos += laenge;
        }
        byte[] generator = Generator(ec);
        var pruef = bloecke.Select(b => Rest(b, generator)).ToList();

        var ergebnis = new List<byte>();
        for (int i = 0; i < d1 + 1; i++)
            foreach (var b in bloecke) if (i < b.Length) ergebnis.Add(b[i]);
        for (int i = 0; i < ec; i++)
            foreach (var p in pruef) ergebnis.Add(p[i]);
        return ergebnis.ToArray();
    }

    // Rechnen im Galois-Feld GF(256) mit dem Polynom 0x11D
    private static byte Mal(byte a, byte b)
    {
        int ergebnis = 0, x = a, y = b;
        while (y > 0)
        {
            if ((y & 1) != 0) ergebnis ^= x;
            x <<= 1;
            if ((x & 0x100) != 0) x ^= 0x11D;
            y >>= 1;
        }
        return (byte)ergebnis;
    }

    /// <summary>Generatorpolynom (x - α⁰)(x - α¹)…, Koeffizienten ohne den führenden 1.</summary>
    private static byte[] Generator(int grad)
    {
        var g = new byte[grad];
        g[grad - 1] = 1;
        byte wurzel = 1;
        for (int i = 0; i < grad; i++)
        {
            for (int j = 0; j < grad; j++)
            {
                g[j] = Mal(g[j], wurzel);
                if (j + 1 < grad) g[j] ^= g[j + 1];
            }
            wurzel = Mal(wurzel, 2);
        }
        return g;
    }

    private static byte[] Rest(byte[] daten, byte[] generator)
    {
        var rest = new byte[generator.Length];
        foreach (byte b in daten)
        {
            byte faktor = (byte)(b ^ rest[0]);
            Array.Copy(rest, 1, rest, 0, rest.Length - 1);
            rest[^1] = 0;
            for (int i = 0; i < rest.Length; i++) rest[i] ^= Mal(generator[i], faktor);
        }
        return rest;
    }

    // ---------------------------------------------------------------
    //  Feste Muster: Suchmuster, Taktlinien, Ausrichtung, Version
    // ---------------------------------------------------------------
    private static void FunktionsmusterZeichnen(bool[,] feld, bool[,] fest, int version)
    {
        int n = feld.GetLength(0);
        void Setzen(int spalte, int zeile, bool dunkel) { feld[zeile, spalte] = dunkel; fest[zeile, spalte] = true; }

        for (int i = 0; i < n; i++) { Setzen(6, i, i % 2 == 0); Setzen(i, 6, i % 2 == 0); }

        foreach (var (x, y) in new[] { (3, 3), (n - 4, 3), (3, n - 4) })
            for (int dy = -4; dy <= 4; dy++)
                for (int dx = -4; dx <= 4; dx++)
                {
                    int xx = x + dx, yy = y + dy;
                    if (xx < 0 || yy < 0 || xx >= n || yy >= n) continue;
                    int abstand = Math.Max(Math.Abs(dx), Math.Abs(dy));
                    Setzen(xx, yy, abstand != 2 && abstand != 4);
                }

        var lagen = Ausrichtung[version];
        for (int i = 0; i < lagen.Length; i++)
            for (int j = 0; j < lagen.Length; j++)
            {
                if ((i == 0 && j == 0) || (i == 0 && j == lagen.Length - 1) || (i == lagen.Length - 1 && j == 0)) continue;
                for (int dy = -2; dy <= 2; dy++)
                    for (int dx = -2; dx <= 2; dx++)
                        Setzen(lagen[i] + dx, lagen[j] + dy, Math.Max(Math.Abs(dx), Math.Abs(dy)) != 1);
            }

        FormatSchreiben(feld, fest, 0);   // Platz reservieren, richtige Werte kommen nach dem Maskieren

        if (version >= 7)
        {
            int rest = version;
            for (int i = 0; i < 12; i++) rest = (rest << 1) ^ ((rest >> 11) * 0x1F25);
            int bits = version << 12 | rest;
            for (int i = 0; i < 18; i++)
            {
                bool dunkel = ((bits >> i) & 1) != 0;
                int a = n - 11 + i % 3, b = i / 3;
                Setzen(a, b, dunkel);
                Setzen(b, a, dunkel);
            }
        }
    }

    /// <summary>Formatinformation (Fehlerkorrektur M + Maske) an beide Stellen schreiben.</summary>
    private static void FormatSchreiben(bool[,] feld, bool[,] fest, int maske)
    {
        int n = feld.GetLength(0);
        int daten = 0 << 3 | maske;   // M = 00
        int rest = daten;
        for (int i = 0; i < 10; i++) rest = (rest << 1) ^ ((rest >> 9) * 0x537);
        int bits = (daten << 10 | rest) ^ 0x5412;
        bool Bit(int i) => ((bits >> i) & 1) != 0;
        void Setzen(int spalte, int zeile, bool dunkel) { feld[zeile, spalte] = dunkel; fest[zeile, spalte] = true; }

        for (int i = 0; i <= 5; i++) Setzen(8, i, Bit(i));
        Setzen(8, 7, Bit(6));
        Setzen(8, 8, Bit(7));
        Setzen(7, 8, Bit(8));
        for (int i = 9; i < 15; i++) Setzen(14 - i, 8, Bit(i));
        for (int i = 0; i < 8; i++) Setzen(n - 1 - i, 8, Bit(i));
        for (int i = 8; i < 15; i++) Setzen(8, n - 15 + i, Bit(i));
        Setzen(8, n - 8, true);   // immer dunkles Modul
    }

    // ---------------------------------------------------------------
    //  Datenbits im Zickzack von unten rechts einsetzen
    // ---------------------------------------------------------------
    private static void DatenPlatzieren(bool[,] feld, bool[,] fest, byte[] woerter)
    {
        int n = feld.GetLength(0), i = 0;
        for (int rechts = n - 1; rechts >= 1; rechts -= 2)
        {
            if (rechts == 6) rechts = 5;
            for (int senkrecht = 0; senkrecht < n; senkrecht++)
                for (int j = 0; j < 2; j++)
                {
                    int x = rechts - j;
                    bool nachOben = ((rechts + 1) & 2) == 0;
                    int y = nachOben ? n - 1 - senkrecht : senkrecht;
                    if (fest[y, x] || i >= woerter.Length * 8) continue;
                    feld[y, x] = ((woerter[i >> 3] >> (7 - (i & 7))) & 1) != 0;
                    i++;
                }
        }
    }

    private static void Maskieren(bool[,] feld, bool[,] fest, int maske)
    {
        int n = feld.GetLength(0);
        for (int y = 0; y < n; y++)
            for (int x = 0; x < n; x++)
            {
                if (fest[y, x]) continue;
                bool kippen = maske switch
                {
                    0 => (x + y) % 2 == 0,
                    1 => y % 2 == 0,
                    2 => x % 3 == 0,
                    3 => (x + y) % 3 == 0,
                    4 => (x / 3 + y / 2) % 2 == 0,
                    5 => x * y % 2 + x * y % 3 == 0,
                    6 => (x * y % 2 + x * y % 3) % 2 == 0,
                    _ => ((x + y) % 2 + x * y % 3) % 2 == 0,
                };
                if (kippen) feld[y, x] = !feld[y, x];
            }
    }

    /// <summary>Strafpunkte nach dem Standard: je weniger, desto besser lesbar.</summary>
    private static int Strafpunkte(bool[,] f)
    {
        int n = f.GetLength(0), punkte = 0, dunkel = 0;
        for (int richtung = 0; richtung < 2; richtung++)
            for (int a = 0; a < n; a++)
            {
                int lauf = 1;
                for (int b = 1; b < n; b++)
                {
                    bool jetzt = richtung == 0 ? f[a, b] : f[b, a], vorher = richtung == 0 ? f[a, b - 1] : f[b - 1, a];
                    if (jetzt == vorher) { lauf++; if (lauf == 5) punkte += 3; else if (lauf > 5) punkte++; }
                    else lauf = 1;
                }
                for (int b = 0; b + 10 < n; b++)
                {
                    bool M(int k) => richtung == 0 ? f[a, b + k] : f[b + k, a];
                    bool muster1 = M(0) && !M(1) && M(2) && M(3) && M(4) && !M(5) && M(6) && !M(7) && !M(8) && !M(9) && !M(10);
                    bool muster2 = !M(0) && !M(1) && !M(2) && !M(3) && M(4) && !M(5) && M(6) && M(7) && M(8) && !M(9) && M(10);
                    if (muster1 || muster2) punkte += 40;
                }
            }
        for (int y = 0; y < n; y++)
            for (int x = 0; x < n; x++)
            {
                if (f[y, x]) dunkel++;
                if (y + 1 < n && x + 1 < n && f[y, x] == f[y, x + 1] && f[y, x] == f[y + 1, x] && f[y, x] == f[y + 1, x + 1]) punkte += 3;
            }
        int gesamt = n * n;
        punkte += Math.Abs(dunkel * 20 - gesamt * 10) / gesamt * 10;
        return punkte;
    }

    /// <summary>Lohnt ein QR-Code fürs Handy? Nur Web-Adressen, Telefon und E-Mail (nicht Ordner auf dem PC).</summary>
    public static bool FuersHandy(string? link) =>
        link != null && (link.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                         || link.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                         || link.StartsWith("tel:", StringComparison.OrdinalIgnoreCase)
                         || link.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase));
}
