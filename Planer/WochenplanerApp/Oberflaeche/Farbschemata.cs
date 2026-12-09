// =====================================================================
//  Farbschemata.cs – 25 Farbschemata als Rahmenstile (1.119, aus dem CD-Thread,
//  CorporateDesign/Farbschemata/farbschemata.json). Je Schema fünf Farben:
//  Leiste, Knopf, Akzent, Hell, Zusatz. Daraus baut Bauen() einen ganzen Rahmenstil,
//  die Schrift wird nach Kontrast gewählt (Weiß oder fast Schwarz).
//  Im Designs-Fenster stehen sie in einer eigenen Gruppe "Farbschemata".
//  VBA-Vergleich: eine Tabelle mit Farbwerten, aus der eine Schleife die Formate setzt.
// =====================================================================
using System.Windows;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public static class Farbschemata
{
    public const string Gruppe = "Farbschema";   // nicht mehr benutzt (1.124: normale Listen)

    /// <summary>Ein Schema (Farben aus dem CD-Thread) und der Charakter des Designs daraus (1.124):
    /// eigener Name, hell oder dunkel, Rundung, Schrift, flach, Großbuchstaben, Farbe des Spaltenkopfs.</summary>
    private sealed record Schema(int Nr, string Name, string Leiste, string Knopf, string Akzent, string Hell, string Zusatz,
                                 string Design, bool HellerRahmen, double Rundung, string Schrift, bool Flach, bool Gross, string Kopf);

    private static readonly Schema[] Liste =
    {
        new( 1, "Farbenfroh und ausgewogen", "#264653", "#2A9D8F", "#E2725B", "#F4F1DE", "#E9C46A", "Petrol & Terrakotta", false, 6, "Segoe UI", false, false, "knopf"),
        new( 2, "Leuchtende Akzentfarben", "#1B1B3A", "#3A86FF", "#FF5A1F", "#DDE8FF", "#8338EC", "Neon-Nacht", false, 10, "Bahnschrift", false, false, "leiste"),
        new( 3, "Natürlich und erdig", "#3E2C1C", "#6B7F3A", "#87AFC7", "#EFE6D2", "#8B5E3C", "Waldboden", true, 4, "Georgia", false, false, "leiste"),
        new( 4, "Kühl und frisch", "#002395", "#2F4FB8", "#50C878", "#E6F2FA", "#A8E6CF", "Kaiserblau", false, 2, "Segoe UI", true, false, "knopf"),
        new( 5, "Kühn und lebendig", "#13294B", "#1E6FD9", "#FF4F4F", "#EAFBF9", "#40E0D0", "Koralle & Türkis", true, 12, "Segoe UI Variable Display, Segoe UI", false, false, "leiste"),
        new( 6, "Zinnoberrot und Russisch Grün", "#111111", "#679267", "#E34234", "#EDEDED", "#A52A2A", "Zinnober", false, 0, "Bahnschrift", false, true, "leiste"),
        new( 7, "Stilvoll und anspruchsvoll", "#2F3640", "#5D6D7E", "#4682B4", "#F2F3F4", "#D5D8DC", "Stahl", true, 3, "Calibri", true, false, "leiste"),
        new( 8, "Lila Farbtöne und Schattierungen", "#3B2528", "#7C4848", "#796878", "#EEE8F1", "#B38B8B", "Toskana", true, 6, "Cambria", false, false, "knopf"),
        new( 9, "Tiefes Violett und Blau", "#2E0854", "#191970", "#1F8FFF", "#ECE9F7", "#6A3FA0", "Mitternacht", false, 8, "Segoe UI", false, false, "leiste"),
        new(10, "Zeitgemäß und kühn", "#1D1D1D", "#5A5A5A", "#E63946", "#F1F1F1", "#FF8FAB", "Schwarz-Rot", false, 0, "Bahnschrift SemiCondensed, Arial Narrow", false, true, "leiste"),
        new(11, "Lebendig und einladend", "#836953", "#E4717A", "#ADFF2F", "#FAF7F5", "#C4C3D0", "Bonbon", true, 14, "Segoe UI", false, false, "knopf"),
        new(12, "Auffallend und einfach", "#100C08", "#2C2C2C", "#7DF9FF", "#FFFFFF", "#6E6E6E", "Elektro", false, 2, "Segoe UI", false, false, "leiste"),
        new(13, "Rot und lebendig", "#560319", "#A4123F", "#E75480", "#ECECEC", "#D3D3D3", "Scharlach", false, 4, "Segoe UI", false, false, "knopf"),
        new(14, "Kunstvoll und kreativ", "#1B2A6B", "#E34234", "#DAA520", "#EFDFBB", "#F3CF7A", "Atelier", true, 6, "Georgia", false, false, "leiste"),
        new(15, "Elegant und doch nahbar", "#00147E", "#E0115F", "#E0AC8D", "#FBF3EE", "#F2D3C2", "Rubin & Puder", true, 10, "Cambria", false, false, "leiste"),
        new(16, "Elegant und futuristisch", "#2A3439", "#0F52BA", "#FFCC99", "#E5E4E2", "#B5651D", "Saphir", false, 6, "Segoe UI Variable Display, Segoe UI", false, false, "knopf"),
        new(17, "Innovativ und kühn", "#1C1C1C", "#00A86B", "#FF5A36", "#2E2E2E", "#FFE302", "Jade & Orange", false, 0, "Bahnschrift", false, false, "leiste"),
        new(18, "Texturiert und dynamisch", "#3C1414", "#36454F", "#DB7093", "#F3ECEE", "#8A4B3A", "Siena", false, 4, "Calibri", false, false, "knopf"),
        new(19, "Minimalistisch und doch warm", "#8B8589", "#D1BEA8", "#DA614E", "#F0EAD6", "#5E585B", "Eierschale", true, 8, "Calibri", true, false, "leiste"),
        new(20, "Lebendig und gestochen scharf", "#301934", "#7851A9", "#DE3163", "#F1ECF7", "#483D8B", "Cerise", false, 8, "Segoe UI", false, false, "knopf"),
        new(21, "Sauber und energiegeladen", "#4F86F7", "#9966CC", "#87CEEB", "#FFFFFF", "#2B4C9E", "Blaubeere", true, 12, "Segoe UI", false, false, "leiste"),
        new(22, "Unternehmen und Traditionelle", "#123524", "#2F4F4F", "#8BA8B7", "#F1F3F1", "#8B5A2B", "Kontor", true, 2, "Cambria", true, false, "leiste"),
        new(23, "Blau und erfrischend", "#0F2F52", "#26619C", "#66DDDD", "#EAF6FB", "#5E9BD6", "Lapislazuli", false, 6, "Segoe UI", false, false, "knopf"),
        new(24, "Sauber und modern", "#317873", "#3AB09E", "#DBE9F4", "#FFFFFF", "#1F4D4A", "Myrte", true, 8, "Segoe UI Variable Display, Segoe UI", false, false, "leiste"),
        new(25, "Lebendig und elegant", "#483D8B", "#0096FF", "#FF69B4", "#EAF3FB", "#93CCEA", "Kornblume", true, 10, "Segoe UI", false, false, "leiste"),
    };

    /// <summary>
    /// 1.124: Echte Komplett-Designs mit Hilfe der Schemas (Wunsch: "keine Farbschemata, echte Komplett-Designs").
    /// Jedes hat einen eigenen Namen und Charakter (hell/dunkel, Rundung, Schrift, flach, Spaltenkopf),
    /// die Wochentage kommen aus den Schemafarben (so dunkel, dass die Schrift weiß bleibt),
    /// Plangruppen und Org werden in die Farbtöne des Schemas umgefärbt.
    /// </summary>
    public static IEnumerable<KomplettDesign> Komplett() => Basis().Concat(Abwandlungen());

    /// <summary>
    /// 1.129: Abwandlungen fertiger Designs (Wunsch): "Myrte Nacht" = Plan wie Myrte,
    /// Rahmen und Zell-Knöpfe wie Zero Day (fast schwarz mit Neonrand), nur in Myrte-Grün.
    /// </summary>
    private static IEnumerable<KomplettDesign> Abwandlungen()
    {
        var myrte = Basis().First(k => k.Name == "Myrte");
        var w = myrte.Werte.Kopie();
        w.Rahmen = "Myrte Nacht";
        w.Schrift = "Segoe UI Variable Display, Segoe UI";
        w.Kopf = "#102423"; w.KopfSchrift = "#5FE0C8";
        w.OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" };
        w.ZellKnoepfe = new() { "Org", "Fahrzeug" };
        w.ZellKnopfRand = "#3AB09E"; w.ZellKnopfRundung = 6; w.OrgPassend = true;
        yield return new KomplettDesign("Myrte Nacht", "Plan wie Myrte, Rahmen wie Zero Day: fast schwarz mit mintgrünem Neonrand, Org und Fahrzeug als Knöpfe",
                                        w, myrte.Regel);
    }

    private static IEnumerable<KomplettDesign> Basis() => Liste.Select(s =>
    {
        string D(string hex) => Dunkel(hex);
        var toene = new[] { s.Knopf, s.Akzent, s.Zusatz }.Where(x => Saettigung(x) > 0.15).Select(Farbton).ToArray();
        string kopf = s.Kopf == "knopf" ? D(s.Knopf) : s.Leiste;
        return new KomplettDesign(s.Design,
            (s.HellerRahmen ? "Hell" : "Dunkel") + ", " + s.Schrift.Split(',')[0] + (s.Flach ? ", flach" : "") +
            " – aus dem Farbschema „" + s.Name + "“",
            Extras(s.Design, new EigenesDesign
            {
                Rahmen = s.Design, Grunddesign = "Standard", Flach = s.Flach,
                Schrift = s.Schrift == "Segoe UI" ? null : s.Schrift,
                Kopf = kopf, KopfSchrift = Lesbar(kopf), Linie = Mischen(s.Hell, s.Leiste, s.Flach ? 0.45 : 0.3),
                Markierung = Mischen(s.Hell, s.Akzent, 0.35), MeStrich = s.Akzent, AktiveZeile = s.Akzent, OhneAv = s.Zusatz,
                Farben = new()
                {
                    ["farbe_montag"] = D(s.Knopf), ["farbe_dienstag"] = D(s.Akzent), ["farbe_mittwoch"] = D(s.Zusatz),
                    ["farbe_donnerstag"] = D(Mischen(s.Knopf, s.Leiste, 0.4)), ["farbe_freitag"] = D(Mischen(s.Akzent, s.Leiste, 0.4)),
                    ["farbe_samstag"] = D(Mischen(s.Leiste, "#808080", 0.3)), ["farbe_sonntag"] = D(s.Leiste),
                    ["farbe_bereitschaft_name"] = D(s.Akzent), ["farbe_doppelbelegung"] = "#FF6A6A",
                    ["farbe_tag_schrift"] = "#FFFFFF"
                }
            }),
            toene.Length == 0 ? null : new TonRegel { Toene = toene, Faktor = 0.8 });
    });

    /// <summary>So lange abdunkeln, bis weiße Schrift gut lesbar ist (Helligkeit höchstens 120).</summary>
    private static string Dunkel(string hex)
    {
        for (int i = 0; i < 20 && Y(hex) > 120; i++) hex = Mischen(hex, "#000000", 0.1);
        return hex;
    }

    private static double Y(string hex) { var c = Farbe(hex); return 0.299 * c.R + 0.587 * c.G + 0.114 * c.B; }

    private static double Saettigung(string hex)
    {
        var c = Farbe(hex);
        double max = Math.Max(c.R, Math.Max(c.G, c.B)) / 255.0, min = Math.Min(c.R, Math.Min(c.G, c.B)) / 255.0;
        if (max == min) return 0;
        double l = (max + min) / 2;
        return l > 0.5 ? (max - min) / (2 - max - min) : (max - min) / (max + min);
    }

    private static double Farbton(string hex)
    {
        var c = Farbe(hex);
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), d = max - min;
        if (d == 0) return 0;
        double h = max == r ? (g - b) / d % 6 : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
        h *= 60;
        return h < 0 ? h + 360 : h;
    }

    /// <summary>Alle Designs als Rahmenstile (stehen in der normalen Liste "Rahmen und Menüs").</summary>
    public static IEnumerable<Rahmenstil> Stile() => Liste.Select(s => (s.HellerRahmen ? HellBauen(s) : DunkelBauen(s)) with
    {
        // 1.127 (Wunsch): eigene Einstellungs-Symbole statt des Standard-Zahnrads
        Zahnrad = s.Design switch
        {
            "Waldboden" => "Pikto_ZahnradBlatt", "Stahl" => "Pikto_ZahnradHart", "Toskana" => "Pikto_Rosette", _ => null
        },
        Banner = s.Design switch
        {
            "Elektro" => Eckbild.Eingebaut + "Banner_Elektro.png", "Toskana" => Eckbild.Eingebaut + "Banner_Toskana.png",
            "Kornblume" => Eckbild.Eingebaut + "Banner_Kornblume.png", _ => null
        },
        BannerLeiste = s.Design is "Toskana" or "Kornblume"
    });

    /// <summary>1.127: Besonderheiten einzelner Designs (Wünsche).</summary>
    private static EigenesDesign Extras(string name, EigenesDesign d)
    {
        switch (name)
        {
            case "Stahl":   // Org und Fahrzeug wie kleine Stahlplatten
                d.ZellKnoepfe = new() { "Org", "Fahrzeug" };
                d.ZellKnopf3D = 0.6; d.ZellKnopfRundung = 2; d.ZellKnopfAbstand = 2; d.OrgPassend = true;
                break;
            case "Elektro":
                d.Eckbild = Eckbild.Eingebaut + "Elektro_Eckbild.png";
                break;
            case "Mitternacht":   // links bis zur ID und rechts gleich breit dunkler
                d.RandSchatten = 0.5;
                break;
        }
        return d;
    }

    private static string? Knopfschrift(Schema s) => s.Schrift == "Segoe UI" ? null : s.Schrift;

    /// <summary>Dunkle Leisten in der Leistenfarbe, Knöpfe in der Knopffarbe, Menüs hell.</summary>
    private static Rahmenstil DunkelBauen(Schema s)
    {
        bool dunkel = !Hell(s.Leiste);
        string schrift = Lesbar(s.Leiste);
        string leise = Mischen(schrift, s.Leiste, 0.35);
        string feld = Mischen(s.Leiste, dunkel ? "#000000" : "#FFFFFF", 0.3);
        return new Rahmenstil(s.Design, dunkel, s.Leiste, Mischen(s.Leiste, "#000000", 0.3), schrift, leise,
                              s.Knopf, s.Zusatz, s.Akzent, s.Akzent, s.Zusatz, Mischen(s.Hell, s.Akzent, 0.35), Mischen(leise, s.Leiste, 0.4),
                              Mischen(s.Leiste, schrift, 0.3), s.Zusatz, s.Akzent, feld, s.Akzent)
        {
            KnopfSchrift = Lesbar(s.Knopf),
            Menue = s.Hell, MenueSchrift = Lesbar(s.Hell), MenueSchriftLeise = Mischen(Lesbar(s.Hell), s.Hell, 0.4),
            MenueAkzent = Hell(s.Akzent) == Hell(s.Hell) ? s.Knopf : s.Akzent,
            Flaeche = s.Knopf, Titel = s.Leiste, TitelSchrift = schrift, Rundung = s.Rundung,
            Gross = s.Gross, KnopfSchriftart = Knopfschrift(s), KnopfRandDicke = s.Flach ? new Thickness(0) : null,
            KwAktiv = s.Knopf, KwHeute = s.Akzent
        };
    }

    /// <summary>Helle Leisten (die helle Farbe des Schemas), weiße Knöpfe mit farbigem Rand, Titelleiste dunkel.</summary>
    private static Rahmenstil HellBauen(Schema s)
    {
        string schrift = Y(s.Leiste) < 110 ? s.Leiste : "#1A1A1A";   // Schrift in der dunklen Schemafarbe, wenn lesbar
        string leise = Mischen(schrift, s.Hell, 0.4);
        string knopf = Mischen(s.Hell, "#FFFFFF", 0.7);
        string rand = Mischen(s.Hell, s.Leiste, 0.25);
        return new Rahmenstil(s.Design, false, s.Hell, rand, schrift, leise,
                              knopf, Mischen(s.Knopf, s.Hell, 0.3), s.Akzent, s.Knopf, rand, Mischen(s.Hell, s.Knopf, 0.25),
                              Mischen(leise, s.Hell, 0.4), Mischen(s.Hell, s.Leiste, 0.2), s.Zusatz, s.Knopf, "#FFFFFF", s.Akzent)
        {
            KnopfSchrift = schrift,
            Menue = "#FFFFFF", MenueSchrift = "#1A1A1A", MenueSchriftLeise = "#6A6A6A",
            MenueAkzent = Y(s.Knopf) < 160 ? s.Knopf : s.Leiste,
            Flaeche = Mischen(s.Hell, s.Knopf, 0.15), Titel = s.Leiste, TitelSchrift = Lesbar(s.Leiste), TitelDunkel = !Hell(s.Leiste),
            Rundung = s.Rundung, Gross = s.Gross, KnopfSchriftart = Knopfschrift(s),
            KnopfRandDicke = s.Flach ? new Thickness(1) : null,
            KwAktiv = Y(s.Knopf) < 160 ? s.Knopf : s.Leiste, KwHeute = s.Akzent
        };
    }

    private static Color Farbe(string hex) => (Color)ColorConverter.ConvertFromString(hex);

    /// <summary>Helle Farbe? Gleiche Grenze wie überall im Planer (Y &gt; 150 = schwarze Schrift).</summary>
    private static bool Hell(string hex)
    {
        return Farben.Helligkeit(Farbe(hex)) > 150;
    }

    private static string Lesbar(string hex) => Hell(hex) ? "#1A1A1A" : "#FFFFFF";

    private static string Mischen(string a, string b, double anteil)
    {
        return Farben.Hex(Farben.Mischen(Farbe(a), Farbe(b), anteil));
    }
}
