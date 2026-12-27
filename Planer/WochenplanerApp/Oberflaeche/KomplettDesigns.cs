// =====================================================================
//  KomplettDesigns.cs – fertige Gesamt-Looks (1.84)
// =====================================================================
//  Wunsch (29.11.2026): unter "Rahmen und Menüs" auch eine
//  Reihe Komplett-Designs, bei denen die ganze Wochenanzeige und alle
//  Markierungen andere Farben bekommen:
//    * Dunkel elegant        (Anthrazit mit Gold)
//    * Dunkel modern         (Schwarz mit Türkis, klare Farben)
//
//  Ein Komplett-Design ist dasselbe wie "Eigene Einstellungen", nur fest
//  eingebaut: Rahmen, Spaltenkopf, Linien, Markierungen, Wochentage.
//  Die Zeilenfarben (Plangruppen) und Org-Farben stehen in der Datenbank
//  und können sich ändern. Darum werden sie umgerechnet statt fest
//  hinterlegt: Farbton passend zum Design, aber GLEICHE Helligkeit wie
//  das Original. So bleibt schwarze bzw. weiße Schrift lesbar, und
//  hell/dunkel bedeutet weiterhin dasselbe.
//  Die Datenbank bleibt unverändert, es gilt nur in diesem Fenster.
//  VBA-Vergleich: wie ein Office-Design, das alle Farben einer Mappe
//  auf einmal austauscht.
// =====================================================================

using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

/// <summary>Ein Komplett-Design: feste Werte plus Regel zum Umfärben von Zeilen und Org.</summary>
public sealed record KomplettDesign(string Name, string Beschreibung, EigenesDesign Werte,
                                    TonRegel? Regel)
{
    /// <summary>Die Regel als Rechenfunktion (null = Farben aus der Datenbank unverändert).</summary>
    public Func<double, double, (double H, double S)>? Ton => Regel == null ? null : Regel.Anwenden;

    /// <summary>1.122: Gruppe im Designs-Fenster (null = Komplett-Designs, "Farbschema" = eigene Gruppe).</summary>
    public string? Gruppe { get; init; }

    /// <summary>Alle Planfarben: feste Werte plus umgefärbte Plangruppen und Org-Werte.</summary>
    public Dictionary<string, string> Farben(IReadOnlyDictionary<string, string> standard)
    {
        var d = new Dictionary<string, string>(Werte.Farben);
        foreach (var (k, v) in standard)
            if (k.StartsWith("plangruppe:") || k.StartsWith("org:"))
                d[k] = Ton == null ? v : KomplettDesigns.Umfaerben(v, Ton);   // ohne Regel: Farben aus der Datenbank
        return d;
    }

    /// <summary>Als Ausgangspunkt für "Eigene Einstellungen" (mit allen Farben).</summary>
    public EigenesDesign MitFarben(IReadOnlyDictionary<string, string> standard)
    {
        var e = Werte.Kopie();
        e.Farben = Farben(standard);
        e.Vorlage = Name;
        return e;
    }
}

public static class KomplettDesigns
{
    public static KomplettDesign? Finde(string? name)
    {
        // Genau diesen Namen gibt es (auch aus einem älteren Designpaket)? Dann den nehmen.
        if (Alle.FirstOrDefault(k => k.Name == name) is { } genau) return genau;
        // Sonst alte Namen auf die neuen abbilden (gemerkt in planer.ansicht.json)
        name = name switch
        {
            "Retro 3.1" or "Win 3.11" or "Retro 90er" => "Retro 3.11",
            "Robert Reload" => "Robert Reloaded",
            "MS-DOS" => "DOS",
            _ => name
        };
        return Alle.FirstOrDefault(k => k.Name == name);
    }


    /// <summary>Alle Komplett-Designs: die festen unten plus die 25 Farbschemata (1.122).
    /// Als Eigenschaft, weil Felder in Textreihenfolge angelegt werden.</summary>
    public static KomplettDesign[] Alle => _alle ??= Rahmenfarben.Reihenfolge(AbWerk, k => k.Name, DesignPakete.KomplettFolge);
    private static KomplettDesign[] AbWerk => Rahmenfarben.Reihenfolge(DesignPakete.MitPaketen(Feste.Concat(Kreativ).Concat(Modern).Concat(Farbschemata.Komplett()), DesignPakete.Komplett, k => k.Name), k => k.Name, new[]
    {
        "Robert Reloaded", "Old Robert", "Septimotus", "Septimotus hell", "Septimotus Balken", "Septimotus Glas",
        "Cupertino", "Cupertino dunkel", "Retro 3.11", "Klötzchenwelt", "Jump & Run",
        "Vice Sunset", "Matrix", "Zero Day", "Cyberpunk", "Cyberpunk Neon", "Schwarz-Rot-Gold", "Bayern", "Waldboden", "Toskana", "Myrte Nacht",
        "Bento", "Redaktion", "Glas", "Glas Robert", "Glas Kante", "Blaupause", "Knete", "DOS", "Regenbogen", "Maulwurf", "Maulwurf dunkel", "TeleText", "Netzplan", "Warnfarben", "Kabelfarben", "Baustelle", "Hochspannung", "Windpark", "Solarfeld", "Umspannwerk", "Ortsnetz", "Trafostation", "Vektor",
        "Adventabend", "Christkindlmarkt", "Winternacht", "Frühling", "Sommer", "Herbst", "Winter", "Gothic", "Schwarze Rose", "Cyber Rose", "Halloween", "Sauna", "Abendnetz", "Kabelgraben", "Abendeinsatz",
        "Nordlicht", "Salbei", "Soft UI", "Tiefsee", "Kupfer & Schiefer"
    });
    private static KomplettDesign[]? _alle;

    /// <summary>Liste neu zusammenstellen (nach dem Laden von Design-Paketen).</summary>
    public static void Neu() => _alle = null;

    /// <summary>Für die Vorschau-Kachel: Spaltenkopf-Streifen nebeneinander (z. B. Schwarz-Rot-Gold), sonst null.</summary>
    public static Brush? KopfPinsel(EigenesDesign w)
    {
        if (w.KopfStreifen is not { Count: > 1 } streifen) return null;
        var band = new LinearGradientBrush { StartPoint = new System.Windows.Point(0, 0), EndPoint = new System.Windows.Point(1, 0) };
        for (int i = 0; i < streifen.Count; i++)
        {
            if (Farbumwandler.Pinsel(streifen[i]) is not SolidColorBrush f) continue;
            band.GradientStops.Add(new GradientStop(f.Color, (double)i / streifen.Count));
            band.GradientStops.Add(new GradientStop(f.Color, (double)(i + 1) / streifen.Count));
        }
        band.Freeze();
        return band;
    }

    private static readonly KomplettDesign[] Feste =
    {
        new("Robert Reloaded", "So wie der Planer standardmäßig aussieht: dunkle Leisten, Farben aus der Datenbank",
            new EigenesDesign { Rahmen = "Dunkel", Grunddesign = "Standard" },
            null),

        new("Old Robert", "Wie der alte Tabellen-Planer: dunkle Tabelle, schwarze Linien, Datum senkrecht am Rand, flach ohne 3D",
            new EigenesDesign
            {
                Rahmen = "Tabelle", Grunddesign = "Tabelle klassisch", Schrift = "Calibri", Groesse = 14,
                ZeilenMindesthoehe = 23, KopfHoehe = 31, KopfGroesse = 13.3, TagKopfGroesse = 37,
                SpaltenSchrift = new() { ["EingetragenVon"] = 12 },
                Menueband = true, GruppenAbstand = 14,
                Kopf = "#A6A6A6", KopfSchrift = "#000000", Linie = "#000000",   // Kopf wie Zeile 1 im Excel (1.96: hellgrau, schwarze Schrift)
                Flach = true, TagSenkrecht = true, RandRechts = true,
                // Donnerstag im alten hellen Türkis wie im Excel, Wochentage immer weiß beschriftet (29.11.2026)
                Farben = new()
                {
                    ["farbe_donnerstag"] = "#1FA4A8", ["farbe_tag_schrift"] = "#FFFFFF",
                    ["fahrzeug:#D6C1B5"] = "#DBD1CB", ["farbe_doppelbelegung"] = "#FF6A6A",
                    ["rolle:#FFE699"] = "#FFF2CC"
                },
                ExcelMarkierung = true,
                ExcelDoppelt = true,
                InfoWieExcel = true,
                DickeLinieRechts = new() { "EingetragenVon" },
                Spaltenbreiten = new()
                {
                    ["Bereitschaft"] = 25, ["Name"] = 116, ["IdNummer"] = 30, ["Org"] = 73, ["Gruppe"] = 45,
                    ["Fahrzeug"] = 213, ["Taetigkeit"] = 420, ["Ort"] = 178, ["Hinweis"] = 227, ["Zeit"] = 63,
                    ["Auftrag"] = 95, ["Produkt"] = 63, ["EingetragenVon"] = 101, ["Erledigt"] = 67, ["Gruende"] = 168
                },
                Ausrichtung = new()
                {
                    ["ID"] = "R", ["Org"] = "M", ["Gruppe"] = "M", ["Fahrzeug"] = "M", ["Tätigkeit"] = "M",
                    ["Ort"] = "M", ["Hinweis"] = "M", ["Eingetragen von"] = "M"
                },
                KopfText = new() { [""] = ">", ["B"] = "", ["Name"] = "<{Dienst}>", ["ID"] = "" }
            },
            null),



        new("Dunkel elegant", "Anthrazit mit Gold, gedeckte Edelstein-Töne für die Wochentage, ruhige Zeilen",
            new EigenesDesign
            {
                Rahmen = "Elegant (Anthrazit)", Grunddesign = "Standard",
                Kopf = "#2F2F33", KopfSchrift = "#E3C58A", Linie = "#E4E0D8",
                Markierung = "#F3E6C8", MeStrich = "#B08D57", AktiveZeile = "#C8A96A", OhneAv = "#D9822B",
                Farben = Tage("#4B3F5C", "#7A5230", "#3E5E50", "#3C5568", "#6B3A4C", "#6B6356", "#3A3A3A", "#8C1C13", "#F2C4BE")
            },
            new TonRegel { GrauH = 40, GrauS = 0.10, Faktor = 0.5 }),

        new("Dunkel modern", "Fast schwarz mit Türkis, klare kräftige Wochentage, frische Zeilenfarben",
            new EigenesDesign
            {
                Rahmen = "Modern (Schwarz)", Grunddesign = "Standard",
                Kopf = "#1F2329", KopfSchrift = "#FFFFFF", Linie = "#E5E7EB",
                Markierung = "#CFFAFE", MeStrich = "#F43F5E", AktiveZeile = "#22D3EE", OhneAv = "#F59E0B",
                Farben = Tage("#6366F1", "#F97316", "#10B981", "#06B6D4", "#EC4899", "#78716C", "#374151", "#E11D48", "#FECDD3")
            },
            new TonRegel { GrauH = 215, GrauS = 0.12, Faktor = 0.9 }),







        new("Zero Day", "Modernes Hacking-Dashboard: Nachtblau, Cyan und Violett, klare Schrift",
            new EigenesDesign
            {
                Rahmen = "Zero Day", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, OrgPassend = true,
                Kopf = "#121A2E", KopfSchrift = "#00E5FF", Linie = "#2A3654",
                Markierung = "#C4B5FD", MeStrich = "#00E5FF", AktiveZeile = "#1C2540", OhneAv = "#FFB000",
                Farben = Tage("#12324A", "#2A1F4A", "#0F3B47", "#33204A", "#12324A", "#161D33", "#0B1020", "#7C3AED", "#FF4D6D")
            },
            new TonRegel { Toene = new double[] { 195, 265, 300 }, Faktor = 0.8 }),





        new("Schwarz-Rot-Gold", "Wie die Fahne: Tage in Schwarz mit wehendem Fahnenband, goldener Tagesrahmen, Wochenende rot, helle Zeilen",
            new EigenesDesign
            {
                Rahmen = "Schwarz-Rot-Gold", Grunddesign = "Standard", Schrift = "Bahnschrift",
                PlanHintergrund = new() { "#FFFFFF" },
                Kopf = "#1A1A1A", KopfSchrift = "#FFFFFF", KopfStreifen = new() { "#000000", "#DD0000", "#FFCE00" }, Linie = "#E2E2E2",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                Markierung = "#FFF0B3", MeStrich = "#DD0000", MeBreite = 2, AktiveZeile = "#000000", AktiveBreite = 2, OhneAv = "#FF8C00",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#FFCE00", ZellKnopfRundung = 3, ZellKnopfDicke = 2, OrgPassend = true,
                TagBlockRahmen = 3, TagBlockFarbe = "#FFCE00", TagAbstand = 10, TagKopfMuster = "Flagge:#000000,#DD0000,#FFCE00",
                Farben = new(Tage("#1A1A1A", "#1A1A1A", "#1A1A1A", "#1A1A1A", "#1A1A1A", "#B00000", "#B00000", "#DD0000", "#FFB3B3"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 0, 48 }, Faktor = 0.45 }),

        new("Bayern", "Weiß-blau: Tage in Bayernblau mit Rauten, weißer Plan mit feinen Linien, Rauten-Banner oben",
            new EigenesDesign
            {
                Rahmen = "Bayern", Grunddesign = "Standard", Schrift = "Segoe UI",
                PlanHintergrund = new() { "#FFFFFF" },
                Kopf = "#003C71", KopfSchrift = "#FFFFFF", Linie = "#DCE8F4", OhneLinieRechts = AlleFelder,
                Markierung = "#D6E8F7", MeStrich = "#C8102E", MeBreite = 2, AktiveZeile = "#003C71", AktiveBreite = 2, OhneAv = "#F28C00",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 4, OrgPassend = true,
                TagBlockRahmen = 2, TagBlockFarbe = "#0066B3", TagAbstand = 8, TagKopfMuster = "Rauten:#FFFFFF",
                Farben = new(Tage("#0066B3", "#0066B3", "#0066B3", "#0066B3", "#0066B3", "#003C71", "#003C71", "#C8102E", "#F7C6CE"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 205 }, Faktor = 0.4 }),

    };

    // =================================================================
    //  Gemeinsam: gedämpfte Zeilenfarben (gleiche Helligkeit, halbe Sättigung),
    //  Org und Fahrzeug als weiche Pillen, Spaltenkopf mit leichtem Verlauf
    //  (wirkt gewölbt), keine Linien zwischen ID und Fahrzeug, moderne Schrift.
    //  Angelehnt an aktuelle Oberflächen-Trends: Aurora-Verläufe, skandinavische
    //  Naturtöne, Soft UI (Neumorphismus), tiefe Meerestöne, Kupfer/Schiefer.
    // =================================================================
    private static readonly KomplettDesign[] Modern =
    {
        new("Nordlicht", "Nachtblau mit Polarlicht-Türkis und Violett, weiche Pillen, gewölbter Kopf, gedämpfte Zeilen",
            Pillen(new EigenesDesign
            {
                Rahmen = "Nordlicht", Kopf = "#1F2A3D", KopfSchrift = "#CFFAFE", KopfVerlauf = new() { "#2E3F5E", "#1B2333" },
                Linie = "#DCE3EC", ZellKnopfRand = "#B8C4D6", ZellKnopf3D = 0.45, ZellKnopfRundung = 11,
                Markierung = "#D5F5EF", MeStrich = "#A78BFA", AktiveZeile = "#2DD4BF", OhneAv = "#F5B971",
                Farben = Tage("#0F766E", "#3B5BA9", "#5B4B9A", "#1E6F8C", "#8A4A75", "#4B5568", "#334155", "#BE3455", "#FBC4CF")
            }),
            new TonRegel { Toene = new double[] { 170, 215, 260, 320, 35 }, Faktor = 0.55 }),

        new("Salbei", "Helles Leinen, Salbeigrün und Terrakotta: warm, ruhig, viel Luft, Naturtöne im Plan",
            Pillen(new EigenesDesign
            {
                Rahmen = "Salbei", Kopf = "#E6E0D5", KopfSchrift = "#2F3A33", KopfVerlauf = new() { "#F6F3EE", "#E0D8CA" },
                Linie = "#E3DDD2", ZellKnopfRand = "#CFC6B6", ZellKnopf3D = 0.3, ZellKnopfRundung = 11,
                Markierung = "#DCEADF", MeStrich = "#C9774F", AktiveZeile = "#5E8A6E", OhneAv = "#D9A441",
                Farben = Tage("#5E8A6E", "#B5714F", "#5F819B", "#857399", "#A97A35", "#9A9285", "#7A7368", "#B5523B", "#F3C3B5")
            }),
            new TonRegel { Faktor = 0.45 }),


        new("Tiefsee", "Petrol und Meerestöne mit Koralle als Akzent, mehr Tiefe im Plan (3D-Kanten, dunkler Rand)",
            Pillen(new EigenesDesign
            {
                Rahmen = "Tiefsee", Kopf = "#123440", KopfSchrift = "#BFF3EE", KopfVerlauf = new() { "#1F5563", "#0F2A33" },
                Linie = "#D3E2E4", DreiDStark = true, RandSchatten = 0.3,
                ZellKnopfRand = "#7FB8BD", ZellKnopf3D = 0.6, ZellKnopfRundung = 6, ZellKnopfAbstand = 3,
                Markierung = "#CDEFEC", MeStrich = "#FF8C78", AktiveZeile = "#0E7C86", OhneAv = "#F6AD55",
                Farben = Tage("#0E7C86", "#1F5F8B", "#2C7A6B", "#2B4F7E", "#7A4E7E", "#3D5A63", "#23414A", "#E0705C", "#FFC9BF")
            }),
            new TonRegel { Toene = new double[] { 175, 200, 215, 10, 40 }, Faktor = 0.6 }),

        new("Kupfer & Schiefer", "Schiefergrau mit Kupfer: Pillen mit feinem Kupferrand, warme gedeckte Wochentage",
            Pillen(new EigenesDesign
            {
                Rahmen = "Kupfer & Schiefer", Kopf = "#2B2F36", KopfSchrift = "#E8B48F", KopfVerlauf = new() { "#3E434D", "#24272D" },
                Linie = "#E2DED8", ZellKnopfRand = "#B9875F", ZellKnopf3D = 0.5, ZellKnopfRundung = 4,
                Markierung = "#F6E3D4", MeStrich = "#C8794A", AktiveZeile = "#C8794A", OhneAv = "#E0A84F",
                Farben = Tage("#A85F33", "#4F6272", "#6E5A4A", "#3F5E5A", "#8A5A44", "#5A5F68", "#3A3F48", "#B5452E", "#F4C7B8")
            }),
            new TonRegel { Toene = new double[] { 25, 205, 160, 0 }, Faktor = 0.5 }),
    };

    /// <summary>Spaltenbreiten der Maulwurf-Designs: die große Schrift braucht breitere Spalten (Org passt sich selbst an).</summary>
    private static Dictionary<string, double> MaulwurfBreiten() => new()
    {
        ["Bereitschaft"] = 26, ["Name"] = 185, ["IdNummer"] = 44, ["Gruppe"] = 82, ["Fahrzeug"] = 190,
        ["Taetigkeit"] = 360, ["Ort"] = 180, ["Hinweis"] = 220, ["Zeit"] = 78, ["Auftrag"] = 130,
        ["Produkt"] = 92, ["EingetragenVon"] = 152, ["Erledigt"] = 104, ["Gruende"] = 200
    };

    // =================================================================
    private static readonly List<string> AlleFelder = new()
    {
        "Bereitschaft", "Name", "IdNummer", "Org", "Gruppe", "Fahrzeug", "Taetigkeit", "Ort", "Hinweis",
        "Zeit", "Auftrag", "Produkt", "EingetragenVon", "Erledigt", "Gruende"
    };

    private static readonly KomplettDesign[] Kreativ =
    {
        new("Bento", "Jeder Tag eine eigene Karte mit Luft dazwischen, weiße Leisten, Indigo-Akzent, weiche Pillen",
            new EigenesDesign
            {
                Rahmen = "Bento", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                TagAbstand = 16, PlanHintergrund = new() { "#E6E8EE" },
                Kopf = "#FFFFFF", KopfSchrift = "#111827", Linie = "#ECEEF2",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#E5E7EB", ZellKnopfRundung = 8, ZellKnopf3D = 0.3, OrgPassend = true,
                Markierung = "#E0E7FF", MeStrich = "#4F46E5", AktiveZeile = "#4F46E5", OhneAv = "#F59E0B",
                Farben = Tage("#4F46E5", "#0EA5E9", "#10B981", "#8B5CF6", "#F97316", "#94A3B8", "#64748B", "#E11D48", "#FECDD3")
            },
            new TonRegel { Faktor = 0.6 }),

        new("Redaktion", "Wie eine Zeitungsseite: Papier, Serifenschrift, keine senkrechten Linien, Zeilen neutral, Ortsfarbe nur im Namensfeld",
            new EigenesDesign
            {
                Rahmen = "Redaktion", Grunddesign = "Standard", Schrift = "Georgia", Groesse = 13.5, Flach = true,
                ZeilenNeutral = "#FBF8F1", PlanHintergrund = new() { "#F7F3EA" },
                OhneLinieRechts = AlleFelder, Linie = "#D9D1C0",
                Kopf = "#1A1A1A", KopfSchrift = "#F7F3EA",
                Markierung = "#F3E3B5", MeStrich = "#9B2C2C", AktiveZeile = "#1A1A1A", OhneAv = "#C27C0E",
                Farben = new(Tage("#1F2A44", "#4A2C2A", "#2F3E2E", "#3A2F4A", "#5A3A1A", "#6B6B6B", "#4A4A4A", "#9B2C2C", "#F2C9C0"))
                         { ["farbe_tag_schrift"] = "#FBF8F1" }
            },
            new TonRegel { Faktor = 0.55 }),

        new("Glas", "Polarlicht-Verlauf hinter durchscheinenden Zeilen, milchige Pillen, weiße Haarlinien",
            new EigenesDesign
            {
                Rahmen = "Glas", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#8E8CD8", "#8DB4EA", "#9BE3DE" }, ZeilenDeckkraft = 0.42,
                InfoImmerKraeftig = true,
                Kopf = "#2A2350", KopfSchrift = "#FFFFFF", KopfVerlauf = new() { "#41388A", "#1A1530" }, Linie = "#FFFFFF",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#FFFFFF", ZellKnopfRundung = 10, ZellKnopf3D = 0.7, OrgPassend = true,
                ZellKnopfSchattenUnten = 2,
                Markierung = "#C7BEFF", MeStrich = "#DB2777", AktiveZeile = "#3B2F8F",
                OhneAv = "#F59E0B",
                Farben = Tage("#5B4BC4", "#3B82C4", "#2A9D8F", "#7B5BC4", "#C2569B", "#6E6A99", "#4E4A7A", "#DB2777", "#FBCFE8")
            },
            new TonRegel { Faktor = 0.6 }),

        new("Glas Robert", "Glas-Look mit den gewohnten Planfarben (etwas blasser), Graublau-Verlauf dahinter, runde Glas-Pillen",
            new EigenesDesign
            {
                Rahmen = "Glas Robert", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#5E86D6", "#8EC5EA", "#A9E3D3", "#B9A9E6" }, ZeilenDeckkraft = 0.55, InfoDeckkraft = 0.66,
                InfoImmerKraeftig = true,
                Kopf = "#2F3540", KopfSchrift = "#FFFFFF", KopfVerlauf = new() { "#4A5261", "#23272F" }, Linie = "#FFFFFF",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#FFFFFF", ZellKnopfRundung = 10, ZellKnopf3D = 0.7, OrgPassend = true,
                ZellKnopfSchattenUnten = 2,
                Markierung = "#E3EEFF", MeStrich = "#E0553A", AktiveZeile = "#1F3A5F", OhneAv = "#F59E0B"
                // keine eigenen Farben: Tage, Plangruppen, Org und Fahrzeuge kommen aus der Datenbank, unten blasser gemacht
            },
            new TonRegel { Faktor = 0.9 }),

        new("Glas Kante", "Glas-Look mit eckigen, kantigen 3D-Knöpfen in Plan und Leiste, Polarlicht-Verlauf",
            new EigenesDesign
            {
                Rahmen = "Glas Kante", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#8E8CD8", "#8DB4EA", "#9BE3DE" }, ZeilenDeckkraft = 0.42,
                InfoImmerKraeftig = true,
                Kopf = "#2A2350", KopfSchrift = "#FFFFFF", KopfVerlauf = new() { "#41388A", "#1A1530" }, Linie = "#FFFFFF",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#FFFFFF", ZellKnopfRundung = 0, ZellKnopf3D = 0.9, OrgPassend = true,
                ZellKnopfSchattenUnten = 3,
                Markierung = "#C7BEFF", MeStrich = "#DB2777", AktiveZeile = "#3B2F8F", OhneAv = "#F59E0B",
                Farben = Tage("#5B4BC4", "#3B82C4", "#2A9D8F", "#7B5BC4", "#C2569B", "#6E6A99", "#4E4A7A", "#DB2777", "#FBCFE8")
            },
            new TonRegel { Faktor = 0.6 }),


        new("Regenbogen", "Pride: jeder Tag in einer Farbe der Regenbogenfahne mit runden Rahmen, Fahnenband in der Tageszeile, weißer Plan, bunte Knöpfe",
            new EigenesDesign
            {
                Rahmen = "Regenbogen", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#FFFFFF" }, ZeilenNeutral = "#FFFFFF",
                Kopf = "#1E1B2E", KopfSchrift = "#FFFFFF",
                KopfStreifen = new() { "#E40303", "#FF8C00", "#FFED00", "#008026", "#004DFF", "#750787" }, Linie = "#EDEDED",
                OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 12, OrgPassend = true,
                Markierung = "#F3E8FF", MeStrich = "#111111", MeBreite = 2, AktiveZeile = "#750787", AktiveBreite = 2, OhneAv = "#FF8C00",
                TagBlockRahmen = 3, TagBlockRundung = 12, TagAbstand = 10,
                TagKopfMuster = "Flagge:#E40303,#FF8C00,#FFED00,#008026,#004DFF,#750787",
                Farben = Tage("#E40303", "#FF8C00", "#FFED00", "#008026", "#004DFF", "#750787", "#5BCEFA", "#E40303", "#FFB3C1")
            },
            null),

        new("Blaupause", "Technische Zeichnung: Kästchenpapier hinter fast durchsichtigen Zeilen, Konstruktionsschrift, Felder als Beschriftungsschilder",
            new EigenesDesign
            {
                Rahmen = "Blaupause", Grunddesign = "Standard", Schrift = "Bahnschrift", Flach = true,
                PlanHintergrund = new() { "#EEF4FB" }, PlanRaster = "#CCDDF1", PlanRasterGroesse = 16, ZeilenDeckkraft = 0.28,
                InfoDeckkraft = 0.42,
                PlanBild = Eckbild.Eingebaut + "Blaupause_Mast.png", Eckbild = Eckbild.Eingebaut + "Blaupause_Isolator_Notiz.png",
                Kopf = "#173A6B", KopfSchrift = "#FFFFFF", Linie = "#A9C2E2",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#173A6B", ZellKnopfRundung = 0, ZellKnopf3D = 0, ZellKnopfAbstand = 3, OrgPassend = true,
                Markierung = "#FFF3B0", MeStrich = "#E4572E", AktiveZeile = "#E4572E", OhneAv = "#F59E0B",
                Farben = Tage("#173A6B", "#1F4E8C", "#2A5F9E", "#1F4E8C", "#173A6B", "#5B7AA6", "#3E5E8A", "#E4572E", "#FFC9B8")
            },
            new TonRegel { Faktor = 0.7 }),

        new("Maulwurf", "Für schlechtes Sehen: große, klare Schrift (Verdana), höhere Zeilen, dunkle Schrift auf hellem Grund, ruhige gedeckte Farben, breite Markierungen",
            new EigenesDesign
            {
                Rahmen = "Maulwurf", Grunddesign = "Standard", Schrift = "Verdana", Groesse = 17,
                ZeilenMindesthoehe = 30, KopfHoehe = 38, KopfGroesse = 16, TagKopfGroesse = 30,
                Spaltenbreiten = MaulwurfBreiten(), OrgPassend = true,
                PlanHintergrund = new() { "#FFFFFF" },
                Kopf = "#26323D", KopfSchrift = "#FFFFFF", Linie = "#6B6B6B",
                Markierung = "#FFE066", MeStrich = "#0050B3", MeBreite = 2, AktiveZeile = "#0050B3", AktiveBreite = 2, OhneAv = "#C25E00",
                Farben = new(Tage("#26323D", "#26323D", "#26323D", "#26323D", "#26323D", "#55606B", "#55606B", "#0050B3", "#D93025"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Faktor = 0.35 }),

        new("Netzplan", "Wie ein Ortsnetzplan: Papierweiß, Tage mit Mittelspannungskabel, Stationen, Kabelverteilern und Hausanschlüssen in Netzblau und Rot",
            new EigenesDesign
            {
                Rahmen = "Netzplan", Grunddesign = "Standard", Schrift = "Segoe UI",
                PlanHintergrund = new() { "#F4F7FB" }, Kopf = "#DCE6F2", KopfSchrift = "#1F3A5F", Linie = "#C9D6E6",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 2, OrgPassend = true,
                Markierung = "#CFE0F5", MeStrich = "#C0392B", AktiveZeile = "#1F3A5F", OhneAv = "#E67E22",
                TagBlockRahmen = 2, TagBlockFarbe = "#1F3A5F", TagKopfMuster = "Ortsnetz:#1F3A5F,#C0392B", TagAbstand = 8,
                Farben = new(Tage("#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#E6ECF4", "#E6ECF4", "#C0392B", "#C0392B"))
                         { ["farbe_tag_schrift"] = "#1F3A5F" }
            },
            new TonRegel { Faktor = 0.5 }),

        new("Warnfarben", "Farben der Sicherheitszeichen: Gelb-Schwarz mit Warnstreifen, Rot und Grün auf Anthrazit, schräge Ecken",
            new EigenesDesign
            {
                Rahmen = "Warnfarben", Grunddesign = "Standard", Schrift = "Bahnschrift",
                PlanHintergrund = new() { "#2B2B2B" }, DunkleZeilen = "#333333", PlanSchrift = "#F2F2F2",
                Kopf = "#1A1A1A", KopfSchrift = "#FFD100", Linie = "#444444",
                Markierung = "#5A4A00", MeStrich = "#2ECC71", MeBreite = 2, AktiveZeile = "#FFD100", OhneAv = "#FF7A00",
                TagBlockRahmen = 2, TagBlockSchraeg = 10, TagKopfMuster = "Streifen:#1A1A1A", TagAbstand = 8,
                Farben = new(Tage("#FFD100", "#FFD100", "#FFD100", "#FFD100", "#FFD100", "#E0B800", "#E0B800", "#E30613", "#E30613"))
                         { ["farbe_tag_schrift"] = "#1A1A1A" }
            },
            new TonRegel { Toene = new double[] { 50, 140, 0, 210 }, Faktor = 1.3 }),

        new("Kabelfarben", "Tage in den Aderfarben Braun, Schwarz, Grau, Blau, Grün; runde Rahmen, Org und Fahrzeug als runde Adern",
            new EigenesDesign
            {
                Rahmen = "Kabelfarben", Grunddesign = "Standard", Schrift = "Segoe UI",
                PlanHintergrund = new() { "#EFEDEA" }, ZeilenNeutral = "#FAF9F7",
                Kopf = "#5A5A5A", KopfSchrift = "#FFFFFF", Linie = "#DDD8D2",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 12, OrgPassend = true,
                Markierung = "#FFE9A8", MeStrich = "#2F6DB5", MeBreite = 2, AktiveZeile = "#3B2A1A", OhneAv = "#E67E22",
                TagBlockRahmen = 4, TagBlockRundung = 14, TagAbstand = 8,
                Farben = new(Tage("#8B5A2B", "#1E1E1E", "#7A7A7A", "#2F6DB5", "#3E8E41", "#6E6259", "#6E6259", "#C0392B", "#C0392B"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 25, 210, 120, 0 }, Faktor = 0.6 }),

        new("Septimotus", "Wie das Startbild: Nachtblau, Tage in Türkis mit runden Rahmen, Wochenende Gold, dunkle Zeilen mit heller Schrift",
            new EigenesDesign
            {
                Rahmen = "Septimotus", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#101A23" }, DunkleZeilen = "#1A2833", PlanSchrift = "#E6EEF2",
                Kopf = "#14202B", KopfSchrift = "#2EC4B6", Linie = "#24384A", OhneLinieRechts = AlleFelder,
                Markierung = "#1F4A52", MeStrich = "#F4B942", MeBreite = 2, AktiveZeile = "#2EC4B6", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagBlockRahmen = 3, TagBlockRundung = 12, TagAbstand = 10,
                Farben = new(Tage("#2EC4B6", "#2EC4B6", "#2EC4B6", "#2EC4B6", "#2EC4B6", "#F4B942", "#F4B942", "#F4B942", "#7A3B3B"))
                         { ["farbe_tag_schrift"] = "#14202B" }
            },
            new TonRegel { Toene = new double[] { 175, 40, 210 }, Faktor = 0.9 }),

        new("Septimotus hell", "Hell und klar: weißer Plan mit feinen Linien, Tageszeilen in Nachtblau mit türkisem Rahmen, Org und Fahrzeug als runde Balken",
            new EigenesDesign
            {
                Rahmen = "Septimotus hell", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F4F7F9" }, ZeilenNeutral = "#FFFFFF",
                Kopf = "#E6EEF2", KopfSchrift = "#14202B", Linie = "#E1E8ED", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 12, OrgPassend = true,
                Markierung = "#D5F3F0", MeStrich = "#F4B942", MeBreite = 3, AktiveZeile = "#14202B", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#2EC4B6", TagBlockRundung = 12, TagAbstand = 10,
                Farben = new(Tage("#14202B", "#14202B", "#14202B", "#14202B", "#14202B", "#2B4A5E", "#2B4A5E", "#F4B942", "#FFD6D6"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 175, 40, 210 }, Faktor = 0.5 }),

        new("Septimotus Balken", "Das Septimotus-Zeichen oben in der Leiste: sieben Balken in Türkis und Gold, nachtblaue Tageszeilen, helle Zeilen",
            new EigenesDesign
            {
                Rahmen = "Septimotus Balken", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#FFFFFF" },
                Kopf = "#14202B", KopfSchrift = "#FFFFFF", Linie = "#E3E9EE",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 6, OrgPassend = true,
                Markierung = "#D5F3F0", MeStrich = "#F4B942", MeBreite = 3, AktiveZeile = "#14202B", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagAbstand = 6,
                Farben = new(Tage("#14202B", "#14202B", "#14202B", "#14202B", "#14202B", "#1F3A4D", "#1F3A4D", "#F4B942", "#FFD6D6"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 175, 40, 210 }, Faktor = 0.6 }),

        new("Septimotus Glas", "Glas in Septimotus-Farben: Verlauf von Türkis nach Gold hinter durchscheinenden Zeilen, nachtblauer Kopf, leuchtende Balken oben",
            new EigenesDesign
            {
                Rahmen = "Septimotus Glas", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#8FD3D8", "#CDEDEA", "#F6E2B3" }, ZeilenDeckkraft = 0.42, InfoImmerKraeftig = true,
                Kopf = "#14202B", KopfSchrift = "#FFFFFF", KopfVerlauf = new() { "#24384A", "#0E1820" }, Linie = "#FFFFFF",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#FFFFFF", ZellKnopfRundung = 12, ZellKnopf3D = 0.7, OrgPassend = true,
                ZellKnopfSchattenUnten = 2,
                Markierung = "#BFEFEA", MeStrich = "#F4B942", MeBreite = 3, AktiveZeile = "#14202B", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagBlockRahmen = 3, TagBlockFarbe = "#FFFFFF", TagBlockRundung = 22, TagAbstand = 12,
                Farben = new(Tage("#1E9E93", "#1E9E93", "#1E9E93", "#1E9E93", "#1E9E93", "#C9952F", "#C9952F", "#F4B942", "#FFD6D6"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 175, 40, 210 }, Faktor = 0.6 }),

        new("Hochspannung", "Nacht über der Freileitung: tiefblauer Plan, leuchtend türkise Leiterseile im Banner über der ganzen Leiste, Tage mit leuchtendem Rahmen",
            new EigenesDesign
            {
                Rahmen = "Hochspannung", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#0A0F22" }, DunkleZeilen = "#111934", PlanSchrift = "#E6F0FF",
                Kopf = "#0B1633", KopfSchrift = "#5BE7FF", Linie = "#1C2647", OhneLinieRechts = AlleFelder,
                Markierung = "#1B3A7A", MeStrich = "#FFC94A", MeBreite = 2, AktiveZeile = "#5BE7FF", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#5BE7FF", TagAbstand = 0, TagKopfLeuchten = "#5BE7FF",
                Farben = new(Tage("#13285A", "#13285A", "#13285A", "#13285A", "#13285A", "#2B1B5A", "#2B1B5A", "#FFC94A", "#5A2B3B"))
                         { ["farbe_tag_schrift"] = "#E6F0FF" }
            },
            new TonRegel { Toene = new double[] { 200, 190, 260 }, Faktor = 0.8 }),

        new("Windpark", "Windräder in der Abenddämmerung als Banner über die ganze Leiste, heller Plan in Petrol und Sand, runde Pillen",
            new EigenesDesign
            {
                Rahmen = "Windpark", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F5FAF9" },
                Kopf = "#0F2A33", KopfSchrift = "#EAF6F5", Linie = "#DCEAE8",
                OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" },
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 12, OrgPassend = true,
                Markierung = "#D3ECE9", MeStrich = "#D9894A", MeBreite = 3, AktiveZeile = "#0F2A33", AktiveBreite = 2, OhneAv = "#E8A96B",
                TagAbstand = 0,
                Farben = new(Tage("#1C4E5A", "#1C4E5A", "#1C4E5A", "#1C4E5A", "#1C4E5A", "#C9773B", "#C9773B", "#D9894A", "#F7D9C4"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 175, 30, 200 }, Faktor = 0.45 }),

        new("Solarfeld", "Sonnenuntergang über dem Solarpark als Banner über die ganze Leiste, warmer heller Plan, Tage in Abendviolett und Orange mit goldenem Rahmen",
            new EigenesDesign
            {
                Rahmen = "Solarfeld", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#FBF7F2" },
                Kopf = "#23264A", KopfSchrift = "#FFC56B", Linie = "#EDE3DA", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 8, OrgPassend = true,
                Markierung = "#FBE3D3", MeStrich = "#E07A4F", MeBreite = 3, AktiveZeile = "#23264A", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#FFC56B", TagAbstand = 0,
                Farben = new(Tage("#5B3A66", "#5B3A66", "#5B3A66", "#5B3A66", "#5B3A66", "#C9623A", "#C9623A", "#E07A4F", "#F9D3C3"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 30, 280, 230 }, Faktor = 0.5 }),

        new("Umspannwerk", "Blaue Stunde: 20-kV-Leitung läuft ins Umspannwerk, als Banner über die ganze Leiste; klarer heller Plan in Stahlblau, warmes Licht als Akzent",
            new EigenesDesign
            {
                Rahmen = "Umspannwerk", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F4F6FA" },
                Kopf = "#1B2B45", KopfSchrift = "#FFD58A", Linie = "#DFE4EC", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 6, OrgPassend = true,
                Markierung = "#DCE4F2", MeStrich = "#E0A458", MeBreite = 3, AktiveZeile = "#1B2B45", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#FFD58A", TagAbstand = 0,
                Farben = new(Tage("#2E4468", "#2E4468", "#2E4468", "#2E4468", "#2E4468", "#7A5A78", "#7A5A78", "#E0A458", "#F6DCC0"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 215, 320, 35 }, Faktor = 0.45 }),

        new("Ortsnetz", "Abends im Wohngebiet: Trafostation, Kabelverteiler und leuchtende Erdkabel zu den Häusern als Banner über die ganze Leiste; heller Plan, Tage in Nachtblau, Kabelblau und warmes Fensterlicht als Akzent",
            new EigenesDesign
            {
                Rahmen = "Ortsnetz", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F3F6F9" },
                Kopf = "#16283C", KopfSchrift = "#FFC66B", Linie = "#DCE3EA", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 6, OrgPassend = true,
                Markierung = "#D8E8F4", MeStrich = "#FFB347", MeBreite = 3, AktiveZeile = "#16283C", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#3FD0FF", TagAbstand = 0,
                Farben = new(Tage("#16283C", "#16283C", "#16283C", "#16283C", "#16283C", "#2F4C6B", "#2F4C6B", "#FFB347", "#F6DCC0"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 205, 195, 35 }, Faktor = 0.45 }),
        new("Trafostation", "Kompaktstation mit offenen Türen und Kabeltrommel als Banner über die ganze Leiste; heller Plan, Tage in Betongrau, Tagesrahmen und Akzente im Gelb des Warnschilds",
            new EigenesDesign
            {
                Rahmen = "Trafostation", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F2F4F4" },
                Kopf = "#1E3236", KopfSchrift = "#FFD200", Linie = "#DDE2E2", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 3, OrgPassend = true,
                Markierung = "#E4EAE6", MeStrich = "#FFD200", MeBreite = 3, AktiveZeile = "#1E3236", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#FFD200", TagAbstand = 0,
                Farben = new(Tage("#4C5658", "#4C5658", "#4C5658", "#4C5658", "#4C5658", "#2F4A3A", "#2F4A3A", "#FFD200", "#F6DCC0"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 190, 140, 50 }, Faktor = 0.4 }),
        new("Vektor", "Digitales Gitter bis zum Horizont als Banner über die ganze Leiste, fast schwarzer Plan mit grüner Schrift wie im Banner, Tage mit leuchtender Kante",
            new EigenesDesign
            {
                Rahmen = "Vektor", Grunddesign = "Standard", Schrift = "Cascadia Mono, Consolas",
                PlanHintergrund = new() { "#010A04" }, DunkleZeilen = "#04140A", PlanSchrift = "#4DF07A",
                Kopf = "#021A0A", KopfSchrift = "#39FF7A", Linie = "#0B2A15", OhneLinieRechts = AlleFelder,
                Markierung = "#0B4A22", MeStrich = "#E6FF5C", MeBreite = 2, AktiveZeile = "#39FF7A", AktiveBreite = 2, OhneAv = "#FFB347",
                TagBlockRahmen = 1, TagBlockFarbe = "#39FF7A", TagBlockRundung = 2, TagAbstand = 8, TagKopfLeuchten = "#39FF7A",
                TagKopfStriche = true, PlanBild = Eckbild.Eingebaut + "Vektor_Hintergrund.png", PlanBildFuellen = true, ZeilenDeckkraft = 0.65,
                SpaltenHintergrund = new() { ["Zeit"] = "#1239FF7A" },
                Farben = new(Tage("#06331A", "#06331A", "#06331A", "#06331A", "#06331A", "#0E4D2A", "#0E4D2A", "#E6FF5C", "#3A4A10"))
                         { ["farbe_tag_schrift"] = "#4DF07A" }
            },
            new TonRegel { Toene = new double[] { 140, 160, 90 }, Faktor = 0.8 }),

        new("Adventabend", "Tannen unter einer bunten Lichterkette als Banner über die ganze Leiste, dunkler Plan in Tannengrün, Tage in Weinrot und Tannengrün mit Lichterkette, goldene Pillen",
            new EigenesDesign
            {
                Rahmen = "Adventabend", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#10231A" }, DunkleZeilen = "#183325", PlanSchrift = "#F3EBD8",
                Kopf = "#0B1F15", KopfSchrift = "#E9D9B0", Linie = "#0E2419", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 12, OrgPassend = true,
                Markierung = "#2F5A44", MeStrich = "#D9A441", MeBreite = 2, AktiveZeile = "#D9A441", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagKopfMuster = "Lichterkette:#FFD36E,#FF6B5E,#7FD1FF,#9BE37A",
                Farben = new(Tage("#7A1E24", "#1F5A3A", "#7A1E24", "#1F5A3A", "#7A1E24", "#5A4A1E", "#5A4A1E", "#D9A441", "#5A2B3B"))
                         { ["farbe_tag_schrift"] = "#FFF4DC" }
            },
            new TonRegel { Toene = new double[] { 0, 140, 45 }, Faktor = 0.7 }),

        new("Christkindlmarkt", "Buden, Lichterketten und Christbaum auf dem Weihnachtsmarkt als Banner über die ganze Leiste, warmer heller Plan, Tage in Weinrot und Holzbraun mit goldenem Rahmen",
            new EigenesDesign
            {
                Rahmen = "Christkindlmarkt", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                Eckbild = Eckbild.Eingebaut + "Eck_Christbaum.png",
                PlanHintergrund = new() { "#FBF6EE" },
                Kopf = "#3A1418", KopfSchrift = "#F2C46B", Linie = "#EADCCB", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 10, OrgPassend = true,
                Markierung = "#F6E3CF", MeStrich = "#C8102E", MeBreite = 3, AktiveZeile = "#3A1418", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#F2C46B", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#7A1E24", "#7A1E24", "#7A1E24", "#7A1E24", "#7A1E24", "#6B4528", "#6B4528", "#C8102E", "#F6D3C3"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 0, 30, 120 }, Faktor = 0.5 }),

        new("Winternacht", "Verschneiter Wald in der Nacht mit leuchtendem Christbaum als Banner über die ganze Leiste, dunkler Plan in Nachtblau, Tage mit eisblauem Rahmen",
            new EigenesDesign
            {
                Rahmen = "Winternacht", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                Eckbild = Eckbild.Eingebaut + "Eck_Laterne.png",
                PlanHintergrund = new() { "#0A1322" }, DunkleZeilen = "#111F36", PlanSchrift = "#E8F0FA",
                Kopf = "#0E1A2E", KopfSchrift = "#A9D6FF", Linie = "#1C2C47", OhneLinieRechts = AlleFelder,
                Markierung = "#1E3A60", MeStrich = "#F2C46B", MeBreite = 2, AktiveZeile = "#A9D6FF", AktiveBreite = 2, OhneAv = "#FF8A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#A9D6FF", TagBlockRundung = 10, TagAbstand = 10, TagKopfLeuchten = "#A9D6FF",
                Farben = new(Tage("#1A2E4F", "#1A2E4F", "#1A2E4F", "#1A2E4F", "#1A2E4F", "#3A2E5A", "#3A2E5A", "#F2C46B", "#5A2B3B"))
                         { ["farbe_tag_schrift"] = "#E8F0FA" }
            },
            new TonRegel { Toene = new double[] { 210, 250, 0 }, Faktor = 0.8 }),

        new("Frühling", "Blühende Bäume auf der Frühlingswiese als Banner über die ganze Leiste, heller Plan, Tage in frischem Grün und Blütenrosa",
            new EigenesDesign
            {
                Rahmen = "Frühling", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F7FBF4" },
                Kopf = "#2F5E3A", KopfSchrift = "#FFFFFF", Linie = "#DDEBD6", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 14, OrgPassend = true,
                Markierung = "#FBE3EA", MeStrich = "#D9668A", MeBreite = 3, AktiveZeile = "#2F5E3A", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#F7B2C4", TagBlockRundung = 14, TagAbstand = 8,
                Farben = new(Tage("#4F8F55", "#4F8F55", "#4F8F55", "#4F8F55", "#4F8F55", "#C2577A", "#C2577A", "#D9668A", "#F9D3DF"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 110, 340, 50 }, Faktor = 0.45 }),

        new("Sommer", "Kornfeld mit Mohn unter blauem Himmel als Banner über die ganze Leiste, heller sonniger Plan, Tage in Himmelblau und Sonnengelb",
            new EigenesDesign
            {
                Rahmen = "Sommer", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#FFFCF2" },
                Kopf = "#1D5F8C", KopfSchrift = "#FFE08A", Linie = "#F0E6C8", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 14, OrgPassend = true,
                Markierung = "#FFF1C2", MeStrich = "#E9A21E", MeBreite = 3, AktiveZeile = "#1D5F8C", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#FFD84D", TagBlockRundung = 14, TagAbstand = 8,
                Farben = new(Tage("#1D6FA3", "#1D6FA3", "#1D6FA3", "#1D6FA3", "#1D6FA3", "#B9771A", "#B9771A", "#E9A21E", "#FBE3B0"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 45, 200, 0 }, Faktor = 0.45 }),

        new("Herbst", "Bunte Bäume im Abendlicht mit fallendem Laub als Banner über die ganze Leiste, warmer heller Plan, Tage in Rostrot und Ocker",
            new EigenesDesign
            {
                Rahmen = "Herbst", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                Eckbild = Eckbild.Eingebaut + "Eck_Laubhaufen.png",
                PlanHintergrund = new() { "#FBF5EC" },
                Kopf = "#4A2E1B", KopfSchrift = "#F2B35A", Linie = "#EADCC8", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 10, OrgPassend = true,
                Markierung = "#F7E0C6", MeStrich = "#C0392B", MeBreite = 3, AktiveZeile = "#4A2E1B", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#F2B35A", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#9A4520", "#9A4520", "#9A4520", "#9A4520", "#9A4520", "#7A5A1E", "#7A5A1E", "#C0392B", "#F5D0B8"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 25, 40, 0 }, Faktor = 0.5 }),

        new("Winter", "Verschneite Tannen im klaren Wintertag als Banner über die ganze Leiste, kühler heller Plan, Tage in Eisblau und Schiefer",
            new EigenesDesign
            {
                Rahmen = "Winter", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F2F6FA" },
                Kopf = "#1F3B5A", KopfSchrift = "#DCEBFA", Linie = "#DCE4EC", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 10, OrgPassend = true,
                Markierung = "#DCEBFA", MeStrich = "#3F6E99", MeBreite = 3, AktiveZeile = "#1F3B5A", AktiveBreite = 2, OhneAv = "#F2A33A",
                TagBlockRahmen = 2, TagBlockFarbe = "#CFE6FF", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#3F6E99", "#3F6E99", "#3F6E99", "#3F6E99", "#3F6E99", "#5E7088", "#5E7088", "#C0392B", "#F2D0D0"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 210, 195, 230 }, Faktor = 0.4 }),

        new("Gothic", "Gotisches Kirchenschiff im Kerzenlicht mit Spitzbögen und rot leuchtenden Glasfenstern als Banner über die ganze Leiste, fast schwarzer Plan, Tage in Steingrau und Blutrot mit kerzengoldenem Rahmen, Schrift Cambria",
            new EigenesDesign
            {
                Rahmen = "Gothic", Grunddesign = "Standard", Schrift = "Cambria, Georgia",
                PlanHintergrund = new() { "#0D0D0F" }, DunkleZeilen = "#18171B", PlanSchrift = "#E4DED6",
                Kopf = "#08080A", KopfSchrift = "#E0B060", Linie = "#0D0D0F", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 2, OrgPassend = true,
                Markierung = "#3A2A2E", MeStrich = "#E0B060", MeBreite = 2, AktiveZeile = "#C0283A", AktiveBreite = 2, OhneAv = "#E07A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#9A7840", TagAbstand = 6,
                Farben = new(Tage("#6A121E", "#3A393F", "#6A121E", "#3A393F", "#6A121E", "#26252A", "#26252A", "#E0B060", "#4A2A30"))
                         { ["farbe_tag_schrift"] = "#F2ECE4" }
            },
            new TonRegel { Toene = new double[] { 350, 240, 40 }, Faktor = 0.45 }),

        new("Schwarze Rose", "Gotische Kapelle mit Kerzen, Samtvorhängen, roten Rosen und Glasfenstern als Banner über die ganze Leiste, schwarzer Plan, Tage in Samtrot und Schwarz mit rosenrotem Rahmen, Schrift Palatino",
            new EigenesDesign
            {
                Rahmen = "Schwarze Rose", Grunddesign = "Standard", Schrift = "Palatino Linotype, Georgia",
                Eckbild = Eckbild.Eingebaut + "Eck_SchwarzeRose.png",
                PlanHintergrund = new() { "#0A0809" }, DunkleZeilen = "#161214", PlanSchrift = "#EDE3E0",
                Kopf = "#060405", KopfSchrift = "#D9455A", Linie = "#0A0809", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 8, OrgPassend = true,
                Markierung = "#3A1A22", MeStrich = "#E8C07A", MeBreite = 2, AktiveZeile = "#D9455A", AktiveBreite = 2, OhneAv = "#E07A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#9B1B30", TagBlockRundung = 8, TagAbstand = 6,
                Farben = new(Tage("#5A0F1A", "#1E1A1C", "#5A0F1A", "#1E1A1C", "#5A0F1A", "#2A2226", "#2A2226", "#E8C07A", "#4A1A26"))
                         { ["farbe_tag_schrift"] = "#F5ECEA" }
            },
            new TonRegel { Toene = new double[] { 350, 320, 40 }, Faktor = 0.5 }),

        new("Cyber Rose", "Schwarze Rose auf nassem Boden mit rot leuchtenden Leiterbahnen als Banner über die ganze Leiste, schwarzer Plan mit silberner Schrift, Tage mit rot leuchtender Kante",
            new EigenesDesign
            {
                Rahmen = "Cyber Rose", Grunddesign = "Standard", Schrift = "Bahnschrift, Segoe UI",
                PlanHintergrund = new() { "#050507" }, DunkleZeilen = "#0E0F13", PlanSchrift = "#D8DEE6",
                Kopf = "#08080B", KopfSchrift = "#FF3B48", Linie = "#16171C", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 2, OrgPassend = true,
                Markierung = "#3A1016", MeStrich = "#C8D4E0", MeBreite = 2, AktiveZeile = "#FF2A3A", AktiveBreite = 2, OhneAv = "#FF9A3D",
                TagBlockRahmen = 1, TagBlockFarbe = "#FF2A3A", TagBlockRundung = 2, TagAbstand = 8, TagKopfLeuchten = "#FF2A3A",
                TagKopfStriche = true, NeonSchrift = true,
                Farben = new(Tage("#2A0A10", "#2A0A10", "#2A0A10", "#2A0A10", "#2A0A10", "#1A1C22", "#1A1C22", "#C8D4E0", "#4A1A24"))
                         { ["farbe_tag_schrift"] = "#F2F4F7" }
            },
            new TonRegel { Faktor = 1 }),

        new("Halloween", "Kathedrale mit leuchtender Rosette vor dem Vollmond, Fledermäuse und Friedhofszaun als Banner über die ganze Leiste, geschnitzter Kürbis unten rechts, fast schwarzer Plan, Tage in Bordeaux und Violett mit altgoldenem Rahmen",
            new EigenesDesign
            {
                Rahmen = "Halloween", Grunddesign = "Standard", Schrift = "Cambria, Georgia",
                Eckbild = Eckbild.Eingebaut + "Eck_Kuerbis.png",
                PlanHintergrund = new() { "#100C14" }, DunkleZeilen = "#1A1420", PlanSchrift = "#E6DDD0",
                Kopf = "#0B080E", KopfSchrift = "#C9A45C", Linie = "#0E0A12", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 2, OrgPassend = true,
                Markierung = "#3A2440", MeStrich = "#C9A45C", MeBreite = 2, AktiveZeile = "#B23A48", AktiveBreite = 2, OhneAv = "#E07A3D",
                TagBlockRahmen = 2, TagBlockFarbe = "#8C6A3A", TagAbstand = 6,
                Farben = new(Tage("#5A1424", "#3A1F4A", "#5A1424", "#3A1F4A", "#5A1424", "#2A2230", "#2A2230", "#C9A45C", "#4A2A3A"))
                         { ["farbe_tag_schrift"] = "#F0E6D6" }
            },
            new TonRegel { Toene = new double[] { 330, 280, 40 }, Faktor = 0.6 }),

        new("Sauna", "Finnische Sauna mit Holzbänken, dampfendem Ofen und Birkenzweigen als Banner über die ganze Leiste, Saunakübel mit Kelle unten rechts, heller Plan wie helles Saunaholz, Tage in warmem Holzbraun, Wochenende in Ofenstein-Grau",
            new EigenesDesign
            {
                Rahmen = "Sauna", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                Eckbild = Eckbild.Eingebaut + "Eck_Sauna.png",
                PlanHintergrund = new() { "#FBF4EA", "#F6EBDC" },
                Kopf = "#3A2616", KopfSchrift = "#E8A55A", Linie = "#EADCC8", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 10, OrgPassend = true,
                Markierung = "#F6DFC2", MeStrich = "#B5541E", MeBreite = 3, AktiveZeile = "#3A2616", AktiveBreite = 2, OhneAv = "#E8823A",
                TagBlockRahmen = 2, TagBlockFarbe = "#C8925A", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#8A5A32", "#8A5A32", "#8A5A32", "#8A5A32", "#8A5A32", "#5A5650", "#5A5650", "#B5541E", "#F5D0B8"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 30, 95, 205 }, Faktor = 0.5 }),

        new("Abendnetz", "Freileitung, Trafostation und Hubsteiger im Abendlicht über dem Feld als Banner über die ganze Leiste, ruhiger heller Plan, Tage in Wolkengrau-Blau, Wochenende in Feldgrün, dünner roter Me-Strich",
            new EigenesDesign
            {
                Rahmen = "Abendnetz", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#FAF9F6", "#F3F2EE" },
                Kopf = "#34404C", KopfSchrift = "#F2D3A0", Linie = "#E4E6E3", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 8, OrgPassend = true,
                Markierung = "#F4E6D0", MeStrich = "#FF0000", MeBreite = 1, AktiveZeile = "#34404C", AktiveBreite = 2, OhneAv = "#E8A03A",
                TagBlockRahmen = 2, TagBlockFarbe = "#C9D2DA", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#5A6B7B", "#5A6B7B", "#5A6B7B", "#5A6B7B", "#5A6B7B", "#6B7A52", "#6B7A52", "#B5541E", "#F5D0B8"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 210, 90, 35 }, Faktor = 0.4 }),

        new("Kabelgraben", "Kabelmontage im Graben bei Dämmerung mit Baustellenlicht, Absperrung und Kabeltrommel als Banner über die ganze Leiste, dunkler Plan in Abendblau, ruhige Farben, Me-Strich gelbweiß wie das Licht der Lampen",
            new EigenesDesign
            {
                Rahmen = "Kabelgraben", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#121821" }, DunkleZeilen = "#1A212C", PlanSchrift = "#E2E6EC",
                Kopf = "#141B26", KopfSchrift = "#F5E6A0", Linie = "#121821", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 6, OrgPassend = true,
                Markierung = "#2C3A52", MeStrich = "#FFF4C2", MeBreite = 2, AktiveZeile = "#F5E6A0", AktiveBreite = 1, OhneAv = "#E8A03A",
                TagBlockRahmen = 2, TagBlockFarbe = "#3C4C66", TagBlockRundung = 6, TagAbstand = 8,
                Farben = new(Tage("#2C3C56", "#2C3C56", "#2C3C56", "#2C3C56", "#2C3C56", "#3A3A44", "#3A3A44", "#F5E6A0", "#4A2A30"))
                         { ["farbe_tag_schrift"] = "#EEF1F5", ["orgfest:AV"] = "#6CCB5F", ["orgfett:AV"] = "ja", ["orgfest:Mitarbeit"] = "#A9C25A", ["orgfett:Mitarbeit"] = "nein" }
            },
            new TonRegel { Toene = new double[] { 215, 60, 15 }, Faktor = 0.5 }),

        new("Abendeinsatz", "Störungseinsatz am Abend: Feldweg, Einsatzwagen mit Warnlicht und Hubsteiger am Mast vor dem Sonnenuntergang als Banner über die ganze Leiste, ruhiger heller Plan, Tage in Dämmerungsblau, Wochenende in Feldgrün, Me-Strich orange wie das Warnlicht",
            new EigenesDesign
            {
                Rahmen = "Abendeinsatz", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI",
                PlanHintergrund = new() { "#F4F5F7", "#ECEEF1" },
                Kopf = "#262E38", KopfSchrift = "#F3C48A", Linie = "#E1E4E8", OhneLinieRechts = AlleFelder,
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRundung = 8, OrgPassend = true,
                Markierung = "#F7E3CC", MeStrich = "#FF8A1E", MeBreite = 2, AktiveZeile = "#262E38", AktiveBreite = 2, OhneAv = "#E07A2E",
                TagBlockRahmen = 2, TagBlockFarbe = "#C5CDD8", TagBlockRundung = 10, TagAbstand = 8,
                Farben = new(Tage("#41506A", "#41506A", "#41506A", "#41506A", "#41506A", "#4E5A44", "#4E5A44", "#B8572E", "#F6D9C4"))
                         { ["farbe_tag_schrift"] = "#FFFFFF" }
            },
            new TonRegel { Toene = new double[] { 215, 30, 95 }, Faktor = 0.4 }),

        new("Baustelle", "Asphaltgrau mit gelber Baustellenmarkierung als Tagesrahmen und rot-weißen Absperrbaken",
            new EigenesDesign
            {
                Rahmen = "Baustelle", Grunddesign = "Standard", Schrift = "Bahnschrift",
                PlanHintergrund = new() { "#2E2E2E" }, DunkleZeilen = "#3A3A3A", PlanSchrift = "#EDEDED",
                Kopf = "#262626", KopfSchrift = "#F5C400", Linie = "#4A4A4A",
                Markierung = "#5A4A00", MeStrich = "#FFFFFF", MeBreite = 2, AktiveZeile = "#4FC3F7", OhneAv = "#FF8A00",
                TagBlockRahmen = 4, TagBlockFarbe = "#F5C400", TagKopfMuster = "Baken:#E30613", TagAbstand = 10,
                Farben = new(Tage("#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#D9D9D9", "#D9D9D9", "#E30613", "#E30613"))
                         { ["farbe_tag_schrift"] = "#1A1A1A" }
            },
            new TonRegel { Toene = new double[] { 48, 0, 200 }, Faktor = 1.2 }),

        new("Maulwurf dunkel", "Für schlechtes Sehen, dunkel: große, klare Schrift (Verdana), höhere Zeilen, helle Schrift auf dunklem Grund, breite Markierungen",
            new EigenesDesign
            {
                Rahmen = "Maulwurf dunkel", Grunddesign = "Standard", Schrift = "Verdana", Groesse = 17,
                ZeilenMindesthoehe = 30, KopfHoehe = 38, KopfGroesse = 16, TagKopfGroesse = 30,
                Spaltenbreiten = MaulwurfBreiten(), OrgPassend = true,
                PlanHintergrund = new() { "#121212" }, DunkleZeilen = "#1C1C1C", PlanSchrift = "#F2F2F2",
                Kopf = "#000000", KopfSchrift = "#FFFFFF", Linie = "#5A5A5A",
                Markierung = "#5C4A00", MeStrich = "#FFD600", MeBreite = 2, AktiveZeile = "#66B3FF", AktiveBreite = 2, OhneAv = "#FF9E40",
                Farben = new(Tage("#A9C1D6", "#A9C1D6", "#A9C1D6", "#A9C1D6", "#A9C1D6", "#CFCFCF", "#CFCFCF", "#FF8A80", "#FF5252"))
                         { ["farbe_tag_schrift"] = "#000000" }
            },
            new TonRegel { Faktor = 0.35 }),

        new("TeleText", "Wie eine Videotext-Seite: schwarzer Grund, reine Blockfarben, Konsolenschrift, alles eckig und flach",
            new EigenesDesign
            {
                Rahmen = "TeleText", Grunddesign = "Standard", Schrift = "Consolas, Lucida Console", Flach = true,
                PlanHintergrund = new() { "#000000" },
                Kopf = "#0000FF", KopfSchrift = "#FFFF00", Linie = "#000000",
                ZellKnoepfe = new() { "Org", "Fahrzeug" }, ZellKnopfRand = "#000000", ZellKnopfRundung = 0, ZellKnopf3D = 0,
                ZellKnopfAbstand = 2, ZellKnopfOhneGlanz = true, OrgPassend = true,
                Markierung = "#FFFF00", MeStrich = "#FF0000", MeBreite = 2, AktiveZeileFlaeche = "#5500FFFF", OhneAv = "#FF00FF",
                Farben = new(Tage("#00FFFF", "#FFFF00", "#00FF00", "#FF00FF", "#00FFFF", "#FFFFFF", "#FFFFFF", "#FF0000", "#FF0000"))
                         { ["farbe_tag_schrift"] = "#000000" }
            },
            new TonRegel { Raster = 60, Faktor = 1.6 }),

        new("Knete", "Pastell ohne Gitter, Name, Org, Fahrzeug und Erledigt als dicke weiche Knöpfe wie aus Knetmasse",
            new EigenesDesign
            {
                Rahmen = "Knete", Grunddesign = "Standard", Schrift = "Segoe UI Variable Display, Segoe UI", GitterAus = true,
                ZeilenNeutral = "#FFF8F2", PlanHintergrund = new() { "#FBE9DD" },
                Kopf = "#FFE3D3", KopfSchrift = "#3D2E3A", KopfVerlauf = new() { "#FFF3EB", "#FBD5C1" }, Linie = "#F4E2D6",
                ZellKnoepfe = new() { "Name", "Org", "Fahrzeug", "Erledigt" }, ZellKnopfRand = "#F2D7C9",
                ZellKnopfRundung = 14, ZellKnopf3D = 1, ZellKnopfAbstand = 3, ZellKnopfDicke = 1, OrgPassend = true,
                Markierung = "#FFE3EA", MeStrich = "#E5738F", AktiveZeile = "#E5738F", OhneAv = "#F0A35E",
                Farben = Tage("#E5738F", "#E8955A", "#4FAF8A", "#5B95CC", "#9A7BCF", "#B8A9A0", "#9C8C84", "#E5738F", "#FFD0DA")
            },
            new TonRegel { Faktor = 0.7 }),
    };

    /// <summary>Gemeinsame Grundwerte der modernen Designs (1.172).</summary>
    private static EigenesDesign Pillen(EigenesDesign d)
    {
        d.Grunddesign = "Standard";
        d.Schrift ??= "Segoe UI Variable Display, Segoe UI";
        d.OhneLinieRechts = new() { "IdNummer", "Org", "Gruppe", "Fahrzeug" };
        d.ZellKnoepfe = new() { "Org", "Fahrzeug" };
        d.OrgPassend = true;
        return d;
    }



    private static Dictionary<string, string> Tage(string mo, string di, string mi, string don, string fr, string sa, string so,
                                                   string bereitschaft, string doppelt) => new()
    {
        ["farbe_montag"] = mo, ["farbe_dienstag"] = di, ["farbe_mittwoch"] = mi, ["farbe_donnerstag"] = don,
        ["farbe_freitag"] = fr, ["farbe_samstag"] = sa, ["farbe_sonntag"] = so,
        ["farbe_bereitschaft_name"] = bereitschaft, ["farbe_doppelbelegung"] = doppelt
    };


    // ---- Farbrechnung -------------------------------------------------

    /// <summary>Neuer Farbton/Sättigung, aber gleiche Helligkeit (wie das Auge sie sieht) wie das Original.</summary>
    public static string Umfaerben(string hex, Func<double, double, (double H, double S)> ton)
    {
        if (!TryRgb(hex, out var c)) return hex;
        var (h, s, _) = Hsl(c);
        var (h2, s2) = ton(h, s);
        double ziel = Helligkeit(c);
        double lo = 0, hi = 1;
        for (int i = 0; i < 24; i++)   // Halbieren: Helligkeit steigt mit L
        {
            double mitte = (lo + hi) / 2;
            if (Helligkeit(AusHsl(h2, s2, mitte)) < ziel) lo = mitte; else hi = mitte;
        }
        var n = AusHsl(h2, s2, (lo + hi) / 2);
        return $"#{n.R:X2}{n.G:X2}{n.B:X2}";
    }

    /// <summary>
    /// Leuchtende Schriftfarbe auf dunklem Grund: Farbton bleibt, Sättigung voll, Helligkeit in einem
    /// Band, das auf Schwarz gut lesbar und noch farbig ist. Graue Farben bleiben grau (nur heller).
    /// </summary>
    public static string? Neon(string? hex, double mindestHell = 150, double hoechstHell = 175)
    {
        if (string.IsNullOrWhiteSpace(hex) || !TryRgb(hex, out var c)) return null;
        var (h, s, _) = Hsl(c);
        bool grau = s < 0.08;
        double s2 = grau ? s : 1;
        // Pastellfarben (z. B. Gruppen) werden dunkler und damit kräftiger, dunkle Farben heller
        double ziel = grau ? Math.Max(Helligkeit(c), mindestHell) : Math.Clamp(Helligkeit(c), mindestHell, hoechstHell);
        double lo = 0, hi = 1;
        for (int i = 0; i < 24; i++)
        {
            double mitte = (lo + hi) / 2;
            if (Helligkeit(AusHsl(h, s2, mitte)) < ziel) lo = mitte; else hi = mitte;
        }
        var n = AusHsl(h, s2, (lo + hi) / 2);
        return $"#{n.R:X2}{n.G:X2}{n.B:X2}";
    }

    private static double Helligkeit(Color c) => Farben.Helligkeit(c);

    private static bool TryRgb(string hex, out Color c)
    {
        c = Colors.White;
        if (Farbumwandler.Pinsel(hex) is not SolidColorBrush b) return false;
        c = b.Color;
        return true;
    }

    private static (double H, double S, double L) Hsl(Color c)
    {
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
        double l = (max + min) / 2, d = max - min;
        if (d < 1e-9) return (0, 0, l);
        double s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        double h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
        return (h * 60, s, l);
    }

    private static Color AusHsl(double h, double s, double l)
    {
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
        double Kanal(double t)
        {
            t = (t % 1 + 1) % 1;
            if (t < 1 / 6.0) return p + (q - p) * 6 * t;
            if (t < 0.5) return q;
            if (t < 2 / 3.0) return p + (q - p) * (2 / 3.0 - t) * 6;
            return p;
        }
        double hh = h / 360;
        return Color.FromRgb((byte)Math.Round(Kanal(hh + 1 / 3.0) * 255), (byte)Math.Round(Kanal(hh) * 255),
                             (byte)Math.Round(Kanal(hh - 1 / 3.0) * 255));
    }
}
