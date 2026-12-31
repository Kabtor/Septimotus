// =====================================================================
//  Rahmenfarben.cs – Farben für Leisten, Knöpfe, Menüs und Titelleiste
// =====================================================================
//  Wunsch (29.11.2026, Version 1.83): Fensterrahmen mit den
//  Knöpfen und alle Menüs sollen umschaltbar sein: hell, dunkel, grau
//  (klassisch Windows), dunkelblau, hellblau, dunkelrot, hellrot.
//  Weitere (z. B. Firmenfarben) kommen aus Designpaketen (DesignPakete.cs).
//
//  So geht's: Alle Leisten, Knöpfe und Menüs holen ihre Farbe über einen
//  Namen ("LeisteHintergrund", "KnopfRand" ...) aus den Ressourcen des
//  Programms (App.xaml), und zwar mit DynamicResource = "nimm, was gerade
//  dort steht". Ein Rahmenstil tauscht nur diese Farben aus, alles Offene
//  färbt sich sofort um. Fenster, die ihren Inhalt im Code bauen
//  (Grunddaten, Serie ...), nehmen die Farben beim nächsten Öffnen.
//  Gilt für den ganzen Rechner (planer.ansicht.json, "Rahmen").
//
//  Die Farbwerte sind ein Vorschlag. Ein neuer Stil = eine Zeile unten.
//

using System.Windows;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

/// <summary>Ein Satz Rahmenfarben. Dunkel = helle Schrift auf dunklem Grund (Titelleiste im dunklen Modus).</summary>
public sealed record Rahmenstil(
    string Name, bool Dunkel,
    string Leiste, string Rand, string Schrift, string SchriftLeise,
    string Knopf, string KnopfRand, string KnopfRandHover,
    string Akzent, string MenueRand, string MenueHover, string Gesperrt,
    string Griff, string GriffHover, string GriffZiehen,
    string Feld, string Aktiv)
{
    /// <summary>Hintergrund der Menüs (null = wie die Leiste).</summary>
    public string? Menue { get; init; }
    public string? MenueSchrift { get; init; }
    public string? MenueSchriftLeise { get; init; }
    /// <summary>Haken im Menü (null = Akzent).</summary>
    public string? MenueAkzent { get; init; }
    /// <summary>Schrift auf den Knöpfen (null = Leistenschrift).</summary>
    public string? KnopfSchrift { get; init; }
    /// <summary>Zweite Fläche, z. B. Karten in den Einstellungen, KW im Kalender (null = Knopffarbe).</summary>
    public string? Flaeche { get; init; }
    /// <summary>Titelleiste, falls anders als die Leiste.</summary>
    public string? Titel { get; init; }
    public string? TitelSchrift { get; init; }
    public bool? TitelDunkel { get; init; }
    /// <summary>1.140: Statusleiste unten, falls anders als der Rand (Standard).</summary>
    public string? Status { get; init; }
    /// <summary>1.148: Schrift der Statusleiste, falls anders als die leise Leistenschrift (Cyberpunk: schwarz auf Cyan).</summary>
    public string? StatusSchrift { get; init; }
    /// <summary>Rundung der Knöpfe (3 = wie bisher, 14 = "Pille").</summary>
    public double Rundung { get; init; } = 3;
    /// <summary>Symbole auf Knöpfen und in Menüs (Symbole.cs).</summary>
    public bool Icons { get; init; }
    /// <summary>Farbe des Logos aus dem Designpaket (null = weiß auf dunklen, blau auf hellen Leisten).</summary>
    public string? Logo { get; init; }
    /// <summary>Angezeigte KW unten (Hintergrund) und Rand der aktuellen Woche (null = wie bisher).</summary>
    public string? KwAktiv { get; init; }
    public string? KwHeute { get; init; }

    /// <summary>Ecken einzeln (z. B. links rund, rechts eckig). null = Rundung überall.</summary>
    public CornerRadius? Ecken { get; init; }
    /// <summary>Randdicke der Knöpfe (z. B. Jump &amp; Run unten dicker = Blockschatten). null = 1.</summary>
    public Thickness? KnopfRandDicke { get; init; }
    /// <summary>Innenabstand der Knöpfe. null = 10,4.</summary>
    public Thickness? KnopfPolster { get; init; }
    /// <summary>Innenabstand der Knöpfe in Fenstern und Dialogen. null = 12,5.</summary>
    public Thickness? FensterKnopfPolster { get; init; }
    /// <summary>Hauptknopf (Speichern, OK). null = Akzentfarbe.</summary>
    public string? HauptKnopf { get; init; }
    /// <summary>Knopf für Schritte ohne Zurück (Endgültig löschen). null = Rot.</summary>
    public string? GefahrKnopf { get; init; }
    /// <summary>Wo der Text im Knopf steht (z. B. rechts unten).</summary>
    public HorizontalAlignment KnopfTextH { get; init; } = HorizontalAlignment.Center;
    public VerticalAlignment KnopfTextV { get; init; } = VerticalAlignment.Center;
    /// <summary>Knopftexte in GROSSBUCHSTABEN.</summary>
    public bool Gross { get; init; }
    /// <summary>Schriftart der Knöpfe (null = wie bisher).</summary>
    public string? KnopfSchriftart { get; init; }
    /// <summary>1.126: eigene Planer-Piktogramme (Palme bei Urlaub, Drehpfeil bei Serie) auch ohne Symbole (Win 3.11).</summary>
    public bool Piktos { get; init; }
    /// <summary>1.227: Symbole ja, aber ohne Planer-Piktogramme (Palme, Serienpfeile).</summary>
    public bool OhnePiktos { get; init; }
    /// <summary>1.126: nie Symbole, auch nicht auf Lupe/Zahnrad: dort Windows-Zeichen oder KnopfWorte.</summary>
    public bool OhneSymbole { get; init; }
    /// <summary>1.126: Wörter statt Symbol auf einzelnen Leistenknöpfen (Name des Knopfs → Wort), z. B. "KONFIG".</summary>
    public Dictionary<string, string>? KnopfWorte { get; init; }
    /// <summary>1.127: eigenes Symbol für den Einstellungsknopf (z. B. "Pikto_ZahnradHart", "Farbig_Win311"). null = wie bisher.</summary>
    public string? Zahnrad { get; init; }
    /// <summary>1.129: zweites Logo mittig in der Leiste (Bild aus dem Designpaket oder Datei im Bilderordner). Verschwindet beim Schmalerwerden zuerst.</summary>
    public string? ZweitLogo { get; init; }
    /// <summary>Jeder Knopf eine andere Farbe aus dieser Liste. null = alle gleich.</summary>
    public string[]? Bunt { get; init; }
    /// <summary>1.98: Figur unten rechts auf dem Rand des Planers (Bild in Oberflaeche/Bilder). null = keine.</summary>
    public string? Maskottchen { get; init; }
    /// <summary>1.119: Gruppe im Designs-Fenster (null = Rahmen und Menüs, "Farbschema" = eigene Gruppe).</summary>
    public string? Gruppe { get; init; }
    /// <summary>Bannerbild im freien Platz der oberen Leiste ("eingebaut:Name.jpg" oder Bild aus dem Designpaket). null = keins.</summary>
    public string? Banner { get; init; }
    /// <summary>Höhe des Banners (null = 44).</summary>
    public double? BannerHoehe { get; init; }
    /// <summary>Welcher Streifen des Banners zu sehen ist: 0 = oben, 0,5 = Mitte, 1 = unten.</summary>
    public double BannerStelle { get; init; } = 0.5;
    /// <summary>Banner als Hintergrund der ganzen oberen Leiste statt im freien Platz.</summary>
    public bool BannerLeiste { get; init; }
    /// <summary>Banner höchstens so viel breiter als das Bild selbst (1,5 = oben/unten höchstens ein Drittel weg),
    /// mittig im freien Platz und an den Rändern weich ausgeblendet. null = ganzer freier Platz.</summary>
    public double? BannerStreckung { get; init; }
    /// <summary>Schriftart der Menüs (null = Segoe UI).</summary>
    public string? MenueSchriftart { get; init; }
    /// <summary>Schriftgröße der Menüs (null = 12).</summary>
    public double? MenueSchriftGroesse { get; init; }
    /// <summary>Schrift des Menüpunkts unter der Maus (null = MenueSchrift).</summary>
    public string? MenueHoverSchrift { get; init; }
    /// <summary>Rundung des Menüpunkts unter der Maus (null = 3).</summary>
    public double? MenueRundung { get; init; }
    /// <summary>Pixel-Symbole im Zahnrad-Menü: "farbig" (16 Farben), "einfarbig" (in der Schriftfarbe), "teletext" (grobe Blöcke). null = Linien-Symbole.</summary>
    public string? MenueSymbole { get; init; }
    /// <summary>Größe der Symbole im Menü (null = 16).</summary>
    public double? MenueSymbolGroesse { get; init; }
    /// <summary>Strichstärke der Linien-Symbole als Faktor (null = 1).</summary>
    public double? SymbolStrich { get; init; }
    /// <summary>Abgeschrägte Ecken der Knöpfe (oben links und unten rechts) in Pixel. 0 = keine.</summary>
    public double KnopfSchraeg { get; init; }
    /// <summary>Leuchten um die Knöpfe (Farbe). null = keins.</summary>
    public string? KnopfLeuchten { get; init; }
}

public static class Rahmenfarben
{
    //                       Name               dunkel  Leiste     Rand       Schrift    leise      Knopf      KnopfRand  Hover      Akzent     MenüRand   MenüHover  gesperrt   Griff      GriffHover GriffZiehen Feld      Aktiv
    /// <summary>Alle Rahmenstile: die festen unten plus die 25 Farbschemata (Farbschemata.cs, 1.119).</summary>
    /// Als Eigenschaft, weil die Felder in Textreihenfolge angelegt werden (Feste steht weiter unten).
    public static Rahmenstil[] Alle => _alle ??= Reihenfolge(AbWerk, s => s.Name, DesignPakete.RahmenFolge);
    private static Rahmenstil[] AbWerk => Reihenfolge(DesignPakete.MitPaketen(Feste.Concat(Farbschemata.Stile()), DesignPakete.Rahmen, s => s.Name), s => s.Name, new[]
    {
        "Dunkel", "Hell", "Tabelle", "Septimotus", "Septimotus hell", "Septimotus Balken", "Septimotus Glas",
        "Cupertino", "Cupertino dunkel", "Retro 3.11", "Jump & Run", "Klötzchenwelt", "Vice Sunset", "Matrix", "Zero Day", "Cyberpunk", "Cyberpunk Neon", "Schwarz-Rot-Gold", "Bayern",
        "Grau (klassisch)", "Dunkelblau", "Hellblau", "Dunkelrot", "Hellrot",
        "Nordlicht", "Salbei", "Soft UI", "Tiefsee", "Kupfer & Schiefer",
        "Bento", "Redaktion", "Glas", "Glas Robert", "Glas Kante", "Blaupause", "Knete", "DOS", "Regenbogen", "Maulwurf", "Maulwurf dunkel", "TeleText", "Netzplan", "Warnfarben", "Kabelfarben", "Baustelle", "Hochspannung", "Windpark", "Solarfeld", "Umspannwerk", "Ortsnetz", "Trafostation", "Vektor",
        "Adventabend", "Christkindlmarkt", "Winternacht", "Frühling", "Sommer", "Herbst", "Winter", "Gothic", "Schwarze Rose", "Cyber Rose", "Halloween", "Sauna", "Abendnetz", "Kabelgraben", "Abendeinsatz"
    });

    /// <summary>Erst die Namen aus der Liste in dieser Reihenfolge, dann der Rest in der alten Reihenfolge.</summary>
    public static T[] Reihenfolge<T>(IEnumerable<T> alle, Func<T, string> name, string[] zuerst)
    {
        var liste = alle.ToList();
        int Platz(T x) { int i = Array.IndexOf(zuerst, name(x)); return i < 0 ? zuerst.Length : i; }
        return liste.Select((x, i) => (x, i)).OrderBy(p => Platz(p.x)).ThenBy(p => p.i).Select(p => p.x).ToArray();
    }
    private static Rahmenstil[]? _alle;

    /// <summary>Liste neu zusammenstellen (nach dem Laden von Design-Paketen).</summary>
    public static void Neu() => _alle = null;

    private static readonly Rahmenstil[] Feste =
    {
        new("Dunkel",            true,  "#2D2D30", "#1E1E1E", "#F0F0F0", "#B0B0B0", "#3E3E42", "#55555A", "#9A9AA0", "#4FA3E0", "#4A4A50", "#3E4A5A", "#7A7A7A", "#686870", "#8A8A92", "#A8A8B0", "#252526", "#F4B084")
            { Logo = "#2B5DFF", Icons = true, OhnePiktos = true },
        new("Hell",              false, "#F3F3F3", "#D0D0D0", "#1E1E1E", "#5A5A5A", "#FFFFFF", "#ADADAD", "#0078D7", "#0078D7", "#CCCCCC", "#CCE4F7", "#A0A0A0", "#C2C2C2", "#A6A6A6", "#888888", "#FFFFFF", "#C0504D"),
        new("Grau (klassisch)",  false, "#D4D0C8", "#808080", "#000000", "#404040", "#E4E1DA", "#808080", "#000080", "#000080", "#808080", "#B6BDD2", "#8C8C8C", "#B0ACA4", "#9C988F", "#807C74", "#FFFFFF", "#A04000"),
        new("Dunkelblau",        true,  "#1F2A44", "#141C2E", "#F0F4FA", "#A9B6CC", "#2C3A5C", "#43557D", "#8FA6D0", "#6CB4FF", "#3A4A6C", "#34507E", "#6E7A90", "#4A5B80", "#62759C", "#7D90B5", "#19223A", "#FFB070"),
        new("Hellblau",          false, "#DCEAF7", "#A9C4E2", "#0F2440", "#3F5878", "#F4F9FE", "#8FB0D6", "#1F5FA8", "#1F6FC5", "#A9C4E2", "#B9D5F2", "#8AA0BA", "#A9C4E2", "#8FB0D6", "#6F95C4", "#FFFFFF", "#C05A00"),
        new("Dunkelrot",         true,  "#4A1416", "#300C0D", "#FBEFEF", "#D6AEAE", "#5E1D20", "#7E3236", "#D49A9C", "#FF8A80", "#6E2A2D", "#74282C", "#9A7070", "#7A3437", "#94484B", "#AE6064", "#3C1012", "#FFC07A"),
        new("Hellrot",           false, "#F8DEDC", "#E4AAA6", "#3A0E0C", "#7A3A36", "#FFF3F2", "#D99490", "#B3261E", "#C62828", "#E4AAA6", "#F2C1BD", "#B38E8B", "#E4AAA6", "#D99490", "#C9746F", "#FFFFFF", "#9C3D00"),
        new("Tabelle",           true,  "#4E4E4E", "#424242", "#FFFFFF", "#D0D0D0", "#5C5C5C", "#707070", "#A6A6A6", "#5BC98C", "#666666", "#5E5E5E", "#8A8A8A", "#7A7A7A", "#9A9A9A", "#B4B4B4", "#3E3E3E", "#5BC98C")
            { Titel = "#4E4E4E", Rundung = 4, KwAktiv = "#217346", KwHeute = "#5BC98C" },
        new("Elegant (Anthrazit)", true, "#232326", "#18181A", "#EDE8DF", "#A8A196", "#2F2F33", "#4A4740", "#C8A96A", "#C8A96A", "#3E3B36", "#3A3630", "#6F6A62", "#55524C", "#6E6A62", "#8A857B", "#1C1C1E", "#E3C58A")
            { Rundung = 2 },
        new("Modern (Schwarz)",  true,  "#121417", "#0A0B0D", "#F2F4F7", "#9AA3AF", "#1F2329", "#2E343C", "#22D3EE", "#22D3EE", "#2E343C", "#1E3A44", "#5C6470", "#3A414B", "#4F5864", "#6B7684", "#0E1013", "#FACC15")
            { Rundung = 6 },

        new("Zero Day",          true,  "#0B1020", "#1E2A44", "#E6EDF3", "#8B97B0", "#121A2E", "#00E5FF", "#A855F7", "#00E5FF", "#1E2A44", "#1C2540", "#3A4458", "#1E2A44", "#00E5FF", "#A855F7", "#121A2E", "#A855F7")
            { KnopfSchrift = "#E6EDF3", Menue = "#121A2E", MenueSchrift = "#E6EDF3", MenueSchriftLeise = "#8B97B0", MenueAkzent = "#A855F7",
              Flaeche = "#1C2540", Titel = "#070B16", TitelSchrift = "#00E5FF", Rundung = 6,
              KwAktiv = "#0E7490", KwHeute = "#7C3AED",
              Banner = Eckbild.Eingebaut + "Banner_ZeroDay.jpg" },
        new("Schwarz-Rot-Gold",  true,  "#141414", "#FFCE00", "#FFFFFF", "#B0B0B0", "#DD0000", "#FFCE00", "#FFFFFF", "#FFCE00", "#DD0000", "#FFE3E3", "#5A5A5A", "#3A3A3A", "#DD0000", "#FFCE00", "#262626", "#FFCE00")
            { KnopfSchrift = "#FFFFFF", Menue = "#FFFFFF", MenueSchrift = "#1A1A1A", MenueSchriftLeise = "#6A6A6A", MenueAkzent = "#DD0000",
              Flaeche = "#DD0000", Titel = "#000000", TitelSchrift = "#FFCE00", Rundung = 2,
              KnopfRandDicke = new Thickness(0, 0, 0, 4), KwAktiv = "#DD0000", KwHeute = "#FFCE00",
              Banner = Eckbild.Eingebaut + "Banner_SchwarzRotGold.png" },
        new("Bayern",            false, "#FFFFFF", "#0066B3", "#003C71", "#4A6F94", "#0066B3", "#0066B3", "#003C71", "#0066B3", "#9CC3E6", "#E3EFFA", "#9AA9B8", "#9CC3E6", "#5E9ED6", "#0066B3", "#FFFFFF", "#003C71")
            { KnopfSchrift = "#FFFFFF", Menue = "#FFFFFF", MenueSchrift = "#003C71", MenueSchriftLeise = "#4A6F94", MenueAkzent = "#0066B3",
              Flaeche = "#E3EFFA", Titel = "#0066B3", TitelSchrift = "#FFFFFF", TitelDunkel = true, Status = "#0066B3", StatusSchrift = "#FFFFFF",
              Rundung = 4, KwAktiv = "#0066B3", KwHeute = "#C8102E",
              Banner = Eckbild.Eingebaut + "Banner_Bayern.png" },
        new("Myrte Nacht",       true,  "#0B1716", "#1C3A36", "#E8F4F2", "#8FB3AE", "#102423", "#5FE0C8", "#DBE9F4", "#5FE0C8", "#1C3A36", "#17302D", "#3A5450", "#1C3A36", "#5FE0C8", "#DBE9F4", "#102423", "#3AB09E")
            { Banner = Eckbild.Eingebaut + "Banner_MyrteNacht.png", BannerLeiste = true, KnopfSchrift = "#E8F4F2", Menue = "#102423", MenueSchrift = "#E8F4F2", MenueSchriftLeise = "#8FB3AE", MenueAkzent = "#5FE0C8",
              Flaeche = "#17302D", Titel = "#070F0E", TitelSchrift = "#5FE0C8", Rundung = 6,
              KwAktiv = "#317873", KwHeute = "#5FE0C8" },

        // Nordlicht: Nachtblau mit Polarlicht-Türkis und Violett (Aurora-Verläufe, gedämpft)
        new("Nordlicht",         true,  "#1B2333", "#121826", "#E8EEF6", "#94A3B8", "#243047", "#33415C", "#5EEAD4", "#5EEAD4", "#33415C", "#2A3A55", "#4B5568", "#33415C", "#475A7A", "#5EEAD4", "#151C2A", "#A78BFA")
            { KnopfSchrift = "#E8EEF6", Menue = "#1F2940", MenueSchrift = "#E8EEF6", MenueSchriftLeise = "#94A3B8", MenueAkzent = "#5EEAD4",
              Flaeche = "#243047", Titel = "#121826", TitelSchrift = "#E8EEF6", Rundung = 10,
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#0F766E", KwHeute = "#A78BFA",
              Zahnrad = "Pikto_ZahnradFein", Banner = Eckbild.Eingebaut + "Banner_Nordlicht.png", BannerLeiste = true },
        // Salbei: helles Leinen, Salbeigrün und Terrakotta (skandinavisch, warm, viel Luft)
        new("Salbei",            false, "#EFEBE3", "#D9D2C5", "#2F3A33", "#6B756D", "#FAF8F4", "#D2CABC", "#6F9A7E", "#5E8A6E", "#D9D2C5", "#E3ECE5", "#A8A194", "#D2CABC", "#B9B0A1", "#5E8A6E", "#FFFFFF", "#C9774F")
            { KnopfSchrift = "#2F3A33", Menue = "#FAF8F4", MenueSchrift = "#2F3A33", MenueSchriftLeise = "#6B756D", MenueAkzent = "#5E8A6E",
              Flaeche = "#E6E0D5", Titel = "#E7E2D8", TitelSchrift = "#2F3A33", TitelDunkel = false, Rundung = 10,
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#5E8A6E", KwHeute = "#C9774F",
              Zahnrad = "Pikto_ZahnradBlatt" },
        // Tiefsee: Petrol und Meerestöne, Koralle als einziger warmer Akzent, kräftigere Tiefe im Plan
        new("Tiefsee",           true,  "#0F2A33", "#0A1D24", "#E6F2F2", "#8FB3B5", "#163A45", "#24525F", "#FF8C78", "#4FD1C5", "#24525F", "#1E4A57", "#4B6A70", "#24525F", "#2F6676", "#4FD1C5", "#0C232B", "#FF8C78")
            { KnopfSchrift = "#E6F2F2", Menue = "#123440", MenueSchrift = "#E6F2F2", MenueSchriftLeise = "#8FB3B5", MenueAkzent = "#4FD1C5",
              Flaeche = "#163A45", Titel = "#0A1D24", TitelSchrift = "#E6F2F2", Rundung = 8,
              KnopfRandDicke = new Thickness(1, 1, 1, 2), KwAktiv = "#0E7C86", KwHeute = "#E0705C" },
        // Kupfer & Schiefer: Schiefergrau mit Kupfer, helle Menüs, ruhig und edel
        new("Kupfer & Schiefer", true,  "#2B2F36", "#1E2126", "#F1ECE6", "#A8A29A", "#363B44", "#4A505B", "#D08A5B", "#C8794A", "#4A505B", "#F3E4D8", "#6B6F76", "#4A505B", "#5C636F", "#C8794A", "#24272D", "#C8794A")
            { KnopfSchrift = "#F1ECE6", Menue = "#FAF6F1", MenueSchrift = "#2B2F36", MenueSchriftLeise = "#6B6F76", MenueAkzent = "#C8794A",
              Flaeche = "#363B44", Titel = "#1E2126", TitelSchrift = "#E8B48F", Rundung = 4,
              KnopfRandDicke = new Thickness(1, 1, 1, 2), KwAktiv = "#A85F33", KwHeute = "#6F8FA6" },

        // Bento: weiße Leisten wie moderne Web-Apps, Indigo-Akzent, große Rundungen
        new("Bento",             false, "#FFFFFF", "#E5E7EB", "#111827", "#6B7280", "#F3F4F6", "#E5E7EB", "#6366F1", "#4F46E5", "#E5E7EB", "#EEF2FF", "#9CA3AF", "#D1D5DB", "#9CA3AF", "#4F46E5", "#FFFFFF", "#F59E0B")
            { KnopfSchrift = "#111827", Menue = "#FFFFFF", MenueSchrift = "#111827", MenueSchriftLeise = "#6B7280", MenueAkzent = "#4F46E5",
              Flaeche = "#F3F4F6", Titel = "#FFFFFF", TitelSchrift = "#111827", TitelDunkel = false, Rundung = 12,
              KnopfRandDicke = new Thickness(0), KnopfSchriftart = "Segoe UI Variable Display, Segoe UI",
              KwAktiv = "#4F46E5", KwHeute = "#F59E0B", Zahnrad = "Pikto_ZahnradFein" },
        // Redaktion: Zeitungspapier, schwarze Schrift, Serifen, eckig, Dunkelrot als einziger Akzent
        new("Redaktion",         false, "#F7F3EA", "#1A1A1A", "#1A1A1A", "#5C5649", "#F7F3EA", "#1A1A1A", "#9B2C2C", "#9B2C2C", "#1A1A1A", "#EFE6D2", "#A39C8C", "#CFC6B2", "#A39C8C", "#9B2C2C", "#FFFDF8", "#9B2C2C")
            { KnopfSchrift = "#1A1A1A", Menue = "#FBF8F1", MenueSchrift = "#1A1A1A", MenueSchriftLeise = "#5C5649", MenueAkzent = "#9B2C2C",
              Flaeche = "#EFE6D2", Titel = "#F7F3EA", TitelSchrift = "#1A1A1A", TitelDunkel = false, Rundung = 0,
              KnopfRandDicke = new Thickness(0, 0, 0, 1), KnopfSchriftart = "Georgia",
              KwAktiv = "#1A1A1A", KwHeute = "#9B2C2C", Logo = "#1A1A1A" },
        // Glas: tiefes Indigo, Eisblau als Akzent; der Plan dahinter leuchtet im Verlauf
        new("Glas",              true,  "#1A1530", "#100C22", "#F1F0FF", "#A9A4D0", "#2A2350", "#4A4280", "#8BE3FF", "#8BE3FF", "#3A3170", "#2E2860", "#5A5580", "#3A3170", "#4A4280", "#8BE3FF", "#14102A", "#F9A8D4")
            { KnopfSchrift = "#F1F0FF", Menue = "#221C42", MenueSchrift = "#F1F0FF", MenueSchriftLeise = "#A9A4D0", MenueAkzent = "#8BE3FF",
              Flaeche = "#2A2350", Titel = "#100C22", TitelSchrift = "#F1F0FF", Rundung = 12,
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#5B4BC4", KwHeute = "#DB2777" },
        new("Glas Robert",       true,  "#262A31", "#1A1D22", "#F2F4F7", "#A7AFBA", "#323843", "#4B5361", "#7CC4F0", "#7CC4F0", "#3A414D", "#2F3A4A", "#68707C", "#4B5361", "#5E6775", "#7CC4F0", "#1E2227", "#F4B084")
            { KnopfSchrift = "#F2F4F7", Menue = "#2B3038", MenueSchrift = "#F2F4F7", MenueSchriftLeise = "#A7AFBA", MenueAkzent = "#7CC4F0",
              Flaeche = "#323843", Titel = "#1A1D22", TitelSchrift = "#F2F4F7", Rundung = 12,
              KnopfRandDicke = new Thickness(1, 1, 1, 2),
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#3F6E9E", KwHeute = "#E0553A" },
        new("Glas Kante",        true,  "#1A1530", "#100C22", "#F1F0FF", "#A9A4D0", "#2E2758", "#8B84C9", "#8BE3FF", "#8BE3FF", "#3A3170", "#2E2860", "#5A5580", "#3A3170", "#4A4280", "#8BE3FF", "#14102A", "#F9A8D4")
            { KnopfSchrift = "#F1F0FF", Menue = "#221C42", MenueSchrift = "#F1F0FF", MenueSchriftLeise = "#A9A4D0", MenueAkzent = "#8BE3FF",
              Flaeche = "#2A2350", Titel = "#100C22", TitelSchrift = "#F1F0FF", Rundung = 0,
              KnopfRandDicke = new Thickness(1, 1, 2, 3),
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#5B4BC4", KwHeute = "#DB2777" },
        new("Regenbogen",        true,  "#1E1B2E", "#15121F", "#FFFFFF", "#C9C3E0", "#2E2945", "#FFFFFF", "#FFFFFF", "#FFD23F", "#3A3456", "#2E2945", "#6E6888", "#3A3456", "#4E4770", "#FFD23F", "#15121F", "#FF5C8A")
            { KnopfSchrift = "#FFFFFF", Menue = "#26223A", MenueSchrift = "#FFFFFF", MenueSchriftLeise = "#C9C3E0", MenueAkzent = "#FFD23F",
              Flaeche = "#2E2945", Titel = "#15121F", TitelSchrift = "#FFFFFF", Rundung = 10,
              Bunt = new[] { "#C8102E", "#D35400", "#B7950B", "#138D3C", "#1F4FB4", "#6C2A8C" },
              KnopfSchriftart = "Segoe UI Variable Display, Segoe UI", KwAktiv = "#6C2A8C", KwHeute = "#C8102E" },
        // Blaupause: technisches Dunkelblau, eckig, Konstruktionsschrift
        new("Blaupause",         true,  "#173A6B", "#0F2A50", "#FFFFFF", "#B9CCE6", "#1F4E8C", "#7FA6DA", "#FFFFFF", "#9CC3F5", "#0F2A50", "#E8F0FB", "#5A7AA6", "#2A5A96", "#7FA6DA", "#FFFFFF", "#123058", "#FFD166")
            { KnopfSchrift = "#FFFFFF", Menue = "#F4F8FD", MenueSchrift = "#173A6B", MenueSchriftLeise = "#5A7AA6", MenueAkzent = "#E4572E",
              Flaeche = "#1F4E8C", Titel = "#0F2A50", TitelSchrift = "#FFFFFF", Rundung = 0,
              KnopfSchriftart = "Bahnschrift", KwAktiv = "#E4572E", KwHeute = "#FFD166", Zahnrad = "Pikto_ZahnradHart",
              Banner = Eckbild.Eingebaut + "Banner_Blaupause.png", BannerHoehe = 40 },
        // Knete: Pastell-Pfirsich, dicke weiche Knöpfe wie aus Knetmasse (Claymorphism)
        new("Knete",             false, "#FFF1E8", "#F2D7C9", "#3D2E3A", "#7A6670", "#FFFFFF", "#F2D7C9", "#FF8FAB", "#E5738F", "#F2D7C9", "#FFE3EA", "#C9B3AA", "#F2D7C9", "#E7C3B3", "#E5738F", "#FFFFFF", "#6CC3A0")
            { KnopfSchrift = "#3D2E3A", Menue = "#FFF8F3", MenueSchrift = "#3D2E3A", MenueSchriftLeise = "#7A6670", MenueAkzent = "#E5738F",
              Flaeche = "#FFE3D3", Titel = "#FFF1E8", TitelSchrift = "#3D2E3A", TitelDunkel = false, Rundung = 18,
              KnopfRandDicke = new Thickness(1, 1, 1, 4), KnopfSchriftart = "Segoe UI Variable Display, Segoe UI",
              KwAktiv = "#E5738F", KwHeute = "#6FA8DC", Zahnrad = "Pikto_ZahnradFein" },
        new("Maulwurf",          false, "#F2F2F2", "#8A8A8A", "#111111", "#3D3D3D", "#FFFFFF", "#5A5A5A", "#0050B3", "#0050B3", "#5A5A5A", "#FFE066", "#8A8A8A", "#9A9A9A", "#5A5A5A", "#0050B3", "#FFFFFF", "#0050B3")
            { KnopfSchrift = "#111111", Menue = "#FFFFFF", MenueSchrift = "#111111", MenueSchriftLeise = "#3D3D3D", MenueAkzent = "#0050B3",
              Flaeche = "#E4E4E4", Titel = "#F2F2F2", TitelSchrift = "#111111", TitelDunkel = false, Rundung = 4,
              KnopfRandDicke = new Thickness(2), KnopfSchriftart = "Verdana", KwAktiv = "#0050B3", KwHeute = "#C25E00",
              MenueSchriftart = "Verdana", MenueSchriftGroesse = 15, MenueSymbolGroesse = 22, SymbolStrich = 1.4 },
        new("Maulwurf dunkel",   true,  "#1A1A1A", "#5A5A5A", "#F2F2F2", "#C8C8C8", "#2A2A2A", "#BDBDBD", "#66B3FF", "#66B3FF", "#8A8A8A", "#3A4A5A", "#7A7A7A", "#6A6A6A", "#9A9A9A", "#66B3FF", "#121212", "#66B3FF")
            { KnopfSchrift = "#F2F2F2", Menue = "#1A1A1A", MenueSchrift = "#F2F2F2", MenueSchriftLeise = "#C8C8C8", MenueAkzent = "#66B3FF",
              Flaeche = "#2A2A2A", Titel = "#1A1A1A", TitelSchrift = "#F2F2F2", TitelDunkel = true, Rundung = 4,
              KnopfRandDicke = new Thickness(2), KnopfSchriftart = "Verdana", KwAktiv = "#1F5FA8", KwHeute = "#FF9E40",
              MenueSchriftart = "Verdana", MenueSchriftGroesse = 15, MenueSymbolGroesse = 22, SymbolStrich = 1.4 },
        new("Netzplan",          true,  "#1F3A5F", "#16304F", "#FFFFFF", "#C9D6E6", "#1F3A5F", "#FFFFFF", "#9FC3EA", "#5B8FC7", "#2C4A70", "#2C4A70", "#7A8BA0", "#5B7393", "#7D95B5", "#9FC3EA", "#16304F", "#F5B041")
            { Menue = "#FFFFFF", MenueSchrift = "#1F3A5F", MenueSchriftLeise = "#5B7393", MenueAkzent = "#C0392B", KnopfSchrift = "#FFFFFF",
              Flaeche = "#2C4A70", Titel = "#1F3A5F", TitelSchrift = "#FFFFFF", Rundung = 2, KnopfRandDicke = new Thickness(1.5),
              KwAktiv = "#5B8FC7", KwHeute = "#C0392B" },
        new("Warnfarben",        true,  "#1A1A1A", "#FFD100", "#FFD100", "#BFA200", "#262626", "#FFD100", "#FFFFFF", "#FFD100", "#FFD100", "#3A3300", "#666666", "#444444", "#FFD100", "#FFE566", "#262626", "#FFD100")
            { KnopfSchrift = "#FFD100", Menue = "#1A1A1A", MenueSchrift = "#F2F2F2", MenueSchriftLeise = "#BFBFBF", MenueAkzent = "#FFD100",
              Flaeche = "#333333", Titel = "#1A1A1A", TitelSchrift = "#FFD100", Rundung = 0, KnopfSchraeg = 6, KnopfRandDicke = new Thickness(2),
              Gross = true, KnopfSchriftart = "Bahnschrift SemiCondensed, Arial Narrow", HauptKnopf = "#FFD100", KwAktiv = "#E30613", KwHeute = "#FFD100" },
        new("Kabelfarben",       true,  "#3B3B3B", "#2A2A2A", "#FFFFFF", "#C8C8C8", "#4A4A4A", "#6A6A6A", "#C9A227", "#2F6DB5", "#5A5A5A", "#4F4F4F", "#8A8A8A", "#6A6A6A", "#8A8A8A", "#C9A227", "#2E2E2E", "#C9A227")
            { Menue = "#FAF9F7", MenueSchrift = "#222222", MenueSchriftLeise = "#5A5A5A", MenueAkzent = "#2F6DB5", KnopfSchrift = "#FFFFFF",
              Flaeche = "#4A4A4A", Titel = "#3B3B3B", TitelSchrift = "#FFFFFF", Rundung = 14, KwAktiv = "#2F6DB5", KwHeute = "#8B5A2B" },
        new("Septimotus",        true,  "#14202B", "#0E1820", "#E6EEF2", "#8FA6B4", "#1F3140", "#2EC4B6", "#F4B942", "#2EC4B6", "#2B4558", "#1F4A52", "#5B7080", "#2B4558", "#3C5A70", "#2EC4B6", "#1A2833", "#F4B942")
            { KnopfSchrift = "#E6EEF2", Menue = "#14202B", MenueSchrift = "#E6EEF2", MenueSchriftLeise = "#8FA6B4", MenueAkzent = "#2EC4B6",
              Flaeche = "#1F3140", Titel = "#14202B", TitelSchrift = "#E6EEF2", Rundung = 12, Status = "#0E1820",
              KwAktiv = "#2EC4B6", KwHeute = "#F4B942", Banner = Eckbild.Eingebaut + "Banner_Septimotus.png", BannerHoehe = 30 },
        new("Septimotus Glas",   true,  "#14202B", "#0E1820", "#E6EEF2", "#8FA6B4", "#1F3140", "#2EC4B6", "#F4B942", "#2EC4B6", "#2B4558", "#1F4A52", "#5B7080", "#2B4558", "#3C5A70", "#2EC4B6", "#1A2833", "#F4B942")
            { KnopfSchrift = "#E6EEF2", Menue = "#14202B", MenueSchrift = "#E6EEF2", MenueSchriftLeise = "#8FA6B4", MenueAkzent = "#2EC4B6",
              Flaeche = "#1F3140", Titel = "#14202B", TitelSchrift = "#E6EEF2", Rundung = 12, Status = "#0E1820",
              KwAktiv = "#2EC4B6", KwHeute = "#F4B942", Banner = Eckbild.Eingebaut + "Banner_Septimotus.png", BannerHoehe = 30, KnopfLeuchten = "#2EC4B6" },
        new("Septimotus Balken", true,  "#14202B", "#0E1820", "#E6EEF2", "#8FA6B4", "#1F3140", "#2EC4B6", "#F4B942", "#2EC4B6", "#2B4558", "#1F4A52", "#5B7080", "#2B4558", "#3C5A70", "#2EC4B6", "#1A2833", "#F4B942")
            { KnopfSchrift = "#E6EEF2", Menue = "#14202B", MenueSchrift = "#E6EEF2", MenueSchriftLeise = "#8FA6B4", MenueAkzent = "#2EC4B6",
              Flaeche = "#1F3140", Titel = "#14202B", TitelSchrift = "#E6EEF2", Rundung = 12, Status = "#0E1820",
              KwAktiv = "#2EC4B6", KwHeute = "#F4B942", Banner = Eckbild.Eingebaut + "Banner_Septimotus.png", BannerHoehe = 30 },
        new("Septimotus hell",   false, "#FFFFFF", "#E6EEF2", "#14202B", "#5B7080", "#14202B", "#14202B", "#2EC4B6", "#14202B", "#C9D6DF", "#E6F7F5", "#9AA9B5", "#C9D6DF", "#9FB3C1", "#2EC4B6", "#FFFFFF", "#F4B942")
            { KnopfSchrift = "#FFFFFF", Menue = "#FFFFFF", MenueSchrift = "#14202B", MenueSchriftLeise = "#5B7080", MenueAkzent = "#2EC4B6",
              Flaeche = "#F4F7F9", Titel = "#14202B", TitelSchrift = "#FFFFFF", TitelDunkel = true, Status = "#14202B", StatusSchrift = "#E6EEF2",
              Rundung = 12, KwAktiv = "#2EC4B6", KwHeute = "#F4B942", Banner = Eckbild.Eingebaut + "Banner_Septimotus.png", BannerHoehe = 30 },
        new("Hochspannung",      true,  "#070B1A", "#13285A", "#E6F0FF", "#8EA3C8", "#13285A", "#2B4A8A", "#5BE7FF", "#5BE7FF", "#2B4A8A", "#1B3A7A", "#56688F", "#2B4A8A", "#3E5FA8", "#5BE7FF", "#0B1633", "#FFC94A")
            { KnopfSchrift = "#E6F0FF", Menue = "#0B1633", MenueSchrift = "#E6F0FF", MenueSchriftLeise = "#8EA3C8", MenueAkzent = "#5BE7FF",
              Flaeche = "#111934", Titel = "#070B1A", TitelSchrift = "#E6F0FF", Rundung = 10, Status = "#070B1A",
              KwAktiv = "#1F6FEB", KwHeute = "#5BE7FF", KnopfLeuchten = "#5BE7FF",
              Banner = Eckbild.Eingebaut + "Banner_Hochspannung.png", BannerLeiste = true },
        new("Windpark",          true,  "#0F2A33", "#1C4E5A", "#EAF6F5", "#A9C9C7", "#1C4E5A", "#3E8C8C", "#F6CB8E", "#3E8C8C", "#C9DEDC", "#E3F1EF", "#8AA7A6", "#A9C9C7", "#6FA6A3", "#3E8C8C", "#FFFFFF", "#F6CB8E")
            { KnopfSchrift = "#EAF6F5", Menue = "#FFFFFF", MenueSchrift = "#0F2A33", MenueSchriftLeise = "#4F6F73", MenueAkzent = "#3E8C8C",
              Flaeche = "#EEF6F5", Titel = "#0F2A33", TitelSchrift = "#EAF6F5", Rundung = 14, Status = "#0F2A33", StatusSchrift = "#EAF6F5",
              KwAktiv = "#3E8C8C", KwHeute = "#E8A96B",
              Banner = Eckbild.Eingebaut + "Banner_Windpark.png", BannerLeiste = true },
        new("Solarfeld",         true,  "#14182E", "#23264A", "#FFF4E3", "#C9B8C9", "#23264A", "#6B3F6E", "#FFC56B", "#E07A4F", "#D9CFD9", "#FBEDE3", "#9A8F9F", "#C9B8C9", "#A98FA9", "#E07A4F", "#FFFFFF", "#FFC56B")
            { KnopfSchrift = "#FFF4E3", Menue = "#FFFFFF", MenueSchrift = "#14182E", MenueSchriftLeise = "#5D5A72", MenueAkzent = "#E07A4F",
              Flaeche = "#FBF4EC", Titel = "#14182E", TitelSchrift = "#FFF4E3", Rundung = 8, Status = "#14182E", StatusSchrift = "#FFF4E3",
              KwAktiv = "#E07A4F", KwHeute = "#FFC56B",
              Banner = Eckbild.Eingebaut + "Banner_Solarfeld.png", BannerLeiste = true },
        new("Umspannwerk",       true,  "#0E1726", "#1B2B45", "#EEF2F8", "#A9B6CC", "#1B2B45", "#4A5F86", "#FFD58A", "#FFD58A", "#D3DAE6", "#EEF2F8", "#8A96AB", "#A9B6CC", "#7F8FAD", "#FFD58A", "#FFFFFF", "#FFD58A")
            { KnopfSchrift = "#EEF2F8", Menue = "#FFFFFF", MenueSchrift = "#0E1726", MenueSchriftLeise = "#4F5D75", MenueAkzent = "#4A5F86",
              Flaeche = "#F1F4F9", Titel = "#0E1726", TitelSchrift = "#EEF2F8", Rundung = 6, Status = "#0E1726", StatusSchrift = "#EEF2F8",
              KwAktiv = "#4A5F86", KwHeute = "#FFD58A",
              Banner = Eckbild.Eingebaut + "Banner_Umspannwerk.png", BannerLeiste = true },
        new("Ortsnetz",          true,  "#0C1622", "#16283C", "#EAF4FA", "#9FB4C6", "#16283C", "#2F4C6B", "#3FD0FF", "#3FD0FF", "#C9D6E2", "#EAF4FA", "#7F93A6", "#9FB4C6", "#5E7A96", "#FFC66B", "#FFFFFF", "#3FD0FF")
            { KnopfSchrift = "#EAF4FA", Menue = "#FFFFFF", MenueSchrift = "#0C1622", MenueSchriftLeise = "#4A5D70", MenueAkzent = "#2F4C6B",
              Flaeche = "#F2F6F9", Titel = "#0C1622", TitelSchrift = "#EAF4FA", Rundung = 6, Status = "#0C1622", StatusSchrift = "#EAF4FA",
              KwAktiv = "#2F4C6B", KwHeute = "#FFC66B",
              Banner = Eckbild.Eingebaut + "Banner_Ortsnetz.png", BannerLeiste = true },
        new("Trafostation",      true,  "#101A1C", "#1E3236", "#EEF1F1", "#A3B0B2", "#1E3236", "#4C5658", "#FFD200", "#FFD200", "#C9D0D1", "#EEF1F1", "#7E8A8C", "#A3B0B2", "#6F7A7C", "#FFD200", "#FFFFFF", "#FFD200")
            { KnopfSchrift = "#EEF1F1", Menue = "#FFFFFF", MenueSchrift = "#101A1C", MenueSchriftLeise = "#4C5658", MenueAkzent = "#4C5658",
              Flaeche = "#F1F3F3", Titel = "#101A1C", TitelSchrift = "#EEF1F1", Rundung = 4, Status = "#101A1C", StatusSchrift = "#EEF1F1",
              KwAktiv = "#4C5658", KwHeute = "#FFD200",
              Banner = Eckbild.Eingebaut + "Banner_Trafostation.png", BannerLeiste = true },
        new("Vektor",            true,  "#000A03", "#06331A", "#4DF07A", "#2FA552", "#021A0A", "#1FBF5A", "#4DF07A", "#39FF7A", "#0B4A22", "#06331A", "#2E6B40", "#0B4A22", "#1FBF5A", "#39FF7A", "#021A0A", "#39FF7A")
            { KnopfSchrift = "#4DF07A", Menue = "#010D05", MenueSchrift = "#4DF07A", MenueSchriftLeise = "#2FA552", MenueAkzent = "#39FF7A",
              Flaeche = "#03170A", Titel = "#000A03", TitelSchrift = "#39FF7A", Rundung = 4, Status = "#000A03", StatusSchrift = "#4DF07A",
              KwAktiv = "#0E7A35", KwHeute = "#39FF7A", KnopfLeuchten = "#39FF7A",
              Banner = Eckbild.Eingebaut + "Banner_Vektor.png", BannerLeiste = true },
        new("Adventabend", true, "#0E2A1C", "#1C4030", "#F3EBD8", "#B9C4B5", "#1C4030", "#2F5A44", "#D9A441", "#D9A441", "#2F5A44", "#1F4A34", "#6B7A70", "#2F5A44", "#4A7A60", "#D9A441", "#132E21", "#D9A441")
            { KnopfSchrift = "#F3EBD8", Menue = "#0F2519", MenueSchrift = "#F3EBD8", MenueSchriftLeise = "#B9C4B5", MenueAkzent = "#D9A441",
              Flaeche = "#15301F", Titel = "#0E2A1C", TitelSchrift = "#F3EBD8", Rundung = 12, Status = "#0E2A1C",
              KwAktiv = "#2F6B4A", KwHeute = "#D9A441",
              Banner = Eckbild.Eingebaut + "Banner_Adventabend.png", BannerLeiste = true },
        new("Christkindlmarkt", true, "#3A1418", "#5A2328", "#FBEBD8", "#D2B8A8", "#5A2328", "#7A3A3A", "#F2C46B", "#F2C46B", "#D9C7B5", "#FBEDE3", "#9A8F8F", "#C9B8A8", "#A98F7F", "#C8102E", "#FFFFFF", "#F2C46B")
            { KnopfSchrift = "#FBEBD8", Menue = "#FFFFFF", MenueSchrift = "#3A1418", MenueSchriftLeise = "#6B5050", MenueAkzent = "#F2C46B",
              Flaeche = "#FBF4EC", Titel = "#3A1418", TitelSchrift = "#FBEBD8", Rundung = 10, Status = "#3A1418", StatusSchrift = "#FBEBD8",
              KwAktiv = "#7A1E24", KwHeute = "#F2C46B",
              Banner = Eckbild.Eingebaut + "Banner_Christkindlmarkt.png", BannerLeiste = true },
        new("Winternacht", true, "#0B1626", "#1A2E4F", "#E8F0FA", "#9FB2C8", "#1A2E4F", "#2E4A75", "#A9D6FF", "#A9D6FF", "#2E4A75", "#1E3A60", "#56688F", "#2E4A75", "#3E5FA8", "#A9D6FF", "#0F1D33", "#F2C46B")
            { KnopfSchrift = "#E8F0FA", Menue = "#0E1A2E", MenueSchrift = "#E8F0FA", MenueSchriftLeise = "#9FB2C8", MenueAkzent = "#A9D6FF",
              Flaeche = "#111F36", Titel = "#0B1626", TitelSchrift = "#E8F0FA", Rundung = 10, Status = "#0B1626",
              KwAktiv = "#2E5A8F", KwHeute = "#F2C46B",
              Banner = Eckbild.Eingebaut + "Banner_Winternacht.png", BannerLeiste = true },
        new("Frühling", true, "#2F5E3A", "#3F7A4C", "#FFFFFF", "#CFE6D2", "#3F7A4C", "#5A9A63", "#F7B2C4", "#F7B2C4", "#CFE3CC", "#EAF5E6", "#8FA58F", "#B8D4B4", "#8FBF8A", "#D9668A", "#FFFFFF", "#F7B2C4")
            { KnopfSchrift = "#FFFFFF", Menue = "#FFFFFF", MenueSchrift = "#1E3A22", MenueSchriftLeise = "#4F6B52", MenueAkzent = "#F7B2C4",
              Flaeche = "#F3F9F0", Titel = "#2F5E3A", TitelSchrift = "#FFFFFF", Rundung = 14, Status = "#2F5E3A", StatusSchrift = "#FFFFFF",
              KwAktiv = "#4F9A55", KwHeute = "#F7B2C4",
              Banner = Eckbild.Eingebaut + "Banner_Fruehling.png", BannerLeiste = true },
        new("Sommer", true, "#1D5F8C", "#2F7AAE", "#FFFFFF", "#CFE3F2", "#2F7AAE", "#4A92C2", "#FFD84D", "#FFD84D", "#E6DDBE", "#FFF4D6", "#9A9580", "#D9CFA8", "#C9B878", "#E9A21E", "#FFFFFF", "#FFD84D")
            { KnopfSchrift = "#FFFFFF", Menue = "#FFFFFF", MenueSchrift = "#22303A", MenueSchriftLeise = "#5A6670", MenueAkzent = "#FFD84D",
              Flaeche = "#FFF9EA", Titel = "#1D5F8C", TitelSchrift = "#FFFFFF", Rundung = 14, Status = "#1D5F8C", StatusSchrift = "#FFFFFF",
              KwAktiv = "#1D6FA3", KwHeute = "#FFD84D",
              Banner = Eckbild.Eingebaut + "Banner_Sommer.png", BannerLeiste = true },
        new("Herbst", true, "#4A2E1B", "#6B4528", "#FBEBD8", "#D9C2A8", "#6B4528", "#8E5A32", "#F2B35A", "#E67E22", "#E3D2BC", "#F7E9D7", "#9A8B7A", "#D4BFA4", "#B89A78", "#C0392B", "#FFFFFF", "#F2B35A")
            { KnopfSchrift = "#FBEBD8", Menue = "#FFFFFF", MenueSchrift = "#3D2A1B", MenueSchriftLeise = "#6E5A48", MenueAkzent = "#E67E22",
              Flaeche = "#FAF1E6", Titel = "#4A2E1B", TitelSchrift = "#FBEBD8", Rundung = 10, Status = "#4A2E1B", StatusSchrift = "#FBEBD8",
              KwAktiv = "#A04A1C", KwHeute = "#F2B35A",
              Banner = Eckbild.Eingebaut + "Banner_Herbst.png", BannerLeiste = true },
        new("Winter", true, "#1F3B5A", "#2E5378", "#EAF2FB", "#B8CCE0", "#2E5378", "#4A73A0", "#CFE6FF", "#A9D6FF", "#D3DEE9", "#E9F0F7", "#8A98A8", "#BFCDDB", "#93A9C1", "#3F6E99", "#FFFFFF", "#CFE6FF")
            { KnopfSchrift = "#EAF2FB", Menue = "#FFFFFF", MenueSchrift = "#1E2B38", MenueSchriftLeise = "#55636F", MenueAkzent = "#A9D6FF",
              Flaeche = "#F0F4F8", Titel = "#1F3B5A", TitelSchrift = "#EAF2FB", Rundung = 10, Status = "#1F3B5A", StatusSchrift = "#EAF2FB",
              KwAktiv = "#3F6E99", KwHeute = "#CFE6FF",
              Banner = Eckbild.Eingebaut + "Banner_Winter.png", BannerLeiste = true },
        new("Gothic", true, "#050506", "#2A2628", "#E4DED6", "#A39A94", "#1A181C", "#3A3236", "#E0B060", "#E0B060", "#3A3236", "#2A1C20", "#6A6266", "#3A3236", "#5A3A40", "#E0B060", "#18171B", "#C0283A")
            { KnopfSchrift = "#E4DED6", Menue = "#121114", MenueSchrift = "#E4DED6", MenueSchriftLeise = "#A39A94", MenueAkzent = "#E0B060",
              Flaeche = "#151417", Titel = "#050506", TitelSchrift = "#E0B060", Rundung = 2, Status = "#050506",
              KwAktiv = "#6A121E", KwHeute = "#E0B060",
              Banner = Eckbild.Eingebaut + "Banner_Gothic.png", BannerLeiste = true },
        new("Schwarze Rose", true, "#000000", "#2A1A1E", "#EDE3E0", "#A8969A", "#1A1214", "#3A2228", "#D9455A", "#D9455A", "#3A2228", "#2E1418", "#6A5A5E", "#3A2228", "#5A2A34", "#D9455A", "#161214", "#9B1B30")
            { KnopfSchrift = "#EDE3E0", Menue = "#100C0E", MenueSchrift = "#EDE3E0", MenueSchriftLeise = "#A8969A", MenueAkzent = "#D9455A",
              Flaeche = "#141012", Titel = "#000000", TitelSchrift = "#D9455A", Rundung = 8, Status = "#000000",
              KwAktiv = "#5A0F1A", KwHeute = "#E8C07A",
              Banner = Eckbild.Eingebaut + "Banner_SchwarzeRose.png", BannerLeiste = true },
        new("Cyber Rose", true, "#000000", "#2A0A10", "#E4E8EE", "#8E98A4", "#121318", "#3A1218", "#FF2A3A", "#FF2A3A", "#3A1218", "#2A0C12", "#5A5E66", "#2A2C33", "#5A1A22", "#FF2A3A", "#121318", "#FF2A3A")
            { KnopfSchrift = "#E4E8EE", Menue = "#0B0B0E", MenueSchrift = "#E4E8EE", MenueSchriftLeise = "#8E98A4", MenueAkzent = "#FF3B48",
              Flaeche = "#0E0F13", Titel = "#000000", TitelSchrift = "#FF3B48", Rundung = 2, Status = "#000000",
              KwAktiv = "#6A0E18", KwHeute = "#FF3B48", KnopfLeuchten = "#FF2A3A",
              Banner = Eckbild.Eingebaut + "Banner_CyberRose.png", BannerLeiste = true },
        new("Halloween", true, "#0E0A12", "#2A1F30", "#E6DDD0", "#A89CA8", "#1E1624", "#3A2A40", "#C9A45C", "#C9A45C", "#3A2A40", "#2A1C30", "#6A5E6A", "#3A2A40", "#5A3A60", "#C9A45C", "#1A1420", "#B23A48")
            { KnopfSchrift = "#E6DDD0", Menue = "#140F18", MenueSchrift = "#E6DDD0", MenueSchriftLeise = "#A89CA8", MenueAkzent = "#C9A45C",
              Flaeche = "#16111B", Titel = "#0E0A12", TitelSchrift = "#C9A45C", Rundung = 2, Status = "#0E0A12",
              KwAktiv = "#5A1424", KwHeute = "#C9A45C",
              Banner = Eckbild.Eingebaut + "Banner_Halloween.png", BannerLeiste = true },
        new("Sauna", true, "#3A2616", "#5A3B22", "#F6E7D2", "#CDB394", "#5A3B22", "#7A5432", "#E8A55A", "#E8823A", "#E2D2BC", "#F6EADB", "#9A8670", "#C9B396", "#A88A68", "#B5541E", "#FFFFFF", "#E8A55A")
            { KnopfSchrift = "#F6E7D2", Menue = "#FFFFFF", MenueSchrift = "#3A2616", MenueSchriftLeise = "#6E5A46", MenueAkzent = "#E8823A",
              Flaeche = "#FAF2E7", Titel = "#3A2616", TitelSchrift = "#F6E7D2", Rundung = 10, Status = "#3A2616", StatusSchrift = "#F6E7D2",
              KwAktiv = "#8A5A32", KwHeute = "#E8A55A",
              Banner = Eckbild.Eingebaut + "Banner_Sauna.jpg", BannerLeiste = true },
        new("Abendnetz", true, "#34404C", "#46525E", "#F2EEE8", "#C3C9CF", "#46525E", "#5D6A77", "#E8B26A", "#E8B26A", "#D3D8DD", "#EEF1F4", "#8E979F", "#C2CAD1", "#A3AEB8", "#D98B3A", "#FFFFFF", "#E8B26A")
            { KnopfSchrift = "#F2EEE8", Menue = "#FFFFFF", MenueSchrift = "#2A333C", MenueSchriftLeise = "#5E6873", MenueAkzent = "#D98B3A",
              Flaeche = "#F6F5F1", Titel = "#34404C", TitelSchrift = "#F2EEE8", Rundung = 10, Status = "#34404C", StatusSchrift = "#F2EEE8",
              KwAktiv = "#5A6B7B", KwHeute = "#E8B26A",
              Banner = Eckbild.Eingebaut + "Banner_Abendnetz.png", BannerLeiste = true },
        new("Kabelgraben", true, "#1A2230", "#2A3445", "#E8ECF2", "#A7B1BF", "#2A3445", "#3C4860", "#F5E6A0", "#F5E6A0", "#2A3445", "#24303F", "#6B7585", "#3C4860", "#56647C", "#F5E6A0", "#1E2735", "#F5E6A0")
            { KnopfSchrift = "#E8ECF2", Menue = "#1C2431", MenueSchrift = "#E8ECF2", MenueSchriftLeise = "#A7B1BF", MenueAkzent = "#F5E6A0",
              Flaeche = "#1E2735", Titel = "#141B26", TitelSchrift = "#E8ECF2", Rundung = 6, Status = "#141B26",
              KwAktiv = "#3C5070", KwHeute = "#F5E6A0",
              Banner = Eckbild.Eingebaut + "Banner_Kabelgraben.png", BannerLeiste = true },
        new("Abendeinsatz", true, "#262E38", "#38424F", "#F1ECE4", "#B9C0C9", "#38424F", "#4E5968", "#F3A45A", "#F08A2E", "#D2D7DD", "#EDF0F3", "#8A939D", "#C0C8D0", "#A0AAB5", "#F08A2E", "#FFFFFF", "#F3A45A")
            { KnopfSchrift = "#F1ECE4", Menue = "#FFFFFF", MenueSchrift = "#262E38", MenueSchriftLeise = "#5B6570", MenueAkzent = "#E07A2E",
              Flaeche = "#F4F5F7", Titel = "#262E38", TitelSchrift = "#F1ECE4", Rundung = 10, Status = "#262E38", StatusSchrift = "#F1ECE4",
              KwAktiv = "#41506A", KwHeute = "#F3A45A",
              Banner = Eckbild.Eingebaut + "Banner_Abendeinsatz.png", BannerLeiste = true },
        new("Baustelle",         true,  "#262626", "#F5C400", "#F5C400", "#BFA000", "#333333", "#F5C400", "#FFFFFF", "#F5C400", "#F5C400", "#3A3300", "#666666", "#4A4A4A", "#F5C400", "#FFFFFF", "#2E2E2E", "#F5C400")
            { KnopfSchrift = "#F5C400", Menue = "#262626", MenueSchrift = "#EDEDED", MenueSchriftLeise = "#BFBFBF", MenueAkzent = "#F5C400",
              Flaeche = "#3A3A3A", Titel = "#262626", TitelSchrift = "#F5C400", Rundung = 2, KnopfRandDicke = new Thickness(2),
              Gross = true, KnopfSchriftart = "Bahnschrift SemiCondensed, Arial Narrow", KwAktiv = "#E30613", KwHeute = "#F5C400" },
        new("TeleText",          true,  "#000000", "#0000FF", "#FFFFFF", "#00FFFF", "#0000FF", "#0000FF", "#FFFF00", "#FFFF00", "#FFFFFF", "#0000FF", "#808080", "#0000FF", "#00FFFF", "#FFFF00", "#000000", "#FF00FF")
            { KnopfSchrift = "#FFFF00", Menue = "#000000", MenueSchrift = "#FFFFFF", MenueSchriftLeise = "#00FFFF", MenueAkzent = "#FF0000",
              Flaeche = "#0000FF", Titel = "#000000", TitelSchrift = "#FFFF00", Status = "#0000FF", StatusSchrift = "#FFFF00", Rundung = 0,
              KnopfRandDicke = new Thickness(0), KnopfSchriftart = "Consolas, Lucida Console", OhneSymbole = true,
              KwAktiv = "#FF0000", KwHeute = "#00FF00", Logo = "#FFFFFF" ,
              MenueSchriftart = "Consolas", MenueHoverSchrift = "#FFFF00", MenueRundung = 0, MenueSymbole = "teletext" },
    };

    /// <summary>Alte Namen (bis 1.83) auf die neuen abbilden.</summary>
    private static string? NeuerName(string? name) => name switch
    {
        "MS-DOS" => "DOS",
        "Retro 3.1" or "Win 3.11" or "Retro 90er" => "Retro 3.11",
        "Excel" or "Excel (dunkel)" => "Tabelle",
        _ => name
    };

    /// <summary>Der gerade gültige Stil (Standard: Dunkel, wie bisher).</summary>
    public static Rahmenstil Aktuell { get; private set; } = Alle[0];

    /// <summary>1.106: Rahmenstil des Planerfensters, zu dem ein Element gehört (null = keins, dann Aktuell).</summary>
    public static Func<DependencyObject, Rahmenstil?>? StilVon { get; set; }

    /// <summary>Stil eines Elements: der seines Planerfensters, sonst der gerade aktive.</summary>
    public static Rahmenstil Von(DependencyObject d) => StilVon?.Invoke(d) ?? Aktuell;

    /// <summary>Stil nach Namen (unbekannt/leer = Dunkel, alte Namen werden umgestellt).</summary>
    public static Rahmenstil Finde(string? name)
    {
        // Erst den Namen genau so suchen (z. B. ein älteres Designpaket heißt noch "Win 3.11"),
        // erst danach den neuen Namen. Sonst fiele ein altes Paket auf "Dunkel" zurück.
        return Alle.FirstOrDefault(x => x.Name == name)
               ?? Alle.FirstOrDefault(x => x.Name == NeuerName(name)) ?? Alle[0];
    }

    /// <summary>
    /// Stil für das Programm setzen (Dialoge, Menüs, neue Fenster). Seit 1.106 hat jedes Planerfenster
    /// zusätzlich seinen eigenen Stil in seinen Ressourcen; hier gilt der des zuletzt aktiven Fensters.
    /// alleNeu = alle offenen Knöpfe und Titelleisten neu setzen.
    /// </summary>
    public static void Anwenden(string? name, bool alleNeu = true)
    {
        Symbole.Anmelden();   // Knöpfe und Menüs bekommen beim Erscheinen ihre Icons (1.84)
        FokusRahmen.Anmelden();   // deutlicher Tastatur-Rahmen in der Akzentfarbe
        var s = Finde(name);
        Aktuell = s;
        var r = Application.Current?.Resources;
        if (r == null) return;
        Schreiben(s, r);
        if (!alleNeu) return;
        Symbole.AlleNeu();
        // Titelleisten aller offenen Fenster neu färben
        foreach (Window w in Application.Current!.Windows) Titelleiste(w);
    }

    /// <summary>Alle Farben und Formen eines Stils in ein Ressourcen-Wörterbuch schreiben (App oder ein Fenster).</summary>
    public static void Schreiben(Rahmenstil s, ResourceDictionary r)
    {
        void Setze(string schluessel, string farbe) => r[schluessel] = Farbumwandler.Pinsel(farbe);
        // Blasse Teile nur so weit kräftiger, bis sie die Grenze erreichen (3 Bedienelemente, 4,5 Text);
        // was schon reicht, bleibt unverändert. Flächen zuerst, weil die Prüfungen auf ihnen rechnen.
        string feld = Lesbare(s.Feld, s.Schrift, s.Leiste);
        string flaeche = Lesbare(s.Flaeche ?? s.Knopf, s.Schrift, s.Leiste);
        string menue = s.Menue ?? s.Leiste;
        Setze("LeisteHintergrund", s.Leiste);
        Setze("LeisteRand", s.Rand);
        Setze("StatusHintergrund", s.Status ?? s.Rand);
        Setze("StatusSchrift", Mindestens(s.StatusSchrift ?? s.SchriftLeise, 4.5, s.Status ?? s.Rand));
        Setze("LeisteSchrift", s.Schrift);
        Setze("LeisteSchriftLeise", Mindestens(s.SchriftLeise, 4.5, s.Leiste, feld, flaeche));
        Setze("KnopfHintergrund", s.Knopf);
        Setze("KnopfRand", s.KnopfRand);
        Setze("KnopfRandHover", s.KnopfRandHover);
        Setze("Akzent", s.Akzent);
        Setze("MenueRand", s.MenueRand);
        Setze("MenueHover", s.MenueHover);
        Setze("SchriftGesperrt", s.Gesperrt);
        // Griff der Bildlaufleiste liegt auf der Leistenfarbe (ScrollBar-Stil in App.xaml)
        Setze("GriffFarbe", Mindestens(s.Griff, 3, s.Leiste));
        Setze("GriffHover", Mindestens(s.GriffHover, 3, s.Leiste));
        Setze("GriffZiehen", Mindestens(s.GriffZiehen, 3, s.Leiste));
        // Rand der Haken-Kästchen: eigener Wert, damit die Knopfränder bleiben, wie sie sind
        Setze("KastenRand", Mindestens(s.KnopfRand, 3, s.Leiste, feld));
        // Tastatur-Rahmen (FokusRahmen in App.xaml) in der Akzentfarbe, sichtbar auf Leiste und Karten
        string fokus = Mindestens(s.Akzent, 3, s.Leiste, flaeche);
        Setze("FokusFarbe", fokus);
        // innerer Strich des Tastatur-Rahmens: Schwarz oder Weiß, was sich von der Akzentfarbe besser abhebt
        Setze("FokusInnen", Kontrast(fokus, "#000000") >= Kontrast(fokus, "#FFFFFF") ? "#000000" : "#FFFFFF");
        // Karten in Fenstern und Eingabefelder zeigen die Leistenschrift auf dieser Farbe: ist sie zu
        // schwach (helle Fläche bei heller Schrift), lieber eine Fläche nahe der Leiste nehmen
        Setze("FeldHintergrund", feld);
        Setze("AktivFarbe", s.Aktiv);
        Setze("AktivKnopfSchrift", AktivAufKnopf(s));
        Setze("MenueHintergrund", s.Menue ?? s.Leiste);
        Setze("MenueSchrift", s.MenueSchrift ?? (s.Menue == null ? s.Schrift : Lesbar(s.Menue)));
        Setze("MenueSchriftLeise", Mindestens(s.MenueSchriftLeise ?? (s.Menue == null ? s.SchriftLeise : Lesbar(s.Menue, leise: true)), 4.5, menue));
        Setze("MenueAkzent", s.MenueAkzent ?? s.Akzent);
        // Ohne eigenen Wert: die normale Menüschrift, wenn sie auf der Hover-Farbe lesbar ist (4,5), sonst Schwarz/Weiß
        string menueSchrift = s.MenueSchrift ?? (s.Menue == null ? s.Schrift : Lesbar(s.Menue));
        Setze("MenueHoverSchrift", s.MenueHoverSchrift
            ?? (Kontrast(menueSchrift, s.MenueHover) >= 4.5 ? menueSchrift : Lesbar(s.MenueHover)));
        r["MenueSchriftart"] = new FontFamily((s.MenueSchriftart ?? "Segoe UI") + ", Segoe UI");
        r["MenueSchriftGroesse"] = s.MenueSchriftGroesse ?? 12.0;
        r["MenueRundung"] = new CornerRadius(s.MenueRundung ?? 3);
        r["MenueSymbolGroesse"] = s.MenueSymbolGroesse ?? 16.0;
        r["MenueSymbolSpalte"] = new GridLength((s.MenueSymbolGroesse ?? 16.0) + 6);
        Setze("KnopfSchrift", s.KnopfSchrift ?? s.Schrift);
        Setze("FlaecheHintergrund", flaeche);
        Setze("ReiterAktivSchrift", Lesbar(s.Akzent));
        Setze("ReiterHoverSchrift", Lesbar(s.MenueHover));
        r["KnopfRundung"] = s.Ecken ?? new CornerRadius(s.Rundung);
        r["KnopfRandDicke"] = s.KnopfRandDicke ?? new Thickness(1);
        r["KnopfPolster"] = s.KnopfPolster ?? new Thickness(10, 4, 10, 4);
        r["FensterKnopfPolster"] = s.FensterKnopfPolster ?? new Thickness(12, 5, 12, 5);
        r["FensterKnopfKleinPolster"] = new Thickness(8, 3, 8, 3);
        r["FensterKnopfGroesse"] = 13.0;
        // Hauptknopf: die Schrift bleibt, wie das Design sie bisher hatte (meist weiß); reicht der Kontrast
        // nicht, wird der Knopf dunkler (bzw. bei dunkler Schrift heller), bis 4,5 erreicht sind.
        string haupt = s.HauptKnopf ?? s.Akzent;
        string hauptSchrift = NachHelligkeit(haupt);
        Setze("HauptKnopfHintergrund", Mindestens(haupt, 4.5, hauptSchrift));
        Setze("HauptKnopfSchrift", hauptSchrift);
        Setze("GefahrHintergrund", s.GefahrKnopf ?? "#C00000");
        Setze("GefahrSchrift", Lesbar(s.GefahrKnopf ?? "#C00000"));
        r["KnopfTextH"] = s.KnopfTextH;
        r["KnopfTextV"] = s.KnopfTextV;
        try
        {
            r["Maskottchen"] = s.Maskottchen == null ? null : Eckbild.Laden(Eckbild.Eingebaut + s.Maskottchen);
        }
        catch { r["Maskottchen"] = null; }
        // Logo: auf dunklen und blauen Leisten weiß, auf hellen blau
        Setze("LogoFarbe", s.Logo ?? (s.Dunkel ? "#FFFFFF" : "#2B5DFF"));
        Setze("KwAktivFarbe", s.KwAktiv ?? "#305496");
        Setze("KwHeuteFarbe", s.KwHeute ?? "#ED7D31");
        r["KnopfSchraeg"] = s.KnopfSchraeg;
        r["KnopfLeuchten"] = Leuchten.Effekt(s.KnopfLeuchten, 8);
    }

    /// <summary>Pinsel einer Rahmenfarbe nach Namen (für Fenster, die im Code gebaut werden).</summary>
    public static Brush Pinsel(string schluessel) =>
        Application.Current?.TryFindResource(schluessel) as Brush ?? Brushes.Gray;

    /// <summary>
    /// Titelleiste in der Farbe der Leisten. heller = Zusatzfenster des Planers (etwas anders,
    /// damit man das Hauptfenster erkennt): bei dunklen Stilen heller, bei hellen dunkler.
    /// </summary>
    public static void Titelleiste(Window fenster, bool anders = false)
    {
        if (anders) Zusatzfenster.AddOrUpdate(fenster, true);
        else anders = Zusatzfenster.TryGetValue(fenster, out _);
        var st = Von(fenster);
        bool dunkel = st.TitelDunkel ?? st.Dunkel;
        var c = (Farbumwandler.Pinsel(st.Titel ?? st.Leiste) as SolidColorBrush)?.Color ?? Colors.Gray;
        if (anders) c = Mischen(c, dunkel ? Colors.White : Colors.Black, 0.18);
        var t = (Farbumwandler.Pinsel(st.TitelSchrift ?? st.Schrift) as SolidColorBrush)?.Color ?? Colors.White;
        DunkleTitelleiste.Anwenden(fenster, c.R, c.G, c.B, randAuch: anders, dunkel: dunkel, schrift: t);
    }

    /// <summary>Welche Fenster die "andere" Titelleiste haben (vergisst geschlossene Fenster von selbst).</summary>
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Window, object> Zusatzfenster = new();

    /// <summary>
    /// Schrift, die auf diesem Hintergrund gut lesbar ist (für Menüs mit eigenem Hintergrund): dunkel oder hell,
    /// je nachdem, was den besseren Kontrast ergibt (Anwender 27.12.2026, vorher nach Helligkeit &gt; 140).
    /// </summary>
    private static string Lesbar(string hintergrund, bool leise = false)
    {
        bool dunkleSchrift = Kontrast(hintergrund, "#1E1E1E") >= Kontrast(hintergrund, "#F0F0F0");
        return dunkleSchrift ? (leise ? "#5A5A5A" : "#1E1E1E") : (leise ? "#B0B0B0" : "#F0F0F0");
    }

    /// <summary>Schrift nach der alten Helligkeitsgrenze 140 (nur noch für den Hauptknopf, dort bleibt die Schrift).</summary>
    private static string NachHelligkeit(string hintergrund) =>
        Farben.Helligkeit(Farben.Aus(hintergrund, Colors.White)) > 140 ? "#1E1E1E" : "#F0F0F0";

    /// <summary>
    /// Farbe so wenig wie nötig heller oder dunkler machen, bis sie auf allen Gründen mindestens den Kontrast
    /// soll erreicht. Reicht sie schon, kommt sie unverändert zurück. Geht es nicht ganz (z. B. ein heller und
    /// ein dunkler Grund), wird die Mischung mit dem besten schwächsten Kontrast genommen, nie eine schlechtere.
    /// VBA-Vergleich: Do While Kontrast &lt; soll: Farbe = Farbe ein Stück Richtung Schwarz/Weiß: Loop
    /// </summary>
    internal static string Mindestens(string farbe, double soll, params string[] gruende)
    {
        var c = Farben.Aus(farbe, Colors.Gray);
        double Schwaechster(Color x) => gruende.Min(g => Farben.Kontrast(Farben.Leuchtdichte(x), Farben.Leuchtdichte(Farben.Aus(g, Colors.Gray))));
        double start = Schwaechster(c);
        if (start >= soll) return farbe;
        Color? beste = null;
        double besterWert = start;
        for (int schritt = 1; schritt <= 50; schritt++)
        {
            foreach (var ziel in new[] { Colors.Black, Colors.White })
            {
                var m = Farben.Mischen(c, ziel, schritt / 50.0, runden: true);
                double w = Schwaechster(m);
                if (w >= soll) return MitDeckkraft(m, c.A);
                if (w > besterWert + 0.01) { besterWert = w; beste = m; }
            }
        }
        return beste is Color b ? MitDeckkraft(b, c.A) : farbe;
    }

    private static string MitDeckkraft(Color c, byte a) =>
        a == 255 ? Farben.Hex(c) : $"#{a:X2}{c.R:X2}{c.G:X2}{c.B:X2}";

    /// <summary>
    /// Hintergrund, auf dem die Schrift gut lesbar ist (Kontrast nach WCAG mindestens 3 : 1). Reicht der
    /// gewünschte Hintergrund nicht, wird eine Fläche aus der Leistenfarbe mit etwas Schrift gemischt.
    /// VBA-Vergleich: wie eine Prüfung "If Kontrast < 3 Then Farbe = Ersatz".
    /// </summary>
    internal static string Lesbare(string hintergrund, string schrift, string leiste)
    {
        if (Kontrast(hintergrund, schrift) >= 3) return hintergrund;
        var l = (Farbumwandler.Pinsel(leiste) as SolidColorBrush)?.Color ?? Colors.Black;
        var t = (Farbumwandler.Pinsel(schrift) as SolidColorBrush)?.Color ?? Colors.White;
        var m = Mischen(l, t, 0.10);
        return $"#{m.R:X2}{m.G:X2}{m.B:X2}";
    }

    /// <summary>
    /// Schrift für den gewählten Knopf (z. B. "Monat" im My-Planer): die Aktiv-Farbe, wenn sie auf dem
    /// Knopf lesbar ist (Kontrast mindestens 3 : 1), sonst Akzent oder die normale Knopfschrift.
    /// Halb durchsichtige Knöpfe werden dafür mit der Leistenfarbe gemischt.
    /// </summary>
    internal static string AktivAufKnopf(Rahmenstil s)
    {
        var leiste = Farben.Aus(s.Leiste, Colors.Black);
        var knopf = Farben.Aus(s.Knopf, leiste);
        var grund = Farben.Hex(Farben.Mischen(leiste, Color.FromRgb(knopf.R, knopf.G, knopf.B), knopf.A / 255.0));
        foreach (var kandidat in new[] { s.Aktiv, s.Akzent, s.KnopfSchrift ?? s.Schrift })
            if (!string.IsNullOrEmpty(kandidat) && Kontrast(kandidat, grund) >= 3) return kandidat;
        return Lesbar(grund);
    }

    /// <summary>Kontrastverhältnis zweier Farben nach WCAG (1 = gleich, 21 = Schwarz auf Weiß).</summary>
    internal static double Kontrast(string a, string b)
    {
        static double Leuchtkraft(string farbe) => Farben.Leuchtdichte(Farben.Aus(farbe, Colors.Gray));
        return Farben.Kontrast(Leuchtkraft(a), Leuchtkraft(b));
    }

    private static Color Mischen(Color a, Color b, double anteil) => Farben.Mischen(a, b, anteil);
}
