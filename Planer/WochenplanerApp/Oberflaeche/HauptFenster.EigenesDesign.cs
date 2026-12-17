// =====================================================================
//  HauptFenster.EigenesDesign.cs – Zahnrad › Designs › Eigene Einstellungen
// =====================================================================
//  Wunsch (29.11.2026, Version 1.83): Unter "Designs" ein Punkt
//  "Eigene Einstellungen". Dort stellt jeder für sich ein:
//    * alle Farben im Plan (Wochentage, Bereitschaft, Doppelbelegung,
//      Plangruppen, Org-Werte), Spaltenkopf, Linien, Schrift
//    * Markierungen: markierte Zelle, Me-Markierung, aktive Zeile, ohne AV,
//      Breite von Me-Markierung und aktiver Zeile in drei Stufen
//    * Gitternetz ganz aus
//    * Rahmen und Menüs (Rahmenfarben.cs)
//  und speichert das als Vorlage bzw. lädt eine Vorlage.
//
//  Wichtig: Das ändert NICHTS in der Datenbank. Die Werte stehen je Fenster
//  in planer.ansicht.json, die Vorlagen als kleine Dateien im Ordner
//  "Designvorlagen" daneben (zum Weitergeben einfach die Datei kopieren).
//  VBA-Vergleich: wie persönliche Excel-Optionen statt Formatierung im Blatt.
// =====================================================================

using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Plan;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

/// <summary>Die eigenen Einstellungen eines Fensters (oder einer Vorlage). null = Standard.</summary>
public sealed class EigenesDesign
{
    /// <summary>Welches feste Design darunter liegt (Standard, Tabelle klassisch ...).</summary>
    public string? Grunddesign { get => _grunddesign; set => _grunddesign = NeuerGrundName(value); }
    private string? _grunddesign;

    /// <summary>Alter Name eines festen Designs (in gespeicherten Einstellungen) auf den neuen abbilden.</summary>
    public static string? NeuerGrundName(string? name) => name == "Excel klassisch" ? "Tabelle klassisch" : name;
    public string? Schrift { get; set; }
    public double? Groesse { get; set; }
    public string? Kopf { get; set; }
    public string? KopfSchrift { get; set; }
    public string? Linie { get; set; }
    public bool GitterAus { get; set; }
    /// <summary>1.88: ohne 3D-Kanten (Infozeilen, Tageszeile, Streifen), flach wie im alten Excel.</summary>
    public bool Flach { get; set; }
    /// <summary>1.88: Wochentag senkrecht im Farbstreifen links (wie Spalte A im alten Excel).</summary>
    public bool TagSenkrecht { get; set; }
    /// <summary>1.350: Farbstreifen des Wochentags auch rechts hinter der letzten Spalte (wie im alten Excel).</summary>
    public bool RandRechts { get; set; }
    /// <summary>1.97: kräftigere 3D-Kanten an Infozeilen und Tageskopf (Jump &amp; Run, Klötzchenwelt).</summary>
    public bool DreiDStark { get; set; }
    /// <summary>1.142: noch einen Tick kräftiger als DreiDStark, gleiche Art (Klötzchenwelt).</summary>
    public bool DreiDSehrStark { get; set; }
    /// <summary>1.142: Zell-Knöpfe ohne Glanz/Schatten auf der Fläche, nur harte Kanten wie die Knöpfe oben (Klötzchenwelt).</summary>
    public bool ZellKnopfOhneGlanz { get; set; }
    /// <summary>1.101: Markieren wie im Excel (grüner Rahmen, Zellen behalten ihre Farbe).</summary>
    public bool ExcelMarkierung { get; set; }
    /// <summary>1.101: bei Excel-Markierung trotzdem den Rahmen um die ganze Zeile zeigen.</summary>
    public bool ZeilenRahmenDazu { get; set; }
    /// <summary>1.114: doppelt belegte Fahrzeuge wie im Excel (rot, zur Mitte hell, gelber Rand).</summary>
    public bool ExcelDoppelt { get; set; }
    /// <summary>1.115: eigene Spaltenbreiten des Designs (Feld → Breite), z. B. wie im alten Excel. null = wie gebaut.</summary>
    public Dictionary<string, double>? Spaltenbreiten { get; set; }
    /// <summary>1.116: Infozeilen wie im Excel: "Nordhafen" fett statt "Info Nordhafen" kursiv.</summary>
    public bool InfoWieExcel { get; set; }
    /// <summary>1.117: Spalten (Feld) mit dickerer Linie rechts, z. B. nach "Eingetragen von" wie im Excel.</summary>
    public List<string>? DickeLinieRechts { get; set; }
    /// <summary>1.121: Spalten (Feld) ohne Linie rechts (Zero Day: ID bis Fahrzeug).</summary>
    public List<string>? OhneLinieRechts { get; set; }
    /// <summary>1.121: Spalten (Feld), deren Farbe als "Knopf in der Zeile" erscheint (Zero Day: Org, Fahrzeug).</summary>
    public List<string>? ZellKnoepfe { get; set; }
    /// <summary>1.125: Rand der Zell-Knöpfe (null = Akzentfarbe), Rundung, Randdicke.</summary>
    public string? ZellKnopfRand { get; set; }
    public double ZellKnopfRundung { get; set; } = 6;
    public double ZellKnopfDicke { get; set; } = 1;
    /// <summary>1.127: 3D-Effekt der Zell-Knöpfe (0 = flach, 1 = kräftig) und Abstand zum Zellrand.</summary>
    public double ZellKnopf3D { get; set; }
    public double ZellKnopfAbstand { get; set; } = 4;
    /// <summary>1.127: links bis zur ID-Spalte und rechts gleich breit dunkler werden (0 = aus, Mitternacht 0,45).</summary>
    public double RandSchatten { get; set; }
    /// <summary>1.129: Zell-Knöpfe mit harter Kante wie 8-Bit-Blöcke (Jump &amp; Run) statt weichem Glanz.</summary>
    public bool ZellKnopfPixel { get; set; }
    /// <summary>1.129: Spaltenkopf als waagrechte Streifen (z. B. Schwarz, Rot, Gold wie eine Flagge). null = einfarbig.</summary>
    public List<string>? KopfStreifen { get; set; }
    /// <summary>1.172: Spaltenkopf mit weichem Verlauf von oben nach unten (erste Farbe oben), wirkt leicht gewölbt. null = einfarbig.</summary>
    public List<string>? KopfVerlauf { get; set; }

    // ---- 1.173: Aufbau statt nur Farben (Wunsch: "5 wirklich ganz unterschiedliche") ----
    /// <summary>Alle Zeilen in dieser einen Farbe; die Farbe der Plangruppe bleibt nur im Namensfeld (Redaktion, Knete). null = aus.</summary>
    public string? ZeilenNeutral { get; set; }
    /// <summary>Deckkraft der Zeilen- und Feldfarben (1 = deckend, 0,4 = man sieht den Hintergrund durch, Glas).</summary>
    public double ZeilenDeckkraft { get; set; } = 1;
    /// <summary>1.209: eigene Deckkraft für Infozeilen (etwas kräftiger, damit sie sich abheben). null = wie ZeilenDeckkraft.</summary>
    public double? InfoDeckkraft { get; set; }
    /// <summary>1.215 (Glas): leere Infozeilen schon in der kräftigen Farbe wie mit Eintrag; der 3D-Rand kommt nur mit Eintrag.</summary>
    public bool InfoImmerKraeftig { get; set; }
    /// <summary>1.215 (Glas): dunkle Schattenkante unten an den Zell-Knöpfen in Pixel (wie die Knöpfe der Leiste mit Rahmen). null = keine.</summary>
    public double? ZellKnopfSchattenUnten { get; set; }
    /// <summary>Hintergrund hinter dem Plan: eine Farbe oder ein schräger Verlauf (Glas, Bento). null = Leistenfarbe.</summary>
    public List<string>? PlanHintergrund { get; set; }
    /// <summary>Kästchenpapier hinter dem Plan: Linienfarbe (Blaupause), Kästchengröße in Pixeln.</summary>
    public string? PlanRaster { get; set; }
    public double PlanRasterGroesse { get; set; } = 16;
    /// <summary>Abstand über jedem Tag in Pixeln: die Tage stehen wie Karten einzeln (Bento).</summary>
    public double TagAbstand { get; set; }
    /// <summary>1.125: Spalte Org so breit, dass der längste Org-Wert hineinpasst (Zero Day).</summary>
    public bool OrgPassend { get; set; }
    /// <summary>1.102: Bild unten rechts (siehe Eckbild.cs). null = wie der Rahmenstil, "" = keins.</summary>
    public string? Eckbild { get; set; }
    /// <summary>Größe des Eckbilds als Faktor (1 = etwa 15 % der Fensterhöhe).</summary>
    public double EckbildGroesse { get; set; } = 1;
    /// <summary>1.195: großes Bild hinter dem Plan, mittig (Blaupause: Mast-Zeichnung). Werte wie Eckbild. null = keins.</summary>
    public string? PlanBild { get; set; }
    /// <summary>true = Hintergrundbild füllt die ganze Fläche (eigene Fotos), false = mittig mit Rand, ganz sichtbar (Blaupause).</summary>
    public bool PlanBildFuellen { get; set; }
    /// <summary>1.89: Ausrichtung je Spalte (Überschrift → "L", "M", "R"), z. B. wie im alten Excel. null = wie gebaut.</summary>
    public Dictionary<string, string>? Ausrichtung { get; set; }
    /// <summary>1.108: anderer Text im Spaltenkopf (Überschrift → angezeigter Text, "" = leer).
    /// Beginnt der Text mit "&lt;", läuft er nach links über die Spalte davor (wie verbundene Zellen im Excel).</summary>
    public Dictionary<string, string>? KopfText { get; set; }

    public string? Markierung { get; set; }    // markierte Zelle
    public string? MeStrich { get; set; }      // roter Strich unter mir / meinem AV
    public int MeBreite { get; set; } = 1;     // 0 schmal, 1 mittel, 2 breit
    public string? AktiveZeile { get; set; }   // Rahmen um die Zeile mit dem Cursor
    /// <summary>1.225: ganze aktive Zeile einfärben, mit Deckkraft (#AARRGGBB). null = nur Rahmen.</summary>
    public string? AktiveZeileFlaeche { get; set; }
    public int AktiveBreite { get; set; } = 1;
    public string? OhneAv { get; set; }        // Rahmen "zugeteilt, aber der AV ist heute nicht AV"

    /// <summary>Farben im Plan, Schlüssel siehe Plan/EigeneFarbe.cs.</summary>
    public Dictionary<string, string> Farben { get; set; } = new();

    /// <summary>Rahmen und Menüs. Nur in Vorlagen (im Fenster gilt der Rahmen für alle Fenster).</summary>
    public string? Rahmen { get; set; }

    /// <summary>1.187: Mindesthöhe jeder Planzeile in Pixel (Old Robert 23 = 17,35 pt wie im Excel). null = so hoch wie der Text.</summary>
    public double? ZeilenMindesthoehe { get; set; }
    /// <summary>1.187: Höhe der Spaltenköpfe in Pixel (Old Robert 31 = Zeile 1 im Excel). null = so hoch wie der Text.</summary>
    public double? KopfHoehe { get; set; }
    /// <summary>1.188: Schriftgröße der Spaltenköpfe (Old Robert 13,3 = 10 pt wie Zeile 1 im Excel). null = wie der Plan.</summary>
    public double? KopfGroesse { get; set; }
    /// <summary>1.188: Schriftgröße je Spalte (Feld → Pixel), z. B. Old Robert "Eingetragen von" 12 = 9 pt wie im Excel.</summary>
    public Dictionary<string, double>? SpaltenSchrift { get; set; }
    /// <summary>Hintergrund je Spalte (Feld → Farbe, gern halb durchsichtig "#AARRGGBB"), z. B. Vektor: Zeit leicht grün.</summary>
    public Dictionary<string, string>? SpaltenHintergrund { get; set; }
    /// <summary>1.189: Menüband wie im Excel zwischen Navigationsleiste und Plan (HauptFenster.Menueband.cs).</summary>
    public bool Menueband { get; set; }
    /// <summary>1.190: Abstand in Pixel zwischen zwei Plangruppen (Old Robert 14 = schmale Leerzeile im Excel). 0 = keiner.</summary>
    public double GruppenAbstand { get; set; }
    /// <summary>1.187: Schriftgröße des großen Datums im Tageskopf (Old Robert 37 = 28 pt wie im Excel). null = 26.</summary>
    public double? TagKopfGroesse { get; set; }

    /// <summary>1.96: aus welchem Komplett-Design diese Werte geladen wurden (null = keins).</summary>
    public string? Vorlage { get; set; }

    /// <summary>Rahmen in der Tagesfarbe um jeden Tag (Dicke in Pixel, 0 = keiner).</summary>
    public double TagBlockRahmen { get; set; }
    /// <summary>Farbe des Tagesrahmens (null = Tagesfarbe).</summary>
    public string? TagBlockFarbe { get; set; }
    /// <summary>Abgeschrägte Ecken am Tagesrahmen (Pixel, 0 = eckig).</summary>
    public double TagBlockSchraeg { get; set; }
    /// <summary>
    /// Dunkle Zeilen (Neon-Designs): alle Zeilen in dieser Farbe, die Farben von Plangruppe, Org und
    /// Fahrzeug werden zur Schriftfarbe. null = aus.
    /// </summary>
    public string? DunkleZeilen { get; set; }
    /// <summary>
    /// Nur mit DunkleZeilen: Gruppen-, Org- und Fahrzeugfarben als kräftige Neonschrift
    /// (Farbton bleibt, volle Sättigung, gut lesbar auf dunkel) statt aufgehellt-pastell.
    /// </summary>
    public bool NeonSchrift { get; set; }
    /// <summary>1.519: Sicht "Horizontal" als Excel-Tabelle (feste Unterspalten je Tag, eine Zeile je Person, Teams mit vier Zeilen).</summary>
    public bool SichtTabelle { get; set; }
    /// <summary>Schrift im Plan, wo der Inhalt keine eigene Farbe hat (null = schwarz).</summary>
    public string? PlanSchrift { get; set; }
    /// <summary>Runde Ecken am Tagesrahmen (Pixel, 0 = eckig).</summary>
    public double TagBlockRundung { get; set; }
    /// <summary>Neon-Leuchten an Tagesrahmen, aktiver Zeile, Me-Strich und Orange (Stärke, 0 = aus).</summary>
    public double Leuchten { get; set; }
    /// <summary>Farbe, in der die Tagesüberschrift leuchtet (null = kein Leuchten am Text).</summary>
    public string? TagKopfLeuchten { get; set; }
    /// <summary>Muster rechts in der Tageszeile: "Streifen:#Farbe", "Baken:#Farbe" oder "Schiene:#Farbe". null = keins.</summary>
    public string? TagKopfMuster { get; set; }
    /// <summary>"///" hinter dem Datum in der Tagesüberschrift.</summary>
    public bool TagKopfStriche { get; set; }

    public EigenesDesign Kopie() =>
        JsonSerializer.Deserialize<EigenesDesign>(JsonSerializer.Serialize(this)) ?? new EigenesDesign();
}

public partial class HauptFenster
{
    private const string EigenName = "Eigene Einstellungen";

    /// <summary>Eigene Einstellungen dieses Fensters (auch wenn gerade ein festes Design gilt).</summary>
    private EigenesDesign? _eigen;

    /// <summary>
    /// Die Werte, die gerade gelten: eigene Einstellungen oder ein Komplett-Design (1.84,
    /// KomplettDesigns.cs). null = ein festes Design ohne eigene Werte.
    /// </summary>
    private EigenesDesign? Wirksam => _design == EigenName ? _eigen : KomplettDesigns.Finde(_design)?.Werte;

    private bool EigenAktiv => Wirksam != null;

    /// <summary>Eigene Planfarben für Wochenplan.Laden (null = wie in der Datenbank).</summary>
    private IReadOnlyDictionary<string, string>? EigeneFarben
    {
        get
        {
            if (_design == EigenName) return _eigen != null && _eigen.Farben.Count > 0 ? _eigen.Farben : null;
            // Komplett-Design: Zeilen- und Org-Farben aus der Datenbank umrechnen (ändern sich ja)
            return KomplettDesigns.Finde(_design) is { } k ? k.Farben(StandardPlanFarben().Standard) : null;
        }
    }

    /// <summary>Planfarben aus der Datenbank (Wochentage, Plangruppen, Org) plus die Namen der Gruppen und Orgs.</summary>
    private (Dictionary<string, string> Standard, List<string> Plangruppen, List<string> Orgs) StandardPlanFarben()
    {
        var standard = new Dictionary<string, string>();
        var plangruppen = new List<string>();
        var orgs = new List<string>();
        if (_db == null) return (standard, plangruppen, orgs);
        try
        {
            foreach (var (k, v) in Wochenplan.PlanFarben(_db.LadeEinstellungswerte())) standard[k] = v;
            foreach (var g in _db.LadePlangruppen())
            {
                plangruppen.Add(g.Name);
                standard[EigeneFarbe.Plangruppe(g.Name)] = g.Farbe ?? "#FFFFFF";
            }
            foreach (var (kuerzel, farbe) in _db.LadeOrgFarben(_darfUrlaub))
            {
                if (kuerzel.Length == 0 || orgs.Contains(kuerzel)) continue;
                orgs.Add(kuerzel);
                standard[EigeneFarbe.Org(kuerzel)] = farbe ?? "#FFFFFF";
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); /* ohne Datenbank: nur Rahmen, Tabelle und Markierungen */ }
        return (standard, plangruppen, orgs);
    }

    /// <summary>Breiten in Pixel: schmal, mittel, breit (mittel = wie bisher).</summary>
    private static readonly double[] MeBreiten = { 1, 2, 4 };
    private static readonly double[] RahmenBreiten = { 1, 2, 4 };

    /// <summary>Aus KontrastSetzen: eigene Markierfarben und -breiten über die der Kontraststufe legen.</summary>
    private void MarkierungenEigen()
    {
        var e = Wirksam;
        Resources["MeStrichFarbe"] = Farbumwandler.Pinsel(e?.MeStrich ?? "#E00000");
        OhneAvFarbeAnpassen();
        ZeilenRahmen.Background = null;   // 1.225: nur DOS färbt die ganze Zeile
        LeuchtenSetzen();
        if (e == null) { FremdFarbeSetzen(); return; }
        if (e.Markierung != null) Resources["MarkierFarbe"] = Farbumwandler.Pinsel(e.Markierung);
        Resources["MeStrichHoehe"] = MeBreiten[Math.Clamp(e.MeBreite, 0, 2)] + _kontrast;
        // 1.226 (Wunsch): aktive Zeile muss sich klar vom Me-Strich unterscheiden und dunkel genug sein
        if (!(e.AktiveZeileFlaeche != null && e.AktiveZeile == null))
            ZeilenRahmen.BorderBrush = Farbumwandler.Pinsel(AktiveZeileFarbe(e, _kontrast >= 3 ? "#0A6CFF" : "#1F3864",
                                                                             Rahmenfarben.Von(this).Leiste));
        double r = RahmenBreiten[Math.Clamp(e.AktiveBreite, 0, 2)] + (_kontrast >= 3 ? 1 : 0);
        ZeilenRahmen.BorderThickness = new Thickness(0, r, 0, r);
        if (e.AktiveZeileFlaeche != null)
        {
            // 1.225 (Wunsch, DOS): statt Rahmen die ganze Zeile durchscheinend einfärben (Leuchtbalken wie in DOS-Menüs)
            ZeilenRahmen.Background = Farbumwandler.Pinsel(e.AktiveZeileFlaeche);
            if (e.AktiveZeile == null) ZeilenRahmen.BorderThickness = new Thickness(0);
        }
        FremdFarbeSetzen();
        LeuchtenSetzen();
    }

    /// <summary>Neon-Leuchten der Markierungen in ihrer eigenen Farbe (nur wenn das Design es will).</summary>
    private void LeuchtenSetzen()
    {
        var e = Wirksam;
        double staerke = e?.Leuchten ?? 0;
        string? Farbe(string schluessel) => Resources[schluessel] is System.Windows.Media.SolidColorBrush b ? b.Color.ToString() : null;
        Resources["MeLeuchten"] = Leuchten.Effekt(staerke > 0 ? Farbe("MeStrichFarbe") : null, staerke);
        Resources["OhneAvLeuchten"] = Leuchten.Effekt(staerke > 0 ? Farbe("OhneAvFarbe") : null, staerke);
        ZeilenRahmen.Effect = staerke > 0 && ZeilenRahmen.BorderBrush is System.Windows.Media.SolidColorBrush z
            ? Leuchten.Effekt(z.Color.ToString(), staerke * 1.5) : null;
        Resources["TagKopfLeuchten"] = Leuchten.Effekt(e?.TagKopfLeuchten, Math.Max(6, staerke));
        Resources["TagKopfStriche"] = e?.TagKopfStriche == true ? Visibility.Visible : Visibility.Collapsed;
        var muster = Leuchten.Muster(e?.TagKopfMuster);
        Resources["TagKopfMuster"] = muster.Pinsel;
        // negative Breite = Anteil der sichtbaren Tageszeile (Rauten: zwei Drittel)
        _musterAnteil = muster.Breite < 0 ? -muster.Breite : 0;
        _musterFest = Math.Max(0, muster.Breite);
        _musterMitte = Leuchten.MusterStelle(e?.TagKopfMuster) == HorizontalAlignment.Center;
        Resources["TagKopfMusterMaske"] = Leuchten.MusterMaske(e?.TagKopfMuster);
        MusterLageSetzen();
        Resources["PlanSchrift"] = Farbumwandler.Pinsel(e?.PlanSchrift) ?? System.Windows.Media.Brushes.Black;
    }

    /// <summary>
    /// 1.285 (Wunsch 04.12.2026): Namen aus anderen Abteilungen in der Farbe "ohne AV" (Orange), aber
    /// nie gleich oder ähnlich wie die aktive Zeile oder der Me-Strich; sonst Türkis.
    /// </summary>
    private void FremdFarbeSetzen()
    {
        var e = Wirksam;
        string ohneAv = e?.OhneAv ?? "#FF8C00";
        var f = LiesRgb(ohneAv) ?? (255, 140, 0);
        var me = LiesRgb(e?.MeStrich ?? "#E00000") ?? (224, 0, 0);
        var aktiv = ZeilenRahmen.BorderBrush is System.Windows.Media.SolidColorBrush b ? (b.Color.R, b.Color.G, b.Color.B) : (31, 56, 100);
        bool zuNah = Farbabstand(f, me) < 200 || Farbabstand(f, ((int)aktiv.Item1, (int)aktiv.Item2, (int)aktiv.Item3)) < 200;
        _fremdFarbe = zuNah ? "#00A3A3" : ohneAv;
        Resources["FremdFarbe"] = Farbumwandler.Pinsel(_fremdFarbe);
    }

    /// <summary>Häufigste Zeilenfarbe der gezeigten Personen (aus FremdeFaerben); null = weiß.</summary>
    private string? _zeilenGrund;

    /// <summary>Rahmen "ohne AV": Farbe aus dem Design, aber gut sichtbar auf der häufigsten Zeilenfarbe.</summary>
    private void OhneAvFarbeAnpassen()
    {
        Resources["OhneAvFarbe"] = Farbumwandler.Pinsel(GutSichtbar(Wirksam?.OhneAv ?? "#FF8C00", _zeilenGrund));
        if ((Wirksam?.Leuchten ?? 0) > 0) LeuchtenSetzen();
    }

    /// <summary>
    /// 1.292 (Wunsch 04.12.2026): Bei manchen Designs fiel das Orange (ohne AV, andere Abteilung) auf
    /// der Zeilenfarbe kaum auf, z. B. Orange auf Flieder. Regel: Kontrast nach WCAG mindestens 2,3
    /// (so viel hat Orange #FF8C00 auf Weiß, dort bleibt es also gleich). Reicht er nicht, wird die
    /// Farbe in 10-%-Schritten dunkler (auf hellem Grund) bzw. heller (auf dunklem Grund).
    /// VBA-Vergleich: eine Schleife, die so lange an der Farbe dreht, bis die Bedingung stimmt.
    /// </summary>
    internal static string GutSichtbar(string farbe, string? hintergrund)
    {
        if (LiesRgb(farbe) is not { } f) return farbe;
        var h = hintergrund != null && LiesRgb(hintergrund) is { } hg ? hg : (255, 255, 255);
        double lh = Leuchtdichte(h);
        bool heller = lh < 0.18;   // dunkler Grund: aufhellen
        for (int i = 0; i < 20 && Kontrast(Leuchtdichte(f), lh) < 2.3; i++)
            f = heller ? ((int)Math.Round(f.R + (255 - f.R) * 0.15), (int)Math.Round(f.G + (255 - f.G) * 0.15), (int)Math.Round(f.B + (255 - f.B) * 0.15))
                       : ((int)Math.Round(f.R * 0.9), (int)Math.Round(f.G * 0.9), (int)Math.Round(f.B * 0.9));
        return $"#{f.R:X2}{f.G:X2}{f.B:X2}";
    }

    private static double Kontrast(double a, double b) => Farben.Kontrast(a, b);

    private static double Leuchtdichte((int R, int G, int B) c) => Farben.Leuchtdichte(c);

    /// <summary>Farbe für Namen aus anderen Abteilungen (Text "#RRGGBB", siehe FremdFarbeSetzen).</summary>
    private string _fremdFarbe = "#FF8C00";

    /// <summary>
    /// 1.226 (Wunsch): Bei vielen Designs hatten Me-Strich und Rahmen der aktiven Zeile die gleiche
    /// oder eine sehr ähnliche Farbe (die Farbschemata nahmen für beides den Akzent), bei anderen war der
    /// Rahmen zu hell. Regel: Die Farbe muss deutlich anders als der Me-Strich sein (Farbabstand ab 200,
    /// "Redmean", 0..765) und dunkel genug (Helligkeit bis 110 von 255), damit sie auf den hellen Zeilen
    /// auffällt. Passt die Farbe aus dem Design nicht, kommt die erste passende aus: Spaltenkopf dunkler,
    /// noch dunkler, Leiste, Dunkelblau, Schwarz. So bleibt sie in den Farben des Designs.
    /// </summary>
    internal static string AktiveZeileFarbe(EigenesDesign e, string standard, string leiste)
    {
        string me = e.MeStrich ?? "#E00000";
        // Dunkle Zeilen (Neon-Designs): die aktive Zeile muss hell sein, sonst sieht man sie nicht
        bool dunkel = e.DunkleZeilen != null;
        string?[] kandidaten = dunkel
            ? new[] { e.AktiveZeile ?? standard, "#FFFFFF", "#00E5FF", "#FFE066" }
            : new[]
            {
                e.AktiveZeile ?? standard,
                e.Kopf == null ? null : Abdunkeln(e.Kopf, 90), e.Kopf == null ? null : Abdunkeln(e.Kopf, 50),
                Abdunkeln(leiste, 90), "#1F3864", "#000000"
            };
        foreach (var k in kandidaten)
            if (k != null && LiesRgb(k) is { } f && Farbabstand(f, LiesRgb(me) ?? (224, 0, 0)) >= 200
                && (dunkel ? Helligkeit(f) >= 110 : Helligkeit(f) <= 110))
                return k;
        return dunkel ? "#FFFFFF" : "#000000";
    }

    private static (int R, int G, int B)? LiesRgb(string hex)
    {
        try
        {
            var c = (System.Windows.Media.Color)System.Windows.Media.ColorConverter.ConvertFromString(hex);
            return (c.R, c.G, c.B);
        }
        catch (Exception) { return null; }
    }

    private static double Helligkeit((int R, int G, int B) c) => Farben.Helligkeit(c);

    private static double Farbabstand((int R, int G, int B) a, (int R, int G, int B) b)
    {
        double rm = (a.R + b.R) / 2.0, dr = a.R - b.R, dg = a.G - b.G, db = a.B - b.B;
        return Math.Sqrt((512 + rm) * dr * dr / 256 + 4 * dg * dg + (767 - rm) * db * db / 256);
    }

    /// <summary>In 10-%-Schritten Schwarz dazumischen, bis die Helligkeit höchstens "grenze" ist.</summary>
    private static string? Abdunkeln(string hex, double grenze)
    {
        if (LiesRgb(hex) is not { } c) return null;
        for (int i = 0; i < 30 && Helligkeit(c) > grenze; i++)
            c = ((int)Math.Round(c.R * 0.9), (int)Math.Round(c.G * 0.9), (int)Math.Round(c.B * 0.9));
        return $"#{c.R:X2}{c.G:X2}{c.B:X2}";
    }

    // ---- Rahmen und Menüs (seit 1.106 je Fenster) -----------------------------

    /// <summary>Untermenü "Rahmen und Menüs" im Zahnrad › Designs.</summary>
    private MenuItem RahmenMenue()
    {
        var oben = new MenuItem { Header = "Rahmen und Menüs", ToolTip = "Farbe von Leisten, Knöpfen und Menüs (dieses Fenster)" };
        var schemata = new MenuItem { Header = "Farbschemata" };   // 1.119: die 25 Schemas in einem Untermenü
        foreach (var stil in Rahmenfarben.Alle)
        {
            var punkt = new MenuItem { Header = stil.Name, IsCheckable = true, IsChecked = stil == MeinStil };
            punkt.Click += (_, _) => RahmenSetzen(stil.Name, speichern: true);
            (stil.Gruppe == Farbschemata.Gruppe ? schemata : oben).Items.Add(punkt);
        }
        if (schemata.Items.Count > 0) oben.Items.Add(schemata);
        return oben;
    }

    // ---- 1.106: Rahmen je Fenster (Wunsch: "alles je Fenster, mit Knopf für alle") ----

    /// <summary>Name des Rahmenstils dieses Fensters.</summary>
    private string _rahmen = Rahmenfarben.Alle[0].Name;

    /// <summary>Rahmenstil dieses Fensters.</summary>
    internal Rahmenstil MeinStil => Rahmenfarben.Finde(_rahmen);

    /// <summary>
    /// Rahmenstil für DIESES Fenster setzen: Farben und Formen kommen in die Ressourcen des Fensters
    /// (gehen vor denen des Programms). Ist es das aktive Fenster, folgen Dialoge und Menüs mit.
    /// </summary>
    private void RahmenSetzen(string? name, bool speichern)
    {
        Rahmenfarben.StilVon ??= d => Window.GetWindow(d) is HauptFenster h ? h.MeinStil : null;
        _rahmen = Rahmenfarben.Finde(name).Name;
        Rahmenfarben.Schreiben(MeinStil, Resources);
        if (IsActive || !IsLoaded || AlleFenster.All(f => !f.IsActive))
            Rahmenfarben.Anwenden(_rahmen, alleNeu: false);
        Symbole.FensterNeu(this);
        if (IsLoaded) Rahmenfarben.Titelleiste(this);
        RahmenNeuFaerben();
        EckbildSetzen();   // 1.110: Maskottchen dieses Fensters, nicht das eines anderen
        LeisteAnpassen();  // 1.129: zweites Logo je Rahmenstil, Bannerbild
        if (!speichern || _meineDaten == null) return;
        _meineDaten.Rahmen = _rahmen;
        AnsichtDateiSchreiben(this);
    }

    /// <summary>Fenster wird aktiv: Dialoge und Menüs bekommen seinen Rahmen.</summary>
    private void RahmenBeiAktivierung()
    {
        if (Rahmenfarben.Aktuell != MeinStil) Rahmenfarben.Anwenden(_rahmen, alleNeu: false);
    }

    /// <summary>Was im Code gefärbt wurde (nicht über DynamicResource), neu färben.</summary>
    private void RahmenNeuFaerben()
    {
        foreach (var kind in GruppenFilter.Children)
        {
            if (kind is TextBlock t) t.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchriftLeise");
            else if (kind is Control c) c.SetResourceReference(Control.ForegroundProperty, "LeisteSchrift");
        }
        KontrastKnoepfeMarkieren();
        BlindKnoepfeMarkieren();
        Rahmenfarben.Titelleiste(this);
    }

    // ---- Fenster "Eigene Einstellungen" -----------------------------------

    /// <summary>Ordner für Vorlagen: neben planer.ansicht.json.</summary>
    private static string VorlagenOrdner =>
        Path.Combine(Path.GetDirectoryName(_ansichtDatei) is { Length: > 0 } o ? o : AppContext.BaseDirectory, "Designvorlagen");

    /// <summary>Das offene Design-Fenster dieses Planerfensters (nur eins, 1.87 nicht mehr modal).</summary>
    private EigenesDesignFenster? _designFenster;

    private void EigenesDesignOeffnen()
    {
        if (_designFenster != null) { _designFenster.Activate(); return; }
        // Was vorher galt (für "Abbrechen")
        var vorherEigen = _eigen?.Kopie();
        string? vorherDesign = _design;
        string vorherRahmen = _rahmen;

        // Start: die bisherigen eigenen Werte, sonst das gerade gewählte feste Design als Grundlage
        var start = _eigen?.Kopie() ?? new EigenesDesign { Grunddesign = _design ?? Designs[0].Name };
        start.Rahmen = _rahmen;

        // Was ohne eigene Farbe gilt (zum Anzeigen und für "zurück auf Standard")
        var (standard, plangruppen, orgs) = StandardPlanFarben();
        // Läuft gerade ein Komplett-Design: das als Ausgangspunkt (mit umgerechneten Farben)
        if (_eigen == null || _design != EigenName)
            if (KomplettDesigns.Finde(_design) is { } komplett) { start = komplett.MitFarben(standard); start.Rahmen = _rahmen; }

        var grund = Designs.ToDictionary(d => d.Name, d => (d.Kopf, d.KopfSchrift, d.Linie, d.Schrift, d.Groesse));

        Dictionary<string, string> letzteFarben = new(EigeneFarben ?? new Dictionary<string, string>());
        void Vorschau(EigenesDesign d)
        {
            if (d.Rahmen != _rahmen) RahmenSetzen(d.Rahmen, speichern: false);
            bool planNeu = !GleicheFarben(letzteFarben, d.Farben) || _design != EigenName
                           || d.InfoWieExcel != (Wirksam?.InfoWieExcel == true);   // 1.116
            letzteFarben = new(d.Farben);
            _eigen = d.Kopie();
            DesignAnwenden(EigenName);
            KontrastSetzen(_kontrast);
            if (planNeu) NeuLaden(weitersagen: false);
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
        }

        var fenster = new EigenesDesignFenster(start, standard, plangruppen, orgs, grund, Designs[0].Name,
                                               VorlagenOrdner, Vorschau, RotationsDesigns, RotationSetzen) { Owner = this };
        _designFenster = fenster;
        // Nicht modal (Wunsch 29.11.2026): der Planer bleibt bedienbar, ausgewertet wird beim Schließen
        fenster.Closed += (_, _) => { _designFenster = null; Schliessen(fenster); };
        fenster.Show();

        void Schliessen(EigenesDesignFenster fenster)
        {
        // 1.96: Komplett-Design geladen und nichts daran geändert? Dann das Komplett-Design selbst
        // wählen statt einer Kopie. So kommen spätere Verbesserungen (z. B. an Old Robert) auch an.
        if (fenster.Uebernommen && UnveraendertesKomplett(fenster.Ergebnis, standard) is { } komplettName)
        {
            string rahmen = fenster.Ergebnis.Rahmen ?? _rahmen;
            _eigen = null;
            DesignAnwenden(komplettName);
            KontrastSetzen(_kontrast);
            NeuLaden(weitersagen: false);
            RahmenSetzen(rahmen, speichern: true);
            AnsichtSpeichern();
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
            Statuszeile.Text = $"Komplett-Design „{komplettName}“ übernommen.";
            if (fenster.FuerAlle) DesignAnAlleWeitergeben();
        }
        else if (fenster.Uebernommen)
        {
            Vorschau(fenster.Ergebnis);
            _eigen!.Rahmen = null;   // Rahmen steht je Fenster extra in der Datei (FensterDaten.Rahmen, 1.106)
            RahmenSetzen(fenster.Ergebnis.Rahmen, speichern: true);
            AnsichtSpeichern();
            Statuszeile.Text = "Eigene Einstellungen übernommen.";
            if (fenster.FuerAlle) DesignAnAlleWeitergeben();
        }
        else
        {
            // Abbrechen: alles wie vorher
            _eigen = vorherEigen;
            _design = vorherDesign;
            bool planNeu = !GleicheFarben(letzteFarben, EigeneFarben);
            if (_rahmen != vorherRahmen) RahmenSetzen(vorherRahmen, speichern: false);
            DesignAnwenden(vorherDesign);
            KontrastSetzen(_kontrast);
            if (planNeu) NeuLaden(weitersagen: false);
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, FuellerAnpassen);
        }
        }
    }

    /// <summary>
    /// 1.106 (Knopf "Für alle Fenster übernehmen"): Design und Rahmen dieses Fensters auch in allen
    /// anderen offenen Planerfenstern einstellen und dort speichern. Gilt auch für Fenster, die später
    /// aus der Datei wieder aufgehen (Rahmen oben in der Datei).
    /// </summary>
    private void DesignAnAlleWeitergeben()
    {
        if (_ansicht != null) _ansicht.Rahmen = _rahmen;
        RotationAnAlle();
        foreach (var f in AlleFenster.ToList())
        {
            if (ReferenceEquals(f, this)) continue;
            f.RahmenSetzen(_rahmen, speichern: false);
            f._eigen = _eigen?.Kopie();
            f.DesignAnwenden(_design);
            f.KontrastSetzen(f._kontrast);
            f.NeuLaden(weitersagen: false);
            f.AnsichtSpeichern();
            f.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, f.FuellerAnpassen);
        }
    }

    /// <summary>Name des Komplett-Designs, wenn d genau dessen Werte hat (Rahmen darf anders sein), sonst null.</summary>
    private static string? UnveraendertesKomplett(EigenesDesign d, IReadOnlyDictionary<string, string> standard)
    {
        if (KomplettDesigns.Finde(d.Vorlage) is not { } k) return null;
        var soll = k.MitFarben(standard);
        if (!GleicheFarben(soll.Farben, d.Farben)) return null;
        // Rest vergleichen: beide ohne Farben und Rahmen als Text
        var a = d.Kopie(); var b = soll.Kopie();
        a.Farben = new(); b.Farben = new(); a.Rahmen = null; b.Rahmen = null;
        return System.Text.Json.JsonSerializer.Serialize(a) == System.Text.Json.JsonSerializer.Serialize(b) ? k.Name : null;
    }

    private static bool GleicheFarben(IReadOnlyDictionary<string, string>? a, IReadOnlyDictionary<string, string>? b)
    {
        a ??= new Dictionary<string, string>();
        b ??= new Dictionary<string, string>();
        return a.Count == b.Count && a.All(p => b.TryGetValue(p.Key, out var w) && string.Equals(w, p.Value, StringComparison.OrdinalIgnoreCase));
    }
}
