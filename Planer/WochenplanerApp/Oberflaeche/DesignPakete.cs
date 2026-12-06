// =====================================================================
//  DesignPakete.cs – Designs, Rahmen und Knöpfe als Dateien und Pakete
// =====================================================================
//  Umbau-Konzept Etappe 2b: Ein Design muss nicht mehr im Programmcode
//  stehen. Es ist eine Textdatei (JSON) mit
//    * Rahmen und Knöpfen (Rahmenstil: Leisten, Menüs, Knopfformen),
//    * Komplett-Designs (Werte wie "Eigene Einstellungen" plus TonRegel),
//    * Bildern, die das Design braucht (Eckbild, Logo), als Text eingebettet.
//  Eine Datei mit einem Design (.plandesign) und ein Paket mit vielen
//  (.planpaket) haben denselben Aufbau, nur der Inhalt ist verschieden.
//
//  Eingespielt wird in die Tabelle erweiterung (art = 'design'), wie die
//  Plugins. Freigegebene Pakete lädt jeder Planer beim Start und hängt sie
//  an die eingebauten Designs an. Gleicher Name wie ein eingebautes:
//  das aus dem Paket gilt.
//  Bilder im Paket werden mit "eingebaut:Name.png" angesprochen, genau wie
//  die Bilder im Programm. Gesucht wird zuerst im Paket.
//  VBA-Vergleich: wie eine .thmx-Designdatei in Office, die man in
//  jede Mappe laden kann, ohne das Programm zu ändern.
// =====================================================================

using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

/// <summary>Ein Eintrag im Paket: entweder Rahmen und Knöpfe (Rahmen) oder ein Komplett-Design (Werte, Regel).</summary>
public sealed class DesignEintrag
{
    /// <summary>"rahmen" oder "komplett".</summary>
    public string Art { get; set; } = "komplett";
    public string Name { get; set; } = "";
    public string? Beschreibung { get; set; }
    public string? Gruppe { get; set; }
    public Rahmenstil? Rahmen { get; set; }
    public EigenesDesign? Werte { get; set; }
    public TonRegel? Regel { get; set; }
}

/// <summary>Inhalt einer .plandesign- oder .planpaket-Datei.</summary>
public sealed class DesignPaket
{
    public int Format { get; set; } = 1;
    public string Name { get; set; } = "";
    public string? Version { get; set; }
    public string? Herausgeber { get; set; }
    public string? Beschreibung { get; set; }
    public List<DesignEintrag> Designs { get; set; } = new();
    /// <summary>Bilder: Dateiname → Inhalt als Base64-Text.</summary>
    public Dictionary<string, string> Bilder { get; set; } = new();
    /// <summary>
    /// Formen (WPF-Pfadangabe wie "M0 0 L10 10 Z"), gefüllt in der Schriftfarbe. "Logo" erscheint oben
    /// in der Leiste; Namen wie "search", "bin", "check" ersetzen die eingebauten Knopf-Symbole.
    /// </summary>
    public Dictionary<string, string> Formen { get; set; } = new();
    /// <summary>Farbpaletten für die Farbauswahl (Name → Hex-Werte, 7 je Reihe).</summary>
    public Dictionary<string, List<string>> Paletten { get; set; } = new();
    /// <summary>Namen einzelner Farben für den Tooltip ("#2B5DFF" → "Hausblau #2B5DFF").</summary>
    public Dictionary<string, string> Farbnamen { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    [JsonIgnore] public IEnumerable<string> KomplettNamen => Designs.Where(d => d.Art == "komplett").Select(d => d.Name);
    [JsonIgnore] public IEnumerable<string> RahmenNamen => Designs.Where(d => d.Art == "rahmen").Select(d => d.Name);
}

public static class DesignPakete
{
    public const string EndungEinzeln = ".plandesign";
    public const string EndungPaket = ".planpaket";
    public const string DateiFilter = "Design oder Paket (*.plandesign;*.planpaket)|*.plandesign;*.planpaket";

    // ---- Lesen und Schreiben ------------------------------------------

    private static readonly JsonSerializerOptions Optionen = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        PropertyNameCaseInsensitive = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,   // Umlaute lesbar
        Converters = { new JsonStringEnumConverter(), new DickeAlsText(), new EckenAlsText() }
    };

    public static byte[] Speichern(DesignPaket p) => JsonSerializer.SerializeToUtf8Bytes(p, Optionen);

    /// <summary>Datei lesen und prüfen. Wirft eine verständliche Ausnahme, wenn sie nicht passt.</summary>
    public static DesignPaket Lesen(byte[] inhalt)
    {
        DesignPaket? p;
        try { p = JsonSerializer.Deserialize<DesignPaket>(inhalt, Optionen); }
        catch (JsonException f) { throw new InvalidDataException("Die Datei ist kein Design-Paket (" + f.Message + ")."); }
        if (p == null || p.Designs.Count == 0) throw new InvalidDataException("In der Datei steht kein Design.");
        if (p.Format > 1) throw new InvalidDataException("Die Datei ist für eine neuere Planer-Version gemacht.");
        foreach (var d in p.Designs)
        {
            if (string.IsNullOrWhiteSpace(d.Name)) throw new InvalidDataException("Ein Design in der Datei hat keinen Namen.");
            if (d.Art == "rahmen" && d.Rahmen == null) throw new InvalidDataException($"„{d.Name}“: Rahmen fehlt.");
            if (d.Art == "komplett" && d.Werte == null) throw new InvalidDataException($"„{d.Name}“: Werte fehlen.");
            if (d.Art is not ("rahmen" or "komplett")) throw new InvalidDataException($"„{d.Name}“: unbekannte Art „{d.Art}“.");
        }
        if (string.IsNullOrWhiteSpace(p.Name)) p.Name = p.Designs[0].Name;
        return p;
    }

    // ---- Was gerade gilt (aus der Datenbank) ----------------------------

    /// <summary>Rahmen und Knöpfe aus freigegebenen Paketen.</summary>
    public static IReadOnlyList<Rahmenstil> Rahmen { get; private set; } = Array.Empty<Rahmenstil>();
    /// <summary>Komplett-Designs aus freigegebenen Paketen.</summary>
    public static IReadOnlyList<KomplettDesign> Komplett { get; private set; } = Array.Empty<KomplettDesign>();
    /// <summary>Name des Pakets je Design (für die Anzeige).</summary>
    public static IReadOnlyDictionary<string, string> PaketVon { get; private set; } = new Dictionary<string, string>();

    private static Dictionary<string, byte[]> _bilder = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _formen = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Paletten aller geladenen Pakete (für die Farbauswahl).</summary>
    public static IReadOnlyDictionary<string, List<string>> Paletten { get; private set; } = new Dictionary<string, List<string>>();
    /// <summary>Schriften, die Designs aus Paketen verwenden (stehen in der Schriftauswahl oben).</summary>
    public static IReadOnlyList<string> Schriften { get; private set; } = Array.Empty<string>();
    /// <summary>Paletten aus Plugins (z. B. Firmen-Plugins); ein Paket mit gleichem Namen geht vor.</summary>
    public static Dictionary<string, List<string>> PluginPaletten { get; } = new();
    /// <summary>Farbnamen aus Plugins (Tooltip im Farbeinsteller).</summary>
    public static Dictionary<string, string> PluginFarbnamen { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Farbnamen aller geladenen Pakete.</summary>
    public static IReadOnlyDictionary<string, string> Farbnamen { get; private set; } = new Dictionary<string, string>();
    private static readonly Dictionary<string, Geometry?> FormSpeicher = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, ImageSource?> BildSpeicher = new(StringComparer.OrdinalIgnoreCase);
    private static bool _geladen;

    /// <summary>
    /// Freigegebene Pakete aus der Datenbank holen (einmal je Programmstart, neu = nach Änderungen
    /// im Reiter Erweiterungen). Fehler landen im Fehlerprotokoll, die eingebauten Designs bleiben.
    /// </summary>
    public static void Laden(PlanerDatenbank? db, bool neu = false)
    {
        if (db == null || (_geladen && !neu)) return;
        _geladen = true;
        _letzteDb = db;
        // Reihenfolge für alle (Grunddaten › Erweiterungen › Reihenfolge festlegen)
        try
        {
            var werte = db.LadeEinstellungswerte();
            // In Stücken gespeichert (design_reihenfolge_1, _2 ...), weil ein Wert höchstens 400 Zeichen hat
            string[] Folge(string schluessel) => string.Join("|", Enumerable.Range(1, FolgeStuecke)
                    .Select(i => werte.TryGetValue($"{schluessel}_{i}", out var w) ? w : null)
                    .Where(w => !string.IsNullOrWhiteSpace(w)))
                .Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Select(n => n == "Retro 90er" ? "Retro 3.11" : n).ToArray();   // umbenannt, Platz in der Reihenfolge bleibt
            KomplettFolge = Folge("design_reihenfolge");
            RahmenFolge = Folge("rahmen_reihenfolge");
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var pakete = new List<DesignPaket>();
        try
        {
            foreach (var (e, inhalt) in db.LadeFreigegebene("design"))
            {
                try { pakete.Add(Lesen(inhalt)); }
                catch (Exception f) { Fehlerprotokoll.Schreiben(new InvalidDataException($"Design-Paket „{e.Name}“: {f.Message}", f)); }
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        // 1.268: danach die eigenen (nur für mich); bei gleichem Namen gilt das eigene
        foreach (var datei in EigeneDateien())
        {
            try { pakete.Add(Lesen(File.ReadAllBytes(datei))); }
            catch (Exception f) { Fehlerprotokoll.Schreiben(new InvalidDataException($"Eigenes Design „{Path.GetFileName(datei)}“: {f.Message}", f)); }
        }
        Setzen(pakete);
    }

    private static PlanerDatenbank? _letzteDb;

    /// <summary>Höchstens so viele Stücke je Reihenfolge (je bis 380 Zeichen).</summary>
    private const int FolgeStuecke = 20;

    /// <summary>
    /// Reihenfolge als Einstellungen zum Speichern: Namen mit "|" getrennt, in Stücke bis 380 Zeichen
    /// geteilt (die Spalte wert fasst 400). Übrige Stücke werden geleert. namen = null: alles leeren.
    /// </summary>
    public static List<(string Schluessel, string? Wert)> FolgeWerte(string schluessel, IReadOnlyList<string>? namen)
    {
        var stuecke = new List<string>();
        var jetzt = new System.Text.StringBuilder();
        foreach (var n in namen ?? Array.Empty<string>())
        {
            if (jetzt.Length > 0 && jetzt.Length + 1 + n.Length > 380) { stuecke.Add(jetzt.ToString()); jetzt.Clear(); }
            if (jetzt.Length > 0) jetzt.Append('|');
            jetzt.Append(n);
        }
        if (jetzt.Length > 0) stuecke.Add(jetzt.ToString());
        if (stuecke.Count > FolgeStuecke) throw new InvalidOperationException("Zu viele Designs für die Reihenfolge.");
        return Enumerable.Range(1, FolgeStuecke)
            .Select(i => ($"{schluessel}_{i}", i <= stuecke.Count ? stuecke[i - 1] : (string?)null)).ToList();
    }

    /// <summary>Vom Admin festgelegte Reihenfolge der Komplett-Designs (leer = ab Werk).</summary>
    public static string[] KomplettFolge { get; private set; } = Array.Empty<string>();
    /// <summary>Vom Admin festgelegte Reihenfolge der Rahmen und Knöpfe (leer = ab Werk).</summary>
    public static string[] RahmenFolge { get; private set; } = Array.Empty<string>();

    /// <summary>Nach Hinzufügen/Entfernen eines eigenen Designs: alles neu laden (gilt sofort).</summary>
    public static void NeuLaden() => Laden(_letzteDb, neu: true);

    /// <summary>
    /// 1.268: Ordner für eigene Designs (nur für mich, auf diesem Rechner):
    /// %LOCALAPPDATA%\Wochenplaner\Eigene\Designs. Kein Recht nötig.
    /// </summary>
    public static string EigenerOrdner =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wochenplaner", "Eigene", "Designs");

    /// <summary>Die eigenen Design-Dateien (.plandesign, .planpaket), nach Namen sortiert.</summary>
    public static List<string> EigeneDateien()
    {
        try
        {
            if (!Directory.Exists(EigenerOrdner)) return new();
            return Directory.GetFiles(EigenerOrdner)
                .Where(d => d.EndsWith(EndungEinzeln, StringComparison.OrdinalIgnoreCase) || d.EndsWith(EndungPaket, StringComparison.OrdinalIgnoreCase))
                .OrderBy(d => d, StringComparer.OrdinalIgnoreCase).ToList();
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return new(); }
    }

    /// <summary>Diese Pakete gelten ab jetzt (später eingespielte überschreiben frühere bei gleichem Namen).</summary>
    public static void Setzen(IEnumerable<DesignPaket> pakete)
    {
        var rahmen = new Dictionary<string, Rahmenstil>();
        var komplett = new Dictionary<string, KomplettDesign>();
        var von = new Dictionary<string, string>();
        var bilder = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var formen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var paletten = new Dictionary<string, List<string>>();
        var farbnamen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in pakete)
        {
            foreach (var (name, pfad) in p.Formen) formen[name] = pfad;
            foreach (var (name, farben) in p.Paletten) paletten[name] = farben;
            foreach (var (hex, name) in p.Farbnamen) farbnamen[hex] = name;
            foreach (var d in p.Designs)
            {
                if (d.Art == "rahmen" && d.Rahmen != null)
                    rahmen[d.Name] = d.Rahmen with { Name = d.Name, Gruppe = d.Gruppe ?? d.Rahmen.Gruppe };
                else if (d.Art == "komplett" && d.Werte != null)
                    komplett[d.Name] = new KomplettDesign(d.Name, d.Beschreibung ?? "", d.Werte, d.Regel) { Gruppe = d.Gruppe };
                von[(d.Art == "rahmen" ? "R:" : "K:") + d.Name] = p.Name;
            }
            foreach (var (name, text) in p.Bilder)
            {
                try { bilder[name] = Convert.FromBase64String(text); }
                catch (FormatException) { Fehlerprotokoll.Schreiben(new InvalidDataException($"Bild „{name}“ in „{p.Name}“ ist kaputt.")); }
            }
        }
        Rahmen = rahmen.Values.ToList();
        Komplett = komplett.Values.ToList();
        PaketVon = von;
        _bilder = bilder;
        _formen = formen;
        Paletten = paletten;
        Schriften = pakete.SelectMany(p => p.Designs).Select(d => d.Werte?.Schrift).OfType<string>()
                          .Where(s => s.Length > 0 && !s.Contains("Segoe")).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        Farbnamen = farbnamen;
        BildSpeicher.Clear();
        FormSpeicher.Clear();
        Rahmenfarben.Neu();
        KomplettDesigns.Neu();
    }

    /// <summary>Eingebaute Liste plus Pakete; gleicher Name = das aus dem Paket gilt.</summary>
    public static IEnumerable<T> MitPaketen<T>(IEnumerable<T> eingebaut, IReadOnlyList<T> ausPaketen, Func<T, string> name)
    {
        var namen = ausPaketen.Select(name).ToHashSet();
        return eingebaut.Where(x => !namen.Contains(name(x))).Concat(ausPaketen);
    }

    /// <summary>Kommt dieses Design aus einem Paket? Dann dessen Name, sonst null (eingebaut).</summary>
    public static string? Paket(string designName, bool rahmen) =>
        PaketVon.TryGetValue((rahmen ? "R:" : "K:") + designName, out var p) ? p : null;

    // ---- Bilder --------------------------------------------------------

    /// <summary>Bild aus einem Paket (Name ohne "eingebaut:"). null = kein Paket hat es.</summary>
    public static ImageSource? Bild(string name)
    {
        if (BildSpeicher.TryGetValue(name, out var schon)) return schon;
        ImageSource? bild = null;
        if (_bilder.TryGetValue(name, out var inhalt))
        {
            try
            {
                var b = new BitmapImage();
                b.BeginInit();
                b.CacheOption = BitmapCacheOption.OnLoad;
                b.StreamSource = new MemoryStream(inhalt);
                b.EndInit();
                b.Freeze();
                bild = b;
            }
            catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
        }
        BildSpeicher[name] = bild;
        return bild;
    }

    /// <summary>
    /// 1.275: Logo, das ein Plugin mitbringt (WPF-Pfadangabe). Seit 1.276 hat es Vorrang vor allem
    /// anderen (Designpaket, eigenes Bild, "kein Logo"): So legt eine Firma ihr Branding per Plugin fest.
    /// VBA-Vergleich: ein Add-In setzt beim Laden eine öffentliche Variable.
    /// </summary>
    public static string? LogoVonPlugin { get; set; }

    /// <summary>true = ein Plugin legt das Logo fest, niemand kann es in den Einstellungen ändern.</summary>
    public static bool LogoFest => !string.IsNullOrWhiteSpace(LogoVonPlugin);

    /// <summary>Logo für die Leiste: erst vom Plugin, sonst aus einem Designpaket, sonst null.</summary>
    public static Geometry? Logo()
    {
        if (LogoFest)
        {
            try { var g = Geometry.Parse(LogoVonPlugin); g.Freeze(); return g; }
            catch (Exception f) { Fehlerprotokoll.Schreiben(new InvalidDataException("Logo aus einem Plugin ist kaputt.", f)); }
        }
        return Form("Logo");
    }

    /// <summary>Form aus einem Paket (z. B. "Logo", "search"). null = kein Paket hat sie.</summary>
    public static Geometry? Form(string name)
    {
        if (FormSpeicher.TryGetValue(name, out var schon)) return schon;
        Geometry? form = null;
        if (_formen.TryGetValue(name, out var pfad))
        {
            try { form = Geometry.Parse(pfad); form.Freeze(); }
            catch (Exception f) { Fehlerprotokoll.Schreiben(new InvalidDataException($"Form „{name}“ im Designpaket ist kaputt.", f)); }
        }
        FormSpeicher[name] = form;
        return form;
    }

    /// <summary>Inhalt eines Bildes: erst aus Paketen, dann aus dem Programm (für das Zusammenstellen).</summary>
    private static byte[]? BildInhalt(string name)
    {
        if (_bilder.TryGetValue(name, out var inhalt)) return inhalt;
        try
        {
            var res = Application.GetResourceStream(new Uri("pack://application:,,,/Oberflaeche/Bilder/" + name));
            if (res == null) return null;
            using var s = res.Stream;
            using var m = new MemoryStream();
            s.CopyTo(m);
            return m.ToArray();
        }
        catch (Exception) { return null; }   // nicht im Programm
    }

    // ---- Zusammenstellen -------------------------------------------------

    /// <summary>
    /// Ein Paket aus vorhandenen Designs bauen (eingebaute oder aus Paketen). Zu jedem Komplett-Design
    /// kommt sein Rahmen mit. Bilder werden eingebettet; eigene Bilddateien (Pfad) werden dabei zu
    /// "eingebaut:Dateiname".
    /// </summary>
    public static DesignPaket Zusammenstellen(string name, string? beschreibung, string? herausgeber,
                                              IEnumerable<KomplettDesign> komplett, IEnumerable<Rahmenstil> rahmen)
    {
        var p = new DesignPaket
        {
            Name = name, Beschreibung = beschreibung, Herausgeber = herausgeber,
            Version = DateTime.Now.ToString("yyyy-MM-dd")
        };
        var rahmenListe = rahmen.ToList();
        foreach (var k in komplett)
        {
            var w = k.Werte.Kopie();
            w.Eckbild = BildMitnehmen(p, w.Eckbild);
            w.PlanBild = BildMitnehmen(p, w.PlanBild);
            p.Designs.Add(new DesignEintrag
            {
                Art = "komplett", Name = k.Name, Beschreibung = k.Beschreibung, Gruppe = k.Gruppe, Werte = w, Regel = k.Regel
            });
            if (w.Rahmen is { } rn && rahmenListe.All(r => r.Name != rn) && Rahmenfarben.Alle.FirstOrDefault(r => r.Name == rn) is { } dazu)
                rahmenListe.Add(dazu);
        }
        foreach (var r in rahmenListe)
        {
            var neu = r with
            {
                ZweitLogo = BildMitnehmen(p, r.ZweitLogo),
                Banner = BildMitnehmen(p, r.Banner),
                Maskottchen = BildMitnehmen(p, r.Maskottchen == null ? null : Eckbild.Eingebaut + r.Maskottchen) is { } m
                              ? m[Eckbild.Eingebaut.Length..] : null
            };
            p.Designs.Add(new DesignEintrag { Art = "rahmen", Name = r.Name, Gruppe = r.Gruppe, Rahmen = neu });
        }
        return p;
    }

    /// <summary>Bild ins Paket legen und den Verweis liefern, der im Paket gilt.</summary>
    private static string? BildMitnehmen(DesignPaket p, string? wert)
    {
        if (string.IsNullOrEmpty(wert)) return wert;
        string datei;
        byte[]? inhalt;
        if (wert.StartsWith(Eckbild.Eingebaut))
        {
            datei = wert[Eckbild.Eingebaut.Length..];
            inhalt = BildInhalt(datei);
        }
        else if (File.Exists(wert))
        {
            datei = Path.GetFileName(wert);
            inhalt = File.ReadAllBytes(wert);
        }
        else return wert;   // z. B. Logo im Bilderordner der Datenbank: Verweis bleibt
        if (inhalt == null) return wert;
        p.Bilder[datei] = Convert.ToBase64String(inhalt);
        return Eckbild.Eingebaut + datei;
    }

    // ---- WPF-Werte als kurzer Text ("1,2,3,4") ---------------------------

    private static double[] Zahlen(string text) =>
        text.Split(',', StringSplitOptions.TrimEntries).Select(t => double.Parse(t, System.Globalization.CultureInfo.InvariantCulture)).ToArray();

    private static string Text(params double[] z) =>
        string.Join(",", z.Select(x => x.ToString(System.Globalization.CultureInfo.InvariantCulture)));

    private sealed class DickeAlsText : JsonConverter<Thickness>
    {
        public override Thickness Read(ref Utf8JsonReader r, Type t, JsonSerializerOptions o)
        {
            var z = Zahlen(r.GetString() ?? "0");
            return z.Length == 4 ? new Thickness(z[0], z[1], z[2], z[3]) : new Thickness(z[0]);
        }
        public override void Write(Utf8JsonWriter w, Thickness v, JsonSerializerOptions o) =>
            w.WriteStringValue(Text(v.Left, v.Top, v.Right, v.Bottom));
    }

    private sealed class EckenAlsText : JsonConverter<CornerRadius>
    {
        public override CornerRadius Read(ref Utf8JsonReader r, Type t, JsonSerializerOptions o)
        {
            var z = Zahlen(r.GetString() ?? "0");
            return z.Length == 4 ? new CornerRadius(z[0], z[1], z[2], z[3]) : new CornerRadius(z[0]);
        }
        public override void Write(Utf8JsonWriter w, CornerRadius v, JsonSerializerOptions o) =>
            w.WriteStringValue(Text(v.TopLeft, v.TopRight, v.BottomRight, v.BottomLeft));
    }
}
