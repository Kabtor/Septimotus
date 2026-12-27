// =====================================================================
//  Erweiterungen/Tastenkuerzel.cs – Plugins melden eigene Tasten an (1.475)
// =====================================================================
//  Ab Schnittstelle 6 kann ein Plugin beim Start sagen: "Bei Strg + Ü
//  bitte diese Aktion ausführen". Das Hauptfenster fragt bei jedem
//  Tastendruck zuerst seine eigenen Kürzel ab (Strg + F, Strg + Z ...)
//  und erst danach diese Liste.
//  Regeln:
//    * Die Tasten stehen als Text da, z. B. "Strg+Ü", "Strg+Umschalt+F7",
//      "Alt+K" (englisch geht auch: "Ctrl+Shift+F7"). So braucht diese
//      Datei kein WPF und läuft auch in den Tests.
//    * Ist das Kürzel schon im Planer belegt, gewinnt der Planer: das
//      Kürzel des Plugins wird nicht angenommen, und es kommt ein Eintrag
//      ins Fehlerprotokoll (fehler.log). Dasselbe, wenn ein anderes Plugin
//      es schon angemeldet hat (wer zuerst kommt, gewinnt).
//    * recht (z. B. "erweiterungen"): nur wer dieses Recht hat, löst die
//      Aktion aus. Alle anderen merken nichts (die Taste tut nichts).
//  VBA-Vergleich: Application.OnKey "^ü", "MeinMakro" – nur dass der
//  Planer vorher prüft, ob die Taste schon vergeben ist.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Erweiterungen;

/// <summary>Umschalttasten eines Kürzels (mehrere zusammen möglich).</summary>
[Flags]
public enum Umschalttasten
{
    Keine = 0,
    Strg = 1,
    Umschalt = 2,
    Alt = 4
}

/// <summary>Ein Kürzel: Umschalttasten + eine Taste ("Ü", "F7", "A", "1", "BILD AUF" ...), Taste immer in Großbuchstaben.</summary>
public sealed record TastenKuerzel(Umschalttasten Mit, string Taste)
{
    /// <summary>So steht es in Menüs und im Fehlerprotokoll, z. B. "Strg+Umschalt+F7".</summary>
    public override string ToString()
    {
        var teile = new List<string>();
        if (Mit.HasFlag(Umschalttasten.Strg)) teile.Add("Strg");
        if (Mit.HasFlag(Umschalttasten.Umschalt)) teile.Add("Umschalt");
        if (Mit.HasFlag(Umschalttasten.Alt)) teile.Add("Alt");
        teile.Add(Taste.Length == 1 ? Taste : char.ToUpperInvariant(Taste[0]) + Taste[1..].ToLowerInvariant());
        return string.Join("+", teile);
    }
}

/// <summary>Ein angemeldetes Kürzel eines Plugins.</summary>
public sealed record PluginKuerzel(TastenKuerzel Kuerzel, string Beschreibung, Action Aktion, string? Recht, string Plugin);

public static class Tastenkuerzel
{
    /// <summary>Andere Schreibweisen für dieselbe Taste (alles in Großbuchstaben).</summary>
    private static readonly Dictionary<string, string> TastenNamen = new(StringComparer.OrdinalIgnoreCase)
    {
        ["PLUS"] = "+", ["MINUS"] = "-", ["ENTER"] = "ENTER", ["EINGABE"] = "ENTER", ["RETURN"] = "ENTER",
        ["ESC"] = "ESC", ["ESCAPE"] = "ESC", ["ENTF"] = "ENTF", ["DEL"] = "ENTF", ["DELETE"] = "ENTF",
        ["EINFG"] = "EINFG", ["INSERT"] = "EINFG", ["INS"] = "EINFG", ["POS1"] = "POS1", ["HOME"] = "POS1",
        ["ENDE"] = "ENDE", ["END"] = "ENDE", ["BILDAUF"] = "BILD AUF", ["PAGEUP"] = "BILD AUF", ["PGUP"] = "BILD AUF",
        ["BILDAB"] = "BILD AB", ["PAGEDOWN"] = "BILD AB", ["PGDN"] = "BILD AB", ["TAB"] = "TAB",
        ["LEER"] = "LEER", ["LEERTASTE"] = "LEER", ["SPACE"] = "LEER",
        ["LINKS"] = "LINKS", ["PFEILLINKS"] = "LINKS", ["LEFT"] = "LINKS", ["RECHTS"] = "RECHTS", ["PFEILRECHTS"] = "RECHTS",
        ["RIGHT"] = "RECHTS", ["HOCH"] = "HOCH", ["PFEILHOCH"] = "HOCH", ["UP"] = "HOCH", ["RUNTER"] = "RUNTER",
        ["PFEILRUNTER"] = "RUNTER", ["DOWN"] = "RUNTER",
    };

    /// <summary>
    /// "Strg+Umschalt+Ü" -> Kürzel. null = nicht lesbar (unbekannte Taste, keine Taste).
    /// Umschalttasten: Strg/Ctrl/Control, Umschalt/Shift/Umsch, Alt. Trennzeichen "+".
    /// Die Taste "+" selbst schreibt man "Plus".
    /// </summary>
    public static TastenKuerzel? Lesen(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        var mit = Umschalttasten.Keine;
        string? taste = null;
        foreach (var roh in text.Split('+', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            string t = roh.ToUpperInvariant();
            switch (t)
            {
                case "STRG": case "CTRL": case "CONTROL": mit |= Umschalttasten.Strg; continue;
                case "UMSCHALT": case "UMSCH": case "SHIFT": mit |= Umschalttasten.Umschalt; continue;
                case "ALT": mit |= Umschalttasten.Alt; continue;
            }
            if (taste != null) return null;   // zwei Tasten ohne Umschalttaste: geht nicht
            string ohneLeer = t.Replace(" ", "");
            if (TastenNamen.TryGetValue(ohneLeer, out var name)) taste = name;
            else if (t.Length == 1) taste = t;
            else if (ohneLeer.Length is 2 or 3 && ohneLeer[0] == 'F' && int.TryParse(ohneLeer[1..], out int f) && f is >= 1 and <= 24) taste = ohneLeer;
            else return null;
        }
        return taste == null ? null : new TastenKuerzel(mit, taste);
    }

    /// <summary>
    /// Kürzel, die der Planer selbst benutzt (ANLEITUNG, Abschnitt Tastenkürzel). Ein Plugin bekommt keines davon.
    /// Bei Änderungen an den Tasten im Hauptfenster hier mitpflegen.
    /// </summary>
    public static readonly IReadOnlyList<string> Eingebaut = new[]
    {
        "F1", "Strg+Bild auf", "Strg+Bild ab", "Alt+Links", "Alt+Rechts", "Strg+H", "Strg+Pos1", "F5", "F2", "F3", "Umschalt+F3",
        "Enter", "Alt+Enter", "Strg+Enter", "Esc", "Entf", "Tab", "Umschalt+Tab",
        "Strg+Z", "Strg+Y", "Strg+C", "Strg+V", "Strg+X", "Strg+A", "Strg+K", "Strg+S", "Strg+F",
        "Strg+Umschalt+F", "Strg+Umschalt+K", "Strg+Umschalt+U", "Strg+Umschalt+.", "Strg+Umschalt+,",
        "Strg+Plus", "Strg+Minus", "Strg+0", "Strg+N", "Strg+Q", "Strg+Links", "Strg+Rechts",
        "Links", "Rechts", "Hoch", "Runter", "Bild auf", "Bild ab", "Pos1", "Ende",
    };

    private static readonly Lazy<HashSet<TastenKuerzel>> EingebautMenge =
        new(() => Eingebaut.Select(Lesen).OfType<TastenKuerzel>().ToHashSet());

    /// <summary>Gehört das Kürzel dem Planer selbst?</summary>
    public static bool IstEingebaut(TastenKuerzel k) => EingebautMenge.Value.Contains(k);

    private static readonly List<PluginKuerzel> _alle = new();

    /// <summary>Alle angenommenen Kürzel der Plugins (für Anzeige und Tests).</summary>
    public static IReadOnlyList<PluginKuerzel> Alle
    {
        get { lock (_alle) return _alle.ToList(); }
    }

    /// <summary>
    /// Kürzel eines Plugins anmelden. Rückgabe: null = angenommen, sonst der Grund, warum nicht
    /// (steht dann auch im Fehlerprotokoll). Ein Plugin-Fehler hier hält den Planer nie auf.
    /// </summary>
    public static string? Hinzufuegen(string plugin, string tasten, string beschreibung, Action aktion, string? recht)
    {
        string? grund = null;
        var k = Lesen(tasten);
        if (k == null) grund = $"Tastenkürzel „{tasten}“ ist nicht lesbar (Beispiel: \"Strg+Umschalt+F7\").";
        else if (k.Mit == Umschalttasten.Keine && !(k.Taste.Length >= 2 && k.Taste[0] == 'F' && char.IsDigit(k.Taste[1])))
            grund = $"Tastenkürzel „{k}“: eine Taste allein geht nur bei F1 bis F24 (sonst fehlt sie beim Tippen).";
        else if (IstEingebaut(k)) grund = $"Tastenkürzel „{k}“ gehört schon dem Planer; das Kürzel des Plugins gilt nicht.";
        else
            lock (_alle)
            {
                if (_alle.FirstOrDefault(x => x.Kuerzel == k) is { } schon)
                    grund = $"Tastenkürzel „{k}“ hat schon das Plugin „{schon.Plugin}“ angemeldet; das zweite gilt nicht.";
                else
                    _alle.Add(new PluginKuerzel(k, beschreibung, aktion, string.IsNullOrWhiteSpace(recht) ? null : recht.Trim(), plugin));
            }
        if (grund != null)
            Fehlerprotokoll.Schreiben("Plugin " + plugin, new InvalidOperationException(grund));
        return grund;
    }

    /// <summary>Kürzel eines Plugins zu diesen Tasten (null = keines).</summary>
    public static PluginKuerzel? Suchen(Umschalttasten mit, string taste)
    {
        var k = new TastenKuerzel(mit, taste.ToUpperInvariant());
        lock (_alle) return _alle.FirstOrDefault(x => x.Kuerzel == k);
    }

    /// <summary>Alle angemeldeten Kürzel vergessen (vor dem Neuladen der Plugins und in Tests).</summary>
    public static void Leeren()
    {
        lock (_alle) _alle.Clear();
    }
}
