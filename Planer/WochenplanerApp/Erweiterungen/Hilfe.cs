// =====================================================================
//  Hilfe.cs – Inhalt des Hilfe-Fensters (F1)
//
//  Was steht im Hilfe-Fenster? Oben, was in der markierten Spalte geht
//  (Doppelklick, Rechtsklick, Tasten), darunter alle Tasten. Plugins
//  können eigene Zeilen dazugeben (z. B. was ihr Doppelklick in einer
//  Spalte macht) und einen Knopf fürs Handbuch.
//
//  VBA-Vergleich: wie eine Tabelle "Hilfe" in der Mappe, die ein
//  UserForm beim Öffnen nach der aktiven Spalte filtert.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>Eine Zeile der Hilfe: wo (Spalte oder Bereich), welche Bedienung, was passiert.</summary>
public sealed record HilfeZeile(string Wo, string Bedienung, string Wirkung, string? Plugin = null);

public static class Hilfe
{
    /// <summary>Was in jeder Spalte des Plans geht (Feldname wie in PlanSpalte.Feld).</summary>
    private static readonly HilfeZeile[] SpaltenEingebaut =
    {
        new("*", "F2, Lostippen", "Zelle bearbeiten; Enter speichert, Esc verwirft, Alt + Enter = neue Zeile in der Zelle"),
        new("*", "Strg + Enter", "wie ein Doppelklick auf die markierte Zelle"),
        new("*", "Entf", "Zelle leeren"),
        new("*", "Rechtsklick, Kontextmenü-Taste oder Umschalt + F10", "Menü zur Zelle"),
        new("*", "Strg + Z / Strg + Y", "rückgängig / wiederholen"),
        new("Bereitschaft", "Doppelklick", "Dienst an diesem Tag an- oder ausschalten"),
        new("Name", "Doppelklick", "weitere Zeile für diese Person (auf einer Infozeile: weitere Infozeile)"),
        new("Name", "Ziehen", "Eintrag in eine andere Zeile, an einen anderen Tag oder in ein anderes Fenster ziehen; mit Umschalt oder Strg = kopieren"),
        new("IdNummer", "Doppelklick", "Skill Tree der Person (Führerschein, Fahrzeuge, Qualifikationen)"),
        new("Org", "Lostippen oder Klick", "Auswahlliste der Org-Werte"),
        new("Org", "Doppelklick auf „U-beantragt“", "Urlaubsantrag genehmigen oder ablehnen (Steuerer), eigenen Antrag ändern"),
        new("Gruppe", "Lostippen oder Klick", "Auswahlliste der Gruppen"),
        new("Fahrzeug", "Lostippen oder Klick", "Auswahlliste der Fahrzeuge"),
        new("Fahrzeug", "Rechtsklick", "Anhänger oder Gerät dazu"),
        new("Taetigkeit", "Nummer tippen + Enter", "Auftrag nachschlagen und die Zeile ausfüllen"),
        new("Taetigkeit", "Doppelklick auf eine Nummer", "Auftrag nachschlagen"),
        new("Ort", "Klick auf den blauen Text", "Link öffnen"),
        new("Ort", "Strg + K", "Link bearbeiten; Doppelklick auf ein leeres Feld ebenso"),
        new("Hinweis", "Strg + Umschalt + F / K / U", "fett, kursiv, unterstrichen"),
        new("Zeit", "Doppelklick", "Zeit-Balken: Ränder ziehen, Enter übernimmt, Esc bricht ab"),
        new("Auftrag", "Nummer tippen + Enter", "Auftrag nachschlagen und die Zeile ausfüllen"),
        new("Auftrag", "Klick auf den blauen Text", "Link öffnen; Strg + K = Link bearbeiten"),
        new("Produkt", "Doppelklick", "Auftragsordner öffnen"),
        new("EingetragenVon", "Doppelklick", "dein Name und die Uhrzeit; Entf macht die Zelle leer"),
        new("Erledigt", "Rechtsklick oder Klick", "Stufen der Rückmeldung wählen, Grund eingeben"),
        new("Gruende", "Lostippen", "Grund als Text"),
    };

    /// <summary>Alle Tasten, nach Bereich.</summary>
    private static readonly HilfeZeile[] TastenEingebaut =
    {
        new("Hilfe", "F1", "dieses Fenster"),
        new("Plan", "Strg + Bild auf / ab, Alt + Pfeil links / rechts", "Woche zurück / vor"),
        new("Plan", "Pfeil links / rechts (ohne markierte Zelle)", "Woche zurück / vor"),
        new("Plan", "Strg + H oder Strg + Pos1", "heute"),
        new("Plan", "F5", "neu laden"),
        new("Plan", "Pfeiltasten, Tab", "von Zelle zu Zelle"),
        new("Plan", "F2", "Zelle bearbeiten"),
        new("Plan", "Strg + Enter", "wie Doppelklick auf die markierte Zelle"),
        new("Plan", "Esc", "Markierung aufheben, Ziehen abbrechen"),
        new("Plan", "Strg + C / X / V", "kopieren, ausschneiden, einfügen"),
        new("Plan", "Strg + Z / Y", "rückgängig / wiederholen (auch Maus-Seitentasten)"),
        new("Plan", "Strg + K", "Link bearbeiten"),
        new("Plan", "Strg + S", "Serientermin"),
        new("Plan", "Strg + Umschalt + F / K / U", "fett, kursiv, unterstrichen"),
        new("Plan", "Strg + Umschalt + . / ,", "Schrift größer / kleiner"),
        new("Plan", "Strg + F, F3, Umschalt + F3", "suchen, weiter, zurück"),
        new("Plan", "Strg + Mausrad, Strg + Plus / Minus", "Zoom; Strg + 0 = 100 %"),
        new("Plan", "Umschalt + Mausrad, Mausrad kippen", "seitlich rollen"),
        new("Plan", "Strg + N", "neues Fenster"),
        new("Plan", "Strg + Q", "nächstes Design"),
        new("Rechtsklick-Menü", "Pfeiltasten", "Größe und Kontrast: Pfeil links / rechts wählt, Enter schaltet"),
        new("My-Planer", "Pfeiltasten", "Monat / 3 Wochen: Tag wählen, im Tag mit Pfeil hoch / runter den Termin; Enter öffnet"),
        new("My-Planer", "Enter oder Doppelklick", "neuer Termin bzw. gewählten Termin öffnen"),
        new("My-Planer", "Strg + Mausrad, Strg + Pfeil links / rechts", "Zoom, strecken; Strg + 0 = ab Werk"),
        new("Terminfenster", "Strg + Enter oder Strg + S", "speichern"),
        new("Terminfenster", "Esc", "schließen; wurde etwas eingegeben, kommt die Frage Speichern / Verwerfen / Abbrechen"),
        new("Fenster und Listen", "Strg + Mausrad", "Größe ändern; Strg + Mausrad-Klick = normal"),
    };

    private static readonly List<HilfeZeile> _plugin = new();

    /// <summary>Knopf fürs Handbuch (nur wenn ein Plugin eines anmeldet).</summary>
    public static (string Text, Action Oeffnen)? Handbuch { get; private set; }

    /// <summary>Plugin gibt eine Zeile dazu. wo = Feldname der Spalte (z. B. "Erledigt") oder ein Bereich (z. B. "Auftragspool").</summary>
    public static void ZeileHinzufuegen(string plugin, string wo, string bedienung, string wirkung)
    {
        lock (_plugin)
        {
            _plugin.RemoveAll(z => z.Wo == wo && z.Bedienung == bedienung);
            _plugin.Add(new HilfeZeile(wo, bedienung, wirkung, plugin));
        }
    }

    public static void HandbuchSetzen(string text, Action oeffnen) => Handbuch = (text, oeffnen);

    /// <summary>Zeilen zur Spalte (Feldname): erst die eigenen der Spalte, dann die der Plugins, zuletzt die für alle Spalten.</summary>
    public static IReadOnlyList<HilfeZeile> ZurSpalte(string? feld)
    {
        var liste = new List<HilfeZeile>();
        if (!string.IsNullOrEmpty(feld))
        {
            liste.AddRange(SpaltenEingebaut.Where(z => z.Wo == feld));
            lock (_plugin) liste.AddRange(_plugin.Where(z => z.Wo == feld));
        }
        liste.AddRange(SpaltenEingebaut.Where(z => z.Wo == "*"));
        return liste;
    }

    /// <summary>Alle Tasten: eingebaute, Zeilen der Plugins für Bereiche, Tastenkürzel der Plugins.</summary>
    public static IReadOnlyList<HilfeZeile> AlleTasten(Func<string, string> spaltenName)
    {
        var liste = new List<HilfeZeile>(TastenEingebaut);
        foreach (var z in SpaltenEingebaut.Where(z => z.Wo != "*"))
            liste.Add(z with { Wo = "Spalte " + spaltenName(z.Wo) });
        lock (_plugin)
            foreach (var z in _plugin)
                liste.Add(z with { Wo = SpaltenEingebaut.Any(s => s.Wo == z.Wo) ? "Spalte " + spaltenName(z.Wo) : z.Wo });
        foreach (var k in Tastenkuerzel.Alle)
            liste.Add(new HilfeZeile("Plugin " + k.Plugin, k.Kuerzel.ToString(), k.Beschreibung, k.Plugin));
        return liste;
    }

    /// <summary>Passt die Zeile zur Suche? Alle Wörter müssen irgendwo vorkommen (Groß/klein egal).</summary>
    public static bool Passt(HilfeZeile z, string? suche)
    {
        if (string.IsNullOrWhiteSpace(suche)) return true;
        string alles = $"{z.Wo} {z.Bedienung} {z.Wirkung}";
        return suche.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                    .All(w => alles.Contains(w, StringComparison.CurrentCultureIgnoreCase));
    }

    /// <summary>Für Tests: Plugin-Zeilen und Handbuch vergessen.</summary>
    public static void Leeren()
    {
        lock (_plugin) _plugin.Clear();
        Handbuch = null;
    }
}
