// =====================================================================
//  EigeneErweiterungen.cs – Plugins und Designs nur für mich
// =====================================================================
//  Steht ganz unten im Designs-Fenster (Zahnrad › Designs …), Karte
//  "Nur für mich: eigene Plugins und Designs". Jeder darf das, ohne Recht:
//  Die Dateien liegen nur auf diesem Rechner im persönlichen Ordner
//    %LOCALAPPDATA%\Wochenplaner\Eigene\Plugins   (*.dll)
//    %LOCALAPPDATA%\Wochenplaner\Eigene\Designs   (*.plandesign, *.planpaket)
//  und wirken nur für die Person, die hier angemeldet ist.
//  Für alle einspielen geht weiter nur in Grunddaten › Erweiterungen
//  (Recht 'erweiterungen', Rolle Administrator).
//  Eigene Designs gelten sofort (die Liste der Komplett-Designs darüber
//  wird neu aufgebaut), eigene Plugins ab dem nächsten Start.
//  VBA-Vergleich: wie persönliche Add-Ins (.xlam) im eigenen
//  AddIns-Ordner statt im gemeinsamen Netzwerkordner.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

/// <summary>
/// Ein Bereich (kein eigenes Fenster), der in eine Karte des Designs-Fensters gesteckt wird.
/// VBA-Vergleich: ein Rahmen (Frame) mit Knöpfen auf einer UserForm statt einer eigenen UserForm.
/// </summary>
public class EigeneErweiterungen : StackPanel
{
    private readonly StackPanel _inhalt;
    private readonly Action _designsGeaendert;
    private const string Titel = "Eigene Plugins und Designs";

    /// <param name="designsGeaendert">Wird nach Hinzufügen/Entfernen eines Designs aufgerufen,
    /// damit das Designs-Fenster seine Liste neu zeigt.</param>
    public EigeneErweiterungen(Action designsGeaendert)
    {
        _inhalt = this;
        _designsGeaendert = designsGeaendert;
        Bauen();
    }

    /// <summary>Fenster, in dem der Bereich steckt (für Meldungen und Dateidialoge).</summary>
    private Window? Besitzer => Window.GetWindow(this);

    private bool? Oeffnen(Microsoft.Win32.OpenFileDialog dialog) =>
        Besitzer is { } b ? dialog.ShowDialog(b) : dialog.ShowDialog();

    // ---- Aufbau ----------------------------------------------------------

    private void Bauen()
    {
        _inhalt.Children.Clear();
        Text("Gilt nur für dich auf diesem Rechner. Andere sehen davon nichts. " +
             "Für alle einspielen geht in Grunddaten › Erweiterungen (nur Administratoren).", leise: true);

        // ---- Plugins ----
        Ueberschrift("Plugins");
        Text("Ein Plugin ist Programmcode. Nur Dateien nehmen, deren Herkunft du kennst. Wirkt ab dem nächsten Start.", leise: true);
        var plugins = PluginLader.EigeneDateien();
        if (plugins.Count == 0) Text("Keine eigenen Plugins.", leise: true);
        foreach (var datei in plugins)
        {
            var geladen = PluginLader.Alle.FirstOrDefault(e => e.Eigen && string.Equals(e.Datei, datei, StringComparison.OrdinalIgnoreCase));
            bool verdeckt = geladen == null && PluginLader.Alle.Any(e => e.AusDatenbank && e.Dateiname.Equals(Path.GetFileName(datei), StringComparison.OrdinalIgnoreCase));
            string zustand = geladen?.Zustand ?? (verdeckt ? "gilt nicht: dasselbe Plugin ist schon für alle eingespielt" : "wird beim nächsten Start geladen");
            Zeile($"{geladen?.Name ?? Path.GetFileNameWithoutExtension(datei)}  –  {zustand}", () => Entfernen(datei, plugin: true));
        }
        Knoepfe(("Plugin hinzufügen …", PluginHinzufuegen), ("Ordner öffnen", () => OrdnerOeffnen(PluginLader.EigenerOrdner)));

        // ---- Designs ----
        Ueberschrift("Designs");
        Text("Design (.plandesign) oder Paket mit mehreren Designs (.planpaket). Gilt sofort: danach unter Zahnrad › Designs auswählen. " +
             "Gleicher Name wie ein vorhandenes Design: deins gilt.", leise: true);
        var designs = DesignPakete.EigeneDateien();
        if (designs.Count == 0) Text("Keine eigenen Designs.", leise: true);
        foreach (var datei in designs)
        {
            string beschreibung;
            try
            {
                var p = DesignPakete.Lesen(File.ReadAllBytes(datei));
                beschreibung = p.Name + "  –  " + string.Join(", ", p.Designs.Select(d => d.Name));
            }
            catch (Exception f) { beschreibung = Path.GetFileName(datei) + "  –  nicht lesbar: " + Fehlerprotokoll.VerstaendlichKurz(f); }
            Zeile(beschreibung, () => Entfernen(datei, plugin: false));
        }
        Knoepfe(("Design oder Paket hinzufügen …", DesignHinzufuegen), ("Ordner öffnen", () => OrdnerOeffnen(DesignPakete.EigenerOrdner)));

        // ---- Anleitung für eine KI (Copilot ...) ----
        Text("Ein eigenes Design kann eine KI (z. B. Copilot) für dich erstellen.", leise: true);
        Knoepfe(("Eigenes Design mit KI …", KiFensterOeffnen));
    }

    // ---- Anleitung für eine KI ---------------------------------------------

    /// <summary>Fenster mit Anleitung, Tipps und Feld für den eigenen Wunsch (KiDesignFenster.cs).</summary>
    private void KiFensterOeffnen()
    {
        try { new KiDesignFenster { Owner = Besitzer }.Show(); }
        catch (Exception f) { Fehler(f); }
    }

    // ---- Aktionen --------------------------------------------------------

    private void PluginHinzufuegen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Eigenes Plugin", Filter = "Plugin (*.dll)|*.dll" };
        if (Oeffnen(dialog) != true) return;
        try
        {
            var angaben = PluginLader.Pruefen(File.ReadAllBytes(dialog.FileName));
            if (angaben is not { } a)
            {
                Meldung.Show(Besitzer, "In dieser Datei steckt kein Plugin für den Planer.", Titel, MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            if (Meldung.Show(Besitzer, $"{a.Name}, Version {a.Version}\nHerausgeber: {a.Herausgeber}\n{a.Beschreibung}\n\n" +
                                   "Ein Plugin ist Programmcode und läuft mit deinen Rechten. Nur nehmen, wenn du weißt, woher es kommt.\n\n" +
                                   "Für dich hinzufügen?", Titel, MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Hinzufügen", "Abbrechen" }) != MessageBoxResult.Yes)
                return;
            Kopieren(dialog.FileName, PluginLader.EigenerOrdner);
            Meldung.Show(Besitzer, $"„{a.Name}“ wird beim nächsten Start geladen (nur bei dir).", Titel, MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f) { Fehler(f); }
        Bauen();
    }

    private void DesignHinzufuegen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Eigenes Design", Filter = DesignPakete.DateiFilter };
        if (Oeffnen(dialog) != true) return;
        try
        {
            var p = DesignPakete.Lesen(File.ReadAllBytes(dialog.FileName));   // prüft, ob die Datei passt
            Kopieren(dialog.FileName, DesignPakete.EigenerOrdner);
            DesignPakete.NeuLaden();
            Meldung.Show(Besitzer, $"„{p.Name}“ ist da ({p.Designs.Count} Design(s)). Auswählen oben bei den Komplett-Designs.",
                         Titel, MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f) { Fehler(f); }
        _designsGeaendert();
    }

    private void Entfernen(string datei, bool plugin)
    {
        if (Meldung.Show(Besitzer, $"„{Path.GetFileName(datei)}“ entfernen?" + (plugin ? "\n\nDas Plugin läuft noch bis zum nächsten Start." : ""),
                         Titel, MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Entfernen", "Abbrechen" }) != MessageBoxResult.Yes)
            return;
        try
        {
            File.Delete(datei);
            if (!plugin) DesignPakete.NeuLaden();
        }
        catch (Exception f) { Fehler(f); }
        if (plugin) Bauen(); else _designsGeaendert();
    }

    /// <summary>Datei in den eigenen Ordner kopieren; gibt es sie schon, nachfragen.</summary>
    private void Kopieren(string quelle, string ordner)
    {
        Directory.CreateDirectory(ordner);
        string ziel = Path.Combine(ordner, Path.GetFileName(quelle));
        if (File.Exists(ziel) && Meldung.Show(Besitzer, $"„{Path.GetFileName(ziel)}“ gibt es schon. Ersetzen?", Titel,
                                              MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Ersetzen", "Abbrechen" }) != MessageBoxResult.Yes)
            return;
        File.Copy(quelle, ziel, overwrite: true);
    }

    private void OrdnerOeffnen(string ordner)
    {
        try
        {
            Directory.CreateDirectory(ordner);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{ordner}\"") { UseShellExecute = true });
        }
        catch (Exception f) { Fehler(f); }
    }

    private void Fehler(Exception f)
    {
        Fehlerprotokoll.Schreiben(f);
        Meldung.Show(Besitzer, Fehlerprotokoll.Verstaendlich(f), Titel, MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    // ---- Bausteine -------------------------------------------------------

    // Farben per Ressource (wie im Designs-Fenster), damit die Vorschau mitwechselt
    private static TextBlock Schrift(TextBlock t, bool leise = false)
    {
        t.SetResourceReference(TextBlock.ForegroundProperty, "LeisteSchrift");
        if (leise) t.Opacity = 0.75;
        return t;
    }

    private void Ueberschrift(string text) => _inhalt.Children.Add(Schrift(new TextBlock
    {
        Text = text, FontSize = 13, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 10, 0, 4)
    }));

    private void Text(string text, bool leise = false) => _inhalt.Children.Add(Schrift(new TextBlock
    {
        Text = text, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 6)
    }, leise));

    private void Zeile(string text, Action entfernen)
    {
        var zeile = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
        var knopf = Knopf("Entfernen", entfernen);
        DockPanel.SetDock(knopf, Dock.Right);
        zeile.Children.Add(knopf);
        zeile.Children.Add(Schrift(new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center }));
        _inhalt.Children.Add(zeile);
    }

    private void Knoepfe(params (string Text, Action Aktion)[] knoepfe)
    {
        var reihe = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        foreach (var (text, aktion) in knoepfe) reihe.Children.Add(Knopf(text, aktion));
        _inhalt.Children.Add(reihe);
    }

    private Button Knopf(string text, Action aktion)
    {
        var k = new Button { Content = text, Margin = new Thickness(0, 0, 6, 4) };
        k.SetResourceReference(StyleProperty, "DunklerKnopf");
        global::Wochenplaner.Oberflaeche.Knoepfe.Normal(k);
        k.Click += (_, _) => aktion();
        return k;
    }
}
