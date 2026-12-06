// =====================================================================
//  StammdatenFenster.Erweiterungen.cs – Reiter "Erweiterungen"
// =====================================================================
//  1.256 (Etappe 1): Plugins aus dem Ordner "Plugins" (nur dieser Rechner).
//  1.257 (Etappe 2): Plugins für alle aus der Datenbank: einspielen,
//  freigeben/sperren, entfernen, als Datei speichern (Recht 'erweiterungen').
//  Der Ordner bleibt zum Testen. Änderungen wirken beim nächsten Start,
//  weil Plugins nur beim Start geladen werden.
//  Etappe 2b: darunter Designs, Rahmen und Knöpfe als Dateien und Pakete
//  (StammdatenFenster.Designpakete.cs).
//  VBA-Vergleich: das Fenster "Add-Ins verwalten" in Excel.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private FrameworkElement ErweiterungenBauen()
    {
        var (rechts, knoepfe, inhalt) = RechteSeite();
        rechts.Margin = new Thickness(0, 10, 0, 0);
        bool darf = false;
        bool sqlGesperrt = false;
        try
        {
            darf = BenutzerId is int b && !_db.NurLesen && _db.HatErweiterungen && _db.HatRecht(b, "erweiterungen");
            // Sicherheit P4: Mit dem eingeschränkten SQL-Benutzer sperrt der Server die Tabelle erweiterung
            if (darf && !_db.DarfErweiterungenSchreiben()) { darf = false; sqlGesperrt = true; }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }

        var einspielen = Knopf("Plugin einspielen …", () => { if (PluginEinspielen()) ErweiterungenNeuBauen(); },
            "Eine Plugin-Datei (.dll) in die Datenbank laden und für alle freigeben. Wirkt beim nächsten Start.");
        einspielen.IsEnabled = darf;
        if (!darf) { einspielen.ToolTip = "Nur mit dem Recht „Erweiterungen verwalten“ (Rollen und Rechte)"; ToolTipService.SetShowOnDisabled(einspielen, true); }
        knoepfe.Children.Add(einspielen);

        // ---- Plugins für alle (Datenbank) --------------------------------
        inhalt.Children.Add(Ueberschrift("Plugins für alle"));
        inhalt.Children.Add(Hinweis("Plugins erweitern den Planer um eigene Regeln, Fenster oder Auswertungen. " +
                                    "Sie stehen in der Datenbank. Freigegebene Plugins lädt jeder Planer beim nächsten Start. " +
                                    "Einspielen, Freigeben und Entfernen nur mit dem Recht „Erweiterungen verwalten“.", 13));
        if (sqlGesperrt)
            inhalt.Children.Add(Hinweis("Mit dieser Datenbank-Anmeldung lassen sich keine Plugins oder Designs für alle einspielen. " +
                                        "Dafür den Planer mit dem Administrator-Zugang zur Datenbank starten.", 13));
        SignaturAbschnitt(inhalt, darf);
        var ausDb = Sicher(() => _db.LadeErweiterungen("plugin")) ?? new();
        var vertraut = Sicher(() => PluginSignatur.VertrauteSchluessel()) ?? new();
        if (!_db.HatErweiterungen)
            inhalt.Children.Add(Hinweis("Diese Datenbank kann noch keine Plugins speichern (ältere Datenbank oder Web-Testserver).", 13));
        else if (ausDb.Count == 0)
            inhalt.Children.Add(Hinweis("Es sind keine Plugins eingespielt.", 13));
        foreach (var e in ausDb)
            inhalt.Children.Add(PluginKasten(e, darf, vertraut));

        // ---- Designs für alle (Datenbank), StammdatenFenster.Designpakete.cs ----
        DesignAbschnitt(inhalt, darf);

        // ---- Nur dieser Rechner (Ordner, zum Testen) -----------------------
        inhalt.Children.Add(Ueberschrift("Nur auf diesem Rechner (zum Testen)"));
        inhalt.Children.Add(Hinweis("Plugins im Ordner „Plugins“ gelten nur hier. Gibt es ein Plugin mit demselben Dateinamen " +
                                    "in der Datenbank, gilt das aus der Datenbank. Wirkt nach dem nächsten Start.", 13));
        inhalt.Children.Add(Hinweis("Ordner: " + PluginLader.HauptOrdner));
        var ordnerKnoepfe = new WrapPanel();
        ordnerKnoepfe.Children.Add(Knopf("Plugin hinzufügen (nur hier) …", PluginHinzufuegen,
            "Eine Plugin-Datei (.dll) in den Ordner „Plugins“ dieses Rechners kopieren."));
        ordnerKnoepfe.Children.Add(Knopf("Plugin-Ordner öffnen", () =>
        {
            try
            {
                Directory.CreateDirectory(PluginLader.HauptOrdner);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{PluginLader.HauptOrdner}\"") { UseShellExecute = true });
            }
            catch (Exception f) { Fehler(f); }
        }));
        inhalt.Children.Add(ordnerKnoepfe);

        var lokal = PluginLader.Alle.Where(p => !p.AusDatenbank).ToList();
        if (lokal.Count == 0)
            inhalt.Children.Add(Hinweis("Hier sind keine Plugins.", 13));

        foreach (var p in lokal)
        {
            var kasten = new StackPanel { Margin = new Thickness(0, 4, 0, 8) };
            var haken = Haken($"{p.Name}" + (p.Plugin != null ? $"  (Version {p.Plugin.Version})" : ""), !p.Aus,
                              "Haken weg = beim nächsten Start nicht laden");
            haken.FontWeight = FontWeights.SemiBold;
            haken.Click += (_, _) => PluginSchalten(p, haken.IsChecked == true);
            kasten.Children.Add(haken);
            if (p.Plugin != null)
            {
                kasten.Children.Add(Hinweis(p.Plugin.Beschreibung, 13));
                kasten.Children.Add(Hinweis("Herausgeber: " + p.Plugin.Herausgeber));
            }
            kasten.Children.Add(Hinweis($"Datei: {p.Datei}"));
            var zustand = Hinweis("Zustand: " + p.Zustand);
            if (p.Fehler != null) zustand.Foreground = System.Windows.Media.Brushes.IndianRed;
            kasten.Children.Add(zustand);
            inhalt.Children.Add(kasten);
        }

        rechts.MaxWidth = 900;
        rechts.HorizontalAlignment = HorizontalAlignment.Left;
        return rechts;
    }

    /// <summary>Ein Plugin aus der Datenbank: Freigabe-Haken, Angaben, Zustand, Knöpfe.</summary>
    private FrameworkElement PluginKasten(Erweiterung e, bool darf, List<string> vertraut)
    {
        var kasten = new StackPanel { Margin = new Thickness(0, 4, 0, 10) };
        var haken = Haken($"{e.Name}" + (e.Version != null ? $"  (Version {e.Version})" : "") + "  – für alle freigegeben", e.Aktiv,
                          darf ? "Haken weg = bei niemandem mehr laden (ab dem nächsten Start)" : "Nur mit dem Recht „Erweiterungen verwalten“");
        haken.FontWeight = FontWeights.SemiBold;
        haken.IsEnabled = darf;
        haken.Click += (_, _) =>
        {
            bool an = haken.IsChecked == true;
            if (Sicher(() => _db.ErweiterungFreigeben(e.Id, an)))
            {
                Gespeichert();
                Meldung.Show(this, $"„{e.Name}“ ist {(an ? "für alle freigegeben" : "gesperrt")}. Das wirkt bei jedem beim nächsten Start des Planers.",
                             "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else haken.IsChecked = !an;
        };
        kasten.Children.Add(haken);
        if (e.Beschreibung != null) kasten.Children.Add(Hinweis(e.Beschreibung, 13));
        kasten.Children.Add(Hinweis($"Herausgeber: {e.Herausgeber ?? "–"}   ·   Datei: {e.DateiName}"));
        kasten.Children.Add(Hinweis($"Eingespielt von {e.EingespieltVon ?? "–"}" +
                                    (e.EingespieltAm is DateTime am ? $" am {am:dd.MM.yyyy HH:mm}" : "") +
                                    $"   ·   Prüfsumme: {e.Pruefsumme[..16]}…   ·   Unterschrift: {SignaturZustand(e, vertraut)}"));
        var geladen = PluginLader.Alle.FirstOrDefault(p => p.ErweiterungId == e.Id);
        string zustand = geladen != null ? geladen.Zustand : e.Aktiv ? "wird beim nächsten Start geladen" : "gesperrt";
        var z = Hinweis("Zustand hier: " + zustand);
        if (geladen?.Fehler != null) z.Foreground = System.Windows.Media.Brushes.IndianRed;
        kasten.Children.Add(z);

        var zeile = new WrapPanel();
        zeile.Children.Add(Knopf("Als Datei speichern …", () =>
        {
            var dialog = new Microsoft.Win32.SaveFileDialog { FileName = e.DateiName, Filter = "Plugin (*.dll)|*.dll" };
            if (dialog.ShowDialog(this) != true) return;
            Sicher(() => File.WriteAllBytes(dialog.FileName, _db.ErweiterungInhalt(e.Id) ?? Array.Empty<byte>()));
        }));
        if (darf)
            zeile.Children.Add(Knopf("Entfernen …", () =>
            {
                if (!FrageMit("Entfernen", $"„{e.Name}“ ganz aus der Datenbank entfernen?\n\nBei allen fehlt es dann ab dem nächsten Start. " +
                           "Nur sperren geht auch über den Haken.", "Erweiterungen")) return;
                if (Sicher(() => _db.ErweiterungEntfernen(e.Id))) { Gespeichert(); ErweiterungenNeuBauen(); }
            }));
        kasten.Children.Add(zeile);
        return kasten;
    }

    /// <summary>Den Reiter nach einer Änderung neu aufbauen.</summary>
    private void ErweiterungenNeuBauen()
    {
        if (_reiter?.SelectedItem is TabItem item && (item.Header as string) == "Erweiterungen")
            item.Content = ErweiterungenBauen();
    }

    /// <summary>
    /// 1.257: Plugin-Datei auswählen, prüfen, Angaben zeigen und in die Datenbank einspielen.
    /// true = eingespielt.
    /// </summary>
    private bool PluginEinspielen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Plugin einspielen", Filter = "Plugin (*.dll)|*.dll" };
        if (dialog.ShowDialog(this) != true) return false;
        byte[] inhalt;
        (string Name, string Version, string Herausgeber, string Beschreibung)? angaben;
        try
        {
            inhalt = File.ReadAllBytes(dialog.FileName);
            angaben = PluginLader.Pruefen(inhalt);
        }
        catch (Exception f)
        {
            Fehler(new InvalidOperationException("Diese Datei lässt sich nicht als Plugin laden:\n\n" + Fehlerprotokoll.Verstaendlich(f)));
            return false;
        }
        if (angaben is not { } a)
        {
            Fehler(new InvalidOperationException("In dieser Datei steckt kein Plugin für den Planer."));
            return false;
        }
        string datei = Path.GetFileName(dialog.FileName);
        bool ersetzt = _db.LadeErweiterungen("plugin").Any(x => x.DateiName.Equals(datei, StringComparison.OrdinalIgnoreCase));
        string summe = PlanerDatenbank.Pruefsumme(inhalt);
        if (!FrageMit("Hinzufügen", $"{a.Name}, Version {a.Version}\nHerausgeber: {a.Herausgeber}\n{a.Beschreibung}\n\n" +
                   $"Datei: {datei}\nPrüfsumme: {summe[..16]}…\n\n" +
                   (ersetzt ? "Ein Plugin mit diesem Dateinamen gibt es schon. Es wird durch diese Version ersetzt.\n\n" : "") +
                   "Ein Plugin ist Programmcode und läuft bei allen, die den Planer starten. " +
                   "Nur Plugins einspielen, deren Herkunft du kennst.\n\nEinspielen und für alle freigeben?", "Plugin einspielen"))
            return false;
        if (!Sicher(() => _db.ErweiterungEinspielen("plugin", a.Name, a.Version, a.Herausgeber, a.Beschreibung,
                                                    datei, inhalt, aktiv: true, BenutzerId))) return false;
        Gespeichert();
        // Sicherheit P2: ErweiterungEinspielen unterschreibt selbst, wenn hier ein Signierschlüssel liegt
        string ohneUnterschrift = PluginLader.SignaturPflicht && !PluginSignatur.HatEigenenSchluessel
            ? "\n\nAuf diesem Rechner liegt kein Signierschlüssel. Das Plugin ist darum nicht unterschrieben und läuft bei den anderen erst, " +
              "wenn es auf dem Rechner mit dem Schlüssel unterschrieben wird („Alle Plugins signieren“)."
            : "";
        Meldung.Show(this, $"„{a.Name}“ ist eingespielt und für alle freigegeben. Es wird beim nächsten Start des Planers geladen." + ohneUnterschrift,
                     "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>Plugin für diesen Rechner an- oder ausschalten (planer.einstellungen.json, "PluginsAus").</summary>
    private void PluginSchalten(PluginEintrag p, bool an)
    {
        Sicher(() =>
        {
            var e = Einstellungen.Laden();
            var aus = (e.PluginsAus ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                                          .ToList();
            aus.RemoveAll(n => n.Equals(p.Dateiname, StringComparison.OrdinalIgnoreCase));
            if (!an) aus.Add(p.Dateiname);
            e.WertSpeichern("PluginsAus", System.Text.Json.JsonSerializer.Serialize(string.Join(";", aus)));
        });
        Meldung.Show(this, $"„{p.Name}“ wird beim nächsten Start {(an ? "geladen" : "nicht mehr geladen")}.",
                     "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    /// <summary>Eine .dll auswählen und in den Plugin-Ordner kopieren.</summary>
    private void PluginHinzufuegen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Plugin auswählen",
            Filter = "Plugin (*.dll)|*.dll"
        };
        if (dialog.ShowDialog(this) != true) return;
        string ziel = Path.Combine(PluginLader.HauptOrdner, Path.GetFileName(dialog.FileName));
        if (File.Exists(ziel) && !FrageMit("Ersetzen", $"„{Path.GetFileName(ziel)}“ gibt es im Plugin-Ordner schon. Ersetzen?", "Erweiterungen"))
            return;
        try
        {
            Directory.CreateDirectory(PluginLader.HauptOrdner);
            File.Copy(dialog.FileName, ziel, overwrite: true);
        }
        catch (IOException)
        {
            // Ein geladenes Plugin ist von Windows gesperrt, solange der Planer läuft
            Fehler(new InvalidOperationException("Das Plugin ist gerade geladen und kann nicht ersetzt werden. " +
                                                 "Bitte den Planer schließen und die Datei von Hand in den Plugin-Ordner kopieren."));
            return;
        }
        catch (Exception f) { Fehler(f); return; }
        Meldung.Show(this, "Das Plugin ist kopiert. Es wird beim nächsten Start des Planers geladen.",
                     "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
    }
}
