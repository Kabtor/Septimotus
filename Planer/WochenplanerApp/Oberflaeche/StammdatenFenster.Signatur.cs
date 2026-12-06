// =====================================================================
//  StammdatenFenster.Signatur.cs – Plugins unterschreiben (Sicherheit P2)
// =====================================================================
//  Im Reiter "Erweiterungen", nur mit dem Recht 'erweiterungen':
//    * Signierschlüssel anlegen (einmal, beim Administrator)
//    * alle Plugins in der Datenbank unterschreiben
//    * Schlüssel sichern / auf einem neuen Rechner wieder einlesen
//  Wie es funktioniert, steht in Daten/PluginSignatur.cs.
//  VBA-Vergleich: Extras › Digitale Signatur im VBA-Editor.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Abschnitt "Unterschrift der Plugins" (Zustand für alle, Knöpfe nur mit Recht).</summary>
    private void SignaturAbschnitt(StackPanel inhalt, bool darf)
    {
        var vertraut = Sicher(() => PluginSignatur.VertrauteSchluessel()) ?? new();
        bool eigener = PluginSignatur.HatEigenenSchluessel;
        if (vertraut.Count == 0)
        {
            var h = Hinweis("Unterschrift: Es gibt noch keinen Signierschlüssel. Plugins aus der Datenbank laufen darum ohne Prüfung. " +
                            "Empfehlung: Signierschlüssel anlegen, dann laufen nur noch Plugins, die du unterschrieben hast.", 13);
            h.Foreground = System.Windows.Media.Brushes.DarkOrange;
            inhalt.Children.Add(h);
        }
        else
            inhalt.Children.Add(Hinweis($"Unterschrift: Plugins aus der Datenbank laufen nur mit gültiger Unterschrift " +
                                        $"({vertraut.Count} vertraute{(vertraut.Count == 1 ? "r" : "")} Schlüssel). " +
                                        (eigener ? "Auf diesem Rechner liegt ein Signierschlüssel." : "Auf diesem Rechner liegt kein Signierschlüssel."), 13));
        if (!darf) return;

        var zeile = new WrapPanel { Margin = new Thickness(0, 0, 0, 6) };
        if (!eigener)
        {
            zeile.Children.Add(Knopf("Signierschlüssel anlegen …", SignierschluesselAnlegen,
                "Einmal anlegen. Der geheime Teil bleibt verschlüsselt auf diesem Rechner, der öffentliche kommt in planer.pluginschluessel.json."));
            zeile.Children.Add(Knopf("Schlüssel einlesen …", SchluesselEinlesen,
                "Eine Sicherung des Signierschlüssels (z. B. vom alten Rechner) auf diesem Rechner einlesen."));
        }
        else
        {
            zeile.Children.Add(Knopf("Alle Plugins signieren", AllePluginsSignieren,
                "Jedes Plugin in der Datenbank mit dem Schlüssel dieses Rechners unterschreiben."));
            zeile.Children.Add(Knopf("Schlüssel sichern …", SchluesselSichern,
                "Den Signierschlüssel mit Kennwort als Datei sichern (für einen neuen Rechner oder eine Vertretung)."));
        }
        inhalt.Children.Add(zeile);
    }

    /// <summary>Zustand der Unterschrift eines Plugins aus der Datenbank (für den Kasten).</summary>
    private string SignaturZustand(Erweiterung e, List<string> vertraut)
    {
        if (string.IsNullOrWhiteSpace(e.Signatur)) return "fehlt";
        if (vertraut.Count == 0) return "vorhanden (noch kein Schlüssel zum Prüfen)";
        var inhalt = Sicher(() => _db.ErweiterungInhalt(e.Id));
        return inhalt != null && PluginSignatur.Pruefen(inhalt, e.Signatur, vertraut) ? "gültig" : "passt nicht";
    }

    private void SignierschluesselAnlegen()
    {
        if (!FrageMit("Anlegen",
                "Einen Signierschlüssel für Plugins anlegen?\n\n" +
                "• Der geheime Teil bleibt nur auf diesem Rechner (mit deinem Windows-Konto verschlüsselt).\n" +
                "• Der öffentliche Teil kommt in die Datei planer.pluginschluessel.json neben deine Einstellungen und " +
                "in den gemeinsamen Programmordner. Damit kommt er beim nächsten Start zu allen.\n" +
                "• Danach werden alle Plugins in der Datenbank unterschrieben.\n\n" +
                "Sobald die Datei bei einem Kollegen ankommt, lädt sein Planer nur noch unterschriebene Plugins. " +
                "Bitte den Schlüssel danach sichern (Knopf „Schlüssel sichern …“).", "Plugins unterschreiben")) return;
        using var schluessel = PluginSignatur.NeuerSchluessel();
        if (!Sicher(() => PluginSignatur.EigenenSchluesselSpeichern(schluessel))) return;
        OeffentlichVerteilenUndSignieren(schluessel);
    }

    private void SchluesselEinlesen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Sicherung des Signierschlüssels", Filter = "Schlüssel-Sicherung (*.p8)|*.p8|Alle Dateien (*.*)|*.*" };
        if (dialog.ShowDialog(this) != true) return;
        string? kennwort = SchluesselKennwortFenster.Fragen(this, "Schlüssel einlesen", "Kennwort der Sicherung:", zweimal: false);
        if (kennwort == null) return;
        System.Security.Cryptography.ECDsa schluessel;
        try { schluessel = PluginSignatur.Einlesen(dialog.FileName, kennwort); }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Signierschlüssel einlesen", f);
            Fehler(new InvalidOperationException("Die Sicherung ließ sich nicht öffnen. Stimmt das Kennwort?"));
            return;
        }
        using (schluessel)
        {
            if (!Sicher(() => PluginSignatur.EigenenSchluesselSpeichern(schluessel))) return;
            OeffentlichVerteilenUndSignieren(schluessel);
        }
    }

    /// <summary>Öffentlichen Teil verteilen und alle Plugins unterschreiben.</summary>
    private void OeffentlichVerteilenUndSignieren(System.Security.Cryptography.ECDsa schluessel)
    {
        List<string>? dateien = null;
        if (!Sicher(() => { dateien = PluginSignatur.OeffentlichVerteilen(Einstellungen.Laden(), PluginSignatur.Oeffentlich(schluessel)); })) return;
        int n = PluginsSignieren(schluessel);
        Gespeichert();
        Meldung.Show(this, $"Der Signierschlüssel ist eingerichtet, {n} Plugin(s) sind unterschrieben.\n\n" +
                           "Öffentlicher Schlüssel steht in:\n" + string.Join("\n", dateien ?? new()) +
                           (dateien?.Count == 1 ? "\n\nDen gemeinsamen Programmordner habe ich nicht gefunden. Bitte die Datei von Hand dorthin legen." : ""),
                     "Plugins unterschreiben", MessageBoxButton.OK, MessageBoxImage.Information);
        ErweiterungenNeuBauen();
    }

    private void AllePluginsSignieren()
    {
        using var schluessel = PluginSignatur.EigenerSchluessel();
        if (schluessel == null) { Fehler(new InvalidOperationException("Der Signierschlüssel auf diesem Rechner ließ sich nicht lesen.")); return; }
        int n = PluginsSignieren(schluessel);
        Gespeichert();
        Meldung.Show(this, $"{n} Plugin(s) sind unterschrieben.", "Plugins unterschreiben", MessageBoxButton.OK, MessageBoxImage.Information);
        ErweiterungenNeuBauen();
    }

    /// <summary>Jedes Plugin in der Datenbank unterschreiben. Rückgabe: Anzahl.</summary>
    private int PluginsSignieren(System.Security.Cryptography.ECDsa schluessel)
    {
        int n = 0;
        foreach (var e in Sicher(() => _db.LadeErweiterungen("plugin")) ?? new())
        {
            var inhalt = Sicher(() => _db.ErweiterungInhalt(e.Id));
            if (inhalt == null) continue;
            if (Sicher(() => _db.ErweiterungSignaturSetzen(e.Id, PluginSignatur.Signieren(inhalt, schluessel)))) n++;
        }
        return n;
    }

    private void SchluesselSichern()
    {
        using var schluessel = PluginSignatur.EigenerSchluessel();
        if (schluessel == null) { Fehler(new InvalidOperationException("Der Signierschlüssel auf diesem Rechner ließ sich nicht lesen.")); return; }
        var dialog = new Microsoft.Win32.SaveFileDialog { FileName = "planer_signierschluessel.p8", Filter = "Schlüssel-Sicherung (*.p8)|*.p8" };
        if (dialog.ShowDialog(this) != true) return;
        string? kennwort = SchluesselKennwortFenster.Fragen(this, "Schlüssel sichern",
            "Kennwort für die Sicherung (mindestens 10 Zeichen). Ohne dieses Kennwort ist die Sicherung wertlos, " +
            "bitte gut aufheben. Die Datei nicht in den gemeinsamen Ordner legen.", zweimal: true);
        if (kennwort == null) return;
        if (Sicher(() => PluginSignatur.Sichern(schluessel, dialog.FileName, kennwort)))
            Meldung.Show(this, "Der Signierschlüssel ist gesichert.", "Plugins unterschreiben", MessageBoxButton.OK, MessageBoxImage.Information);
    }
}
