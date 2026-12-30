// ─────────────────────────────────────────────────────────────────────────────
//  HauptFenster.Version.cs – Hinweis beim Zeigen auf die Versionsnummer unten rechts
//
//  Wunsch Anwender 30.12.2026: Beim Darüberfahren sollen auch die geladenen Plugins
//  mit ihrer Version stehen und, wenn eines gewählt ist, das Komplett-Design.
//  So sieht man bei einem Kollegen auf einen Blick, mit welchem Stand er arbeitet.
//
//  Der Text wird erst beim Öffnen des Hinweises gebaut (ToolTipOpening), damit er
//  immer stimmt, auch nachdem ein Plugin oder Design gewechselt wurde.
//  VBA-Vergleich: wie ein ControlTipText, den man im MouseMove-Ereignis neu setzt.
// ─────────────────────────────────────────────────────────────────────────────
using System.Text;
using System.Windows.Controls;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private void VersionAnzeige_ToolTipOpening(object sender, ToolTipEventArgs e)
    {
        try { VersionAnzeige.ToolTip = VersionHinweis(); }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Versionshinweis", fehler); }
    }

    /// <summary>Text für den Hinweis: Programmstand, Plugins mit Version, Komplett-Design.</summary>
    private string VersionHinweis()
    {
        var b = new StringBuilder();
        b.AppendLine("Programmstand " + Programmversion.Nummer);

        // Nur Plugins, die wirklich laufen (nicht ausgeschaltet, ohne Ladefehler)
        var plugins = PluginLader.Alle.Where(p => p.Plugin != null && !p.Aus && p.Fehler == null).ToList();
        if (plugins.Count > 0)
        {
            b.AppendLine();
            b.AppendLine("Plugins:");
            foreach (var p in plugins)
            {
                string name, version;
                try { name = p.Plugin!.Name; version = p.Plugin.Version; }
                catch { continue; }   // ein kaputtes Plugin soll den Hinweis nicht verhindern
                b.AppendLine($"  {name} {version}");
            }
        }

        // Komplett-Design nur nennen, wenn eines gewählt ist (eingebaute Grunddesigns nicht)
        if (_design != null && KomplettDesigns.Finde(_design) is { } komplett)
        {
            b.AppendLine();
            b.AppendLine("Komplett-Design: " + komplett.Name);
        }
        return b.ToString().TrimEnd();
    }
}
