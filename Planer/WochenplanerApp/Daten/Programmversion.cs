// =====================================================================
//  Programmversion.cs – welche Version des Planers läuft gerade?
// =====================================================================
//  Die Nummer selbst steht in WochenplanerApp.csproj (<Version> und
//  "Stand"). Beim Bauen schreibt .NET sie in die Wochenplaner.dll;
//  hier lesen wir sie wieder aus. So gibt es die Nummer nur an EINER
//  Stelle und man kann nicht vergessen, sie zweimal zu ändern.
//
//  VBA-Vergleich: wie eine Konstante Public Const VERSION = "1.18"
//  in einem Modul, nur dass sie in der Projektdatei steht und auch
//  in den Dateieigenschaften der dll (Rechtsklick > Details) erscheint.
// =====================================================================

using System.Reflection;

namespace Wochenplaner.Daten;

public static class Programmversion
{
    private static readonly Assembly Programm = typeof(Programmversion).Assembly;

    /// <summary>Versionsnummer, z. B. "1.18" (ohne unnötige ".0" am Ende).</summary>
    public static string Nummer
    {
        get
        {
            var v = Programm.GetName().Version;
            if (v == null) return "?";
            return v.Build > 0 ? $"{v.Major}.{v.Minor}.{v.Build}" : $"{v.Major}.{v.Minor}";
        }
    }

    /// <summary>Datum des Stands aus der Projektdatei, z. B. "27.11.2026" (leer, wenn nicht gesetzt).</summary>
    public static string Stand =>
        Programm.GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => a.Key == "Stand")?.Value ?? "";

    /// <summary>Text für die Statusleiste: "Version 1.18 vom 27.11.2026".</summary>
    public static string Text => Stand.Length > 0 ? $"Version {Nummer} vom {Stand}" : $"Version {Nummer}";
}
