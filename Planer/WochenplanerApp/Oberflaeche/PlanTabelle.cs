// =====================================================================
//  PlanTabelle.cs – die Tabelle des Wochenplans, schnell auf Firmenrechnern
// =====================================================================
//  PlanTabelle ist ein ganz normales DataGrid ("erbt" alles davon) mit
//  EINER Änderung: wie es sich gegenüber Bedienungshilfen verhält.
//
//  Warum? Über die Bedienungshilfen-Schnittstelle (UI Automation) lesen
//  Bildschirmleser jede Zelle vor. Dieselbe Schnittstelle nutzen aber auch
//  andere Programme im Hintergrund (Fernwartung, Sicherheitssoftware,
//  Eingabehilfen). Sobald so ein Programm "zuhört", baut das DataGrid zu
//  jeder Zelle ein zusätzliches Objekt auf. Auf einem Testrechner hat das
//  den Wochenwechsel von etwa 0,2 auf 2 Sekunden gebremst (gemessen am
//  23.11.2026).
//
//  Darum gibt es drei Modi (Einstellung "Bedienungshilfen" in
//  planer.einstellungen.json):
//    "automatisch" (Standard): Läuft ein echter Bildschirmleser (Windows-
//        Sprachausgabe, NVDA, JAWS), meldet die Tabelle alle Zellen.
//        Sonst meldet sie nur sich selbst und ist schnell.
//    "voll":    immer alle Zellen melden (wie ein normales DataGrid)
//    "schlank": nie Zellen melden (am schnellsten)
//
//  VBA-Vergleich: Es gibt kein richtiges Gegenstück. Am ehesten ist es wie
//  ein Steuerelement, bei dem man eine einzige Eigenschaft anders einstellt.
// =====================================================================

using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;

namespace Wochenplaner.Oberflaeche;

public class PlanTabelle : DataGrid
{
    public enum BedienungshilfenModus { Automatisch, Voll, Schlank }

    /// <summary>Wird beim Start aus den Einstellungen gesetzt.</summary>
    public static BedienungshilfenModus Modus { get; set; } = BedienungshilfenModus.Automatisch;

    /// <summary>Macht aus dem Text in der Einstellungsdatei einen Modus.</summary>
    public static BedienungshilfenModus ModusAusText(string? text) => text?.Trim().ToLowerInvariant() switch
    {
        "voll"    => BedienungshilfenModus.Voll,
        "schlank" => BedienungshilfenModus.Schlank,
        _         => BedienungshilfenModus.Automatisch   // auch bei leer oder Tippfehler
    };

    /// <summary>Soll die Tabelle gerade alle Zellen melden?</summary>
    public static bool MeldetZellen() => Modus switch
    {
        BedienungshilfenModus.Voll    => true,
        BedienungshilfenModus.Schlank => false,
        _                             => BildschirmleserLaeuft()
    };

    /// <summary>Kurzer Text für die Statuszeile.</summary>
    public static string ModusBeschreibung() => Modus switch
    {
        BedienungshilfenModus.Voll    => "voll",
        BedienungshilfenModus.Schlank => "schlank",
        _ => BildschirmleserLaeuft() ? "automatisch (Bildschirmleser erkannt)" : "automatisch (schnell)"
    };

    // -----------------------------------------------------------------
    //  Fragt Windows, ob ein Bildschirmleser läuft.
    //  Echte Bildschirmleser setzen dafür ein Kennzeichen in Windows
    //  ("SPI_GETSCREENREADER"). Fernwartung oder Sicherheitssoftware tun
    //  das nicht. Die Funktion SystemParametersInfo gehört zu Windows
    //  (user32.dll), es ist also kein zusätzliches Paket nötig.
    //  VBA-Vergleich: wie eine "Declare PtrSafe Function ... Lib "user32""-Zeile.
    // -----------------------------------------------------------------
    private const uint SPI_GETSCREENREADER = 0x0046;

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool SystemParametersInfo(uint uiAction, uint uiParam, ref int pvParam, uint fWinIni);

    public static bool BildschirmleserLaeuft()
    {
        try
        {
            int laeuft = 0;
            return SystemParametersInfo(SPI_GETSCREENREADER, 0, ref laeuft, 0) && laeuft != 0;
        }
        catch
        {
            return false;   // z. B. nicht unter Windows: dann eben "kein Bildschirmleser"
        }
    }

    // -----------------------------------------------------------------
    //  Hier entscheidet die Tabelle, was sie nach außen meldet.
    //  Windows fragt das einmal, wenn ein Programm zum ersten Mal zuhört.
    // -----------------------------------------------------------------
    protected override AutomationPeer OnCreateAutomationPeer()
    {
        if (MeldetZellen()) return base.OnCreateAutomationPeer();   // wie jedes DataGrid
        return new TabelleOhneZellenPeer(this);                       // nur die Tabelle selbst
    }

    /// <summary>Meldet die Tabelle als ein Element ohne Zeilen und Zellen.</summary>
    private class TabelleOhneZellenPeer : FrameworkElementAutomationPeer
    {
        public TabelleOhneZellenPeer(FrameworkElement besitzer) : base(besitzer) { }
        protected override List<AutomationPeer>? GetChildrenCore() => null;
        protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.DataGrid;
        protected override string GetClassNameCore() => nameof(PlanTabelle);
        protected override string GetNameCore() => "Wochenplan";
    }
}
