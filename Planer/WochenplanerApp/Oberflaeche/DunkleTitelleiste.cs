// =====================================================================
//  DunkleTitelleiste.cs – färbt die Titelleiste eines Fensters dunkel
// =====================================================================
//  Die Titelleiste (oben mit Fenstername, _ □ X) zeichnet Windows selbst,
//  nicht WPF. Man kann Windows aber bitten, sie dunkel zu zeichnen:
//    * Windows 10 (ab 2004) und 11: "dunkler Modus" für dieses Fenster
//    * Windows 11 zusätzlich: eine eigene Farbe (hier das Grau der Leisten)
//  Geht etwas nicht (älteres Windows), bleibt die Leiste einfach hell.
//
//  DwmSetWindowAttribute gehört zu Windows (dwmapi.dll), es ist also kein
//  zusätzliches Paket nötig.
//  VBA-Vergleich: wie eine "Declare PtrSafe Function ... Lib "dwmapi""-Zeile.
// =====================================================================

using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace Wochenplaner.Oberflaeche;

public static class DunkleTitelleiste
{
    private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
    private const int DWMWA_BORDER_COLOR = 34;    // nur Windows 11
    private const int DWMWA_CAPTION_COLOR = 35;   // nur Windows 11
    private const int DWMWA_TEXT_COLOR = 36;      // nur Windows 11

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr fenster, int attribut, ref int wert, int groesse);

    /// <summary>
    /// Aufrufen, sobald das Fenster ein Windows-Fenster hat (OnSourceInitialized).
    /// farbe: Hintergrund der Titelleiste, z. B. 0x2D, 0x2D, 0x30.
    /// randAuch = true: auch der dünne Fensterrand bekommt diese Farbe
    /// (für die helleren Zusatzfenster des Planers).
    /// </summary>
    public static void Anwenden(Window fenster) => Rahmenfarben.Titelleiste(fenster);   // Farbe aus dem Rahmenstil (1.83)

    /// <summary>Die eigentliche Arbeit (Rahmenfarben.Titelleiste ruft das mit den Farben des Stils auf).</summary>
    public static void Anwenden(Window fenster, byte rot, byte gruen, byte blau, bool randAuch,
                                bool dunkel, System.Windows.Media.Color schrift)
    {
        try
        {
            IntPtr hwnd = new WindowInteropHelper(fenster).Handle;
            if (hwnd == IntPtr.Zero) return;

            int ja = dunkel ? 1 : 0;   // heller Stil: Titelleiste im hellen Modus (schwarze Knöpfe _ □ X)
            DwmSetWindowAttribute(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ref ja, sizeof(int));

            // Windows erwartet die Farbe als 0x00BBGGRR (Blau zuerst, wie RGB() in VBA)
            int hintergrund = rot | (gruen << 8) | (blau << 16);
            DwmSetWindowAttribute(hwnd, DWMWA_CAPTION_COLOR, ref hintergrund, sizeof(int));
            if (randAuch) DwmSetWindowAttribute(hwnd, DWMWA_BORDER_COLOR, ref hintergrund, sizeof(int));
            int text = schrift.R | (schrift.G << 8) | (schrift.B << 16);
            DwmSetWindowAttribute(hwnd, DWMWA_TEXT_COLOR, ref text, sizeof(int));
        }
        catch
        {
            // z. B. nicht unter Windows: Titelleiste bleibt, wie sie ist
        }
    }
}
