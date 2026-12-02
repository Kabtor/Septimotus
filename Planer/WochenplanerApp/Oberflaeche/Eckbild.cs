// =====================================================================
//  Eckbild.cs – Bild unten rechts im Planer (1.102)
// =====================================================================
//  Wunsch (29.11.2026): Im Designs-Fenster ein freies Feld, in das man
//  ein Bild zieht oder anklickt. Es steht dann unten rechts auf dem Rand
//  des Planers (Maskottchen eines Rahmenstils).
//
//  Gespeichert wird nur ein Text in den eigenen Einstellungen:
//    null                 = wie der Rahmenstil (sein Maskottchen, sonst nichts)
//    ""                   = kein Bild
//    "eingebaut:Name.png" = Bild aus einem Design-Paket oder im Programm (Oberflaeche/Bilder)
//    sonst                = Pfad einer Bilddatei (wird in den Ordner "Eckbilder"
//                           neben planer.ansicht.json kopiert)
//  VBA-Vergleich: wie LoadPicture für ein Image-Steuerelement.
// =====================================================================

using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace Wochenplaner.Oberflaeche;

public static class Eckbild
{
    public const string Eingebaut = "eingebaut:";

    /// <summary>Dateiendungen, die als Eckbild gehen.</summary>
    public static readonly string[] Endungen = { ".png", ".jpg", ".jpeg", ".gif", ".bmp" };

    /// <summary>Bild laden (null, wenn leer, fehlt oder kaputt).</summary>
    public static ImageSource? Laden(string? wert)
    {
        if (string.IsNullOrWhiteSpace(wert)) return null;
        try
        {
            if (wert.StartsWith(Eingebaut))
                return DesignPakete.Bild(wert[Eingebaut.Length..]) ?? new BitmapImage(new Uri("pack://application:,,,/Oberflaeche/Bilder/" + wert[Eingebaut.Length..]));
            if (!File.Exists(wert)) return null;
            var b = new BitmapImage();
            b.BeginInit();
            b.CacheOption = BitmapCacheOption.OnLoad;   // Datei nicht sperren
            b.UriSource = new Uri(wert);
            b.DecodePixelHeight = 600;                   // große Fotos nicht in voller Größe im Speicher
            b.EndInit();
            b.Freeze();
            return b;
        }
        catch { return null; }
    }

    /// <summary>Datei in den Ordner Eckbilder kopieren und den neuen Pfad liefern.</summary>
    public static string Uebernehmen(string datei, string ordner)
    {
        Directory.CreateDirectory(ordner);
        string ziel = Path.Combine(ordner, Path.GetFileName(datei));
        if (!string.Equals(Path.GetFullPath(datei), Path.GetFullPath(ziel), StringComparison.OrdinalIgnoreCase))
            File.Copy(datei, ziel, overwrite: true);
        return ziel;
    }
}
