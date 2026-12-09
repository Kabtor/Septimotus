// =====================================================================
//  Farbumwandler.cs – macht aus "#FCE4D6" eine Farbe für das Fenster
// =====================================================================
//  In der Datenbank stehen Farben als Text. WPF braucht aber einen
//  "Brush" (Pinsel), um eine Fläche zu füllen. Ein "Converter" wandelt
//  bei der Anzeige automatisch um.
//
//  VBA-Vergleich: Cells(r, c).Interior.Color = RGB(252, 228, 214)
//  Hier rechnet der Umwandler aus dem Text die RGB-Werte aus.
//
//  ConverterParameter "Schrift" = Ersatzfarbe Schwarz, wenn keine
//  Farbe hinterlegt ist; sonst durchsichtig (Transparent).
// =====================================================================

using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public class Farbumwandler : IValueConverter
{
    // Bereits umgewandelte Farben merken, damit nicht jede Zelle neu rechnet
    private static readonly Dictionary<string, Brush> Zwischenspeicher = new();

    /// <summary>
    /// Kontrast Stufe 3 (HauptFenster.Kontrast.cs): Hintergrundfarben um diesen Anteil heller
    /// (0 = wie eingestellt, 0,35 = 35 % Richtung Weiß). Schriftfarben bleiben, wie sie sind.
    /// Jedes Fenster hat seinen eigenen Farbumwandler (Ressource "Farbe"), darum gilt es je Fenster.
    /// </summary>
    public double Aufhellen { get; set; }

    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        bool istSchrift = "Schrift".Equals(parameter as string, StringComparison.OrdinalIgnoreCase);
        Brush ersatz = istSchrift ? Brushes.Black : Brushes.Transparent;
        // "Fest" = nie aufhellen (Tagesfarben, Bereitschaft, Erledigt).
        // Dunkle Hintergründe tragen weiße Schrift: heller würde den Kontrast verschlechtern, also auch nicht.
        bool fest = "Fest".Equals(parameter as string, StringComparison.OrdinalIgnoreCase);
        if (!istSchrift && !fest && Aufhellen > 0 && value is string text && !IstDunkel(text))
            return Heller(text, Aufhellen) ?? ersatz;
        return Pinsel(value as string) ?? ersatz;
    }

    /// <summary>
    /// Dunkle Farbe (darauf steht weiße Schrift)? Gerechnet wie die Helligkeit beim Fernsehen:
    /// Grün zählt am meisten, Blau am wenigsten (0 = schwarz, 255 = weiß).
    /// </summary>
    public static bool IstDunkel(string? text)
    {
        if (Pinsel(text) is not SolidColorBrush p) return false;
        var c = p.Color;
        return 0.299 * c.R + 0.587 * c.G + 0.114 * c.B < 140;
    }

    /// <summary>Farbe mit Weiß mischen (anteil 0..1). Ergebnis ebenfalls gemerkt.</summary>
    public static Brush? Heller(string? text, double anteil)
    {
        if (Pinsel(text) is not SolidColorBrush p) return null;
        string schluessel = text + "|" + anteil.ToString("0.00", CultureInfo.InvariantCulture);
        if (Zwischenspeicher.TryGetValue(schluessel, out var gespeichert)) return gespeichert;
        byte Mischen(byte wert) => (byte)Math.Round(wert + (255 - wert) * anteil);
        var c = p.Color;
        var pinsel = new SolidColorBrush(Color.FromArgb(c.A, Mischen(c.R), Mischen(c.G), Mischen(c.B)));
        pinsel.Freeze();
        Zwischenspeicher[schluessel] = pinsel;
        return pinsel;
    }

    /// <summary>
    /// "#RRGGBB" -> Pinsel. Leer oder ungültig = null.
    /// Wird auch von PlanSpalte benutzt (darum "public static").
    /// </summary>
    public static Brush? Pinsel(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return null;

        if (Zwischenspeicher.TryGetValue(text, out var gespeichert))
            return gespeichert;

        try
        {
            var farbe = (Color)ColorConverter.ConvertFromString(text);
            var pinsel = new SolidColorBrush(farbe);
            pinsel.Freeze();   // "einfrieren" = unveränderlich, dadurch schneller
            Zwischenspeicher[text] = pinsel;
            return pinsel;
        }
        catch (FormatException)
        {
            // Ungültige Farbe in der Datenbank: lieber Ersatzfarbe als Absturz
            return null;
        }
    }

    // Rückweg (Farbe -> Text) brauchen wir nicht, die Tabelle ist nur zum Lesen
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => throw new NotSupportedException();
}

/// <summary>
/// Schrift zu einer Hintergrundfarbe aus der Liste (z. B. Fahrzeuge in Standortfarbe):
/// schwarz auf hellem, weiß auf dunklem Grund. Ohne Farbe bleibt die Schrift des Designs (UnsetValue).
/// Sonst stand bei dunklen Menüs weiße Schrift auf hellen Standortfarben.
/// </summary>
public class SchriftZuHintergrund : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture) =>
        value is string farbe && Farbumwandler.Pinsel(farbe) is SolidColorBrush { Color.A: > 0 }
            ? (Farbumwandler.IstDunkel(farbe) ? Brushes.White : Brushes.Black)
            : System.Windows.DependencyProperty.UnsetValue;

    public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture) =>
        throw new NotSupportedException();
}
