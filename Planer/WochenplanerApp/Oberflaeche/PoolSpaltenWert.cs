// Wert einer Plugin-Spalte im Auftragspool (Schnittstelle 13, Erweiterungen/Auftraege.PoolSpalten)
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

/// <summary>
/// 1.589: Wert einer Plugin-Spalte im Pool. Fehler des Plugins landen im Fehlerprotokoll, die Zelle bleibt leer.
/// VBA-Vergleich: eine Formel in der Zelle, die eine Funktion des Add-Ins aufruft.
/// </summary>
public sealed class PoolSpaltenWert : System.Windows.Data.IValueConverter
{
    private readonly Func<PoolAuftrag, string?> _wert;
    private bool _fehlerGemeldet;
    public PoolSpaltenWert(Func<PoolAuftrag, string?> wert) => _wert = wert;

    public object? Convert(object? value, Type targetType, object? parameter, System.Globalization.CultureInfo culture)
    {
        if (value is not PoolAuftrag a) return "";
        try { return _wert(a) ?? ""; }
        catch (Exception f)
        {
            if (!_fehlerGemeldet) { _fehlerGemeldet = true; Fehlerprotokoll.Schreiben("Pool-Spalte (Plugin)", f); }
            return "";
        }
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, System.Globalization.CultureInfo culture) =>
        throw new NotSupportedException();
}
