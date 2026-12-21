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
    private readonly bool _leerAlsNull;
    public PoolSpaltenWert(Func<PoolAuftrag, string?> wert) => _wert = wert;
    /// <summary>1.628: für Tooltips – leer wird null, damit kein leeres Kästchen erscheint.</summary>
    public PoolSpaltenWert(Func<PoolAuftrag, string?> wert, bool leerAlsNull) { _wert = wert; _leerAlsNull = leerAlsNull; }

    public object? Convert(object? value, Type targetType, object? parameter, System.Globalization.CultureInfo culture)
    {
        if (value is not PoolAuftrag a) return _leerAlsNull ? null : "";
        try { var w = _wert(a); return _leerAlsNull && string.IsNullOrWhiteSpace(w) ? null : w ?? ""; }
        catch (Exception f)
        {
            if (!_fehlerGemeldet) { _fehlerGemeldet = true; Fehlerprotokoll.Schreiben("Pool-Spalte (Plugin)", f); }
            return _leerAlsNull ? null : "";
        }
    }

    public object? ConvertBack(object? value, Type targetType, object? parameter, System.Globalization.CultureInfo culture) =>
        throw new NotSupportedException();
}
