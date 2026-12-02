// 1.248 (02.12.2026): Welche Einträge zählen in der Team-Statistik als "gearbeitet"?
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class ReportRegelTests
{
    [DataTestMethod]
    [DataRow("", false, null, true, "leer")]
    [DataRow("✓", false, null, true, "erledigt")]
    [DataRow("x", false, null, false, "x")]
    [DataRow("Termin✓", false, null, false, "neuer Termin zählt nie")]
    [DataRow("Termin✓", false, "ausgefallen", false, "neuer Termin nach ausgefallen")]
    [DataRow("Termin✓", false, "nicht fertig", false, "neuer Termin nach nicht fertig")]
    [DataRow("neu planen", true, "ausgefallen", false, "neu planen ausgefallen")]
    [DataRow("neu planen", true, "nicht fertig", true, "neu planen nicht fertig: es wurde gearbeitet")]
    [DataRow("neu planen", true, null, false, "neu planen ohne Grund (alte Excel-Einträge)")]
    public void Zaehlregel(string symbol, bool neuPlanen, string? grund, bool zaehlt, string fall) =>
        Assert.AreEqual(zaehlt, PlanerDatenbank.ZaehltAlsGearbeitet(symbol, neuPlanen, grund), fall);
}
