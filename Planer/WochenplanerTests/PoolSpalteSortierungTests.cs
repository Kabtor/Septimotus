// =====================================================================
//  PoolSpalteSortierungTests.cs – Sortieren nach Plugin-Spalten
// =====================================================================
//  1.622 (Anwender 21.12.2026): Plugin-Spalten im Pool sortieren.
//  Datum als Datum, leere Zellen immer unten.
// =====================================================================

using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;


namespace Wochenplaner.Tests;

[TestClass]
public class PoolSpalteSortierungTests
{
    [TestMethod]
    public void Datum_wird_als_Datum_verglichen_und_leere_stehen_unten()
    {
        // als Text wäre "02.01.2027" < "21.12.2026"
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("21.12.2026", "02.01.2027", false) < 0);
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("21.12.2026", "02.01.2027", true) > 0);
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("", "01.01.2026", false) > 0, "leer unten (aufsteigend)");
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("", "01.01.2026", true) > 0, "leer unten (absteigend)");
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("9", "10", false) < 0, "Zahl als Zahl");
        Assert.IsTrue(PoolSpaltenSortierung.Vergleichen("D2", "D12", false) < 0, "1.623: D2 vor D12");
    }
}
