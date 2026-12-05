// Datenbank leeren (Startfenster, 04.12.2026): danach ist sie leer und man kann neu übertragen
using Microsoft.Data.SqlClient;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class SqlLeerenTests
{
    [TestMethod]
    public void Leeren_und_wieder_uebertragen()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung is not { } sql) { Assert.Inconclusive("nur mit WOCHENPLANER_SQLSERVER"); return; }
        SqlConnection.ClearAllPools();
        int geloescht = SqlServer.Leeren(sql);
        Assert.IsTrue(geloescht > 20, "Tabellen vorher: " + geloescht);
        using (var v = new SqlConnection(sql))
        {
            v.Open();
            SqlServer.MussLeerSein(v);   // wirft, wenn noch Tabellen da sind
            using var c = v.CreateCommand();
            c.CommandText = "SELECT COUNT(*) FROM sys.views WHERE is_ms_shipped = 0";
            Assert.AreEqual(0, Convert.ToInt32(c.ExecuteScalar()));
        }
        var ergebnis = SqlServer.Umziehen(t.Datei, sql);
        Assert.IsTrue(ergebnis.Where(e => e.Zeilen > 0).Sum(e => e.Zeilen) > 1000);
    }
}
