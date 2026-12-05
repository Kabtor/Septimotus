// 04.12.2026: Nach dem Übertragen einer alten .db auf den SQL Server muss der Administrator
// nach dem ersten Start das Recht 'erweiterungen' haben.
using Microsoft.Data.SqlClient;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AdminRechteSqlTests
{
    [TestMethod]
    public void Nach_Uebertragen_hat_Administrator_alle_Adminrechte()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung is not { } sql) { Assert.Inconclusive("nur mit WOCHENPLANER_SQLSERVER"); return; }
        // Zustand wie bei Anwender: Recht fehlt ganz
        using (var v = new SqlConnection(sql))
        {
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = "DELETE FROM rolle_recht WHERE recht_code IN ('erweiterungen','benutzer_wechseln'); DELETE FROM recht WHERE code = 'erweiterungen'; DELETE FROM einstellung WHERE schluessel = 'schema_geprueft'";
            c.ExecuteNonQuery();
        }
        var db = t.Oeffnen();
        db.SchemaErgaenzen();   // wie beim ersten Start nach dem Update
        using (var v = new SqlConnection(sql))
        {
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = "SELECT COUNT(*) FROM rolle_recht rr JOIN rolle r ON r.id = rr.rolle_id " +
                            "WHERE r.name = 'Administrator' AND rr.recht_code IN ('erweiterungen','benutzer_wechseln','stresstest')";
            Assert.AreEqual(3, Convert.ToInt32(c.ExecuteScalar()));
        }
        Assert.IsTrue(db.HatErweiterungen);
    }
}
