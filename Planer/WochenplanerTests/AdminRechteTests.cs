// 04.12.2026: Nach dem Übertragen einer alten .db fehlte dem Administrator das Recht 'erweiterungen'.
// SchemaErgaenzen trägt die Admin-Rechte jetzt bei jedem Start nach.
using Microsoft.Data.Sqlite;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class AdminRechteTests
{
    [TestMethod]
    public void Fehlende_Adminrechte_werden_nachgetragen()
    {
        using var t = new Testdatenbank();
        if (t.SqlServerVerbindung != null) { Assert.Inconclusive("nur SQLite-Lauf"); return; }
        using (var v = new SqliteConnection($"Data Source={t.Datei};Pooling=False"))
        {
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = "DELETE FROM rolle_recht WHERE recht_code IN ('erweiterungen','benutzer_wechseln'); DELETE FROM recht WHERE code = 'erweiterungen'";
            c.ExecuteNonQuery();
        }
        t.Oeffnen().SchemaErgaenzen();
        using (var v = new SqliteConnection($"Data Source={t.Datei};Pooling=False"))
        {
            v.Open();
            using var c = v.CreateCommand();
            c.CommandText = "SELECT COUNT(*) FROM rolle_recht rr JOIN rolle r ON r.id = rr.rolle_id " +
                            "WHERE r.name = 'Administrator' AND rr.recht_code IN ('erweiterungen','benutzer_wechseln','stresstest')";
            Assert.AreEqual(3L, (long)c.ExecuteScalar()!);
        }
    }
}
