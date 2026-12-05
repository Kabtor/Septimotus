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
        // Über t.Sql/t.Wert (mit journal_mode PERSIST wie der Planer): eine eigene rohe Verbindung scheiterte
        // auf dem Windows-Rechner von GitHub mit "disk I/O error", weil der Planer die Datei noch offen hat.
        t.Sql("DELETE FROM rolle_recht WHERE recht_code IN ('erweiterungen','benutzer_wechseln'); DELETE FROM recht WHERE code = 'erweiterungen'");
        t.Oeffnen().SchemaErgaenzen();
        var anzahl = t.Wert("SELECT COUNT(*) FROM rolle_recht rr JOIN rolle r ON r.id = rr.rolle_id " +
                            "WHERE r.name = 'Administrator' AND rr.recht_code IN ('erweiterungen','benutzer_wechseln','stresstest')");
        Assert.AreEqual(3L, Convert.ToInt64(anzahl));
    }
}
