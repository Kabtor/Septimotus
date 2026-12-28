// =====================================================================
//  PlanerDatenbank.Plugins.cs – eigene Tabellen für Plugins (1.637)
// =====================================================================
//  Ein Plugin, das größere Datenmengen hat (z. B. eine Liste mit einigen
//  tausend Zeilen), kann dafür eigene Tabellen anlegen, lesen und
//  beschreiben. Der Kern weiß nicht, was darin steht.
//    * PluginSchemaAnlegen: Befehle wie CREATE TABLE ausführen. Fehlt das
//      Recht dazu (Kollegen-Anmeldung ohne Tabellen-Recht), kommt der
//      Fehlertext zurück, nichts stürzt ab.
//    * PluginLesen: SELECT mit Parametern, Ergebnis als Liste von Zeilen.
//    * PluginSchreiben: mehrere Befehle in EINER Transaktion. Zählt nicht
//      als Änderung am Plan (kein Neuladen bei den Kollegen). Seit 1.757
//      gilt das ab dem nächsten Programmstart, wenn das Plugin den Anfang
//      seiner Tabellennamen in der Einstellung plugin_tabellen anmeldet
//      (Daten/PlanerDatenbank.Merkwerte.cs); ohne Anmeldung zählt es mit.
//  Plugin-Tabellen sollten mit dem Namen des Plugins beginnen oder
//  eindeutig sein, damit sie nicht mit Tabellen des Planers kollidieren.
//  VBA-Vergleich: wie ein Add-In, das sich im Arbeitsblatt eigene, aus-
//  geblendete Blätter anlegt und dort seine Daten ablegt.
// =====================================================================

namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Läuft die Datenbank auf SQL Server (sonst SQLite)? Für Befehle, die sich unterscheiden.</summary>
    public bool IstSqlServer => !IstSqlite;

    // 1.757 (vierte Tempo-Prüfung, E7): Plugins fragen vor jedem Lesen, ob es ihre Tabelle gibt. Das war jedes Mal
    // eine eigene Abfrage. Ein „ja“ wird jetzt je Datenbank gemerkt (für alle Fenster). Ein „nein“ nicht: Die Tabelle
    // kann jederzeit angelegt werden. Geht danach ein Befehl schief, wird das Gemerkte vergessen und neu gefragt.
    // VBA-Vergleich: ein Dictionary „diese Blätter gibt es“, statt jedes Mal On Error Resume Next: Set ws = …
    private static readonly HashSet<string> PluginTabellenDa = new(StringComparer.OrdinalIgnoreCase);

    private void PluginTabellenVergessen()
    {
        string anfang = DatenbankZiel + "|";
        lock (PluginTabellenDa) PluginTabellenDa.RemoveWhere(t => t.StartsWith(anfang, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Gibt es die Tabelle? Fragt direkt (ohne gemerkten Katalog), damit eine gerade
    /// angelegte Tabelle sofort gefunden wird. 1.757: ein „ja“ wird gemerkt.
    /// </summary>
    public bool PluginTabelleDa(string tabelle)
    {
        string schluessel = DatenbankZiel + "|" + tabelle;
        lock (PluginTabellenDa) if (PluginTabellenDa.Contains(schluessel)) return true;
        try
        {
            Abfrage($"SELECT * FROM {tabelle} WHERE 1 = 0", _ => { });
            lock (PluginTabellenDa) PluginTabellenDa.Add(schluessel);
            return true;
        }
        catch (Exception f)
        {
            Verbindungslage.Melden(f);   // 1.757: war es das Netz, soll es der ganze Planer wissen
            return false;
        }
    }

    /// <summary>
    /// Schema-Befehle (CREATE TABLE …, CREATE INDEX …) der Reihe nach ausführen, jeden für sich.
    /// Rückgabe: null = alles gut, sonst der erste Fehlertext (z. B. fehlendes Recht).
    /// Nur lesen: tut nichts und meldet das.
    /// </summary>
    public string? PluginSchemaAnlegen(IEnumerable<string> befehle)
    {
        if (_einstellungen.NurLesen) return "Die Datenbank ist nur zum Lesen geöffnet.";
        foreach (var sql in befehle)
        {
            try { Schreiben(s => s.Ausfuehren(sql), ohneVersion: true); }
            catch (Exception f) { return Fehlerprotokoll.Verstaendlich(f); }
        }
        // Neue Tabellen beim nächsten Nachsehen kennen: Merkliste UND Zeitpunkt des Katalogs zurücksetzen.
        // 1.639: Vorher wurde nur die Liste geleert; der Katalog galt dann noch 5 Minuten als frisch, und
        // jede Tabelle (auch „einsatz“) hieß „gibt es nicht“ (Fehler beim KW-Wechsel nach dem Start eines Plugins).
        lock (_spaltenCache) { _spaltenCache.Clear(); _katalogUm = null; }
        lock (KatalogeGeteilt) KatalogeGeteilt.Remove(DatenbankZiel);   // auch den mit anderen Fenstern geteilten Katalog neu lesen
        PluginTabellenVergessen();   // 1.757
        return null;
    }

    /// <summary>SELECT mit Parametern („@name“). Jede Zeile: Spaltenname -> Wert (NULL = null).</summary>
    public List<Dictionary<string, object?>> PluginLesen(string sql, params (string Name, object? Wert)[] parameter)
    {
        var liste = new List<Dictionary<string, object?>>();
        try
        {
            Abfrage(sql, r =>
            {
                var zeile = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < r.FieldCount; i++) zeile[r.GetName(i)] = r.IsDBNull(i) ? null : r.GetValue(i);
                liste.Add(zeile);
            }, parameter);
        }
        catch (Exception) { PluginTabellenVergessen(); throw; }   // 1.757: vielleicht gibt es die Tabelle nicht mehr
        return liste;
    }

    /// <summary>
    /// Mehrere Befehle in EINER Transaktion (alles oder nichts). Zählt nicht als Änderung am Plan.
    /// VBA-Vergleich: cn.BeginTrans … cn.CommitTrans.
    /// </summary>
    public T PluginSchreiben<T>(Func<PluginSchreiber, T> arbeit)
    {
        try { return MitDeadlockWiederholung(() => Schreiben(s => arbeit(new PluginSchreiber(s)), ohneVersion: true)); }
        catch (Exception) { PluginTabellenVergessen(); throw; }   // 1.757
    }

    /// <summary>Was ein Plugin in der Transaktion tun darf: ausführen, einen Wert lesen, Zeilen lesen.</summary>
    public sealed class PluginSchreiber
    {
        private readonly Schreiber _s;
        internal PluginSchreiber(Schreiber s) => _s = s;

        /// <summary>INSERT/UPDATE/DELETE, Ergebnis: betroffene Zeilen.</summary>
        public int Ausfuehren(string sql, params (string, object?)[] parameter) => _s.Ausfuehren(sql, parameter);

        /// <summary>Ein einzelner Wert (erste Spalte der ersten Zeile), NULL wird null.</summary>
        public object? Wert(string sql, params (string, object?)[] parameter) => _s.Wert(sql, parameter);

        /// <summary>Alle Zeilen als Liste von „Spaltenname -> Wert“.</summary>
        public List<Dictionary<string, object?>> Zeilen(string sql, params (string, object?)[] parameter) => _s.Zeilen(sql, parameter);
    }
}
