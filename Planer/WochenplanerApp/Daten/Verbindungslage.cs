// =====================================================================
//  Verbindungslage.cs – ist die Datenbank gerade erreichbar? (1.592)
// =====================================================================
//  Anwender 17.12.2026: Bei einem Kollegen riss unterwegs (Mobilfunk) die
//  Verbindung zu Azure ab. Danach kamen viele Meldungen, der Planer hing
//  ("reagiert nicht"), weil jede Abfrage bis zum Zeitlimit wartete.
//  Jetzt gilt: Beim ersten Verbindungsfehler merkt sich der Planer hier
//  "Netz weg". Solange
//    * zeigt der Plan still die Offline-Kopie (nur lesen) mit rotem Hinweis,
//    * ruhen die Arbeiten im Hintergrund (Outlook, Pool, Offline-Kopie
//      schreiben, Urlaub-Signal, Nachbarwochen, Plugins),
//    * prüft nur der Mehrnutzer-Takt alle 20-30 Sekunden, ob das Netz
//      wieder da ist. Dann: Hinweis weg, Woche frisch aus der Datenbank.
//  VBA-Vergleich: eine globale Variable "NetzWeg As Boolean", die jedes
//  Makro am Anfang prüft (If NetzWeg Then Exit Sub).
// =====================================================================

namespace Wochenplaner.Daten;

public static class Verbindungslage
{
    private static DateTime? _wegSeit;

    /// <summary>Seit wann keine Verbindung (null = Verbindung da).</summary>
    public static DateTime? WegSeit => _wegSeit;

    /// <summary>true = gerade keine Verbindung zur Datenbank.</summary>
    public static bool Weg => _wegSeit != null;

    /// <summary>Meldet sich, wenn sich die Lage ändert (true = weg, false = wieder da). Kann aus jedem Thread kommen.</summary>
    public static event Action<bool>? Geaendert;

    /// <summary>Nach einem Fehler aufrufen: ist es ein Verbindungsfehler, gilt das Netz als weg. Rückgabe: war einer.</summary>
    public static bool Melden(Exception fehler)
    {
        if (!Fehlerprotokoll.IstVerbindungsfehler(fehler)) return false;
        // 1.715 (Anwender 26.12.2026: „im Testmodus wird die Störung nicht in die Kopie übertragen“): Im Testmodus ist die
        // Datenbank eine Datei auf diesem PC. Ein Netzfehler von woanders (z. B. Zeitüberschreitung beim AD-Abgleich)
        // darf den Planer dort nicht auf „keine Verbindung“ stellen, sonst landet alles nur in der Warteschlange.
        // VBA-Vergleich: lokale Testmappe = nie „Netzlaufwerk weg“.
        if (Testmodus.Aktiv) return false;
        if (_wegSeit == null)
        {
            _wegSeit = DateTime.Now;
            Geaendert?.Invoke(true);
        }
        return true;
    }

    /// <summary>Eine Abfrage hat geklappt: Verbindung wieder da.</summary>
    public static void WiederDa()
    {
        if (_wegSeit == null) return;
        _wegSeit = null;
        Geaendert?.Invoke(false);
    }
}
