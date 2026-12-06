// =====================================================================
//  AlterSpeicherweg.cs – Kurzformen für die Tests, über den ECHTEN Speicherweg
// =====================================================================
//  1.423 (Tempo-Prüfung C1): Die Tests riefen früher eigene Methoden der
//  Datenbank-Klasse auf (NeuerEinsatz, AendereFelder ...), die der Planer
//  selbst gar nicht mehr benutzt: Er speichert alles über Handeln
//  (eine Transaktion, Strg + Z, Verlauf). Darum hat kein Test bemerkt,
//  dass jedes Speichern über Handeln alle gemerkten Wochen ungültig machte.
//  Die alten Methoden sind aus dem Planer entfernt. Diese Kurzformen
//  heißen gleich, gehen aber über Handeln – wie der Planer.
//  VBA-Vergleich: ein Hilfsmakro im Testblatt, das genau dieselbe
//  Prozedur aufruft wie der Knopf im echten Blatt.
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

public static class AlterSpeicherweg
{
    /// <summary>Neuen Eintrag anlegen wie im Planer. Ergebnis: die neue Id.</summary>
    public static int NeuerEinsatz(this PlanerDatenbank db, DateOnly datum, int? mitarbeiterId, int? standortId,
                                   int? benutzerId, params (string Spalte, object? Wert)[] werte)
    {
        int id = 0;
        db.Handeln(benutzerId, h => id = h.Neu(datum, mitarbeiterId, standortId, werte));
        return id;
    }

    /// <summary>Spalten ändern wie im Planer (mit Versionsprüfung).</summary>
    public static Speicherergebnis AendereFelder(this PlanerDatenbank db, int einsatzId, long? version, int? benutzerId,
                                                 params (string Spalte, object? Wert)[] werte) =>
        db.Handeln(benutzerId, h => h.Aendern(einsatzId, version, werte)).Ergebnis;

    /// <summary>Bereitschaft umschalten wie der Doppelklick auf "B" (SetzeBereitschaft).</summary>
    public static bool BereitschaftUmschalten(this PlanerDatenbank db, DateOnly datum, int mitarbeiterId, int? benutzerId)
    {
        bool hat = db.HatBereitschaft(datum, mitarbeiterId);
        db.SetzeBereitschaft(datum, mitarbeiterId, !hat, benutzerId);
        return !hat;
    }
}
