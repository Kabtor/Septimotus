// =====================================================================
//  AbteilungEntfernenDialog.cs – Abteilung löschen, Rückfragen (1.288/1.289)
// =====================================================================
//  Gemeinsam für den Klick auf den Abteilungsnamen und Grunddaten ›
//  Einstellungen › Abteilungen (✕):
//   1. Leere Abteilung: normale Rückfrage, löschen.
//   2. Abteilung mit Inhalt: Meldung, was dranhängt, dann Angebot
//      "Komplett löschen" (Entscheidung 04.12.2026: mit Sicherungen):
//      Name eintippen, Sicherung, dann alles weg (PlanerDatenbank.AbteilungEntfernen.cs).
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class AbteilungEntfernenDialog
{
    /// <summary>Rückgabe true = gelöscht.</summary>
    public static bool Ausfuehren(Window besitzer, PlanerDatenbank db, int id, string name, int? ich)
    {
        if (id == db.AbteilungId)
        {
            Meldung.Show(besitzer, "Die gerade gezeigte Abteilung kann man nicht löschen. Erst oben am Namen in eine andere umschalten.",
                         "Abteilung löschen", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
        if (Meldung.Show(besitzer, $"Abteilung „{name}“ löschen?", "Abteilung löschen",
                         MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return false;
        try
        {
            db.AbteilungLoeschen(id);   // klappt nur, wenn sie leer ist
            return true;
        }
        catch (InvalidOperationException leerNicht)
        {
            // Nicht leer: anbieten, sie mit allem zu löschen
            if (Meldung.Show(besitzer, leerNicht.Message + "\n\n" +
                                       $"Soll „{name}“ trotzdem KOMPLETT gelöscht werden, mit allen Einträgen, Fahrzeugen, Geräten, " +
                                       "Urlaub und Aufträgen? Mitarbeiter verlieren Standort und Rollen dort; wer sonst nirgends " +
                                       "hingehört, tritt mit gestern aus. Vorher wird eine Sicherung gespeichert.",
                             "Abteilung komplett löschen", MessageBoxButton.YesNo, MessageBoxImage.Warning, new[] { "Komplett löschen", "Abbrechen" }) != MessageBoxResult.Yes) return false;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Abteilung löschen", f);
            Meldung.Show(besitzer, "Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Abteilung löschen", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        var eingabe = Eingabe.Frage(besitzer, $"Zur Bestätigung bitte den Namen der Abteilung genau eintippen:\n„{name}“",
                                    "Abteilung komplett löschen", "", 100);
        if (eingabe == null) return false;
        try
        {
            AbteilungEntfernenErgebnis ergebnis;
            System.Windows.Input.Mouse.OverrideCursor = System.Windows.Input.Cursors.Wait;
            try { ergebnis = db.AbteilungKomplettLoeschen(id, eingabe, ich); }
            finally { System.Windows.Input.Mouse.OverrideCursor = null; }
            Meldung.Show(besitzer, $"Die Abteilung „{name}“ ist gelöscht ({ergebnis.Zeilen:N0} Zeilen).\n\nSicherung:\n{ergebnis.Sicherung}" +
                                   (ergebnis.DatenbankKopie != null ? $"\n\nKopie der ganzen Datenbank vorher:\n{ergebnis.DatenbankKopie}" : ""),
                         "Abteilung komplett löschen", MessageBoxButton.OK, MessageBoxImage.Information);
            return true;
        }
        catch (InvalidOperationException f)
        {
            Meldung.Show(besitzer, Fehlerprotokoll.Verstaendlich(f), "Abteilung komplett löschen", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Abteilung komplett löschen", f);
            Meldung.Show(besitzer, "Das hat nicht geklappt, es ist nichts gelöscht:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                         "Abteilung komplett löschen", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        return false;
    }
}
