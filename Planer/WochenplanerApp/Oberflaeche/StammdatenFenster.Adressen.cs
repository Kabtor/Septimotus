// =====================================================================
//  StammdatenFenster.Adressen.cs – Knopf „E-Mail-Adressen holen …“
// =====================================================================
//  Für alle aktuellen Mitarbeiter mit Windows-Kennung, aber ohne E-Mail,
//  sucht das Programm die Adresse (AdressBuch.cs) und trägt sie ein.
//  Von Hand eingetragene Adressen bleiben unverändert.
//  Danach zeigt eine Liste, was gefunden wurde, zum Kontrollieren.
// =====================================================================

using System.Windows;
using System.Windows.Input;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Adressen suchen und eintragen. true = mindestens eine eingetragen.</summary>
    private bool AdressenHolen()
    {
        var offen = Sicher(() => _db.MitarbeiterOhneEmail());
        if (offen == null) return false;
        if (offen.Count == 0)
        {
            Meldung.Show(this, "Alle aktuellen Mitarbeiter mit Windows-Kennung haben schon eine E-Mail-Adresse.",
                         "E-Mail-Adressen", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }

        var gefunden = new List<string>();
        var nicht = new List<string>();
        Mouse.OverrideCursor = Cursors.Wait;   // Sanduhr, die Suche kann ein paar Sekunden dauern
        try
        {
            foreach (var (id, name, kid) in offen)
            {
                string? adresse = AdressBuch.Suchen(kid, out string? quelle);
                bool eingetragen = false;
                if (adresse != null) Sicher(() => { eingetragen = _db.EmailEintragenWennLeer(id, adresse); });
                if (eingetragen)
                    gefunden.Add($"{name} ({kid}): {adresse}   [{quelle}]");
                else nicht.Add($"{name} ({kid})");
            }
        }
        finally { Mouse.OverrideCursor = null; }

        string text = gefunden.Count > 0
            ? $"Eingetragen ({gefunden.Count}):\n" + string.Join("\n", gefunden)
            : "Keine Adresse gefunden.";
        if (nicht.Count > 0)
            text += $"\n\nNicht gefunden ({nicht.Count}), bitte von Hand eintragen:\n" + string.Join("\n", nicht);
        if (gefunden.Count > 0) text += "\n\nBitte kurz kontrollieren. Falsche Adressen einfach im Feld „E-Mail“ ändern.";
        Meldung.Show(this, text, "E-Mail-Adressen", MessageBoxButton.OK,
                     gefunden.Count > 0 ? MessageBoxImage.Information : MessageBoxImage.Warning);
        return gefunden.Count > 0;
    }
}
