// =====================================================================
//  StammdatenFenster.Ausruestung.cs – Reiter "Anhänger und Geräte"
// =====================================================================
//  Anhänger und Spezialgeräte (Überbrückungsgerät, kleines Aggregat ...)
//  pflegt der Einteiler hier selbst. Im Planer hängt man sie dann per
//  Rechtsklick auf die Fahrzeugzelle an ein Fahrzeug
//  (HauptFenster.Ausruestung.cs); sie erscheinen unter dem Fahrzeug.
//
//  "Passt an": Ist kein Fahrzeug angehakt, passt es an jedes. Sonst nur
//  an die angehakten; ein anderes Fahrzeug gibt im Planer eine Warnung
//  (keine Sperre). Gerechnet wird nichts (keine Zuglast o. Ä.).
//  Führerschein und Schein: fehlt beim eingeteilten Mitarbeiter etwas,
//  zeigt der Planer ebenfalls eine Warnung.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private static readonly string[] Arten = { "Anhänger", "Gerät" };

    private FrameworkElement AusruestungBauen()
    {
        var waechter = NeuerWaechter("Anhänger und Geräte");   // "Änderungen speichern?" (1.75)
        var standorte = _db.LadeStandortWahl();
        var klassen = _db.LadeFuehrerscheinklassen();
        var qualis = _db.LadeQualifikationWahl();
        var fahrzeuge = _db.LadeFahrzeuge().Where(f => f.Aktiv).ToList();
        List<AusruestungDaten> alle = new();
        AusruestungDaten? aktuell = null;
        Button? kEntfernen = null, kLoeschen = null;

        // ---- Formular -------------------------------------------------
        var f = new Formular(this);
        var bezeichnung = f.Zeile("Bezeichnung", Textfeld(maxLaenge: 100),
            "So steht es im Planer unter dem Fahrzeug, z. B. „ME | Anhänger Kabeltrommel“.");
        var art = f.Zeile("Art", Liste(Arten), breite: 160);
        var kennzeichen = f.Zeile("Kennzeichen", Textfeld(maxLaenge: 20), "nur bei Anhängern", 160);
        var standort = f.Zeile("Standort", Liste(MitNichts(standorte)), breite: 220);
        var fuehrerschein = f.Zeile("Führerschein nötig", Liste(MitNichts(klassen)),
            "Mindestens nötige Klasse, z. B. BE. Bei Anhängern prüft der Planer zusätzlich: Fahrzeugklasse plus E (C-Lkw + Anhänger = CE).", 120);
        var klein = f.Zeile("", Haken("Bis 750 kg, ohne BE", false,
            "Kleiner Anhänger bis 750 kg: kein E-Führerschein nötig (auch kein C1E/CE). Sonst gilt: Klasse des Fahrzeugs plus E (Pkw B → BE, C1 → C1E, C → CE). Der Planer prüft das automatisch."));
        var quali = f.Zeile("Fähigkeit nötig", Liste(MitNichts(qualis)),
            "z. B. „Überbrückungsgerät (Team)“. Fehlt sie beim Mitarbeiter, zeigt der Planer eine Warnung.", 260);
        var verfuegbar = f.Zeile("", Haken("Verfügbar", true, "Aus = z. B. in Reparatur oder bei der Prüfung. Im Planer gibt es dann eine Warnung."));
        var grund = new GrundFeld(this, f, verfuegbar, "ausruestung");   // Grund + wer/wann (1.74)
        var sortierung = f.Zeile("Sortierung", Textfeld(maxLaenge: 6), "Reihenfolge in der Auswahl im Planer", 120);
        var bemerkung = f.Zeile("Bemerkung", Textfeld(maxLaenge: 400, mehrzeilig: true));
        var info = Hinweis("");
        // Bild rechts neben Art … Bemerkung (StammdatenFenster.Bild.cs)
        var bild = BildEinbauen(f, art, sortierung, () => (art.SelectedItem as string) == "Anhänger" ? "Anhaenger" : "Geraet");
        bild.Geaendert = () => waechter.Merken();   // neues/entferntes Bild = ungespeicherte Änderung
        art.SelectionChanged += (_, _) => klein.IsEnabled = kennzeichen.IsEnabled = (art.SelectedItem as string) == "Anhänger";

        // "Passt an": alle aktiven Fahrzeuge als Haken, in zwei Spalten, nach Standort
        var passtHaken = new Dictionary<int, CheckBox>();
        var passtGitter = new UniformGrid { Columns = 2 };
        foreach (var fz in fahrzeuge)
        {
            var h = Haken(fz.Bezeichnung, tipp: fz.Kennzeichen);
            h.Margin = new Thickness(0, 1, 10, 1);
            passtHaken[fz.Id] = h;
            passtGitter.Children.Add(h);
        }
        var passtText = Hinweis("");
        void PasstTextSetzen()
        {
            int n = passtHaken.Values.Count(h => h.IsChecked == true);
            passtText.Text = n == 0 ? "Kein Fahrzeug angehakt: passt an jedes Fahrzeug."
                                    : $"Passt nur an {n} Fahrzeug(e). Ein anderes Fahrzeug gibt im Planer eine Warnung.";
        }
        foreach (var h in passtHaken.Values) h.Click += (_, _) => PasstTextSetzen();

        void Zeigen(AusruestungDaten? d) => waechter.Laden(() => ZeigenInnen(d));
        void ZeigenInnen(AusruestungDaten? d)
        {
            aktuell = d;
            bezeichnung.Text = d?.Bezeichnung ?? "";
            art.SelectedItem = d?.Art ?? "Anhänger";
            kennzeichen.Text = d?.Kennzeichen ?? "";
            kennzeichen.IsEnabled = klein.IsEnabled = (art.SelectedItem as string) == "Anhänger";
            klein.IsChecked = d?.KleinOhneE == true;
            Waehle(standort, d?.StandortId);
            Waehle(fuehrerschein, d?.Fuehrerschein);
            Waehle(quali, d?.QualifikationId);
            verfuegbar.IsChecked = d?.Verfuegbar ?? true;
            grund.Zeigen(d?.Id);
            sortierung.Text = d?.Sortierung.ToString() ?? "";
            bemerkung.Text = d?.Bemerkung ?? "";
            bild.Setzen(d?.Bild);
            bild.AusschnittSetzen(d == null ? null : Sicher(() => _db.BildAusschnittLaden("ausruestung", d.Id)));
            foreach (var (id, h) in passtHaken) h.IsChecked = d?.PasstAn.Contains(id) == true;
            PasstTextSetzen();
            info.Text = d == null ? "Neuer Anhänger bzw. neues Gerät. Danach im Planer: Rechtsklick auf die Fahrzeugzelle › Anhänger / Gerät."
                      : (d.Aktiv ? "" : "ENTFERNT. Steht nicht mehr in der Auswahl im Planer, alte Einträge behalten es. ")
                        + (d.Einsaetze == 0 ? "Noch in keinem Eintrag verwendet." : $"In {d.Einsaetze} Einträgen verwendet.");
            KnoepfeSetzen();
        }

        AusruestungDaten AusFormular(int id) => new(
            id, bezeichnung.Text.Trim(), art.SelectedItem as string ?? "Gerät",
            (art.SelectedItem as string) == "Anhänger" ? Wert(kennzeichen) : null,
            IdVon(standort), TextVon(fuehrerschein), IdVon(quali), Wert(bemerkung), verfuegbar.IsChecked == true,
            GanzeZahl(sortierung, "Sortierung") ?? (alle.Count == 0 ? 10 : alle.Max(x => x.Sortierung) + 10),
            aktuell?.Aktiv ?? true,
            passtHaken.Where(p => p.Value.IsChecked == true).Select(p => p.Key)
                      // Zuordnungen zu entfernten Fahrzeugen bleiben erhalten
                      .Concat(aktuell?.PasstAn.Where(id2 => !passtHaken.ContainsKey(id2)) ?? Enumerable.Empty<int>())
                      .ToList(),
            KleinOhneE: (art.SelectedItem as string) == "Anhänger" && klein.IsChecked == true, Bild: bild.Datei);

        // ---- Liste ----------------------------------------------------
        var seite = new Seitenliste(this, "auch entfernte zeigen");
        void Fuellen(int? waehlen = null)
        {
            alle = Sicher(() => _db.LadeAusruestungen()) ?? new();
            seite.Box.Items.Clear();
            foreach (var d in alle.Where(d => (d.Aktiv || seite.AuchAlte.IsChecked == true)
                                              && seite.Passt(d.Bezeichnung, d.Art, d.Kennzeichen, d.Standort)))
                seite.Box.Items.Add(seite.Eintrag(this, d.Id, d.Bezeichnung,
                    string.Join(" · ", new[] { d.Art, d.Kennzeichen, d.Standort, d.Verfuegbar ? null : "nicht verfügbar",
                                               d.PasstAn.Count > 0 ? $"passt an {d.PasstAn.Count} Fz." : null }
                                       .Where(t => !string.IsNullOrEmpty(t))),
                    !d.Aktiv));
            seite.Waehle(waehlen);
        }
        seite.Neu = () => Fuellen(seite.GewaehlteId);
        seite.Box.SelectionChanged += (_, _) =>
        {
            if (!waechter.Wechseln(seite)) return;
            if (seite.GewaehlteId is int id && alle.FirstOrDefault(d => d.Id == id) is { } d) Zeigen(d);
        };

        // ---- Knöpfe ---------------------------------------------------
        var (rechts, knoepfe, inhalt) = RechteSeite();
        waechter.Knoepfe = knoepfe;
        waechter.Beobachten(inhalt);
        void KnoepfeSetzen()
        {
            bool vorhanden = aktuell != null;
            kEntfernen!.IsEnabled = vorhanden;
            kEntfernen.Content = vorhanden && !aktuell!.Aktiv ? "Wieder aufnehmen" : "Entfernen";
            kLoeschen!.Visibility = vorhanden && !aktuell!.Aktiv && aktuell.Einsaetze == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        knoepfe.Children.Add(Knopf("＋ Neu", () => { if (!waechter.Fragen()) return; seite.Box.SelectedItem = null; Zeigen(null); bezeichnung.Focus(); },
                                   "Neuen Anhänger oder neues Gerät anlegen"));
        knoepfe.Children.Add(HauptKnopf("Speichern", () =>
        {
            int id = 0;
            if (!Sicher(() => { id = _db.AusruestungSpeichern(AusFormular(aktuell?.Id ?? 0)); grund.Speichern(id);
                                 _db.BildAusschnittSpeichern("ausruestung", id, bild.Ausschnitt); })) return;
            Gespeichert();
            Fuellen(id);
        }));
        kEntfernen = Knopf("Entfernen", () =>
        {
            if (aktuell is not { } d) return;
            if (d.Aktiv && !FrageMit("Entfernen", $"„{d.Bezeichnung}“ entfernen?\n\nEs steht dann nicht mehr in der Auswahl im Planer. " +
                                  "Alte Einträge behalten es.")) return;
            if (!Sicher(() => _db.AusruestungAktiv(d.Id, !d.Aktiv))) return;
            Gespeichert();
            if (d.Aktiv) seite.AuchAlte.IsChecked = true;
            Fuellen(d.Id);
        });
        kLoeschen = GefahrKnopf("Endgültig löschen", () =>
        {
            if (aktuell is not { } d || !FrageMit("Endgültig löschen", $"„{d.Bezeichnung}“ endgültig löschen? Das geht nicht rückgängig.")) return;
            bool ok = false;
            if (!Sicher(() => ok = _db.AusruestungLoeschen(d.Id))) return;
            if (!ok) { Meldung.Show(this, "Wird noch in einem Eintrag verwendet und bleibt deshalb erhalten (nur entfernt).", "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            Gespeichert();
            Fuellen();
            Zeigen(null);
        }, "Nur bei entfernten, die nie verwendet wurden");
        knoepfe.Children.Add(kEntfernen);
        knoepfe.Children.Add(kLoeschen);

        inhalt.Children.Add(info);
        inhalt.Children.Add(f.Gitter);
        inhalt.Children.Add(Ueberschrift("Passt an diese Fahrzeuge"));
        inhalt.Children.Add(passtText);
        // Ein Knopf, der bei jedem Druck weiterschaltet (Wunsch 28.11.2026):
        //   keins angehakt (= passt an jedes) -> nur Fahrzeuge mit Anhängerkupplung -> alle angehakt -> keins ...
        // "Alle" ist zwar dasselbe wie "keins", aber praktisch, um danach nur ein paar wegzunehmen.
        int umschalter = 0;
        var mitKupplung = fahrzeuge.Where(fz => fz.Anhaengerkupplung).Select(fz => fz.Id).ToHashSet();
        string[] knopfText = { "Keins (= an jedes)", "Nur mit Anhängerkupplung", "Alle anhaken" };
        Button? schalter = null;
        schalter = Knopf(knopfText[0], () =>
        {
            foreach (var (id, h) in passtHaken)
                h.IsChecked = umschalter switch { 0 => false, 1 => mitKupplung.Contains(id), _ => true };
            PasstTextSetzen();
            if (umschalter == 1 && mitKupplung.Count == 0)
                passtText.Text = "Bei keinem Fahrzeug ist eine Anhängerkupplung angehakt (Reiter Fahrzeuge). Darum ist keins angehakt.";
            umschalter = (umschalter + 1) % 3;
            schalter!.Content = knopfText[umschalter];
        }, "Jeder Druck schaltet weiter: keins (= passt an jedes) › nur Fahrzeuge mit Anhängerkupplung › alle");
        schalter.HorizontalAlignment = HorizontalAlignment.Left;
        inhalt.Children.Add(schalter);
        inhalt.Children.Add(passtGitter);

        Fuellen();
        if (seite.Box.Items.Count > 0) seite.Box.SelectedIndex = 0; else Zeigen(null);
        return ZweiTeile(seite.Teil, rechts);
    }
}
