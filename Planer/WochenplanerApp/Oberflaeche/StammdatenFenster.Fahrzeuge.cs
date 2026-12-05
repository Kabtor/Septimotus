// =====================================================================
//  StammdatenFenster.Fahrzeuge.cs – Reiter "Fahrzeuge"
// =====================================================================
//  Links alle Fahrzeuge (entfernte nur mit Haken), rechts die Daten.
//  Knöpfe:
//    * Neu          leeres Formular; nach dem Speichern fragt das
//                   Programm, an welche eingeschränkten Anhänger/Geräte
//                   das neue Fahrzeug passt.
//    * Speichern    Änderungen übernehmen
//    * Versetzen …  an einen anderen Standort (Gruppe und das Kürzel
//                   vorne in der Bezeichnung wandern auf Wunsch mit)
//    * Ersetzen …   neues Fahrzeug statt des alten. Das alte wird
//                   inaktiv, alte Wochen behalten es. Auf Wunsch werden
//                   schon geplante Einträge ab einem Tag umgestellt und
//                   die "passt an"-Zuordnungen übernommen.
//    * Entfernen    aktiv = 0 (nicht löschen). Mit "auch entfernte
//                   zeigen" sieht man es wieder und kann es zurückholen
//                   oder, wenn es nie benutzt wurde, endgültig löschen.
//  VBA-Vergleich: das Blatt "Fahrzeuge" in den Grunddaten, nur dass
//  hier niemand Zeilen verschieben muss.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private FrameworkElement FahrzeugeBauen()
    {
        var waechter = NeuerWaechter("Fahrzeuge");   // "Änderungen speichern?" (1.75)
        var standorte = _db.LadeStandortWahl();
        var gruppen = _db.LadeFahrzeuggruppen();
        var gruppenWahl = gruppen.Select(g => new Stammwahl(g.Id, g.Name is { Length: > 0 } n ? $"{g.Kuerzel} ({n})" : g.Kuerzel)).ToList();
        var fahrer = _db.LadeAktiveMitarbeiterWahl();
        var klassen = _db.LadeFuehrerscheinklassen();
        var qualis = _db.LadeQualifikationWahl();
        List<FahrzeugDaten> alle = new();
        FahrzeugDaten? aktuell = null;   // null = neues Fahrzeug im Formular
        Button? kVersetzen = null, kErsetzen = null, kEntfernen = null, kLoeschen = null;

        // ---- Formular -------------------------------------------------
        var f = new Formular(this);
        var bezeichnung = f.Zeile("Bezeichnung", Textfeld(maxLaenge: 100),
            "So steht es in der Fahrzeugliste im Planer, z. B. „ME | Bühne X4 22m 718“. Vorne das Kürzel des Standorts.");
        var kennzeichen = f.Zeile("Kennzeichen", Textfeld(maxLaenge: 20), breite: 160);
        var standort = f.Zeile("Standort", Liste(MitNichts(standorte)), breite: 220);
        var gruppe = f.Zeile("Gruppe (Farbe)", Liste(MitNichts(gruppenWahl)),
            "Bestimmt Farbe und Reihenfolge in der Fahrzeugliste (NOR, SÜD, WES, Team).", 220);
        var primaer = f.Zeile("Primärer Fahrer", Liste(MitNichts(fahrer)),
            "Wer das Fahrzeug normalerweise fährt (darf auch bei mehreren Fahrzeugen stehen).", 220);
        var fuehrerschein = f.Zeile("Führerschein nötig", Liste(MitNichts(klassen)),
            "Hat der eingeteilte Mitarbeiter diese Klasse nicht, zeigt der Planer eine Warnung.", 120);
        var quali = f.Zeile("Fähigkeit nötig", Liste(MitNichts(qualis)),
            "z. B. Hebebühnen- oder Kranschein. Fehlt er beim Mitarbeiter, zeigt der Planer eine Warnung.", 260);
        var gewicht = f.Zeile("Zul. Gesamtgewicht (kg)", Textfeld(maxLaenge: 7), breite: 120);
        var hoehe = f.Zeile("Arbeitshöhe Bühne (m)", Textfeld(maxLaenge: 6), breite: 120);
        var kran = f.Zeile("Kran-Reichweite (m)", Textfeld(maxLaenge: 6), breite: 120);
        var allrad = f.Zeile("", Haken("Allrad"));
        var kupplung = f.Zeile("", Haken("Anhängerkupplung", false,
            "Für den Knopf „Nur mit Anhängerkupplung“ bei Anhänger/Geräte › Passt an diese Fahrzeuge."));
        var verfuegbar = f.Zeile("", Haken("Verfügbar", true, "Aus = z. B. in der Werkstatt oder bei der Prüfung. Wird es trotzdem eingeteilt, warnt der Planer."));
        var grund = new GrundFeld(this, f, verfuegbar, "fahrzeug");   // Grund + wer/wann (1.74)
        var sortierung = f.Zeile("Sortierung", Textfeld(maxLaenge: 6),
            "Reihenfolge innerhalb der Gruppe in der Fahrzeugliste (kleinere Zahl = weiter oben).", 120);
        var bemerkung = f.Zeile("Bemerkung", Textfeld(maxLaenge: 400, mehrzeilig: true));
        var merkmale = f.Zeile("Weitere Merkmale", Textfeld(mehrzeilig: true),
            "Eine Zeile je Merkmal, z. B. „Anhängerkupplung: ja“ oder „Seilwinde: 5 t“. Für alles, wofür es kein eigenes Feld gibt.");
        var info = Hinweis("");
        var passt = Hinweis("");
        // Bild rechts neben Kennzeichen … Sortierung, Bemerkung bleibt volle Breite (StammdatenFenster.Bild.cs)
        var bild = BildEinbauen(f, kennzeichen, sortierung, () => "Fahrzeug");
        bild.Geaendert = () => waechter.Merken();   // neues/entferntes Bild = ungespeicherte Änderung

        // Neues Fahrzeug: Gruppe passend zum Standort vorschlagen
        standort.SelectionChanged += (_, _) =>
        {
            if (aktuell == null && IdVon(gruppe) == null && standort.SelectedItem is Stammwahl { Id: > 0 } s
                && gruppen.FirstOrDefault(g => g.Name == s.Text) is { Id: > 0 } g)
                Waehle(gruppe, g.Id);
        };

        void Zeigen(FahrzeugDaten? d) => waechter.Laden(() => ZeigenInnen(d));
        void ZeigenInnen(FahrzeugDaten? d)
        {
            aktuell = d;
            bezeichnung.Text = d?.Bezeichnung ?? "";
            kennzeichen.Text = d?.Kennzeichen ?? "";
            Waehle(standort, d?.StandortId);
            Waehle(gruppe, d?.GruppeId);
            Waehle(primaer, d?.FahrerId);
            Waehle(fuehrerschein, d?.Fuehrerschein);
            Waehle(quali, d?.QualifikationId);
            gewicht.Text = d?.GewichtKg?.ToString() ?? "";
            hoehe.Text = KommaText(d?.ArbeitshoeheM);
            kran.Text = KommaText(d?.KranM);
            allrad.IsChecked = d?.Allrad ?? false;
            kupplung.IsChecked = d?.Anhaengerkupplung ?? false;
            bild.Setzen(d?.Bild);
            bild.AusschnittSetzen(d == null ? null : Sicher(() => _db.BildAusschnittLaden("fahrzeug", d.Id)));
            verfuegbar.IsChecked = d?.Verfuegbar ?? true;
            grund.Zeigen(d?.Id);
            sortierung.Text = d?.Sortierung.ToString() ?? "";
            bemerkung.Text = d?.Bemerkung ?? "";
            merkmale.Text = d == null ? "" : string.Join(Environment.NewLine,
                (Sicher(() => _db.LadeMerkmale(d.Id)) ?? new()).Select(m => string.IsNullOrEmpty(m.Wert) ? m.Name : $"{m.Name}: {m.Wert}"));
            info.Text = d == null ? "Neues Fahrzeug. Nach dem Speichern steht es sofort in der Fahrzeugliste im Planer."
                      : (d.Aktiv ? "" : "ENTFERNT. Steht nicht mehr in der Fahrzeugliste, alte Einträge behalten es. ")
                        + (d.Einsaetze == 0 ? "Noch in keinem Eintrag verwendet." : $"In {d.Einsaetze} Einträgen verwendet.");
            if (d == null) passt.Text = "";
            else
            {
                var namen = Sicher(() => _db.LadeAusruestungen()) ?? new();
                var dazu = namen.Where(a => a.Aktiv && a.PasstAn.Contains(d.Id)).Select(a => a.Bezeichnung).ToList();
                passt.Text = dazu.Count == 0
                    ? "Anhänger/Geräte, die nur an bestimmte Fahrzeuge passen: keins ist diesem Fahrzeug zugeordnet."
                    : "Zugeordnete Anhänger/Geräte: " + string.Join(", ", dazu);
            }
            KnoepfeSetzen();
        }

        FahrzeugDaten AusFormular(int id) => new(
            id, bezeichnung.Text.Trim(), Wert(kennzeichen), IdVon(standort), IdVon(gruppe), IdVon(primaer),
            TextVon(fuehrerschein), IdVon(quali), GanzeZahl(gewicht, "Gesamtgewicht"), allrad.IsChecked == true,
            Kommazahl(hoehe, "Arbeitshöhe"), Kommazahl(kran, "Kran-Reichweite"), Wert(bemerkung),
            verfuegbar.IsChecked == true,
            GanzeZahl(sortierung, "Sortierung") ?? (alle.Count == 0 ? 10 : alle.Max(x => x.Sortierung) + 10),
            aktuell?.Aktiv ?? true, Anhaengerkupplung: kupplung.IsChecked == true, Bild: bild.Datei);

        // ---- Liste ----------------------------------------------------
        var seite = new Seitenliste(this, "auch entfernte Fahrzeuge zeigen");
        void Fuellen(int? waehlen = null)
        {
            alle = Sicher(() => _db.LadeFahrzeuge()) ?? new();
            seite.Box.Items.Clear();
            foreach (var d in alle.Where(d => (d.Aktiv || seite.AuchAlte.IsChecked == true)
                                              && seite.Passt(d.Bezeichnung, d.Kennzeichen, d.Standort)))
                seite.Box.Items.Add(seite.Eintrag(this, d.Id, d.Bezeichnung,
                    string.Join(" · ", new[] { d.Kennzeichen, d.Standort, d.Verfuegbar ? null : "nicht verfügbar" }.Where(t => !string.IsNullOrEmpty(t))),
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
            kVersetzen!.IsEnabled = vorhanden && aktuell!.Aktiv;
            kErsetzen!.IsEnabled = vorhanden && aktuell!.Aktiv;
            kEntfernen!.IsEnabled = vorhanden;
            kEntfernen.Content = vorhanden && !aktuell!.Aktiv ? "Wieder aufnehmen" : "Entfernen";
            kLoeschen!.Visibility = vorhanden && !aktuell!.Aktiv && aktuell.Einsaetze == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        knoepfe.Children.Add(Knopf("＋ Neu", () => { if (!waechter.Fragen()) return; seite.Box.SelectedItem = null; Zeigen(null); bezeichnung.Focus(); },
                                   "Neues Fahrzeug anlegen"));
        knoepfe.Children.Add(HauptKnopf("Speichern", () =>
        {
            bool neu = aktuell == null;
            int id = 0;
            if (!Sicher(() =>
                {
                    id = _db.FahrzeugSpeichern(AusFormular(aktuell?.Id ?? 0));
                    grund.Speichern(id);
                    _db.BildAusschnittSpeichern("fahrzeug", id, bild.Ausschnitt);
                    // "Name: Wert" je Zeile; ohne Doppelpunkt = nur der Name
                    _db.MerkmaleSetzen(id, merkmale.Text.Split('\n').Select(z => z.Trim()).Where(z => z.Length > 0)
                        .Select(z => z.IndexOf(':') is int i and > 0 ? (z[..i].Trim(), (string?)z[(i + 1)..].Trim()) : (z, (string?)null)));
                })) return;
            Gespeichert();
            if (neu) NeuesFahrzeugZuordnen(id, bezeichnung.Text.Trim());
            Fuellen(id);
        }, "Änderungen übernehmen (Strg + S geht nicht, bitte diesen Knopf)"));
        kVersetzen = Knopf("Versetzen …", () =>
        {
            if (aktuell is not { } alt) return;
            if (FahrzeugVersetzen(alt, standorte, gruppen) is int id) Fuellen(id);
        }, "An einen anderen Standort");
        kErsetzen = Knopf("Ersetzen …", () =>
        {
            if (aktuell is not { } alt) return;
            FahrzeugDaten neu;
            try { neu = AusFormular(alt.Id); } catch (Exception ex) { Fehler(ex); return; }
            if (FahrzeugErsetzen(alt, neu) is int id) Fuellen(id);
        }, "Neues Fahrzeug statt des alten (das alte bleibt für alte Wochen erhalten)");
        kEntfernen = Knopf("Entfernen", () =>
        {
            if (aktuell is not { } d) return;
            if (d.Aktiv && !FrageMit("Entfernen", $"„{d.Bezeichnung}“ entfernen?\n\nEs steht dann nicht mehr in der Fahrzeugliste. " +
                                  "Alte Einträge behalten das Fahrzeug. Über „auch entfernte zeigen“ kann man es zurückholen.")) return;
            if (!Sicher(() => _db.FahrzeugAktiv(d.Id, !d.Aktiv))) return;
            Gespeichert();
            if (d.Aktiv && seite.AuchAlte.IsChecked != true) seite.AuchAlte.IsChecked = true;
            Fuellen(d.Id);
        });
        kLoeschen = GefahrKnopf("Endgültig löschen", () =>
        {
            if (aktuell is not { } d || !FrageMit("Endgültig löschen", $"„{d.Bezeichnung}“ endgültig löschen? Das geht nicht rückgängig.")) return;
            bool ok = false;
            if (!Sicher(() => ok = _db.FahrzeugLoeschen(d.Id))) return;
            if (!ok) { Meldung.Show(this, "Das Fahrzeug wird noch in einem Eintrag oder einer Serie verwendet und bleibt deshalb erhalten (nur entfernt).", "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            Gespeichert();
            Fuellen();
            Zeigen(null);
        }, "Nur bei entfernten Fahrzeugen, die nie verwendet wurden (z. B. aus Versehen angelegt)");
        knoepfe.Children.Add(kVersetzen);
        knoepfe.Children.Add(kErsetzen);
        knoepfe.Children.Add(kEntfernen);
        knoepfe.Children.Add(kLoeschen);

        inhalt.Children.Add(info);
        inhalt.Children.Add(f.Gitter);
        inhalt.Children.Add(passt);
        inhalt.Children.Add(Hinweis("Welche Anhänger und Geräte an das Fahrzeug passen, stellt man im Reiter „Anhänger und Geräte“ ein."));

        Fuellen();
        // Aus dem Planer per Rechtsklick auf ein Fahrzeug geöffnet (1.76): gleich dieses zeigen
        if (_startFahrzeug is int start && alle.Any(f => f.Id == start)) seite.Waehle(start);
        else if (seite.Box.Items.Count > 0) seite.Box.SelectedIndex = 0; else Zeigen(null);
        _startFahrzeug = null;
        _fahrzeugWaehlen = id =>
        {
            if (seite.GewaehlteId == id) return;
            if (alle.FirstOrDefault(f => f.Id == id) is { Aktiv: false }) { seite.AuchAlte.IsChecked = true; Fuellen(seite.GewaehlteId); }
            seite.Waehle(id);
        };
        return ZweiTeile(seite.Teil, rechts);
    }

    /// <summary>
    /// Nach dem Anlegen: Gibt es Anhänger/Geräte, die nur an bestimmte Fahrzeuge passen?
    /// Dann fragen, ob das neue Fahrzeug dazugehört (aus dem Datenbankmodell).
    /// </summary>
    private void NeuesFahrzeugZuordnen(int fahrzeugId, string name)
    {
        var eingeschraenkt = (Sicher(() => _db.LadeAusruestungen()) ?? new()).Where(a => a.Aktiv && a.PasstAn.Count > 0).ToList();
        if (eingeschraenkt.Count == 0) return;
        var haken = eingeschraenkt.Select(a => (a, Haken($"{a.Bezeichnung} ({a.Art})"))).ToList();
        var stapel = new StackPanel();
        foreach (var (_, h) in haken) stapel.Children.Add(h);
        if (!Dialog("Neues Fahrzeug", $"Diese Anhänger und Geräte passen nur an bestimmte Fahrzeuge. Passt „{name}“ dazu? " +
                                      "Anhaken, was passt; der Rest bleibt wie er ist.",
                    new[] { ("Passt an:", (FrameworkElement)stapel) }, okText: "Übernehmen")) return;
        Sicher(() =>
        {
            foreach (var (a, h) in haken.Where(x => x.Item2.IsChecked == true)) _db.PasstAnHinzufuegen(a.Id, fahrzeugId);
        });
    }

    /// <summary>Versetzen: neuer Standort, auf Wunsch Gruppe und Kürzel vorne in der Bezeichnung mit.</summary>
    private int? FahrzeugVersetzen(FahrzeugDaten alt, List<Stammwahl> standorte,
                                   List<(int Id, string Kuerzel, string? Name)> gruppen)
    {
        var ziel = Liste(standorte.Where(s => s.Id != alt.StandortId).Cast<object>());
        if (ziel.Items.Count > 0) ziel.SelectedIndex = 0;
        var mit = Haken("Gruppe (Farbe) und Kürzel in der Bezeichnung anpassen", true,
                        "z. B. aus „WES | Bühne 7“ wird „NOR | Bühne 7“");
        if (!Dialog("Fahrzeug versetzen", $"„{alt.Bezeichnung}“ an einen anderen Standort.\n\n" +
                    "Hinweis: Das Fahrzeug bleibt dasselbe. Auch in alten Wochen steht dann die neue Bezeichnung. " +
                    "Soll alt und neu getrennt bleiben, besser „Ersetzen …“ nehmen.",
                    new (string, FrameworkElement)[] { ("Neuer Standort", ziel), ("", mit) },
                    () => ziel.SelectedItem == null ? "Bitte einen Standort wählen." : null, "Versetzen")) return null;

        var neuerOrt = (Stammwahl)ziel.SelectedItem;
        var neu = alt with { StandortId = neuerOrt.Id };
        if (mit.IsChecked == true && gruppen.FirstOrDefault(g => g.Name == neuerOrt.Text) is { Id: > 0 } g)
        {
            string? altKuerzel = gruppen.FirstOrDefault(x => x.Id == alt.GruppeId).Kuerzel;
            string bez = alt.Bezeichnung;
            if (altKuerzel != null && bez.StartsWith(altKuerzel + " |", StringComparison.OrdinalIgnoreCase))
                bez = g.Kuerzel + bez[altKuerzel.Length..];
            neu = neu with { GruppeId = g.Id, Bezeichnung = bez };
        }
        if (!Sicher(() => _db.FahrzeugSpeichern(neu))) return null;
        Gespeichert();
        return alt.Id;
    }

    /// <summary>Ersetzen: neue Zeile, altes Fahrzeug inaktiv; auf Wunsch Einträge ab einem Tag umstellen.</summary>
    private int? FahrzeugErsetzen(FahrzeugDaten alt, FahrzeugDaten vorlage)
    {
        var bez = Textfeld(vorlage.Bezeichnung, 100);
        var kenn = Textfeld("", 20);
        kenn.ToolTip = "Kennzeichen des neuen Fahrzeugs";
        var zuordnen = Haken("Zuordnungen zu Anhängern/Geräten übernehmen", true);
        var umstellen = Haken("Schon geplante Einträge umstellen ab", true,
                              "Einträge mit dem alten Fahrzeug ab diesem Tag bekommen das neue (auch Serien).");
        var ab = Textfeld(Datumshilfe.Anzeige(_heute()));
        umstellen.Click += (_, _) => ab.IsEnabled = umstellen.IsChecked == true;
        DateOnly abTag = _heute();

        if (!Dialog("Fahrzeug ersetzen",
                    $"Statt „{alt.Bezeichnung}“ kommt ein neues Fahrzeug. Die übrigen Daten (Standort, Fahrer, Führerschein …) " +
                    "werden vom Formular übernommen und lassen sich danach ändern. Das alte Fahrzeug wird entfernt, " +
                    "alte Wochen zeigen es weiter.",
                    new (string, FrameworkElement)[]
                    {
                        ("Neue Bezeichnung", bez), ("Neues Kennzeichen", kenn), ("", zuordnen), ("", umstellen), ("", Datumsfeld(ab))
                    },
                    () =>
                    {
                        if (string.IsNullOrWhiteSpace(bez.Text)) return "Bitte eine Bezeichnung eintragen.";
                        if (umstellen.IsChecked == true) abTag = DatumVon(ab, "ab") ?? _heute();
                        return null;
                    }, "Ersetzen")) return null;

        int neuId = 0, umgestellt = 0;
        if (!Sicher(() =>
            {
                neuId = _db.FahrzeugErsetzen(alt.Id, vorlage with { Bezeichnung = bez.Text.Trim(), Kennzeichen = Wert(kenn) },
                                             zuordnen.IsChecked == true);
                if (umstellen.IsChecked == true) umgestellt = _db.FahrzeugUmstellen(alt.Id, neuId, abTag);
            })) return null;
        Gespeichert();
        Meldung.Show(this, $"„{bez.Text.Trim()}“ ist angelegt, das alte Fahrzeug ist entfernt." +
                           (umstellen.IsChecked == true ? $"\n\n{umgestellt} Einträge ab {Datumshilfe.Anzeige(abTag)} haben jetzt das neue Fahrzeug." : ""),
                     "Fahrzeug ersetzt", MessageBoxButton.OK, MessageBoxImage.Information);
        return neuId;
    }
}
