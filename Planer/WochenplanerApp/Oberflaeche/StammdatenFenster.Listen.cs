// =====================================================================
//  StammdatenFenster.Listen.cs – Reiter "Org-Werte", "Rollen und
//  Rechte", "Standorte und Gruppen"
// =====================================================================
//  Diese Listen sind alle gleich aufgebaut (Liste links, Formular
//  rechts, Neu/Speichern/Ausblenden/Löschen). Darum gibt es EINEN
//  Baustein (ListenReiter), dem man nur sagt, welche Felder es gibt.
//  Die Tabellen selbst stehen in PlanerDatenbank.Listen.cs.
//
//    * Org-Werte: Kürzel in der Spalte "Org", Farben in der Zelle und
//      für den Namen (z. B. Abwesend grau, Sonderdienst blau fett), "zählt als
//      abwesend", "AV-Liste", "Team", Zähler.
//    * Rollen und Rechte: Gruppe im Plan, Namensfarbe, Rechte als Haken.
//    * Standorte und Gruppen: Standorte, Abschnitte im Plan (Farbe,
//      Reihenfolge), Fahrzeuggruppen (Farbe in der Fahrzeugliste) und
//      die Werte der Spalte "Erledigt?".
//
//  Gelöscht wird nur, was nirgends verwendet wird; sonst ausblenden.
//  VBA-Vergleich: die kleinen Tabellen in "Grunddaten" (Kürzel mit
//  Farbe), deren Farben früher die bedingte Formatierung gesteuert haben.
// =====================================================================

using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private enum FeldArt { Text, Zahl, Farbe, JaNein, Wahl }

    /// <summary>Ein Feld im Formular. Wahl: Liste aus (Wert in der Datenbank, angezeigter Text).</summary>
    private sealed record ListenFeld(string Spalte, string Beschriftung, FeldArt Art, string? Tipp = null,
                                     IReadOnlyList<(object? Wert, string Text)>? Wahl = null, int MaxLaenge = 0);

    /// <summary>Werte, die das Programm im Code kennt: das Kürzel darf man nicht umbenennen.</summary>
    private static readonly Dictionary<string, string[]> Geschuetzt = new()
    {
        ["org"] = new[] { "AV", "Abwesend", "Urlaub", "Krank" },
        ["rolle"] = new[] { "Steuerer", "Ausbilder", "Auszubildender", "Monteur", "SB-Monteur" },
    };

    /// <summary>Baut einen Reiter für eine Liste aus PlanerDatenbank.Listen.</summary>
    /// <param name="titel">Text für den Listeneintrag (fett)</param>
    /// <param name="details">kleine Zeile darunter</param>
    /// <param name="zusatz">eigener Teil unter dem Formular (z. B. Rechte), bekommt die Id (null = neu)</param>
    /// <param name="zusatzSpeichern">wird nach dem Speichern mit der Id aufgerufen</param>
    private FrameworkElement ListenReiter(string tabelle, string einleitung, IReadOnlyList<ListenFeld> felder,
                                          Func<Dictionary<string, object?>, string> titel,
                                          Func<Dictionary<string, object?>, string?> details,
                                          Action<StackPanel, int?>? zusatz = null, Action<int>? zusatzSpeichern = null)
    {
        var waechter = NeuerWaechter(tabelle switch
        {
            "org" => "Org-Werte", "rolle" => "Rollen und Rechte", "standort" => "Standorte", "plangruppe" => "Plangruppen",
            "fahrzeuggruppe" => "Fahrzeuggruppen", "erledigt_status" => "Erledigt-Werte", _ => tabelle
        });   // "Änderungen speichern?" (1.75)
        var art = PlanerDatenbank.Listen[tabelle];
        List<Dictionary<string, object?>> alle = new();
        Dictionary<string, object?>? aktuell = null;
        Button? kAktiv = null, kLoeschen = null;

        // ---- Formular aus der Feldliste -------------------------------
        var f = new Formular(this, 200);
        var lesen = new Dictionary<string, Func<object?>>();
        var setzen = new Dictionary<string, Action<object?>>();
        TextBox? erstesFeld = null;
        foreach (var feld in felder)
        {
            switch (feld.Art)
            {
                case FeldArt.JaNein:
                {
                    var h = f.Zeile("", Haken(feld.Beschriftung, tipp: feld.Tipp));
                    lesen[feld.Spalte] = () => h.IsChecked == true ? 1 : 0;
                    setzen[feld.Spalte] = w => h.IsChecked = w != null && Convert.ToBoolean(w);
                    break;
                }
                case FeldArt.Wahl:
                {
                    var eintraege = feld.Wahl!.Select(w => w.Text).ToList();
                    var box = f.Zeile(feld.Beschriftung, Liste(eintraege), feld.Tipp, 240);
                    lesen[feld.Spalte] = () => box.SelectedIndex >= 0 ? feld.Wahl![box.SelectedIndex].Wert : null;
                    setzen[feld.Spalte] = w =>
                    {
                        int i = feld.Wahl!.ToList().FindIndex(x => Equals(Normal(x.Wert), Normal(w)));
                        box.SelectedIndex = i >= 0 ? i : 0;
                    };
                    break;
                }
                default:
                {
                    var tb = Textfeld(maxLaenge: feld.MaxLaenge);
                    erstesFeld ??= tb;
                    FrameworkElement element = feld.Art == FeldArt.Farbe ? Farbfeld(tb) : tb;
                    var zeile = f.Zeile(feld.Beschriftung, element, feld.Tipp, feld.Art == FeldArt.Zahl ? 100 : double.NaN);
                    if (feld.Art == FeldArt.Farbe) zeile.HorizontalAlignment = HorizontalAlignment.Left;
                    string name = feld.Beschriftung;
                    lesen[feld.Spalte] = feld.Art switch
                    {
                        FeldArt.Zahl => () => GanzeZahl(tb, name) ?? 0,
                        FeldArt.Farbe => () =>
                        {
                            string? w = Wert(tb);
                            if (w != null && !Regex.IsMatch(w, "^#[0-9A-Fa-f]{6}$"))
                                throw new InvalidOperationException($"„{name}“: Farbe bitte als #RRGGBB, z. B. #7030A0 (leer = keine).");
                            return w?.ToUpperInvariant();
                        },
                        _ => () => Wert(tb),
                    };
                    setzen[feld.Spalte] = w => tb.Text = w is null ? "" : Convert.ToString(w) ?? "";
                    break;
                }
            }
        }
        var info = Hinweis("");
        var zusatzTeil = new StackPanel();

        static object? Normal(object? w) => w switch { long l => (int)l, int i => i, string s => s, null => null, _ => w };

        void Zeigen(Dictionary<string, object?>? d) => waechter.Laden(() => ZeigenInnen(d));
        void ZeigenInnen(Dictionary<string, object?>? d)
        {
            aktuell = d;
            foreach (var feld in felder) setzen[feld.Spalte](d?.GetValueOrDefault(feld.Spalte));
            if (d == null)
                foreach (var feld in felder.Where(x => x.Spalte == "sortierung"))
                    setzen[feld.Spalte](alle.Count == 0 ? 10 : alle.Max(x => Convert.ToInt32(x.GetValueOrDefault("sortierung") ?? 0)) + 10);
            bool aktiv = d == null || Convert.ToBoolean(d["aktiv"] ?? 1);
            // Geschützte Kürzel: nicht umbenennen, nicht löschen (das Programm sucht nach genau diesem Wort)
            bool geschuetzt = d != null && art.Eindeutig != null && Geschuetzt.TryGetValue(tabelle, out var liste)
                              && liste.Contains(Convert.ToString(d.GetValueOrDefault(art.Eindeutig)));
            if (erstesFeld != null) erstesFeld.IsReadOnly = geschuetzt;
            info.Text = d == null ? "Neuer Eintrag."
                      : (aktiv ? "" : "AUSGEBLENDET. Steht nicht mehr zur Auswahl, alte Einträge behalten den Wert. ")
                        + (geschuetzt ? "Diesen Namen kennt das Programm, er lässt sich nicht umbenennen (Farben usw. schon)." : "");
            zusatzTeil.Children.Clear();
            zusatz?.Invoke(zusatzTeil, d == null ? null : Convert.ToInt32(d["id"]));
            kAktiv!.Visibility = art.HatAktiv && d != null ? Visibility.Visible : Visibility.Collapsed;
            kAktiv.Content = aktiv ? "Ausblenden" : "Wieder aufnehmen";
            kLoeschen!.IsEnabled = d != null && !geschuetzt;
        }

        // ---- Liste ----------------------------------------------------
        var seite = new Seitenliste(this, "auch ausgeblendete zeigen");
        if (!art.HatAktiv) seite.AuchAlte.Visibility = Visibility.Collapsed;
        void Fuellen(int? waehlen = null)
        {
            alle = Sicher(() => _db.LadeListe(tabelle)) ?? new();
            seite.Box.Items.Clear();
            foreach (var d in alle)
            {
                bool aktiv = Convert.ToBoolean(d["aktiv"] ?? 1);
                if (!aktiv && seite.AuchAlte.IsChecked != true) continue;
                string t = titel(d), z = details(d) ?? "";
                if (!seite.Passt(t, z)) continue;
                var eintrag = seite.Eintrag(this, Convert.ToInt32(d["id"]), t, z, !aktiv);
                // kleines Farbfeld vor dem Namen, wenn es eine Farbe gibt
                if ((d.GetValueOrDefault("farbe_hintergrund") ?? d.GetValueOrDefault("name_farbe_hintergrund")) is string farbe
                    && eintrag.Content is StackPanel sp)
                {
                    try
                    {
                        sp.Children.Insert(0, new Border
                        {
                            Height = 4, CornerRadius = new CornerRadius(2), Margin = new Thickness(0, 0, 0, 3),
                            Background = (System.Windows.Media.Brush)new System.Windows.Media.BrushConverter().ConvertFromString(farbe)!
                        });
                    }
                    catch { }
                }
                seite.Box.Items.Add(eintrag);
            }
            seite.Waehle(waehlen);
        }
        seite.Neu = () => Fuellen(seite.GewaehlteId);
        seite.Box.SelectionChanged += (_, _) =>
        {
            if (!waechter.Wechseln(seite)) return;
            if (seite.GewaehlteId is int id && alle.FirstOrDefault(d => Convert.ToInt32(d["id"]) == id) is { } d) Zeigen(d);
        };

        // ---- Knöpfe ---------------------------------------------------
        var (rechts, knoepfe, inhalt) = RechteSeite();
        waechter.Knoepfe = knoepfe;
        waechter.Beobachten(inhalt);
        knoepfe.Children.Add(Knopf("＋ Neu", () => { if (!waechter.Fragen()) return; seite.Box.SelectedItem = null; Zeigen(null); erstesFeld?.Focus(); }));
        knoepfe.Children.Add(HauptKnopf("Speichern", () =>
        {
            int id = aktuell == null ? 0 : Convert.ToInt32(aktuell["id"]);
            if (!Sicher(() =>
                {
                    var werte = felder.ToDictionary(x => x.Spalte, x => lesen[x.Spalte]());
                    id = _db.ListenZeileSpeichern(tabelle, id, werte);
                    zusatzSpeichern?.Invoke(id);
                })) return;
            Gespeichert();
            Fuellen(id);
        }));
        kAktiv = Knopf("Ausblenden", () =>
        {
            if (aktuell == null) return;
            int id = Convert.ToInt32(aktuell["id"]);
            bool aktiv = Convert.ToBoolean(aktuell["aktiv"] ?? 1);
            if (!Sicher(() => _db.ListenZeileAktiv(tabelle, id, !aktiv))) return;
            Gespeichert();
            if (aktiv) seite.AuchAlte.IsChecked = true;
            Fuellen(id);
        }, "Steht dann nicht mehr zur Auswahl; alte Einträge behalten den Wert");
        kLoeschen = Knopf("Löschen", () =>
        {
            if (aktuell == null || !FrageMit("Endgültig löschen", $"„{titel(aktuell)}“ löschen? Das geht nicht rückgängig.")) return;
            bool ok = false;
            if (!Sicher(() => ok = _db.ListenZeileLoeschen(tabelle, Convert.ToInt32(aktuell["id"])))) return;
            if (!ok)
            {
                Meldung.Show(this, "Wird noch verwendet und bleibt deshalb erhalten." +
                                   (art.HatAktiv ? " Stattdessen „Ausblenden“ nehmen." : ""), "Grunddaten",
                             MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            Gespeichert();
            Fuellen();
            Zeigen(null);
        }, "Nur wenn nichts mehr darauf zeigt");
        knoepfe.Children.Add(kAktiv);
        knoepfe.Children.Add(kLoeschen);

        inhalt.Children.Add(Hinweis(einleitung, 13));
        inhalt.Children.Add(info);
        inhalt.Children.Add(f.Gitter);
        inhalt.Children.Add(zusatzTeil);

        Fuellen();
        if (seite.Box.Items.Count > 0) seite.Box.SelectedIndex = 0; else Zeigen(null);
        return ZweiTeile(seite.Teil, rechts);
    }

    private static string? Feld(Dictionary<string, object?> d, string spalte) => Convert.ToString(d.GetValueOrDefault(spalte));
    private static bool Ja(Dictionary<string, object?> d, string spalte) => d.GetValueOrDefault(spalte) is { } w && Convert.ToBoolean(w);
    private static string Verbinden(params string?[] teile) => string.Join(" · ", teile.Where(t => !string.IsNullOrWhiteSpace(t)));

    // =================================================================
    //  Org-Werte
    // =================================================================
    private FrameworkElement OrgBauen() => ListenReiter("org",
        "Die Werte der Spalte „Org“ (AV, Mitarbeit, Abwesend, Kurs …). Neue Org = neuer Eintrag, ohne Programmänderung. " +
        "Farben: leer = keine eigene Farbe.",
        new ListenFeld[]
        {
            new("kuerzel", "Kürzel (steht in der Zelle)", FeldArt.Text, MaxLaenge: 20),
            new("beschreibung", "Beschreibung", FeldArt.Text, "Langer Text, z. B. im Tooltip", MaxLaenge: 200),
            new("farbe_hintergrund", "Zelle: Hintergrund", FeldArt.Farbe),
            new("farbe_schrift", "Zelle: Schrift", FeldArt.Farbe),
            new("fett", "Zelle fett", FeldArt.JaNein),
            new("name_farbe_hintergrund", "Name: Hintergrund", FeldArt.Farbe, "So sieht der NAME aus, wenn jemand an dem Tag diese Org hat"),
            new("name_farbe_schrift", "Name: Schrift", FeldArt.Farbe),
            new("name_fett", "Name fett", FeldArt.JaNein),
            new("ist_abwesend", "Zählt als abwesend (Urlaubsampel, Abwesenheitsplaner, Name blasser)", FeldArt.JaNein),
            new("ist_av", "Erscheint in der Auswahl „Gruppe“ (AV des Tages)", FeldArt.JaNein),
            new("ist_team", "Bildet ein Team", FeldArt.JaNein,
                "Alle, die am Tag diese Org haben, gehören zusammen: im Gruppenmodus untereinander, im Me-Modus mit dabei, " +
                "in der Ansicht Horizontal eine eigene Zeile, Tooltip über Org zeigt das ganze Team"),
            new("nur_steuerer", "Nur für Steuerer sichtbar (alle anderen sehen „Abwesend“, z. B. Urlaub, Krank)", FeldArt.JaNein),
            new("zaehler_art", "Zählt für den Zähler", FeldArt.Text,
                "Name des Zählers (z. B. „Sonderdienst“). Tage mit dieser Org zählen dafür, zu sehen im Skill Tree. Leer = zählt nicht.", MaxLaenge: 10),
            new("sortierung", "Sortierung", FeldArt.Zahl, "Reihenfolge in der Auswahlliste"),
        },
        d => Feld(d, "kuerzel") ?? "",
        d => Verbinden(Feld(d, "beschreibung"), Ja(d, "ist_abwesend") ? "abwesend" : null, Ja(d, "ist_av") ? "AV" : null, Ja(d, "ist_team") ? "Team" : null, Feld(d, "zaehler_art")));

    // =================================================================
    //  Rollen und Rechte
    // =================================================================
    private FrameworkElement RollenBauen()
    {
        var gruppen = (_db.LadeListe("plangruppe")).Where(g => Ja(g, "aktiv"))
                          .Select(g => ((object?)Convert.ToInt32(g["id"]), Feld(g, "name") ?? "")).Prepend((null, "– (bei ihrem Standort)")).ToList();
        var rechte = _db.LadeRechte();
        var haken = new Dictionary<string, CheckBox>();
        string wieSteuerer = (Sicher(() => _db.LadeEinstellungswerte()) ?? new()).GetValueOrDefault("rollen_wie_steuerer") ?? "";

        return ListenReiter("rolle",
            "Rollen entscheiden, in welcher Gruppe jemand im Plan steht und was die Person im Programm darf. " +
            "Wer welche Rolle hat, steht beim Mitarbeiter (mit Zeitraum)." + (_darfRollen ? "" : " Rechte ändern darf nur, wer das Recht „Rollen vergeben“ hat."),
            new ListenFeld[]
            {
                new("name", "Name", FeldArt.Text, MaxLaenge: 50),
                new("plangruppe_id", "Eigene Gruppe im Plan", FeldArt.Wahl, "z. B. Steuerer unter „Steuerung“. Leer = die Person steht bei ihrem Standort.", gruppen),
                new("prioritaet", "Priorität", FeldArt.Zahl, "Hat jemand mehrere Rollen mit eigener Gruppe, gewinnt die kleinere Zahl"),
                new("farbe_hintergrund", "Namensfarbe", FeldArt.Farbe, "Eigene Farbe für den Namen (z. B. Ausbilder gelb), leer = Farbe der Gruppe"),
                new("erscheint_im_plan", "Erscheint im Plan", FeldArt.JaNein, "Aus = z. B. reine Leser aus anderen Abteilungen"),
                new("sortierung", "Sortierung", FeldArt.Zahl),
            },
            d => Feld(d, "name") ?? "",
            d => Verbinden(gruppen.FirstOrDefault(g => Equals(g.Item1, d.GetValueOrDefault("plangruppe_id") is { } x ? Convert.ToInt32(x) : null)).Item2 is { } n && !n.StartsWith("–") ? "Gruppe " + n : null,
                           Ja(d, "erscheint_im_plan") ? null : "nicht im Plan"),
            (teil, id) =>
            {
                haken.Clear();
                teil.Children.Add(Ueberschrift("Rechte"));
                var vorhanden = id is int r ? Sicher(() => _db.LadeRollenRechte(r)) ?? new() : new HashSet<string> { "lesen" };
                // 1.269: Rechte der Rolle Administrator und die Admin-Rechte ändert nur ein Administrator
                bool adminRolle = vorhanden.Overlaps(AdminRechte);
                bool darfAdmin = DarfAdmin();   // einmal fragen, nicht für jeden Haken
                foreach (var (code, beschreibung) in rechte)
                {
                    var h = Haken(code, vorhanden.Contains(code), beschreibung);
                    h.IsEnabled = _darfRollen && (darfAdmin || (!adminRolle && !AdminRechte.Contains(code)));
                    if (beschreibung != null) h.Content = $"{(code == "stammdaten" ? "grunddaten" : code)}:  {beschreibung}";   // Schlüssel in der DB bleibt "stammdaten"
                    haken[code] = h;
                    teil.Children.Add(h);
                }
                if (wieSteuerer.Length > 0)
                    teil.Children.Add(Hinweis($"Einstellung „Rollen mit Steuerer-Rechten“ = {wieSteuerer}: diese Rollen bekommen beim Start " +
                                              "automatisch alle Rechte der Steuerer dazu (wegnehmen geht dort nicht dauerhaft)."));
            },
            id => { if (_darfRollen) _db.RollenRechteSetzen(id, haken.Where(h => h.Value.IsChecked == true).Select(h => h.Key)); });
    }

    // =================================================================
    //  Standorte und Gruppen (vier kleine Reiter in einem)
    // =================================================================
    private FrameworkElement StandorteBauen()
    {
        var innen = new TabControl { Background = System.Windows.Media.Brushes.Transparent, BorderThickness = new Thickness(0), Padding = new Thickness(0) };
        var stil = (Style)Application.Current.FindResource("DunklerReiter");
        var bauplaene = new Dictionary<TabItem, Func<FrameworkElement>>();
        void Teil(string titel, Func<FrameworkElement> bauen)
        {
            var item = new TabItem { Header = titel, Style = stil, FontSize = 13 };
            bauplaene[item] = bauen;
            innen.Items.Add(item);
        }
        void Zeigen()
        {
            if (innen.SelectedItem is TabItem { Content: null } item && bauplaene.TryGetValue(item, out var bauen))
                item.Content = Sicher(bauen) ?? new TextBlock { Text = "Konnte nicht geladen werden.", Foreground = _schrift };
        }

        Teil("Standorte", () => ListenReiter("standort",
            "Die Standorte der Abteilung. Mitarbeiter, Fahrzeuge und Infozeilen hängen daran.",
            new ListenFeld[]
            {
                new("name", "Name", FeldArt.Text, MaxLaenge: 50),
                new("kurzname", "Kurzname", FeldArt.Text, "Steht auf dem Haken unten rechts, z. B. NOR", MaxLaenge: 10),
                new("lagernummer", "Lagernummer", FeldArt.Text, "Wird bei manchen Designs neben dem Standort gezeigt", MaxLaenge: 20),
            },
            d => Feld(d, "name") ?? "", d => Verbinden(Feld(d, "kurzname"), Feld(d, "lagernummer"))));

        Teil("Gruppen im Plan", () =>
        {
            // 1.534: Rollen-Gruppen haben einen versteckten Info-Standort „… (Info)“ für ihre Infos
            var orte = _db.LadeStandortWahl(auchNurInfo: true).Select(s => ((object?)s.Id, s.Text)).Prepend((null, "– (Rollen-Gruppe)")).ToList();
            return ListenReiter("plangruppe",
                "Die Abschnitte im Tagesplan in dieser Reihenfolge und Farbe. Standort-Gruppen zeigen alle vom Standort; " +
                "Rollen-Gruppen (Steuerung, SB, Ausbildung) bekommen ihre Leute über die Rolle.",
                new ListenFeld[]
                {
                    new("name", "Name", FeldArt.Text, MaxLaenge: 50),
                    new("standort_id", "Standort", FeldArt.Wahl, null, orte),
                    new("farbe_hintergrund", "Farbe", FeldArt.Farbe, "Hintergrund der Zeilen dieser Gruppe"),
                    new("nach_standort_unterteilen", "Innerhalb der Gruppe nach Standort sortieren", FeldArt.JaNein, "z. B. Ausbildung NOR / Ausbildung WES"),
                    new("infozeile", "Infozeile", FeldArt.JaNein, "Jeden Tag eine Infozeile oben in der Gruppe (nur bei Gruppen mit Standort). Aus = keine leere Infozeile; vorhandene Infos bleiben sichtbar."),
                    new("sortierung", "Sortierung", FeldArt.Zahl, "Reihenfolge im Plan"),
                },
                d => Feld(d, "name") ?? "", d => orte.FirstOrDefault(o => Equals(o.Item1, d.GetValueOrDefault("standort_id") is { } x ? Convert.ToInt32(x) : null)).Item2);
        });

        Teil("Fahrzeuggruppen", () => ListenReiter("fahrzeuggruppe",
            "Das Kürzel vorne in der Fahrzeugbezeichnung (NOR, SÜD, WES, Team) mit Farbe und Reihenfolge in der Fahrzeugliste.",
            new ListenFeld[]
            {
                new("kuerzel", "Kürzel", FeldArt.Text, MaxLaenge: 10),
                new("name", "Name", FeldArt.Text, "Gleicher Name wie der Standort = beim Versetzen eines Fahrzeugs wird diese Gruppe vorgeschlagen", MaxLaenge: 50),
                new("farbe_hintergrund", "Farbe", FeldArt.Farbe),
                new("sortierung", "Sortierung", FeldArt.Zahl),
            },
            d => Feld(d, "kuerzel") ?? "", d => Feld(d, "name")));

        Teil("Erledigt-Werte", () => ListenReiter("erledigt_status",
            "Die Werte der Spalte „Erledigt?“ mit Farbe. „Neu planen“ = landet in der Liste zum Wieder-Einplanen.",
            new ListenFeld[]
            {
                new("symbol", "Symbol / Text", FeldArt.Text, MaxLaenge: 20),
                new("beschreibung", "Beschreibung", FeldArt.Text, MaxLaenge: 200),
                new("farbe_hintergrund", "Hintergrund", FeldArt.Farbe),
                new("farbe_schrift", "Schrift", FeldArt.Farbe),
                new("fett", "Fett", FeldArt.JaNein),
                new("ist_neu_planen", "Heißt „neu planen“", FeldArt.JaNein),
                new("sortierung", "Sortierung", FeldArt.Zahl),
            },
            d => Feld(d, "symbol") ?? "", d => Feld(d, "beschreibung")));

        innen.SelectedIndex = 0;
        // e.Handled: sonst meldet sich der innere Wechsel auch beim äußeren Reiter
        innen.SelectionChanged += (_, e) => { if (e.Source == innen) { Zeigen(); e.Handled = true; } };
        Zeigen();
        return innen;
    }
}
