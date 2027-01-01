// =====================================================================
//  StammdatenFenster.Einstellungen.cs – Reiter "Einstellungen"
// =====================================================================
//  Die Werte aus der Tabelle einstellung (gelten für ALLE Steuerer,
//  weil sie in der Datenbank stehen) als Formular, nach Themen sortiert:
//  Farben (mit Farbfeld und kleiner Farbauswahl), Urlaub, Aufträge und
//  OneDrive, Infozeilen, Allgemein. Darunter die Liste der
//  Qualifikationen (neue anlegen, nicht mehr gebrauchte ausblenden).
//  Was nur für DIESEN Rechner gilt (planer.einstellungen.json, z. B.
//  welche Datenbank), steht ganz unten mit einem Knopf zum Ordner.
//
//  Neue Einstellungen, die das Programm später braucht, erscheinen hier
//  von selbst (jede Zeile der Tabelle bekommt ein Feld).
//  VBA-Vergleich: die benannten Zellen im Blatt "Grunddaten" (G2, I2 ...).
// =====================================================================

using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Verständliche Namen für bekannte Schlüssel. Unbekannte zeigen den Schlüssel selbst.</summary>
    private static readonly Dictionary<string, string> EinstellungNamen = new(StringComparer.OrdinalIgnoreCase)
    {
        ["farbe_montag"] = "Montag", ["farbe_dienstag"] = "Dienstag", ["farbe_mittwoch"] = "Mittwoch",
        ["farbe_donnerstag"] = "Donnerstag", ["farbe_freitag"] = "Freitag", ["farbe_samstag"] = "Samstag",
        ["farbe_sonntag"] = "Sonntag", ["farbe_bereitschaft_name"] = "Name bei " + Erweiterungen.Dienst.Name,
        ["farbe_doppelbelegung"] = "Fahrzeug doppelt belegt",
        ["abrechnung_ordner"] = "Ordner zum Abrechnen", ["archiv_ordner"] = "Archiv (konventionell)", ["archiv_ordner_aus"] = "Archiv (Spezialteam)",
        ["farbe_fremdes_fahrzeug"] = "Fahrzeug anderer Abteilung",
        ["urlaub_stufen"] = "Ampel-Stufen (%)", ["urlaub_mindestens_da"] = "Mindestens da",
        ["aufbewahrung_jahre"] = "Löschfrist (Jahre)", ["automatik_wochen_voraus"] = "Automatik: Wochen voraus",
        ["test_datum"] = "Testdatum (leer = heute)", ["rollen_wie_steuerer"] = "Rollen mit Steuerer-Rechten",
        ["auftragsliste_datei"] = "Auftragsliste (Datei)", ["auftragsliste_produkt"] = "Produkt beim Übernehmen",
        ["bilder_ordner"] = "Ordner für Bilder (Fahrzeuge, Anhänger)",
        ["abteilung_bezeichnung"] = "Abteilung (oben in der Leiste)", ["logo_datei"] = "Logo (Datei, oben in der Leiste)",
        ["sta_kurztexte"] = "STA-Kurztexte", ["auftragsordner_bereiche"] = "Auftragsordner (Bereiche)",
        ["live_mitlesen"] = "Live mitlesen, was andere tippen",
        ["outlook_kalender_tage"] = "Outlook-Kalender: Tage im Voraus",
        ["gleichzeitig_fragen"] = "Nachfragen, wenn ein Kollege gleichzeitig in dieselbe leere Zeile eingetragen hat",
        ["team_qualifikation"] = "Qualifikation", ["team_name"] = "Name (Org-Wert)",
        ["auftragsordner_tiefe"] = "Ordnertiefe für die Suche", ["auftragsordner_min_ziffern"] = "Auftragsnummer ab Ziffern",
        ["haken_mitnehmen"] = "Haken „Anzeigen“: diese Gruppen mitzeigen",
        ["haken_infozeilen"] = "Haken „Anzeigen“: diese Infozeilen mitzeigen",
        ["geraetekalender_tage_zurueck"] = "Gerätekalender: Tage zurück",
        ["auftragspool_bereiche"] = "Auftragspool: Bereiche", ["auftragspool_download"] = "Auftragspool: Download-Ordner",
        ["auftragspool_steuerer"] = "Auftragspool: Steuerer", ["auftragspool_betriebsstellen"] = "Auftragspool: Betriebsstellen",
        // 1.702 (Anwender 26.12.2026: „Groß und klein schreibung … im Menü dürfen die Texte richtig sein auch mit äöüß“)
        ["auftragspool_bs_namen"] = "Auftragspool: Orte der Betriebsstellen",
        ["adresse_link_zusatz"] = "Adress-Links: Zusatz für die Kartensuche",
        ["fehlerprotokoll_ab"] = "Fehlerprotokolle ab (Datum)",
        ["rueckmeldung_ab"] = "Rückmeldung in Erledigt ab (Stichtag)",
        ["material_lager"] = "Material: Lager je Standort", ["material_ordner"] = "Material: Ordner für Bilder und Dokumente",
        ["stoerung_dispatcher"] = "Störung: Dispatcher („Benachrichtigt von“)",
        ["stoerung_an"] = "Störung: Mail „neue Störung“ an",
        ["stoerung_team"] = "Störung: Team im Betreff",
        ["stoerung_orte"] = "Störung: Orte und Kürzel je Betriebsstelle",
        ["andere_feiertage"] = "Automatik: Feiertage anderer Dienste mitzählen", ["regionen_bevorzugen"] = "Automatik: Regionen bevorzugen",
    };

    /// <summary>Diese Einstellungen sind reine Zahlen (wird beim Speichern geprüft).</summary>
    private static readonly HashSet<string> ZahlEinstellungen = new(StringComparer.OrdinalIgnoreCase)
    {
        "aufbewahrung_jahre", "automatik_wochen_voraus", "urlaub_mindestens_da", "outlook_kalender_tage", "auftragsordner_tiefe", "auftragsordner_min_ziffern",
        "geraetekalender_tage_zurueck"
    };

    /// <summary>
    /// 1.255: Ja/Nein-Einstellungen als Haken statt Textfeld (Wunsch 02.12.2026).
    /// Hinter dem Haken steht weiter das (unsichtbare) Textfeld mit "ja"/"nein",
    /// damit Speichern und "Änderungen speichern?" wie bei allen anderen Feldern laufen.
    /// </summary>
    private static readonly HashSet<string> JaNeinEinstellungen = new(StringComparer.OrdinalIgnoreCase)
    {
        "live_mitlesen", "gleichzeitig_fragen"
    };

    /// <summary>
    /// 1.529 (Wunsch 13.12.2026: seitliches Menü, thematisch sortiert): Bereich links im Menü
    /// und Gruppe (Zwischenüberschrift) je Schlüssel. Unbekannte Schlüssel (z. B. von Plugins)
    /// landen unter „Sonstiges“. VBA-Vergleich: Select Case mit "Like"-Mustern.
    /// </summary>
    private static (string Bereich, string Gruppe) Thema(string schluessel) => schluessel.ToLowerInvariant() switch
    {
        "abteilung_bezeichnung" or "logo_datei" or "bilder_ordner" => (BAbteilung, "Name und Logo"),
        "rollen_wie_steuerer" => (BAbteilung, "Rechte"),
        var s when s.StartsWith("haken_") || s.StartsWith("team_") => (BPlanen, GTeam),
        "automatik_wochen_voraus" => (BPlanen, GAutomatik),
        "live_mitlesen" or "gleichzeitig_fragen" => (BPlanen, "Mehrere Steuerer gleichzeitig"),
        var s when s.StartsWith("urlaub_") => (BPlanen, "Urlaub"),
        "aufbewahrung_jahre" => (BPlanen, "Aufbewahren"),
        var s when s.StartsWith("farbe_") => (BFarben, "Farben im Plan"),
        var s when s.StartsWith("outlook_") || s.StartsWith("geraetekalender") => (BOutlook, "Kalender"),
        // 1.799 (Anwender 31.12.2026): Ordner für die Daten einer Power App (bringt ein Plugin mit)
        var s when s.StartsWith("power_app_") => (BOutlook, "Power App"),
        var s when s.StartsWith("auftragspool_") => (BAuftraege, "Auftragspool"),
        var s when s.StartsWith("onedrive_") => (BAuftraege, "OneDrive und SharePoint"),
        var s when s.StartsWith("auftrag") || s.StartsWith("sta_") => (BAuftraege, "Aufträge"),
        // Ablage-Ordner für Abrechnung und Archiv (bringt ein Plugin mit, z. B. für den Abrechnungs-Ablauf)
        "abrechnung_ordner" or "archiv_ordner" or "archiv_ordner_aus" => (BAuftraege, "Aufträge"),
        // 1.702: Plugin-Werte in eigene Gruppen statt alle unter „Sonstiges“
        "adresse_link_zusatz" => (BAuftraege, "Aufträge"),
        "rueckmeldung_ab" => (BPlanen, "Rückmeldung"),
        var s when s.StartsWith("material_") => (BSonstiges, "Material"),
        var s when s.StartsWith("stoerung_") || s.Contains("_stoerung_") => (BSonstiges, "Störung erfassen"),
        _ => (BSonstiges, "Sonstiges"),
    };

    private const string BAbteilung = "Abteilung", BPlanen = "Planen und Anzeigen", BFarben = "Aussehen",
                         BOutlook = "Power App und Outlook", BAuftraege = "Aufträge und OneDrive", BSonstiges = "Sonstiges",
                         BRechner = "Weitergeben und dieser Rechner", GAutomatik = "Automatik", GTeam = "Spezialteam";

    /// <summary>Reihenfolge links im Menü, mit kurzer Zeile darunter (was drin ist).</summary>
    private static readonly (string Name, string Details)[] Bereiche =
    {
        (BAbteilung, "Name, Logo, Rechte"),
        (BPlanen, "Spezialteam, Automatik, Urlaub, Infozeilen, Qualifikationen"),
        (BFarben, "Reihenfolge der Designs, Farben im Plan"),
        (BOutlook, "Outlook-Kalender, Daten für die Power App"),
        (BAuftraege, "Auftragsliste, Ordner, Auftragspool"),
        (BSonstiges, "Weitere Werte"),
        (BRechner, "Exportieren, Datenbank, dieser PC"),
    };

    /// <summary>Reihenfolge der Gruppen innerhalb eines Bereichs.</summary>
    private static readonly string[] Gruppen =
    {
        "Name und Logo", "Rechte", GTeam, GAutomatik, "Mehrere Steuerer gleichzeitig", "Urlaub", "Rückmeldung", "Aufbewahren",
        "Farben im Plan", "Kalender", "Power App", "Aufträge", "OneDrive und SharePoint", "Auftragspool", "Störung erfassen", "Material", "Sonstiges",
    };

    /// <summary>Ausgeblendet: wird an anderer Stelle gepflegt oder ist nur für die Testdatenbank.</summary>
    private static bool Versteckt(string schluessel) =>
        schluessel.StartsWith(PlanerDatenbank.SerienGruppePrefix, StringComparison.OrdinalIgnoreCase)
        // Namen der Infozeilen haben unten ein eigenes Feld mit ＋ und ✕ (InfozeilenNamenBauen)
        || schluessel.StartsWith("info_titel_", StringComparison.OrdinalIgnoreCase)
        || schluessel.Equals("testdaten_ab_id", StringComparison.OrdinalIgnoreCase)
        || schluessel.Equals("grunddaten_stand", StringComparison.OrdinalIgnoreCase)   // nur fürs Programm (PlanerDatenbank.Grunddaten.cs)
        // 1.525: faire Verteilung hat ihr eigenes Fenster (Planen und Anzeigen › Automatik › „Regeln für Automatik …“)
        || schluessel.StartsWith("verteilung_", StringComparison.OrdinalIgnoreCase)
        // 1.527: Reihenfolge der Designs/Rahmen hat ein eigenes Fenster (Einstellungen › Aussehen und Erweiterungen › „Reihenfolge …“)
        || schluessel.Contains("reihenfolge", StringComparison.OrdinalIgnoreCase)
        // 1.527: Plugin-Fenster mit eigenem Menü
        || schluessel.StartsWith("excel_uebergang_", StringComparison.OrdinalIgnoreCase)
        || schluessel.Equals("report_sta_zuordnung", StringComparison.OrdinalIgnoreCase)
        || schluessel.Equals("schema_geprueft", StringComparison.OrdinalIgnoreCase)
        // 1.617: Liste der Merkwert-Anfänge pflegen die Plugins selbst (Daten/PlanerDatenbank.Merkwerte.cs)
        || schluessel.Equals(PlanerDatenbank.MerkwerteSchluessel, StringComparison.OrdinalIgnoreCase)
        || schluessel.Equals(PlanerDatenbank.MerkwerteStillSchluessel, StringComparison.OrdinalIgnoreCase)   // 1.757
        || schluessel.Equals(PlanerDatenbank.PluginTabellenSchluessel, StringComparison.OrdinalIgnoreCase)   // 1.757
        // 1.531: alter Wert aus dem ersten Datenbankentwurf, wird nirgends gelesen; die Wochen voraus
        // stehen je Art (Spezialteam, Sonderdienst, Bereitschaft) unter Planen und Anzeigen › Automatik
        || schluessel.Equals("automatik_wochen_voraus", StringComparison.OrdinalIgnoreCase)
        // 1.533 (Anwender): Testdatum war nur in Excel für Tests nötig; wer es braucht, trägt es von Hand in die Tabelle ein
        || schluessel.Equals("test_datum", StringComparison.OrdinalIgnoreCase)
        // 1.276: Logo legt ein Plugin fest (Firmen-Branding), dann gibt es hier nichts einzustellen
        || (schluessel.Equals("logo_datei", StringComparison.OrdinalIgnoreCase) && DesignPakete.LogoFest);

    private static string Anzeigename(string schluessel)
    {
        if (EinstellungNamen.TryGetValue(schluessel, out var name)) return name;
        // Plugins setzen oft ein Kürzel vor ihre Schlüssel („xyz_stoerung_an“): ohne Kürzel noch einmal nachsehen
        if (Regex.Match(schluessel, @"^[a-z]{2,5}_(.+)$", RegexOptions.IgnoreCase) is { Success: true } ohne
            && EinstellungNamen.TryGetValue(ohne.Groups[1].Value, out var name2)) return name2;
        if (schluessel.StartsWith("info_titel_", StringComparison.OrdinalIgnoreCase)) return "Infozeile " + schluessel[11..];
        if (Regex.Match(schluessel, @"^onedrive_(sharepoint|lokal)_(\d+)$", RegexOptions.IgnoreCase) is { Success: true } m)
            return (m.Groups[1].Value.Equals("lokal", StringComparison.OrdinalIgnoreCase) ? "OneDrive lokal " : "SharePoint-Link ") + m.Groups[2].Value;
        var text = schluessel.Replace('_', ' ');
        return char.ToUpper(text[0]) + text[1..];
    }

    private FrameworkElement EinstellungenBauen()
    {
        var (rechts, knoepfe, inhalt) = RechteSeite();
        rechts.Margin = new Thickness(0, 10, 0, 0);
        var felder = new Dictionary<string, (TextBox Feld, string? Alt)>(StringComparer.OrdinalIgnoreCase);
        // "Änderungen speichern?" (1.75): geändert = ein Feld weicht vom gespeicherten Wert ab
        var waechter = NeuerWaechter("Einstellungen");
        waechter.Knoepfe = knoepfe;
        waechter.IstGeaendert = () => felder.Any(p => (Wert(p.Value.Feld) ?? "") != (p.Value.Alt ?? ""));

        inhalt.Children.Add(Hinweis("Diese Einstellungen stehen in der Datenbank und gelten für alle. " +
                                    "Geändert wird erst mit „Speichern“; manche wirken erst nach dem nächsten Start des Planers.", 13));

        // 1.617: Merkwerte von Plugins (z. B. ein Wert je Auftrag) sind keine Einstellfelder.
        // Vorher stand jeder davon als eigenes Feld unter „Sonstiges“ (Daten/PlanerDatenbank.Merkwerte.cs).
        var merkwerte = Sicher(() => _db.MerkwertAnfaenge()) ?? new List<string>();
        var zeilen = _db.LadeEinstellungen().Where(z => !Versteckt(z.Schluessel) && !PlanerDatenbank.IstMerkwert(z.Schluessel, merkwerte)).ToList();
        // 1.288 (Wunsch 04.12.2026): Bei mehreren Abteilungen zeigt die Leiste den Namen der gezeigten
        // Abteilung. Dann steht genau der hier und wird beim Speichern umbenannt (Tabelle abteilung).
        bool abteilungsName = false;
        try { abteilungsName = _db.MehrereAbteilungen; } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (abteilungsName)
        {
            string name = Sicher(() => _db.AbteilungName()) ?? "";
            zeilen = zeilen.Select(z => z.Schluessel.Equals("abteilung_bezeichnung", StringComparison.OrdinalIgnoreCase)
                ? z with { Wert = name, Beschreibung = "Name der gerade gezeigten Abteilung (steht oben in der Leiste und in der Auswahl zum Umschalten)." }
                : z).ToList();
        }
        // 1.529: Jeder Bereich ist ein eigener StackPanel; links im Menü wählt man, welcher sichtbar ist.
        // Alle Felder gibt es trotzdem gleichzeitig, deshalb speichert „Speichern“ wie bisher alles.
        // VBA-Vergleich: eine UserForm mit MultiPage, die Seiten wählt man über eine Liste links.
        var bereiche = new Dictionary<string, StackPanel>();
        StackPanel Bereich(string name)
        {
            if (!bereiche.TryGetValue(name, out var b)) bereiche[name] = b = new StackPanel();
            return b;
        }

        // Faire Verteilung: feste Wochen voraus je Art (Spezialteam, Sonderdienst, Bereitschaft), Werte über die Verteilung
        // laden/speichern (Schlüssel verteilung_<Abteilung>_<Art>_fest, je Abteilung)
        bool darfVerteilung = false;
        try { darfVerteilung = BenutzerId is int ichB && _db.HatRecht(ichB, "urlaub"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var verteilFelder = new List<(VerteilungsArt Art, TextBox Feld, string Alt)>();
        foreach (var art in new[] { VerteilungsArt.Team, VerteilungsArt.Sonderdienst, VerteilungsArt.Dienst })
        {
            string alt = Sicher(() => _db.LadeVerteilungsEinstellung(art).FesteWochen.ToString()) ?? "";
            var feld = Textfeld(alt, 100);
            feld.IsEnabled = darfVerteilung && !_db.NurLesen;
            verteilFelder.Add((art, feld, alt));
        }
        bool verteilGeaendert() => verteilFelder.Any(v => (Wert(v.Feld) ?? "") != v.Alt);
        waechter.IstGeaendert = () => felder.Any(p => (Wert(p.Value.Feld) ?? "") != (p.Value.Alt ?? "")) || verteilGeaendert();

        var gruppen = zeilen.GroupBy(z => Thema(z.Schluessel)).ToDictionary(g => g.Key, g => g.ToList());
        // Automatik soll auch erscheinen, wenn automatik_wochen_voraus (noch) nicht in der Datenbank steht
        if (!gruppen.ContainsKey((BPlanen, GAutomatik))) gruppen[(BPlanen, GAutomatik)] = new();
        foreach (var (bereich, _) in Bereiche)
            foreach (var gruppe in Gruppen)
            {
                if (!gruppen.TryGetValue((bereich, gruppe), out var teil)) continue;
                var ziel = Bereich(bereich);
                // 1.533: neutral „Spezialteam“, dahinter der eigene Name (frei wählbar)
                string kopf = gruppe == GTeam && teil.FirstOrDefault(z => z.Schluessel.Equals("team_name", StringComparison.OrdinalIgnoreCase))?.Wert is { } tn
                              && !string.IsNullOrWhiteSpace(tn) ? $"{GTeam} „{tn.Trim()}“" : gruppe;
                ziel.Children.Add(Ueberschrift(kopf));
                var formular = new Formular(this, 260);
                foreach (var z in teil.OrderBy(z => z.Schluessel.StartsWith("farbe_") ? FarbReihenfolge(z.Schluessel) : 0).ThenBy(z => z.Schluessel))
                {
                    var feld = Textfeld(z.Wert, 400);
                    felder[z.Schluessel] = (feld, z.Wert);
                    FrameworkElement element = feld;
                    if (z.Schluessel.StartsWith("farbe_", StringComparison.OrdinalIgnoreCase))
                        element = Farbfeld(feld);
                    else if (ZahlEinstellungen.Contains(z.Schluessel))
                        feld.Width = 100;
                    else if (JaNeinEinstellungen.Contains(z.Schluessel))
                    {
                        // wie ein Kontrollkästchen in VBA, das in eine Zelle "ja"/"nein" schreibt
                        var haken = new CheckBox
                        {
                            IsChecked = !string.Equals(z.Wert?.Trim(), "nein", StringComparison.OrdinalIgnoreCase),
                            VerticalAlignment = VerticalAlignment.Center,
                        };
                        haken.Click += (_, _) => feld.Text = haken.IsChecked == true ? "ja" : "nein";
                        element = haken;
                    }
                    string tipp = (z.Beschreibung ?? "") + $"\n(Schlüssel in der Datenbank: {z.Schluessel})";
                    var zeile = formular.Zeile(Anzeigename(z.Schluessel), element, tipp.Trim());
                    if ((element == feld && ZahlEinstellungen.Contains(z.Schluessel)) || element is CheckBox) zeile.HorizontalAlignment = HorizontalAlignment.Left;
                }
                if (gruppe == GAutomatik)
                {
                    // je Art ein Feld „Wochen voraus“ und darunter der Knopf zu den Regeln
                    foreach (var (art, feld, _) in verteilFelder)
                    {
                        string name = Sicher(() => _db.VerteilungsName(art)) ?? art.ToString();
                        var zeile = formular.Zeile("Wochen voraus: " + name, feld,
                            $"So viele Wochen trägt die faire Verteilung für {name} fest im Plan ein (1 bis 60). " +
                            "Wirkt nur, wenn die Verteilung in den Regeln eingeschaltet ist." +
                            (darfVerteilung ? "" : "\nNur Steuerer können das ändern."));
                        zeile.HorizontalAlignment = HorizontalAlignment.Left;
                    }
                }
                ziel.Children.Add(formular.Gitter);
                if (gruppe == GAutomatik && darfVerteilung)
                {
                    var regeln = Knopf("Regeln für Automatik …", () =>
                    {
                        if (VerteilungFenster.Oeffnen(_db, this, BenutzerId)) Geaendert = true;   // Hauptfenster lädt danach neu
                    }, "Faire Verteilung von Spezialteam, Sonderdienst und Bereitschaft: einschalten, Mitglieder, Konten, Teamregeln");
                    regeln.HorizontalAlignment = HorizontalAlignment.Left;
                    regeln.Margin = new Thickness(0, 6, 0, 4);
                    ziel.Children.Add(regeln);
                }
            }

        // 1.804: Knöpfe der Plugins unter „Sonstiges“ (Erweiterungen/EinstellungKnoepfe.cs), je Gruppe eine Überschrift
        foreach (var g in Erweiterungen.EinstellungKnoepfe.Alle.GroupBy(k => k.Gruppe))
        {
            Bereich(BSonstiges).Children.Add(Ueberschrift(g.Key));
            var reihe = new WrapPanel { Margin = new Thickness(0, 2, 0, 6) };
            foreach (var (_, text, tipp, aktion) in g)
            {
                var k = Knopf(text, () =>
                {
                    try { aktion(); }
                    catch (Exception f) { Fehler(f); }
                }, tipp);
                k.Margin = new Thickness(0, 0, 8, 4);
                k.IsEnabled = !_db.NurLesen;
                reihe.Children.Add(k);
            }
            Bereich(BSonstiges).Children.Add(reihe);
        }

        // Haken bei den Qualifikationen (weiter unten) speichern sofort beim Anklicken, nicht mit "Speichern"
        bool qualiSchonGespeichert = false;
        knoepfe.Children.Add(HauptKnopf("Speichern", () =>
        {
            var geaendert = felder.Where(p => (Wert(p.Value.Feld) ?? "") != (p.Value.Alt ?? "")).ToList();
            foreach (var (schluessel, (feld, _)) in geaendert)
            {
                string? w = Wert(feld);
                if (w == null) continue;
                if (schluessel.StartsWith("farbe_", StringComparison.OrdinalIgnoreCase) && !Regex.IsMatch(w, "^#[0-9A-Fa-f]{6}$"))
                { Fehler(new InvalidOperationException($"„{Anzeigename(schluessel)}“: Farbe bitte als #RRGGBB, z. B. #7030A0.")); return; }
                if (ZahlEinstellungen.Contains(schluessel) && !int.TryParse(w, out _))
                { Fehler(new InvalidOperationException($"„{Anzeigename(schluessel)}“: bitte eine ganze Zahl.")); return; }
                if (schluessel.Equals("test_datum", StringComparison.OrdinalIgnoreCase))
                {
                    if (!Datumshilfe.VersucheEingabe(w, Datumshilfe.Heute, out var d))
                    { Fehler(new InvalidOperationException("„Testdatum“: bitte ein Datum (TT.MM.JJJJ) oder leer.")); return; }
                    feld.Text = Datumshilfe.FuerDatenbank(d);   // in der Datenbank steht JJJJ-MM-TT
                }
            }
            // 1.529: Wochen voraus der fairen Verteilung prüfen (1 bis 60)
            var verteilNeu = new List<(VerteilungsArt Art, int Wochen)>();
            foreach (var (art, feld, alt) in verteilFelder)
            {
                string w = Wert(feld) ?? "";
                if (w == alt) continue;
                if (!int.TryParse(w, out int n) || n < 1 || n > 60)
                { Fehler(new InvalidOperationException($"„Wochen voraus: {Sicher(() => _db.VerteilungsName(art))}“: bitte eine ganze Zahl von 1 bis 60.")); return; }
                verteilNeu.Add((art, n));
            }
            if (verteilNeu.Count > 0)
            {
                foreach (var (art, n) in verteilNeu)
                    if (!Sicher(() => { var e = _db.LadeVerteilungsEinstellung(art); e.FesteWochen = n; _db.SpeichereVerteilungsEinstellung(e); })) return;
                for (int v = 0; v < verteilFelder.Count; v++)
                    verteilFelder[v] = verteilFelder[v] with { Alt = Wert(verteilFelder[v].Feld) ?? "" };
                if (geaendert.Count == 0)
                {
                    Gespeichert();
                    Meldung.Show(this, "Gespeichert.", "Einstellungen", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }
            }
            if (geaendert.Count == 0 && qualiSchonGespeichert)
            {
                Meldung.Show(this, "Die Haken bei den Qualifikationen sind schon gespeichert (das geht sofort beim Anklicken).\n\n" +
                                   "Sonst wurde nichts geändert.", "Einstellungen", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (geaendert.Count == 0) { Meldung.Show(this, "Es wurde nichts geändert.", "Einstellungen", MessageBoxButton.OK, MessageBoxImage.Information); return; }
            bool istName(string k) => abteilungsName && k.Equals("abteilung_bezeichnung", StringComparison.OrdinalIgnoreCase);
            if (geaendert.FirstOrDefault(p => istName(p.Key)) is { Key: not null } umbenennen
                && !Sicher(() => _db.AbteilungUmbenennen(_db.AbteilungId, Wert(umbenennen.Value.Feld) ?? ""))) return;
            if (!Sicher(() => _db.EinstellungenSpeichern(geaendert.Where(p => !istName(p.Key)).Select(p => (p.Key, Wert(p.Value.Feld)))))) return;
            foreach (var (schluessel, (feld, _)) in geaendert) felder[schluessel] = (feld, Wert(feld));
            Gespeichert();
            Meldung.Show(this, $"{geaendert.Count + verteilNeu.Count} Einstellung(en) gespeichert.", "Einstellungen", MessageBoxButton.OK, MessageBoxImage.Information);
        }, "Alle geänderten Felder speichern"));

        // ---- 1.549 (Anwender 15.12.2026): Reihenfolge der Designs auch unter Aussehen ----------
        // Das Fenster gab es schon (Grunddaten › Erweiterungen), dort hat es aber niemand mehr gefunden.
        // Gleiches Recht wie dort: nur wer Erweiterungen für alle pflegen darf (Administrator).
        bool darfReihenfolge = false;
        try { darfReihenfolge = BenutzerId is int ichR && _db.HatRecht(ichR, "erweiterungen"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        Bereich(BFarben).Children.Add(Ueberschrift("Reihenfolge der Designs"));
        Bereich(BFarben).Children.Add(Hinweis("In welcher Reihenfolge die Designs und Rahmen bei allen in der Design-Auswahl stehen. " +
                                              "Kacheln mit der Maus an die gewünschte Stelle ziehen." +
                                              (darfReihenfolge ? "" : " Ändern dürfen das nur Administratoren."), 13));
        var reihenfolgeKnopf = Knopf("Reihenfolge der Designs festlegen …", DesignReihenfolge,
            "In welcher Reihenfolge die Designs bei allen in der Design-Auswahl stehen.");
        reihenfolgeKnopf.IsEnabled = darfReihenfolge;
        reihenfolgeKnopf.HorizontalAlignment = HorizontalAlignment.Left;
        Bereich(BFarben).Children.Add(reihenfolgeKnopf);

        // ---- Namen der Infozeilen ------------------------------------------
        Bereich(BPlanen).Children.Add(Ueberschrift("Namen der Infozeilen"));
        Bereich(BPlanen).Children.Add(Hinweis("Weitere Namen, die man im Plan per Rechtsklick auf die Infozeile › „Name der Infozeile“ " +
                                    "auswählen kann. Der erste Name („Info …“) ist immer da. Wird sofort gespeichert."));
        Bereich(BPlanen).Children.Add(InfozeilenNamenBauen());

        // 1.533 (Anwender): „Feste Infozeilen“ entfällt hier; ob eine Gruppe eine Infozeile hat, steht jetzt
        // als Haken in Grunddaten › Standorte und Gruppen › Gruppen im Plan
        // ---- 1.285: Abteilungen (nur Administratoren) ----------------------
        if (IstAdministrator())
        {
            Bereich(BAbteilung).Children.Add(Ueberschrift("Abteilungen"));
            Bereich(BAbteilung).Children.Add(Hinweis("Mehrere Abteilungen in derselben Datenbank. Jede sieht nur ihre eigenen Mitarbeiter, " +
                                        "Fahrzeuge und Einträge; Steuerer und Administratoren schalten oben am Abteilungsnamen um. " +
                                        "Nur für Administratoren sichtbar."));
            Bereich(BAbteilung).Children.Add(AbteilungenBauen());
        }

        // ---- Qualifikationen --------------------------------------------
        Bereich(BPlanen).Children.Add(Ueberschrift("Qualifikationen"));
        Bereich(BPlanen).Children.Add(Hinweis("Fähigkeiten, die man bei Mitarbeitern anhaken kann (und die Fahrzeuge/Geräte verlangen können). " +
                                    "Haken weg = nicht mehr zur Auswahl; wer sie hat, behält sie. ✎ = umbenennen, ✕ = löschen (nur wenn nirgends benutzt). " +
                                    "Alles hier wird sofort gespeichert (ohne „Speichern“)."));
        var qualiGitter = new UniformGrid { Columns = 2 };
        void QualisFuellen()
        {
            qualiGitter.Children.Clear();
            var aktiv = (Sicher(() => _db.LadeQualifikationWahl()) ?? new()).Select(q => q.Id).ToHashSet();
            foreach (var q in Sicher(() => _db.LadeQualifikationWahl(auchInaktive: true)) ?? new())
            {
                var h = Haken(q.Text, aktiv.Contains(q.Id));
                h.Margin = new Thickness(0, 1, 6, 1);
                h.VerticalAlignment = VerticalAlignment.Center;
                h.Click += (_, _) => { if (Sicher(() => _db.QualifikationAktiv(q.Id, h.IsChecked == true))) { Gespeichert(); qualiSchonGespeichert = true; } };
                // 1.282: Umbenennen und Löschen (Löschen nur, wenn sie niemand hat und nichts sie verlangt)
                var umbenennen = Knopf("✎", () => QualiUmbenennen(q), "Umbenennen (wer sie hat, behält sie)");
                var loeschen = Knopf("✕", () => QualiLoeschen(q), "Löschen (nur wenn sie nirgends benutzt wird, sonst Haken weg)");
                foreach (var k in new[] { umbenennen, loeschen }) { k.Padding = new Thickness(5, 0, 5, 0); k.Margin = new Thickness(2, 1, 0, 1); }
                var zeile = new DockPanel { Margin = new Thickness(0, 0, 14, 0) };
                DockPanel.SetDock(loeschen, Dock.Right);
                DockPanel.SetDock(umbenennen, Dock.Right);
                zeile.Children.Add(loeschen);
                zeile.Children.Add(umbenennen);
                zeile.Children.Add(h);
                qualiGitter.Children.Add(zeile);
            }
        }
        void QualiUmbenennen(Stammwahl q)
        {
            var name = Eingabe.Frage(this, $"Neuer Name für „{q.Text}“:", "Qualifikation umbenennen", q.Text, 100, "Umbenennen");
            if (string.IsNullOrWhiteSpace(name) || name.Trim() == q.Text) return;
            if (!Sicher(() => _db.QualifikationUmbenennen(q.Id, name))) return;
            // Team-Qualifikation zieht in der Datenbank mit; das Feld oben ebenfalls, sonst stünde dort noch der alte Name
            if (felder.TryGetValue("team_qualifikation", out var t) && string.Equals((t.Alt ?? "").Trim(), q.Text, StringComparison.OrdinalIgnoreCase))
            {
                t.Feld.Text = name.Trim();
                felder["team_qualifikation"] = (t.Feld, name.Trim());
            }
            Gespeichert();
            QualisFuellen();
        }
        void QualiLoeschen(Stammwahl q)
        {
            var wo = Sicher(() => _db.QualifikationBenutzt(q.Id));
            if (wo == null) return;
            if (wo.Count > 0)
            {
                Meldung.Show(this, $"„{q.Text}“ kann nicht gelöscht werden, sie wird noch benutzt:\n\n• " + string.Join("\n• ", wo) +
                                   "\n\nStattdessen den Haken wegnehmen: dann steht sie nicht mehr zur Auswahl, wer sie hat, behält sie.",
                             "Qualifikation löschen", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (!FrageMit("Endgültig löschen", $"„{q.Text}“ endgültig löschen?\n\nSie wird nirgends benutzt. Plugins, die sie beim Namen suchen, finden sie danach nicht mehr.")) return;
            if (Sicher(() => _db.QualifikationLoeschen(q.Id))) { Gespeichert(); QualisFuellen(); }
        }
        QualisFuellen();
        var neueQuali = Knopf("Neue Qualifikation …", () =>
        {
            var name = Eingabe.Frage(this, "Name der neuen Qualifikation, z. B. „Motorsäge“:", "Neue Qualifikation", "", 60, "Anlegen");
            if (string.IsNullOrWhiteSpace(name)) return;
            if (Sicher(() => _db.QualifikationAnlegen(name))) { Gespeichert(); QualisFuellen(); }
        });
        neueQuali.HorizontalAlignment = HorizontalAlignment.Left;
        Bereich(BPlanen).Children.Add(neueQuali);
        Bereich(BPlanen).Children.Add(qualiGitter);

        // ---- 1.265: Einstellungen weitergeben ---------------------------
        Bereich(BRechner).Children.Add(Ueberschrift("Einstellungen weitergeben"));
        Bereich(BRechner).Children.Add(Hinweis("Eine Datei „" + EinstellungsPaket.Endung + "“ mit dem Ort der Datenbank, diesen Einstellungen " +
                                    "und den Plugins/Designs. Ein Kollege importiert sie beim ersten Start; eine neue Abteilung " +
                                    "bekommt so dieselben Einstellungen. Mitarbeiter, Fahrzeuge und Einträge sind nie dabei."));
        var weitergeben = new WrapPanel();
        weitergeben.Children.Add(Knopf("Einstellungen exportieren …", EinstellungenExportieren));
        var importKnopf = Knopf("Einstellungen importieren …", EinstellungenImportieren,
                                "Einstellungen (und mit Recht auch Plugins/Designs) aus einer Datei in diese Datenbank übernehmen");
        importKnopf.IsEnabled = !_db.NurLesen;
        weitergeben.Children.Add(importKnopf);
        Bereich(BRechner).Children.Add(weitergeben);

        // ---- Nur dieser Rechner -----------------------------------------
        Bereich(BRechner).Children.Add(Ueberschrift("Nur dieser Rechner"));
        string ordner = "";
        bool sqlServer = false;
        try
        {
            var e = Einstellungen.Laden();
            ordner = e.Ordner;
            sqlServer = e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase);
            Bereich(BRechner).Children.Add(Hinweis("Datenbank: " + _db.Beschreibung, 13));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        Bereich(BRechner).Children.Add(Hinweis($"Diese Werte stehen in {Einstellungen.Dateiname} (z. B. welche Datenbank, nur lesen). " +
                                    "Sie gelten nur hier und werden beim Update nicht überschrieben."));
        var ordnerKnopf = Knopf("Ordner mit den Einstellungsdateien öffnen", () =>
        {
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{ordner}\"") { UseShellExecute = true }); }
            catch (Exception f) { Fehler(f); }
        });
        var rechnerKnoepfe = new WrapPanel();
        rechnerKnoepfe.Children.Add(ordnerKnopf);
        rechnerKnoepfe.Children.Add(Knopf("Andere Datenbank wählen …", () =>
        {
            if (new StartFenster("Mit welcher Datenbank soll der Planer auf diesem Rechner arbeiten?") { Owner = this }.ShowDialog() == true)
                Meldung.Show(this, "Gespeichert. Die andere Datenbank gilt ab dem nächsten Start des Planers.",
                             "Grunddaten", MessageBoxButton.OK, MessageBoxImage.Information);
        }, "Neue anlegen, vorhandene öffnen oder Einstellungen importieren (wie beim ersten Start)"));
        // 04.12.2026: Datenbank allen vorgeben (nur Administratoren, Recht "erweiterungen")
        bool darfVorgeben = false;
        try { darfVorgeben = BenutzerId is int b && _db.HatRecht(b, "erweiterungen"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (darfVorgeben)
            rechnerKnoepfe.Children.Add(Knopf("Diese Datenbank allen vorgeben …", DatenbankAllenVorgeben,
                "Alle Planer stellen sich beim nächsten Start einmal auf diese Datenbank um (kommt mit dem Update über den gemeinsamen Ordner)"));
        // Sicherheit P4: eigener SQL-Benutzer für die Kollegen. Der Planer führt das Skript selbst mit der
        // eigenen (Administrator-)Anmeldung aus, dafür braucht es kein Azure-Portal und kein SSMS.
        if (darfVorgeben && sqlServer)
            rechnerKnoepfe.Children.Add(Knopf("Kollegen-Zugang einrichten …", KollegenZugangEinrichten,
                "Eigener SQL-Benutzer wp_kollegen: darf Einträge ändern, aber keine Tabellen und keine Plugins (Sicherheit)"));
        Bereich(BRechner).Children.Add(rechnerKnoepfe);

        // ---- 1.529: seitliches Menü (wie Mitarbeiter/Fahrzeuge: links Liste, rechts Inhalt) ----
        var seite = new ContentControl();
        var menueListe = new ListBox
        {
            Background = ListeHintergrund, Foreground = _schrift, BorderBrush = Abschnittslinie,
            FontSize = 13, Width = 240, Margin = new Thickness(0, 0, 14, 0), HorizontalContentAlignment = HorizontalAlignment.Stretch,
        };
        ScrollViewer.SetHorizontalScrollBarVisibility(menueListe, ScrollBarVisibility.Disabled);
        foreach (var (name, details) in Bereiche)
        {
            if (!bereiche.TryGetValue(name, out var b) || b.Children.Count == 0) continue;
            var eintrag = new StackPanel { Margin = new Thickness(4, 5, 4, 5) };
            eintrag.Children.Add(new TextBlock { Text = name, FontWeight = FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis });
            eintrag.Children.Add(new TextBlock { Text = details, FontSize = 11.5, Foreground = _leise, TextTrimming = TextTrimming.CharacterEllipsis });
            menueListe.Items.Add(new ListBoxItem { Content = eintrag, Tag = b, ToolTip = name + ": " + details });
        }
        menueListe.SelectionChanged += (_, _) =>
        {
            if (menueListe.SelectedItem is ListBoxItem { Tag: StackPanel b })
            {
                seite.Content = b;
                (inhalt.Parent as ScrollViewer)?.ScrollToTop();
            }
        };
        if (menueListe.Items.Count > 0) menueListe.SelectedIndex = _einstellungenBereich < menueListe.Items.Count ? _einstellungenBereich : 0;
        menueListe.SelectionChanged += (_, _) => _einstellungenBereich = Math.Max(0, menueListe.SelectedIndex);
        inhalt.Children.Add(seite);

        // Menü links neben dem ganzen rechten Teil (Speichern-Knopf und Inhalt)
        var ganz = new DockPanel { Margin = rechts.Margin };
        rechts.Margin = new Thickness(0);
        DockPanel.SetDock(menueListe, Dock.Left);
        ganz.Children.Add(menueListe);
        ganz.Children.Add(rechts);
        return ganz;
    }

    /// <summary>1.529: zuletzt gewählter Bereich im Einstellungsmenü (bleibt beim Neuaufbau nach dem Speichern).</summary>
    private int _einstellungenBereich;

    /// <summary>
    /// Sicherheit P4: SQL-Benutzer wp_kollegen anlegen (oder sein Kennwort ändern). Das Skript
    /// SQL\planer_benutzer.sql steckt im Programm und läuft über die eigene Anmeldung. Das Kennwort
    /// wird nur an den Server geschickt und nirgends gespeichert.
    /// VBA-Vergleich: ein Makro, das den Blattschutz für die Kollegen einrichtet, statt es von Hand zu tun.
    /// </summary>
    private async void KollegenZugangEinrichten()
    {
        if (!_db.DarfAufbauAendern())
        {
            Fehler(new InvalidOperationException("Mit dieser Datenbank-Anmeldung geht das nicht. Bitte den Planer mit deinem eigenen " +
                                                 "Zugang (db_owner) starten, nicht mit dem Kollegen-Zugang."));
            return;
        }
        if (!FrageMit("Weiter",
                "Der Planer legt in dieser Datenbank den Benutzer „wp_kollegen“ an (gibt es ihn schon, bekommt er ein neues Kennwort).\n\n" +
                "wp_kollegen darf Einträge lesen, anlegen, ändern und löschen, aber keine Tabellen ändern und keine Plugins oder Designs für alle einspielen.\n\n" +
                "Danach kann der Planer diese Datenbank gleich allen vorgeben, mit dem Kennwort darin: Die Kollegen müssen dann nichts eintippen.\n\n" +
                "Nach jedem Update den Planer zuerst einmal selbst mit deinem Zugang starten.", "Kollegen-Zugang")) return;
        string? kennwort = SchluesselKennwortFenster.Fragen(this, "Kollegen-Zugang",
            "Kennwort für wp_kollegen (mindestens 10 Zeichen, mit Groß- und Kleinbuchstaben, Ziffer und Sonderzeichen). " +
            "Es wird nirgends gespeichert, bitte nicht in Chats oder Dateien schreiben.", zweimal: true);
        if (kennwort == null) return;
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            var (aufbau, plugins, eintraege) = await System.Threading.Tasks.Task.Run(() => _db.KollegenZugangEinrichten(kennwort));
            Mouse.OverrideCursor = null;
            bool gut = !aufbau && !plugins && eintraege;
            if (!gut)
            {
                Meldung.Show(this, $"Der Benutzer ist angelegt, aber die Kontrolle passt nicht (Tabellen ändern: {aufbau}, Plugins: {plugins}, Einträge: {eintraege}). " +
                                   "Bitte so noch nicht allen vorgeben.", "Kollegen-Zugang", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            if (!FrageMit("Allen vorgeben",
                    "Der Kollegen-Zugang „wp_kollegen“ ist eingerichtet. Kontrolle: darf keine Tabellen ändern, keine Plugins einspielen, aber Einträge ändern.\n\n" +
                    "Jetzt diese Datenbank allen vorgeben, mit wp_kollegen und dem Kennwort? Jeder Planer stellt sich beim nächsten Start um, " +
                    "die Kollegen müssen nichts eintippen.\n\n" +
                    "Das Kennwort steht dann verschleiert in planer.datenbank.json im gemeinsamen Ordner. Wer diesen Ordner lesen kann und gezielt sucht, " +
                    "kann es herausfinden und damit am Planer vorbei Einträge lesen und ändern (aber keine Tabellen und Plugins).",
                    "Kollegen-Zugang")) return;
            var dateien = Einstellungen.Laden().DatenbankVorgeben("wp_kollegen", Environment.UserName, kennwort);
            Meldung.Show(this, "Gespeichert in:\n" + string.Join("\n", dateien) + "\n\n" +
                         (dateien.Count > 1
                             ? "Die Kollegen bekommen die Datei beim nächsten Start über den gemeinsamen Ordner."
                             : $"Einen gemeinsamen Quellordner habe ich nicht gefunden. Bitte die Datei {Einstellungen.DatenbankVorgabeDateiname} " +
                               "von Hand in den Ordner Planer\\WochenplanerApp im gemeinsamen Ordner (Wochenplaner Hilfe) legen."),
                         "Kollegen-Zugang", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f)
        {
            Mouse.OverrideCursor = null;
            Fehlerprotokoll.Schreiben("Kollegen-Zugang einrichten", f);
            Fehler(f);
        }
    }

    /// <summary>
    /// 04.12.2026 (Entscheidung Anwender): Kollegen stellen ihre Datenbank nicht selbst um.
    /// Der Administrator gibt sie hier allen vor (planer.datenbank.json, siehe Einstellungen.cs).
    /// Beim SQL Server wird gefragt, mit welchem SQL-Benutzer sich die Kollegen anmelden.
    /// </summary>
    private void DatenbankAllenVorgeben()
    {
        try
        {
            var e = Einstellungen.Laden();
            bool sql = e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase);
            string? benutzer = null, kennwort = null;
            if (sql)
            {
                string bisher = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(e.SqlServerVerbindung).UserID;
                benutzer = Eingabe.Frage(this,
                    "Mit welchem SQL-Benutzer sollen sich die Kollegen anmelden?\n\n" +
                    "Am besten wp_kollegen (Knopf „Kollegen-Zugang einrichten …“), nicht deiner (db_owner). " +
                    "Das Kennwort kannst du gleich mitliefern, sonst gibt es jeder beim ersten Start einmal ein.\n" +
                    "Leer lassen = Anmeldung mit dem Windows-Konto (geht nicht bei Azure).",
                    "Datenbank allen vorgeben", bisher);
                if (benutzer == null) return;
                // Kennwort mitliefern (Entscheidung 06.12.2026), aber nie das eigene (Administrator-)Kennwort
                if (!string.IsNullOrWhiteSpace(benutzer) && !benutzer.Trim().Equals(bisher, StringComparison.OrdinalIgnoreCase)
                    && Meldung.Show(this, $"Kennwort von „{benutzer.Trim()}“ in die Vorgabe schreiben? Dann müssen die Kollegen nichts eintippen.\n\n" +
                                          "Es steht dort nur verschleiert. Wer den gemeinsamen Ordner lesen kann und gezielt sucht, kann es herausfinden.",
                                    "Datenbank allen vorgeben", MessageBoxButton.YesNo, MessageBoxImage.Question,
                                    new[] { "Kennwort mitliefern", "Jeder tippt es ein" }) == MessageBoxResult.Yes)
                {
                    kennwort = SchluesselKennwortFenster.Fragen(this, "Datenbank allen vorgeben", $"Kennwort von „{benutzer.Trim()}“:", zweimal: true);
                    if (kennwort == null) return;
                }
            }
            if (Meldung.Show(this, $"Alle Planer stellen sich beim nächsten Start einmal auf diese Datenbank um:\n\n{_db.Beschreibung}" +
                             (sql ? $"\nAnmeldung: {(string.IsNullOrWhiteSpace(benutzer) ? "Windows-Konto" : benutzer)}" : "") +
                             "\n\nDanach kann jeder (mit Recht) wieder eine andere wählen; erst eine neue Vorgabe stellt wieder alle um.\n\nVorgeben?",
                             "Datenbank allen vorgeben", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Allen vorgeben", "Abbrechen" }) != MessageBoxResult.Yes) return;
            var dateien = e.DatenbankVorgeben(benutzer, Environment.UserName, kennwort);
            bool gemeinsam = dateien.Count > 1;
            Meldung.Show(this, "Gespeichert in:\n" + string.Join("\n", dateien) + "\n\n" +
                         (gemeinsam
                             ? "Die Kollegen bekommen die Datei beim nächsten Start über den gemeinsamen Ordner."
                             : $"Einen gemeinsamen Quellordner habe ich nicht gefunden. Bitte die Datei {Einstellungen.DatenbankVorgabeDateiname} " +
                               "von Hand in den Ordner Planer\\WochenplanerApp im gemeinsamen Ordner (Wochenplaner Hilfe) legen."),
                         "Datenbank allen vorgeben", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception f) { Fehler(f); }
    }

    /// <summary>
    /// Je Standort (Infozeile) eine Reihe: fester Name "Info Nordhafen", dann die weiteren
    /// Namen als Kärtchen mit ✕, dahinter Feld + "＋ Dazu". Gespeichert wird in der Tabelle
    /// einstellung unter info_titel_&lt;Plangruppe&gt;, mehrere Namen mit ";" getrennt
    /// (so liest sie das Rechtsklick-Menü in HauptFenster.Bearbeiten.cs, InfoTitelMenue).
    /// </summary>
    private FrameworkElement InfozeilenNamenBauen()
    {
        var formular = new Formular(this, 220);
        var werte = Sicher(() => _db.LadeEinstellungswerte()) ?? new Dictionary<string, string?>();
        foreach (var gruppe in (Sicher(() => _db.LadePlangruppen()) ?? new()).Where(g => g.StandortId != null))
        {
            string schluessel = "info_titel_" + gruppe.Name;
            var namen = (werte.TryGetValue(schluessel, out var w) && w != null ? w.Split(';') : Array.Empty<string>())
                        .Select(n => n.Trim()).Where(n => n.Length > 0).Distinct().ToList();

            var reihe = new WrapPanel { Orientation = Orientation.Horizontal };
            void Fuellen()
            {
                reihe.Children.Clear();
                reihe.Children.Add(Kaertchen("Info " + gruppe.Name, null));
                foreach (var name in namen.ToList())
                    reihe.Children.Add(Kaertchen(name, () => { namen.Remove(name); Speichern(); }));
                var neu = Textfeld(null, 100);
                neu.Width = 170;
                neu.Margin = new Thickness(0, 2, 6, 2);
                neu.ToolTip = "Neuer Name, z. B. „Info Team Nord“, dann Enter oder ＋";
                void Dazu()
                {
                    string text = neu.Text.Trim().Replace(";", ",");   // ";" trennt die Namen
                    if (text.Length == 0 || text == "Info " + gruppe.Name || namen.Contains(text)) { neu.Clear(); return; }
                    namen.Add(text);
                    Speichern();
                }
                neu.KeyDown += (_, e) => { if (e.Key == Key.Enter) { Dazu(); e.Handled = true; } };
                var knopf = Knopf("＋ Dazu", Dazu, "Namen hinzufügen");
                knopf.Margin = new Thickness(0, 2, 0, 2);
                reihe.Children.Add(neu);
                reihe.Children.Add(knopf);
            }
            void Speichern()
            {
                if (Sicher(() => _db.EinstellungenSpeichern(new[] { (schluessel, namen.Count == 0 ? null : (string?)string.Join(";", namen)) })))
                    Gespeichert();
                Fuellen();
            }
            Fuellen();
            formular.Zeile("Infozeile " + gruppe.Name, reihe, $"Schlüssel in der Datenbank: {schluessel}");
        }
        return formular.Gitter;
    }

    /// <summary>Kleines Kärtchen mit einem Namen; mit ✕ zum Entfernen (weg == null: fest, ohne ✕).</summary>
    private FrameworkElement Kaertchen(string text, Action? weg)
    {
        var teil = new StackPanel { Orientation = Orientation.Horizontal };
        teil.Children.Add(new TextBlock { Text = text, Foreground = _schrift, VerticalAlignment = VerticalAlignment.Center,
                                          FontStyle = weg == null ? FontStyles.Italic : FontStyles.Normal });
        if (weg != null)
        {
            var x = new TextBlock { Text = "  ✕", Foreground = _leise, Cursor = Cursors.Hand, VerticalAlignment = VerticalAlignment.Center,
                                    ToolTip = "Diesen Namen entfernen (Einträge, die ihn schon haben, behalten ihn)" };
            x.MouseLeftButtonUp += (_, _) => weg();
            teil.Children.Add(x);
        }
        return new Border
        {
            Child = teil, Background = Rahmenfarben.Pinsel("FlaecheHintergrund"), CornerRadius = new CornerRadius(10),
            Padding = new Thickness(10, 3, 10, 3), Margin = new Thickness(0, 2, 6, 2),
            ToolTip = weg == null ? "Standardname, immer da" : null
        };
    }

    private static int FarbReihenfolge(string schluessel) =>
        Array.IndexOf(new[] { "farbe_montag", "farbe_dienstag", "farbe_mittwoch", "farbe_donnerstag", "farbe_freitag",
                              "farbe_samstag", "farbe_sonntag" }, schluessel.ToLowerInvariant()) is int i and >= 0 ? i : 10;

    /// <summary>Feld für eine Farbe: Textfeld (#RRGGBB) + Farbfläche; Klick auf die Fläche öffnet das Farbrad.</summary>
    private FrameworkElement Farbfeld(TextBox feld)
    {
        feld.Width = 100;
        var flaeche = new Border
        {
            Width = 34, Height = 22, CornerRadius = new CornerRadius(3), BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1),
            Margin = new Thickness(8, 0, 0, 0), Cursor = Cursors.Hand, ToolTip = "Klicken: Farbe auswählen"
        };
        void Zeigen()
        {
            try { flaeche.Background = (Brush)new BrushConverter().ConvertFromString(feld.Text.Trim())!; }
            catch { flaeche.Background = Brushes.Transparent; }
        }
        feld.TextChanged += (_, _) => Zeigen();
        Zeigen();

        // Klick auf die Fläche: Farbrad mit R/G/B-Feldern (Oberflaeche/FarbAuswahl.cs)
        flaeche.MouseLeftButtonUp += (_, _) =>
        {
            if (FarbAuswahl.Waehlen(this, feld.Text.Trim()) is { } neu) feld.Text = neu;
        };

        var teil = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Left };
        teil.Children.Add(feld);
        teil.Children.Add(flaeche);
        return teil;
    }

    // =================================================================
    //  1.265: Einstellungen exportieren / importieren (Daten/EinstellungsPaket.cs)
    // =================================================================

    private void EinstellungenExportieren()
    {
        // Was soll hinein? Drei Haken in einem kleinen Fenster
        var ort = Haken("Ort der Datenbank", true, "Damit ein Kollege gleich in derselben Datenbank arbeitet");
        var werte = Haken("Einstellungen (Pfade, Farben, Regeln …)", true);
        var erw = Haken("Plugins und Designs", _db.HatErweiterungen, "Die Dateien selbst kommen mit in die Exportdatei");
        erw.IsEnabled = _db.HatErweiterungen;
        var beschreibung = Textfeld("", 120);
        var auswahl = new StackPanel { Margin = new Thickness(14) };
        auswahl.Children.Add(Hinweis("Was soll in die Datei?", 13));
        auswahl.Children.Add(ort); auswahl.Children.Add(werte); auswahl.Children.Add(erw);
        auswahl.Children.Add(Hinweis("Beschreibung (optional, z. B. „Abteilung Nord“):", 13));
        auswahl.Children.Add(beschreibung);
        var ok = Knopf("Speichern unter …", () => { });
        ok.IsDefault = true;
        ok.Margin = new Thickness(0, 12, 0, 0);
        ok.HorizontalAlignment = HorizontalAlignment.Right;
        auswahl.Children.Add(ok);
        var fenster = new Window
        {
            Title = "Einstellungen exportieren", Owner = this, Width = 420, SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = Background, Content = auswahl
        };
        fenster.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(fenster);
        ok.Click += (_, _) => fenster.DialogResult = true;
        if (fenster.ShowDialog() != true) return;

        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Einstellungen exportieren",
            Filter = $"Planer-Einstellungen (*{EinstellungsPaket.Endung})|*{EinstellungsPaket.Endung}",
            FileName = "Wochenplaner" + EinstellungsPaket.Endung
        };
        if (dialog.ShowDialog(this) != true) return;
        Einstellungen? e = null;
        try { e = Einstellungen.Laden(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var paket = Sicher(() => EinstellungsPaket.Aus(_db, e, ort.IsChecked == true, werte.IsChecked == true, erw.IsChecked == true));
        if (paket == null) return;
        paket.Beschreibung = string.IsNullOrWhiteSpace(beschreibung.Text) ? null : beschreibung.Text.Trim();
        if (!Sicher(() => paket.Speichern(dialog.FileName))) return;
        Meldung.Show(this, "Gespeichert:\n" + dialog.FileName + "\n\nInhalt:\n" + paket.Inhaltsangabe(),
                     "Einstellungen exportieren", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void EinstellungenImportieren()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Einstellungen importieren",
            Filter = $"Planer-Einstellungen (*{EinstellungsPaket.Endung})|*{EinstellungsPaket.Endung}|Alle Dateien (*.*)|*.*"
        };
        if (dialog.ShowDialog(this) != true) return;
        EinstellungsPaket paket;
        try { paket = EinstellungsPaket.Laden(dialog.FileName); }
        catch (Exception f) { Fehler(new InvalidOperationException(Fehlerprotokoll.Verstaendlich(f))); return; }

        bool darfErw = false;
        try { darfErw = BenutzerId is int b && _db.HatErweiterungen && _db.HatRecht(b, "erweiterungen"); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        string ohneErw = paket.Erweiterungen.Count > 0 && !darfErw
            ? "\n\nPlugins/Designs werden NICHT übernommen (nur mit dem Recht „Erweiterungen verwalten“)." : "";
        if (!FrageMit("Übernehmen", "In der Datei steht:\n" + paket.Inhaltsangabe() + ohneErw +
                   "\n\nGleichnamige Einstellungen in dieser Datenbank werden überschrieben (für alle). " +
                   "Der Ort der Datenbank wird hier nicht geändert.\n\nÜbernehmen?", "Einstellungen importieren"))
            return;
        (int, int) ergebnis = default;
        if (!Sicher(() => ergebnis = paket.In(_db, BenutzerId, darfErw))) return;
        Gespeichert();
        Meldung.Show(this, $"Übernommen: {ergebnis.Item1} Einstellungen, {ergebnis.Item2} Erweiterungen.\n" +
                     "Manches (Plugins, Farben) wirkt erst beim nächsten Start.",
                     "Einstellungen importieren", MessageBoxButton.OK, MessageBoxImage.Information);
        // Reiter mit den neuen Werten neu aufbauen
        if (_reiter?.SelectedItem is TabItem item && (item.Header as string) == "Einstellungen")
            item.Content = EinstellungenBauen();
    }
}
