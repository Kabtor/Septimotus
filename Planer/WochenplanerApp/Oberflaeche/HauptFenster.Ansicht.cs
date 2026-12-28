// =====================================================================
//  HauptFenster.Ansicht.cs – welche Gruppen angezeigt werden
//                             und wie breit die Spalten sind
// =====================================================================
//  Rechts in der KW-Leiste stehen Haken: WES, NOR, SÜD, Einteiler,
//  SB, Azubis und je Team-Org einer (= alle Zeilen mit dieser Org).
//  Was nicht angehakt ist, wird ausgeblendet (die Daten
//  bleiben natürlich in der Datenbank). Die Auswahl wird in der Datei
//  planer.ansicht.json neben den Einstellungen gemerkt, so ist sie beim
//  nächsten Start wieder da. Jeder Steuerer hat seine eigene.
//  VBA-Vergleich: Zeilen ein- und ausblenden (Rows.Hidden = True).
//
//  Spaltenbreiten: Zieht man eine Spalte breiter oder schmaler, merkt
//  sich das Programm die Breite in derselben Datei (nur Spalten, die vom
//  Standard abweichen). Rechtsklick auf einen Spaltenkopf -> "Spalten-
//  breiten zurücksetzen" holt die Standardbreiten zurück.
//  VBA-Vergleich: Columns("H").ColumnWidth = 40, beim Öffnen wieder setzen.
// =====================================================================

using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Alle Zeilen der Woche, auch die ausgeblendeten (für Listen wie "Gruppe" und die Serie).</summary>
    private List<PlanZeile> _alleZeilen = new();

    /// <summary>Namen der Plangruppen, die gerade NICHT angezeigt werden.</summary>
    private readonly HashSet<string> _ausgeblendet = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Besondere Namen für die Haken (Plangruppe → Text). Standort-Gruppen heißen wie der
    /// Kurzname ihres Standorts (Grunddaten › Standorte), alle anderen wie die Plangruppe.
    /// </summary>
    private static readonly (string Text, string[] Gruppen)[] FesteHaken =
    {
        ("Steuerer", new[] { "Steuerung" }),
        // Azubis zeigt auch die Ausbilder, die bei einem Standort stehen (Wunsch 27.11.2026)
        ("Azubis", new[] { "Ausbildung", RollePrefix + "Ausbilder" }),
    };

    /// <summary>1.269: die Haken dieses Fensters (Text, Plangruppen), in der Reihenfolge der Plangruppen.</summary>
    private List<(string Text, string[] Gruppen)> _haken = new();

    /// <summary>Standardbreiten aus HauptFenster.xaml, je Feld (zum Vergleichen und Zurücksetzen).</summary>
    private readonly Dictionary<string, double> _standardBreiten = new();

    /// <summary>Wartet kurz nach dem Ziehen, damit nicht bei jedem Pixel gespeichert wird.</summary>
    private DispatcherTimer? _breitenSpeichern;

    private void AnsichtEinrichten(Einstellungen einstellungen)
    {
        if (_db == null) return;
        // 1.398: Pakete, die mit dem Update kamen (Planer\Designpakete\Eigene Pakete), selbst einspielen.
        // Nur wer das Recht 'erweiterungen' hat, darf das auch von Hand (Oberflaeche/PaketeMitUpdate.cs).
        try
        {
            if (!_db.NurLesen && _benutzer is { } ich && _db.HatRecht(ich.Id, "erweiterungen"))
            {
                // 1.524 (Anwender 13.12.2026: Start stand 35 s bei "Ansicht einrichten"): Das Hochladen großer
                // Pakete zu Azure dauert. Darum im Hintergrund, der Planer ist sofort bedienbar.
                // VBA-Vergleich: wie Application.OnTime für eine lange Arbeit, statt sie im Workbook_Open zu machen.
                var db = _db;
                int ichId = ich.Id;
                Task.Run(() => PaketeMitUpdate.Einspielen(db, ichId)).ContinueWith(t =>
                {
                    if (t.IsFaulted || t.Result.Count == 0) return;
                    // 1.401: Die Pakete waren schon geladen (LogoUndAbteilungLaden), also gleich neu laden,
                    // sonst erscheinen die frischen Designs erst beim übernächsten Start.
                    try
                    {
                        DesignPakete.Laden(db, neu: true);
                        LeisteLogoForm.Data = DesignPakete.Logo();
                        Statuszeile.Text = "Designpakete aus dem Update eingespielt: " + string.Join(", ", t.Result) +
                                           ". Neue Designs gelten nach erneutem Anklicken.";
                    }
                    catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
                }, TaskScheduler.FromCurrentSynchronizationContext());
                // 1.491 (Anwender): auch neuere Plugins aus dem Update (Planer\Plugins\<Name>\<Name>.dll) selbst
                // einspielen, bevor sie geladen werden (Erweiterungen/PluginsMitUpdate.cs)
                var (plugins, hinweis) = Erweiterungen.PluginsMitUpdate.Einspielen(_db, ich.Id);
                if (plugins.Count > 0) Statuszeile.Text = "Plugin aus dem Update eingespielt: " + string.Join(", ", plugins);
                else if (hinweis != null) Statuszeile.Text = hinweis;
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        DesignPakete.Laden(_db);   // freigegebene Design-Pakete aus der Datenbank (einmal je Start)

        // Was sich dieses Fenster gemerkt hat (Haken, Spaltenbreiten, Zoom, Platz auf dem
        // Bildschirm). Jedes Fenster hat seinen eigenen Teil in planer.ansicht.json,
        // siehe HauptFenster.Fenster.cs.
        var gemerkt = MeineAnsichtLaden(einstellungen);
        ModusEinrichten(gemerkt);    // Modus, Blindfisch, Design (HauptFenster.Modus.cs / .Design.cs)
        _ausgeblendet.UnionWith(gemerkt.Ausgeblendet);
        SpaltenbreitenEinrichten(gemerkt.Spaltenbreiten);

        // Haken bauen: erst die bekannten, dann alle übrigen Plangruppen
        List<Plangruppe> gruppen;
        try { gruppen = _db.LadePlangruppen(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return; }   // ohne Datenbank keine Haken (die Fehlermeldung kommt woanders)

        var namen = gruppen.Select(g => g.Name).ToList();
        // Wer hat (heute) die Rolle Ausbilder? Die gehören zusätzlich zum Haken Azubis.
        try { _ausbilder = _db.MitRolle("Ausbilder"); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); _ausbilder = new(); }
        // 1.269: je Plangruppe ein Haken, in ihrer Reihenfolge. Text: Kurzname des Standorts,
        // die festen Namen oben oder der Name der Plangruppe.
        Dictionary<int, string> kurz;
        try { kurz = _db.LadeStandortKurznamen(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); kurz = new(); }
        var haken = new List<(string Text, string[] Gruppen)>();
        foreach (var g in gruppen)
        {
            var fest = FesteHaken.FirstOrDefault(h => h.Gruppen.Contains(g.Name, StringComparer.OrdinalIgnoreCase));
            if (fest.Text != null) haken.Add((fest.Text, fest.Gruppen.Where(x => x.StartsWith(RollePrefix) || namen.Contains(x, StringComparer.OrdinalIgnoreCase)).ToArray()));
            else haken.Add((g.StandortId is int s && kurz.TryGetValue(s, out var k) ? k : g.Name, new[] { g.Name }));
        }
        _haken = haken.ToList();

        // Zusätzlich je Team-Org (Haken "Team" bei der Org): blendet alle Zeilen mit dieser Org
        // aus, egal in welcher Plangruppe sie stehen. Gemerkt wird das als "Org:" + Kürzel.
        try { _teamOrgs = _db.LadeTeamOrgs(); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        OrgMitHaken.Clear();
        // 1.736 (Wunsch 27.12.2026): Varianten einer Team-Org (gleiches Kürzel mit Ziffer dahinter, z. B. „Team2“,
        // „Team3“ zu „Team“) bekommen keinen eigenen Haken, der Haken der Grund-Org blendet sie mit ein und aus.
        // VBA-Vergleich: Left(Kürzel, Len(Kürzel) - Ziffern) nachschlagen und in dieselbe Gruppe stecken.
        string Grund(string k)
        {
            string ohne = k.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
            return ohne.Length > 0 && ohne.Length < k.Length && _teamOrgs.Contains(ohne, StringComparer.OrdinalIgnoreCase)
                ? _teamOrgs.First(t => t.Equals(ohne, StringComparison.OrdinalIgnoreCase)) : k;
        }
        foreach (var gruppe in _teamOrgs.GroupBy(Grund, StringComparer.OrdinalIgnoreCase))
        {
            foreach (var teamOrg in gruppe) OrgMitHaken.Add(teamOrg);
            var teile = gruppe.Select(t => OrgPrefix + t).ToArray();
            // früher einzeln ausgeblendet: eine Haken-Gruppe ist ganz an oder ganz aus (so wie der Haken aussieht)
            if (!teile.All(_ausgeblendet.Contains)) foreach (var t in teile) _ausgeblendet.Remove(t);
            haken.Add((gruppe.Key, teile));
        }

        GruppenFilter.Children.Clear();
        GruppenFilter.Children.Add(_anzeigenText = new TextBlock
        {
            Text = "Anzeigen:", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0),
            Foreground = (Brush)Application.Current.FindResource("LeisteSchriftLeise")
        });
        // Haken, die einen anderen mitnehmen (Einstellung haken_mitnehmen, z. B. "NOR=Team"):
        // NOR aus -> Team auch aus, NOR an -> Team auch an. Der mitgenommene Haken lässt
        // sich trotzdem jederzeit extra umschalten.
        var mitnehmen = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            string wert = _db.LadeEinstellungswerte().GetValueOrDefault("haken_mitnehmen") ?? "";
            foreach (var paar in wert.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                if (paar.Split('=', 2, StringSplitOptions.TrimEntries) is [var von, var zu] && von.Length > 0 && zu.Length > 0)
                    mitnehmen[von] = zu;
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        // 1.521 (Anwender): Infozeilen eines Standorts bleiben zu sehen, wenn ein anderer Haken an ist
        // (Einstellung haken_infozeilen, z. B. "Spezialteam=MM": nur Spezialteam an -> Infozeilen von MM trotzdem da).
        // VBA-Vergleich: eine kleine Nachschlagetabelle "wenn Haken X an, dann Infozeilen von Y zeigen".
        _infoMit.Clear();
        try
        {
            string wert = _db.LadeEinstellungswerte().GetValueOrDefault("haken_infozeilen") ?? "";
            foreach (var paar in wert.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                if (paar.Split('=', 2, StringSplitOptions.TrimEntries) is [var wenn, var dann]
                    && haken.FirstOrDefault(h => h.Text.Equals(wenn, StringComparison.OrdinalIgnoreCase)) is { Text: not null } quelle
                    && haken.FirstOrDefault(h => h.Text.Equals(dann, StringComparison.OrdinalIgnoreCase)) is { Text: not null } ziel)
                    _infoMit.Add((quelle.Gruppen, ziel.Gruppen.Where(g => !g.StartsWith(OrgPrefix) && !g.StartsWith(RollePrefix)).ToArray()));
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var boxen = new Dictionary<string, (CheckBox Box, string[] Gruppen)>();

        // Haken an/aus: die zugehörigen Gruppen ein- oder ausblenden
        void Setzen(string[] gruppen, bool an)
        {
            foreach (var g in gruppen)
                if (an) _ausgeblendet.Remove(g); else _ausgeblendet.Add(g);
        }

        // Ganz vorne "Alle": sind mehr Haken an als aus, gehen alle aus, sonst alle an.
        // Ein Kästchen mit Strich (weder an noch aus) heißt: teils, teils.
        var alle = new CheckBox
        {
            Content = "Alle", Margin = new Thickness(0, 0, 16, 0), VerticalAlignment = VerticalAlignment.Center,
            Foreground = (Brush)Application.Current.FindResource("LeisteSchrift"), FontWeight = FontWeights.SemiBold,
            ToolTip = "Alle ein- oder ausblenden: sind mehr Haken an, gehen alle aus, sonst alle an"
        };
        void AlleAnzeigen()
        {
            int an = boxen.Values.Count(b => b.Box.IsChecked == true);
            alle.IsChecked = an == boxen.Count ? true : an == 0 ? false : null;
        }
        alle.Click += (_, _) =>
        {
            int an = boxen.Values.Count(b => b.Box.IsChecked == true);
            bool alleAn = an * 2 <= boxen.Count;   // mehr aus als an (oder gleich viele) -> alle an
            foreach (var (box, gruppen) in boxen.Values)
            {
                box.IsChecked = alleAn;
                Setzen(gruppen, alleAn);
            }
            AlleAnzeigen();
            AnsichtSpeichern();
            Plan.CommitEdit();
            NeuLaden(weitersagen: false);
        };
        GruppenFilter.Children.Add(alle);

        foreach (var (text, zugehoerig) in haken)
        {
            var box = new CheckBox
            {
                Content = text, Margin = new Thickness(0, 0, 12, 0), VerticalAlignment = VerticalAlignment.Center,
                Foreground = (Brush)Application.Current.FindResource("LeisteSchrift"),
                IsChecked = !zugehoerig.All(_ausgeblendet.Contains),
                ToolTip = "Anzeigen: " + string.Join(", ", zugehoerig.Select(g => g.StartsWith(OrgPrefix) ? "alle Zeilen mit Org " + g[OrgPrefix.Length..]
                                                                  : g.StartsWith(RollePrefix) ? "alle mit Rolle " + g[RollePrefix.Length..]
                                                                  : g))
            };
            box.Click += (_, _) =>
            {
                bool an = box.IsChecked == true;
                Setzen(zugehoerig, an);
                if (mitnehmen.TryGetValue(text, out var anderer) && boxen.TryGetValue(anderer, out var mit))
                {
                    mit.Box.IsChecked = an;
                    Setzen(mit.Gruppen, an);
                }
                AlleAnzeigen();
                AnsichtSpeichern();
                Plan.CommitEdit();
                NeuLaden(weitersagen: false);   // nur die Ansicht hat sich geändert, nicht die Daten
            };
            boxen[text] = (box, zugehoerig);
            GruppenFilter.Children.Add(box);
        }
        AlleAnzeigen();
    }

    /// <summary>Kennzeichen in der Haken-Liste für "nach Org ausblenden" statt nach Plangruppe.</summary>
    private const string OrgPrefix = "Org:";

    /// <summary>Kennzeichen für "nach Rolle": "Rolle:Ausbilder" = alle Ausbilder, egal bei welchem Standort.</summary>
    private const string RollePrefix = "Rolle:";

    /// <summary>Mitarbeiter mit der Rolle Ausbilder (beim Bauen der Haken geladen).</summary>
    private HashSet<int> _ausbilder = new();

    /// <summary>Orgs mit eigenem Haken. Für ihre Zeilen zählt NUR dieser Haken, nicht der der Plangruppe.</summary>
    private readonly HashSet<string> OrgMitHaken = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Die Zeilen ohne die ausgeblendeten Gruppen. Tagesüberschriften bleiben immer.
    /// Zeilen einer Team-Org richten sich nur nach ihrem Haken: z. B. Standort aus, Team an -> nur
    /// das Team dieses Standorts ist zu sehen.
    /// </summary>
    /// Ausbilder sind zu sehen, wenn ihr Standort ODER der Haken Azubis an ist.
    private List<PlanZeile> Sichtbar(List<PlanZeile> zeilen) =>
        _ausgeblendet.Count == 0
            ? zeilen
            : zeilen.Where(z => z.Art == Zeilenart.Tageskopf
                                || (z.Org != null && OrgMitHaken.Contains(z.Org)
                                        ? !_ausgeblendet.Contains(OrgPrefix + z.Org)
                                        : !_ausgeblendet.Contains(z.Plangruppe)
                                          || (z.Art != Zeilenart.Info && z.MitarbeiterId is int m && _ausbilder.Contains(m)
                                              && !_ausgeblendet.Contains(RollePrefix + "Ausbilder"))
                                          || (z.Art == Zeilenart.Info && InfozeileMitgenommen(z.Plangruppe)))).ToList();

    /// <summary>1.521: Paare aus haken_infozeilen: (Gruppen des Hakens, der mitnimmt; Plangruppen, deren Infozeilen bleiben).</summary>
    private readonly List<(string[] Wenn, string[] Dann)> _infoMit = new();

    /// <summary>1.521: Bleibt die Infozeile dieser Plangruppe zu sehen, weil ein Haken aus haken_infozeilen an ist?</summary>
    private bool InfozeileMitgenommen(string plangruppe) =>
        _infoMit.Any(p => p.Dann.Contains(plangruppe, StringComparer.OrdinalIgnoreCase) && !p.Wenn.All(_ausgeblendet.Contains));

    /// <summary>Haken, Spaltenbreiten usw. dieses Fensters in planer.ansicht.json schreiben.</summary>
    private void AnsichtSpeichern()
    {
        MeineDatenAktualisieren();   // HauptFenster.Fenster.cs
        AnsichtDateiSchreiben(this);
        BandAktualisieren();         // 1.189: Modus, Stufen usw. im Menüband nachziehen
    }

    // -----------------------------------------------------------------
    //  Spaltenbreiten merken
    // -----------------------------------------------------------------

    /// <summary>
    /// Merkt sich die Standardbreiten, setzt die gespeicherten Breiten und
    /// passt ab jetzt auf, wenn jemand eine Spalte breiter oder schmaler zieht.
    /// </summary>
    private void SpaltenbreitenEinrichten(Dictionary<string, double>? gemerkt)
    {
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
        {
            _standardBreiten[spalte.Feld] = spalte.Width.Value;
            // 1.188: erst die Breite des Designs (Old Robert), darüber nur, was jemand selbst gezogen hat.
            // So kommen neue Design-Breiten bei allen an, die die Spalte nie verändert haben.
            double design = StandardBreite(spalte.Feld);
            if (Math.Abs(design - spalte.Width.Value) >= 1) spalte.Width = new DataGridLength(design);
            if (gemerkt != null && gemerkt.TryGetValue(spalte.Feld, out double breite) && breite is >= 15 and <= 3000
                && !AlteDesignBreite(spalte.Feld, breite))
                spalte.Width = new DataGridLength(breite);
        }

        // Jede Breitenänderung melden lassen (wie ein Change-Ereignis nur für die Breite).
        // DependencyPropertyDescriptor: "sag mir Bescheid, wenn sich diese Eigenschaft ändert".
        var beobachter = DependencyPropertyDescriptor.FromProperty(DataGridColumn.ActualWidthProperty, typeof(DataGridColumn));
        foreach (var spalte in Plan.Columns.Where(s => s != SpalteFueller))
            beobachter.AddValueChanged(spalte, (_, _) => BreiteGeaendert());

        // Nach dem Ziehen 0,8 Sekunden warten, dann einmal speichern
        _breitenSpeichern = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(800) };
        _breitenSpeichern.Tick += (_, _) => { _breitenSpeichern.Stop(); AnsichtSpeichern(); };

        // Rechtsklick auf einen Spaltenkopf: Breiten zurücksetzen.
        // Ein eigener Stil auf Basis des dunklen Spaltenkopfs, der nur das Menü ergänzt.
        var zuruecksetzen = new MenuItem { Header = "Spaltenbreiten zurücksetzen" };
        zuruecksetzen.Click += (_, _) => SpaltenbreitenZuruecksetzen();
        var menue = new ContextMenu();
        menue.Items.Add(zuruecksetzen);
        var kopfStil = new Style(typeof(System.Windows.Controls.Primitives.DataGridColumnHeader), Plan.ColumnHeaderStyle);
        kopfStil.Setters.Add(new Setter(ContextMenuProperty, menue));
        Plan.ColumnHeaderStyle = kopfStil;

        Plan.Loaded += (_, _) => FuellerAnpassen();
    }

    private void BreiteGeaendert()
    {
        FuellerAnpassen();
        RandSchattenSetzen();   // 1.127: Breite des Rand-Schattens folgt der ID-Spalte
        if (_breitenSpeichern == null) return;
        _breitenSpeichern.Stop();    // neu anfangen zu warten, solange noch gezogen wird
        _breitenSpeichern.Start();
    }

    /// <summary>Nur die Spalten, deren Breite vom Standard abweicht (gerundet auf ganze Pixel).</summary>
    private Dictionary<string, double> GeaenderteBreiten()
    {
        var ergebnis = new Dictionary<string, double>();
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
        {
            double breite = Math.Round(spalte.ActualWidth > 0 ? spalte.ActualWidth : spalte.Width.Value);
            if (Math.Abs(breite - StandardBreite(spalte.Feld)) < 1) continue;   // 1.188: Maßstab ist die Design-Breite
            ergebnis[spalte.Feld] = breite;
        }
        return ergebnis;
    }

    /// <summary>
    /// 1.188: Breite einer Spalte, wenn niemand sie verändert hat: die des Designs (Old Robert),
    /// sonst die eingebaute aus HauptFenster.xaml.
    /// </summary>
    private double StandardBreite(string feld)
    {
        double grund = Wirksam?.Spaltenbreiten is { } design && design.TryGetValue(feld, out double b) && b >= 15 ? b
                     : _standardBreiten.TryGetValue(feld, out double standard) ? standard : 0;
        // Anwender 27.12.2026: Fahrzeug so breit, dass jedes Fahrzeug in eine Zeile passt (außer Old Robert, dort fest)
        if (feld == "Fahrzeug" && !FahrzeugBreiteFest) return Math.Max(grund, FahrzeugBreitePassend());
        return grund;
    }

    /// <summary>Old Robert (Excel-Look) behält seine feste Fahrzeugbreite.</summary>
    private bool FahrzeugBreiteFest => Wirksam?.ExcelMarkierung == true && Wirksam?.Spaltenbreiten?.ContainsKey("Fahrzeug") == true;

    /// <summary>
    /// Breite, in die die längste Fahrzeug-Bezeichnung aus den Grunddaten in einer Zeile passt, in der Schrift
    /// des Plans, mit Platz für das Warnzeichen „ ⚠“ und das Polster der Zelle. Einmal je Schrift und Größe gerechnet.
    /// VBA-Vergleich: wie „Spaltenbreite automatisch anpassen“, nur über alle Fahrzeuge statt über die sichtbaren Zellen.
    /// </summary>
    private double FahrzeugBreitePassend()
    {
        string schluessel = Plan.FontFamily.Source + "|" + Plan.FontSize;
        if (_fahrzeugBreite.Schluessel == schluessel) return _fahrzeugBreite.Breite;
        var texte = new List<string>();
        try { if (_db != null) texte.AddRange(_db.LadeFahrzeugAuswahl().Select(f => f.Text)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        if (texte.Count == 0) return 0;
        var schrift = new Typeface(Plan.FontFamily, FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        double breit = texte.Where(t => !string.IsNullOrEmpty(t))
            .Select(t => new FormattedText(t + " ⚠", System.Globalization.CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                                           schrift, Plan.FontSize, Brushes.Black, dpi).WidthIncludingTrailingWhitespace)
            .DefaultIfEmpty(0).Max();
        double ergebnis = Math.Min(400, Math.Ceiling(breit + 24));   // Polster und Rand der Zelle, höchstens 400 Pixel
        _fahrzeugBreite = (schluessel, ergebnis);
        return ergebnis;
    }
    private (string? Schluessel, double Breite) _fahrzeugBreite;

    /// <summary>
    /// 1.188: Breiten, die Old Robert bis 1.187 hatte (Excel bei 95 %). Bis 1.187 wurden sie in
    /// planer.ansicht.json mitgespeichert, als hätte man sie selbst gezogen. Steht dort genau so
    /// ein alter Wert, gilt jetzt die neue Design-Breite.
    /// </summary>
    private static readonly Dictionary<string, double[]> AlteOldRobertBreiten = new()
    {
        ["Bereitschaft"] = new[] { 23.0 }, ["Name"] = new[] { 103.0 }, ["IdNummer"] = new[] { 29.0 }, ["Org"] = new[] { 69.0 },
        ["Gruppe"] = new[] { 43.0 }, ["Fahrzeug"] = new[] { 202.0 }, ["Taetigkeit"] = new[] { 575.0 }, ["Ort"] = new[] { 169.0 },
        ["Hinweis"] = new[] { 237.0 }, ["Zeit"] = new[] { 60.0 }, ["Auftrag"] = new[] { 99.0 }, ["Produkt"] = new[] { 60.0 },
        ["EingetragenVon"] = new[] { 97.0 }, ["Erledigt"] = new[] { 63.0 }, ["Gruende"] = new[] { 160.0 }
    };

    private bool AlteDesignBreite(string feld, double breite) =>
        Wirksam?.Spaltenbreiten != null && AlteOldRobertBreiten.TryGetValue(feld, out var alt)
        && alt.Any(a => Math.Abs(a - breite) < 1);

    private void SpaltenbreitenZuruecksetzen()
    {
        // 1.115: Hat das Design eigene Breiten (Old Robert), gelten diese als Standard
        var design = Wirksam?.Spaltenbreiten;
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
            if (spalte.Feld == "Org" && Wirksam?.OrgPassend == true)
                spalte.Width = new DataGridLength(OrgBreitePassend());   // 1.125 Zero Day
            else if (spalte.Feld == "Fahrzeug")
                spalte.Width = new DataGridLength(StandardBreite("Fahrzeug"));
            else if (design != null && design.TryGetValue(spalte.Feld, out double b) && b >= 15)
                spalte.Width = new DataGridLength(b);
            else if (_standardBreiten.TryGetValue(spalte.Feld, out double standard))
                spalte.Width = new DataGridLength(standard);
        AnsichtSpeichern();
    }

    /// <summary>
    /// 1.125: Breite, in die der längste Org-Wert passt (alle Org aus der Datenbank, auch Urlaub/Krank und
    /// "Abwesend"), in der Schrift des Plans, fett, dazu Platz für den Knopf-Rand und die Zelle.
    /// </summary>
    private double OrgBreitePassend()
    {
        var texte = new List<string> { "Abwesend" };
        try { if (_db != null) texte.AddRange(_db.LadeOrgAuswahl(true).Select(o => o.Text)); } catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var schrift = new Typeface(Plan.FontFamily, FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        double breit = texte.Where(t => !string.IsNullOrEmpty(t))
            .Select(t => new FormattedText(t, System.Globalization.CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                                           schrift, Plan.FontSize, Brushes.Black, dpi).WidthIncludingTrailingWhitespace)
            .DefaultIfEmpty(50).Max();
        return Math.Ceiling(breit + 2 * (4 + 1) + 16);   // Knopf-Abstand und -Rand links/rechts, Polster der Zelle
    }

    /// <summary>Welche Design-Breiten zuletzt galten (null = keine). Beim ersten Aufruf nur merken.</summary>
    private string? _designBreiten;
    private bool _designBreitenBekannt;

    /// <summary>
    /// 1.115: Beim Wechsel auf ein Design mit eigenen Spaltenbreiten (Old Robert) diese setzen,
    /// beim Wechsel weg davon die Standardbreiten zurückholen. Beim Start nichts ändern,
    /// dann gelten die gemerkten Breiten aus planer.ansicht.json.
    /// </summary>
    private void DesignBreitenSetzen()
    {
        var breiten = Wirksam?.Spaltenbreiten;
        string? schluessel = breiten == null ? null
            : string.Join(";", breiten.OrderBy(x => x.Key).Select(x => x.Key + "=" + x.Value));
        if (Wirksam?.OrgPassend == true) schluessel = (schluessel ?? "") + ";OrgPassend";
        if (!_designBreitenBekannt || !IsLoaded)
        {
            _designBreitenBekannt = true;
            _designBreiten = schluessel;
            _designBreitenWerte = breiten == null ? null : new Dictionary<string, double>(breiten);
            _designBreitenOrgPassend = Wirksam?.OrgPassend == true;
            _designBreitenFahrzeugFest = FahrzeugBreiteFest;
            return;
        }
        if (schluessel == _designBreiten) return;
        // 1.728: Was jemand im bisherigen Design selbst gezogen hat, je Design merken
        // (Vergleich mit den Breiten des BISHERIGEN Designs, Wirksam ist schon das neue)
        var bisher = new Dictionary<string, double>();
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
        {
            double breite = Math.Round(spalte.ActualWidth > 0 ? spalte.ActualWidth : spalte.Width.Value);
            double vorgabe = spalte.Feld == "Org" && _designBreitenOrgPassend ? OrgBreitePassend()
                           : spalte.Feld == "Fahrzeug" && !_designBreitenFahrzeugFest
                               ? Math.Max(_designBreitenWerte?.GetValueOrDefault("Fahrzeug") is >= 15 and var fb ? fb : _standardBreiten.GetValueOrDefault("Fahrzeug"), FahrzeugBreitePassend())
                           : _designBreitenWerte != null && _designBreitenWerte.TryGetValue(spalte.Feld, out double b) && b >= 15 ? b
                           : _standardBreiten.TryGetValue(spalte.Feld, out double s) ? s : breite;
            if (Math.Abs(breite - vorgabe) >= 1) bisher[spalte.Feld] = breite;
        }
        if (_meineDaten is { } daten)
        {
            if (bisher.Count > 0) daten.BreitenJeDesign[_designBreiten ?? "-"] = bisher;
            else daten.BreitenJeDesign.Remove(_designBreiten ?? "-");
        }
        _designBreiten = schluessel;
        _designBreitenWerte = breiten == null ? null : new Dictionary<string, double>(breiten);
        _designBreitenOrgPassend = Wirksam?.OrgPassend == true;
        _designBreitenFahrzeugFest = FahrzeugBreiteFest;
        SpaltenbreitenZuruecksetzen();
        // ... und die eigenen Breiten des neuen Designs wieder einsetzen, wenn es welche gibt
        if (_meineDaten?.BreitenJeDesign.TryGetValue(schluessel ?? "-", out var eigene) == true)
        {
            foreach (var spalte in Plan.Columns.OfType<PlanSpalte>())
                if (eigene!.TryGetValue(spalte.Feld, out double breite) && breite is >= 15 and <= 3000)
                    spalte.Width = new DataGridLength(breite);
            AnsichtSpeichern();
        }
    }

    /// <summary>1.728: Breiten und OrgPassend des Designs, das zuletzt galt (Maßstab für "selbst gezogen").</summary>
    private Dictionary<string, double>? _designBreitenWerte;
    private bool _designBreitenOrgPassend;
    private bool _designBreitenFahrzeugFest;

    /// <summary>
    /// Die leere Füllspalte ganz rechts genau so breit machen, dass sie bis zum
    /// rechten Rand reicht. Sind die Spalten zusammen breiter als das Fenster,
    /// ist sie 0 breit und unten erscheint die Bildlaufleiste.
    /// </summary>
    private void FuellerAnpassen()
    {
        if (SpalteFueller == null || Plan.ActualWidth <= 0) return;
        SchmalAnpassen();   // sehr schmal: Spalte B weg, Rand dünn (HauptFenster.Schmal.cs)
        double belegt = Plan.Columns.Where(s => s != SpalteFueller && s.Visibility == Visibility.Visible)
                                    .Sum(s => s.ActualWidth);
        // Plan.ActualWidth ist ohne Zoom gemessen, genau wie die Spaltenbreiten.
        // Abziehen: senkrechte Bildlaufleiste und 2 Pixel für den Rahmen der Tabelle.
        double rest = Math.Max(0, Math.Floor(Plan.ActualWidth - BreiteSenkrechteLeiste() - belegt - 2));
        if (Math.Abs(SpalteFueller.Width.Value - rest) >= 1)
            SpalteFueller.Width = new DataGridLength(rest);
    }
}
