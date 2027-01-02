// =====================================================================
//  HauptFenster.Erweiterungen.cs – was Plugins im Hauptfenster dürfen
// =====================================================================
//  Der Planer gibt jedem Plugin beim Start einen "Kontext" (IPlanerKontext,
//  Erweiterungen/PluginSchnittstelle.cs). Hier steht, was dabei passiert:
//  Statuszeile, Meldung, Punkte im Zahnrad-Menü; ab Version 2 auch Datenbank,
//  Ja/Nein-Fragen und die Tagesmarkierung "Dienst" (Erweiterungen/Dienst.cs).
//  1.475 (Version 6): Tastenkürzel der Plugins (Erweiterungen/Tastenkuerzel.cs),
//  ausgewertet in Fenster_PreviewKeyDown (HauptFenster.xaml.cs) über
//  PluginKuerzelAusfuehren. Die Kürzel des Planers gehen immer vor.
//  1.551 (Version 10): eigene Punkte im Rechtsklickmenü eines Eintrags
//  (PluginMenueVorbereiten, aus MenueVorbereiten), Knopf neben „Ordner öffnen“
//  im Pool, Einstellungen und Pool-Ablagen lesen.
//  Version 11: eigene Listen der Plugins bedienen wie den Pool (Zoom,
//  Rad-Klick-Rollen) und aus einem Plugin zu einem Eintrag im Plan springen.
//  VBA-Vergleich: öffentliche Prozeduren in der Arbeitsmappe, die ein
//  Add-In aufrufen darf.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Zahnrad-Punkte, die Plugins hinzugefügt haben (Text, Aktion).</summary>
    /// 1.660 (Anwender 22.12.2026): für ALLE Planer-Fenster gemeinsam (static). Die Plugins starten nur einmal
    /// mit dem ersten Fenster; vorher fehlten „Aufmaße …“ und „Material …“ im Zahnrad weiterer Fenster.
    /// VBA-Vergleich: Public-Variable in einem Modul statt einer Variablen je UserForm.
    private static readonly List<(string Text, Action Aktion)> _pluginPunkte = new();
    // Punkte, die direkt unter „Auftragspool …“ stehen sollen (Schnittstelle 12)
    private static readonly List<(string Text, Action Aktion)> _pluginPoolPunkte = new();

    /// <summary>Einmal nach dem Öffnen des Fensters: alle geladenen Plugins starten.</summary>
    public void PluginsStarten()
    {
        // 1.257: erst jetzt laden, weil die freigegebenen Plugins in der Datenbank stehen
        PluginLader.Laden(_db, benutzerId: _benutzer?.Id);   // 1.616: mit Benutzer (abgelöste Plugins aufräumen)
        if (PluginLader.Alle.Count == 0) return;
        string vorher = Erweiterungen.Dienst.Name + Erweiterungen.Dienst.Kurz;
        string? logoVorher = DesignPakete.LogoVonPlugin;
        Erweiterungen.Tastenkuerzel.Leeren();   // 1.475: neu anmelden lassen
        Erweiterungen.NeuLaden.Leeren();        // 1.495
        PluginLader.Starten(new Kontext(this));
        // 1.275: Plugin bringt ein Logo mit -> Leiste in allen Fenstern neu (das Logo kam vorher schon dran)
        if (DesignPakete.LogoVonPlugin != logoVorher)
            foreach (var f in Application.Current.Windows.OfType<HauptFenster>())
                f.LogoUndAbteilungLaden();
        // Hat ein Plugin die Tagesmarkierung umbenannt: Spaltenkopf und Buchstaben in allen Fenstern neu
        if (Erweiterungen.Dienst.Name + Erweiterungen.Dienst.Kurz != vorher)
            foreach (var f in Application.Current.Windows.OfType<HauptFenster>())
            {
                f.KopfTextSetzen();
                f.NeuLaden();
            }
        int fehler = PluginLader.Alle.Count(p => p.Fehler != null);
        if (fehler > 0)
            Statuszeile.Text = $"{fehler} Plugin(s) konnten nicht geladen werden (Grunddaten › Erweiterungen).";
    }

    /// <summary>Die Zahnrad-Punkte der Plugins ins Menü hängen (aus Einstellungen_Click).</summary>
    private void PluginPunkteAnhaengen(System.Windows.Controls.ContextMenu menue)
    {
        if (_pluginPunkte.Count == 0) return;
        menue.Items.Add(new System.Windows.Controls.Separator());
        PluginPunkteAnhaengen(menue, _pluginPunkte, true);
    }

    /// <summary>
    /// 1.798 (Schnittstelle 32): die Tag-Punkte der Plugins für diesen Tag ans Menü hängen (My-Planer).
    /// Gibt false zurück, wenn kein Plugin welche hat. Fehler im Plugin werden gemeldet, wie bei den anderen Punkten.
    /// </summary>
    internal bool TagMenueAnhaengen(System.Windows.Controls.ContextMenu menue, DateOnly tag)
    {
        var punkte = Erweiterungen.Auftraege.TagMenue;
        if (punkte.Count == 0) return false;
        if (menue.Items.Count > 0) menue.Items.Add(new System.Windows.Controls.Separator());
        PluginPunkteAnhaengen(menue, punkte.Select(p => (p.Text, (Action)(() => p.Aktion(tag)))).ToList(), true);
        for (int i = 0; i < punkte.Count; i++)
            if (menue.Items[menue.Items.Count - punkte.Count + i] is MenuItem m) m.ToolTip = punkte[i].Tipp;
        return true;
    }

    /// <summary>Plugin-Punkte ins Menü hängen; ein Fehler im Plugin wird gemeldet, stört den Planer aber nicht.</summary>
    private void PluginPunkteAnhaengen(System.Windows.Controls.ContextMenu menue, List<(string Text, Action Aktion)> punkte, bool aktiv)
    {
        foreach (var (text, aktion) in punkte)
        {
            var punkt = new System.Windows.Controls.MenuItem { Header = text, IsEnabled = aktiv };
            punkt.Click += (_, _) =>
            {
                // Ein Fehler im Plugin soll den Planer nicht stören
                try { aktion(); }
                catch (Exception f)
                {
                    Fehlerprotokoll.Schreiben("Plugin-Menüpunkt " + text, f);
                    Meldung.Show("Der Menüpunkt „" + text + "“ eines Plugins hat einen Fehler gemeldet:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                                 "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            };
            menue.Items.Add(punkt);
        }
    }

    // -----------------------------------------------------------------
    //  1.551: Rechtsklickmenü am Eintrag (Schnittstelle 10)
    // -----------------------------------------------------------------
    /// <summary>Die Menüpunkte der Plugins in diesem Fenster (einmal angelegt) und die Zeile, für die das Menü offen ist.</summary>
    private List<MenuItem>? _pluginMenue;
    private PlanZeile? _pluginMenueZeile;

    /// <summary>
    /// Beim Öffnen des Rechtsklickmenüs (MenueVorbereiten): die Punkte der Plugins beim ersten Mal unter
    /// „Serie entfernen …“ einhängen (mit Trennlinie) und jedes Mal fragen, ob sie für diese Zeile gelten.
    /// Graue Punkte blendet NichtNutzbareAusblenden danach aus.
    /// VBA-Vergleich: CommandBars("Cell").Controls.Add mit .Enabled je nach markierter Zelle.
    /// </summary>
    private void PluginMenueVorbereiten(PlanZeile zeile, string? feld = null)
    {
        var punkte = Erweiterungen.Auftraege.EintragMenue;
        if (punkte.Count == 0 || Plan.ContextMenu is not { } menue) return;
        if (_pluginMenue == null)
        {
            _pluginMenue = new List<MenuItem>();
            int nach = menue.Items.IndexOf(MenueSerieEntfernen);
            int stelle = nach >= 0 ? nach + 1 : menue.Items.Count;
            bool unten = Enumerable.Range(0, punkte.Count).Any(i => !Erweiterungen.Auftraege.EintragMenueOben(i));
            if (unten) menue.Items.Insert(stelle++, new System.Windows.Controls.Separator());
            // 1.781: Punkte „ganz oben“ kommen vor alles andere, darunter eine Trennlinie
            int oben = 0;
            if (Enumerable.Range(0, punkte.Count).Any(Erweiterungen.Auftraege.EintragMenueOben))
            {
                menue.Items.Insert(0, new System.Windows.Controls.Separator());
                stelle++;
            }
            for (int nr = 0; nr < punkte.Count; nr++)
            {
                var (text, tipp, _, aktion) = punkte[nr];
                var punkt = new MenuItem { Header = text, ToolTip = tipp };
                punkt.Click += (_, _) =>
                {
                    if (_pluginMenueZeile is not { } z) return;
                    // Ein Fehler im Plugin soll den Planer nicht stören (wie bei den Zahnrad-Punkten)
                    try { aktion(z); }
                    catch (Exception f)
                    {
                        Fehlerprotokoll.Schreiben("Plugin-Menüpunkt " + text, f);
                        Meldung.Show("Der Menüpunkt „" + text + "“ eines Plugins hat einen Fehler gemeldet:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                                     "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                };
                if (Erweiterungen.Auftraege.EintragMenueOben(nr)) { menue.Items.Insert(oben++, punkt); stelle++; }
                else menue.Items.Insert(stelle++, punkt);
                _pluginMenue.Add(punkt);
            }
        }
        _pluginMenueZeile = zeile;
        for (int i = 0; i < _pluginMenue.Count && i < punkte.Count; i++)
        {
            bool an;
            // 1.803: Punkte für eine Spalte nur, wenn in diese Spalte geklickt wurde (sonst grau = ausgeblendet)
            if (Erweiterungen.Auftraege.EintragMenueSpalte(i) is { } nurSpalte && !string.Equals(nurSpalte, feld, StringComparison.Ordinal)) an = false;
            else try { an = punkte[i].Aktiv(zeile); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Plugin-Menüpunkt " + punkte[i].Text, f); an = false; }
            _pluginMenue[i].IsEnabled = an;
        }
    }

    // -----------------------------------------------------------------
    //  1.475: Tastenkürzel der Plugins (Schnittstelle 6)
    // -----------------------------------------------------------------
    /// <summary>
    /// Gehört der Tastendruck zu einem Plugin-Kürzel? Dann (mit Recht) die Aktion ausführen.
    /// true = erledigt. Ohne das nötige Recht passiert nichts, die Taste geht normal weiter.
    /// VBA-Vergleich: das Makro hinter Application.OnKey, mit "If Not HatRecht Then Exit Sub".
    /// </summary>
    private bool PluginKuerzelAusfuehren(KeyEventArgs e)
    {
        if (e.Handled || Erweiterungen.Tastenkuerzel.Alle.Count == 0) return false;
        // Mit Alt meldet WPF die Taste als Key.System, die eigentliche steht in SystemKey
        string? taste = TastenName(e.Key == Key.System ? e.SystemKey : e.Key);
        if (taste == null) return false;
        var mit = Umschalttasten.Keine;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) mit |= Umschalttasten.Strg;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) mit |= Umschalttasten.Umschalt;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Alt)) mit |= Umschalttasten.Alt;
        if (Erweiterungen.Tastenkuerzel.Suchen(mit, taste) is not { } k) return false;
        if (k.Recht != null)
        {
            bool darf;
            try { darf = _db != null && _benutzer is { } ich && _db.HatRecht(ich.Id, k.Recht); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Plugin-Tastenkürzel " + k.Kuerzel, f); darf = false; }
            if (!darf) return false;
        }
        e.Handled = true;
        // Ein Fehler im Plugin soll den Planer nicht stören (wie bei den Zahnrad-Punkten)
        try { k.Aktion(); }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Plugin-Tastenkürzel " + k.Kuerzel + " (" + k.Plugin + ")", f);
            Meldung.Show("Das Tastenkürzel „" + k.Kuerzel + "“ eines Plugins hat einen Fehler gemeldet:\n\n" + Fehlerprotokoll.Verstaendlich(f),
                         "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        return true;
    }

    /// <summary>
    /// WPF-Taste -> Name wie in Erweiterungen/Tastenkuerzel.cs. Umlaute nach deutscher Tastatur
    /// (Ü = Oem1, Ö = Oem3, Ä = Oem7, ß = Oem4). null = Taste, die kein Plugin bekommt.
    /// </summary>
    internal static string? TastenName(Key taste) => taste switch
    {
        >= Key.A and <= Key.Z => taste.ToString(),
        >= Key.D0 and <= Key.D9 => ((char)('0' + (taste - Key.D0))).ToString(),
        >= Key.NumPad0 and <= Key.NumPad9 => ((char)('0' + (taste - Key.NumPad0))).ToString(),
        >= Key.F1 and <= Key.F24 => "F" + (taste - Key.F1 + 1),
        Key.Oem1 => "Ü", Key.Oem3 => "Ö", Key.Oem7 => "Ä", Key.Oem4 => "ß", Key.Oem2 => "#",
        Key.OemPlus or Key.Add => "+", Key.OemMinus or Key.Subtract => "-",
        Key.OemComma => ",", Key.OemPeriod => ".",
        Key.Enter => "ENTER", Key.Escape => "ESC", Key.Delete => "ENTF", Key.Insert => "EINFG",
        Key.Home => "POS1", Key.End => "ENDE", Key.PageUp => "BILD AUF", Key.PageDown => "BILD AB",
        Key.Tab => "TAB", Key.Space => "LEER",
        Key.Left => "LINKS", Key.Right => "RECHTS", Key.Up => "HOCH", Key.Down => "RUNTER",
        _ => null
    };

    /// <summary>Was ein Plugin über den Kontext tun kann (Version 1).</summary>
    private sealed class Kontext : IPlanerKontext
    {
        private readonly HauptFenster _fenster;
        public Kontext(HauptFenster fenster) => _fenster = fenster;

        public string Programmversion => Daten.Programmversion.Nummer;

        public void Hinweis(string text) => _fenster.Dispatcher.Invoke(() => _fenster.Statuszeile.Text = text);

        public void Meldung(string text) => _fenster.Dispatcher.Invoke(() =>
            Oberflaeche.Meldung.Show(text, "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Information));

        public void ZahnradPunkt(string text, Action aktion) { _pluginPunkte.RemoveAll(p => p.Text == text); _pluginPunkte.Add((text, aktion)); }
        public void ZahnradPunktBeimPool(string text, Action aktion) { _pluginPoolPunkte.RemoveAll(p => p.Text == text); _pluginPoolPunkte.Add((text, aktion)); }
        public void PoolSpalte(string kopf, Func<Daten.PoolAuftrag, string?> wert, double breite = 70) =>
            Erweiterungen.Auftraege.PoolSpalteHinzufuegen(kopf, wert, breite);
        public void PoolSpalteMitTipp(string kopf, Func<Daten.PoolAuftrag, string?> wert, double breite, Func<Daten.PoolAuftrag, string?> tipp)
        {
            Erweiterungen.Auftraege.PoolSpalteHinzufuegen(kopf, wert, breite);
            Erweiterungen.Auftraege.PoolSpaltenTippSetzen(wert, tipp);
        }

        public void PoolMenuePunkt(string text, Func<Daten.PoolAuftrag, bool> sichtbar, Action<Daten.PoolAuftrag> aktion) =>
            Erweiterungen.Auftraege.PoolMenuePunktHinzufuegen(text, sichtbar, aktion);

        public PlanerDatenbank? Datenbank => _fenster._db;

        public bool Frage(string text, string titel) => _fenster.Dispatcher.Invoke(() =>
            Oberflaeche.Meldung.Show(text, titel, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes);

        public void DienstBenennen(string name, string kurz, string? mehrzahl) => Erweiterungen.Dienst.Benennen(name, kurz, mehrzahl);

        public void DienstRegel(Func<DienstAenderung, IEnumerable<DateOnly>?> regel) =>
            Erweiterungen.Dienst.RegelHinzufuegen(PluginLader.StartetGerade ?? "Plugin", regel);

        // ---- Version 3 (1.262) --------------------------------------------
        // Auswahl und ZumTag gelten für das Fenster, das gerade vorne ist (bei mehreren Fenstern)
        private static HauptFenster Aktiv(HauptFenster vorgabe) =>
            Application.Current.Windows.OfType<HauptFenster>().FirstOrDefault(f => f.IsActive) ?? vorgabe;

        public T? Auswahl<T>(string titel, string text, IReadOnlyList<T> eintraege, Func<T, string> anzeige) where T : class =>
            _fenster.Dispatcher.Invoke(() => Aktiv(_fenster).Auswahl(titel, text, eintraege.ToList(), anzeige));

        public string? WortWahl(string titel, string text, IReadOnlyList<string> woerter) =>
            _fenster.Dispatcher.Invoke(() => Aktiv(_fenster).WortWahl(titel, text, woerter));

        public void ZumTag(DateOnly tag) => _fenster.Dispatcher.Invoke(() =>
        {
            var f = Aktiv(_fenster);
            f.ZeigeWoche(tag, true);
            f.Activate();
        });

        public void Nachschlagen(Func<string, bool> erkennt, Func<NachschlagAnfrage, NachschlagErgebnis?> suchen) =>
            Erweiterungen.Nachschlagen.Hinzufuegen(PluginLader.StartetGerade ?? "Plugin", erkennt, suchen);

        public void ReportAbschnitt(Func<ReportAnfrage, ReportAbschnitt?> bauen) =>
            ReportErweiterung.Hinzufuegen(PluginLader.StartetGerade ?? "Plugin", bauen);

        // ---- Version 4 (1.263): Aufträge und Pool --------------------------
        public int? BenutzerId => _fenster._benutzer?.Id;

        public void Ordnermuster(Func<string, PoolAuftrag?> zerlegen) => Auftraege.OrdnermusterSetzen(zerlegen);

        public void Bereichsname(Func<string, string> name) => Auftraege.BereichsnameSetzen(name);

        public void PoolWerte(Func<PoolAuftrag, EintragsWerte?> werte) => Auftraege.PoolWerteHinzufuegen(werte);

        public void PoolQuelle(string schluessel, string anzeige, Func<string?> einlesen) =>
            Auftraege.PoolQuelleHinzufuegen(schluessel, anzeige, einlesen);

        public void PoolKnopf(Func<string> beschriftung, Func<object, int> klick) => Auftraege.PoolKnopfHinzufuegen(beschriftung, klick);

        // ---- Version 6 (1.475): Tastenkürzel -------------------------------
        public bool TastenkuerzelAnmelden(string tasten, string beschreibung, Action aktion, string? recht = null) =>
            Erweiterungen.Tastenkuerzel.Hinzufuegen(PluginLader.StartetGerade ?? "Plugin", tasten, beschreibung, aktion, recht) == null;

        // ---- Version 7 (1.488): externe Pool-Quelle ------------------------
        public void PoolExtern(string schluessel, string anzeige, string? nummernMuster) =>
            Auftraege.ExternSetzen(schluessel, anzeige, nummernMuster);

        public void PoolNeuZeigen() => _fenster.Dispatcher.BeginInvoke(() => PoolGeaendert?.Invoke());

        // ---- Version 9 (1.495): F5 ---------------------------------------------
        public void BeiF5(Action aktion) => Erweiterungen.NeuLaden.Hinzufuegen(PluginLader.StartetGerade ?? "Plugin", aktion);

        // ---- Version 10 (1.551): Rechtsklick am Eintrag, Pool-Knopf rechts, Einstellungen ----
        public void EintragMenuePunkt(string text, string? tipp, Func<PlanZeile, bool> aktiv, Action<PlanZeile> aktion) =>
            Auftraege.EintragMenueHinzufuegen(text, tipp, aktiv, aktion);

        public void PoolKnopfRechts(string text, string? tipp, Action<object> klick) => Auftraege.PoolKnopfRechtsHinzufuegen(text, tipp, klick);

        public string? Einstellung(string schluessel) =>
            _fenster._db?.LadeEinstellungswerte().GetValueOrDefault(schluessel) is { } w && PoolPfad(w) is { Length: > 0 } p ? p : null;

        public IReadOnlyList<(string Name, string Pfad)> PoolBereiche() =>
            _fenster._db is { } db ? HauptFenster.PoolBereiche(db.LadeEinstellungswerte()) : Array.Empty<(string, string)>();

        // ---- Version 11: Liste bedienen wie im Pool, zum Eintrag springen ----
        public void ListeBedienen(object fensterObjekt, object listeObjekt, int zoom = 100, Action<int>? gemerkt = null)
        {
            if (fensterObjekt is not Window fenster || listeObjekt is not FrameworkElement liste) return;
            // dieselbe Lupe wie im Auftragspool (HauptFenster.Auftragspool.cs, ListeZoomEinrichten)
            // 1.696: Ist die „Liste“ der ganze Fensterinhalt, zoomt Strg + Mausrad das Fenster (Blindfisch × eigener Zoom),
            // sonst hätten Lupe und Blindfisch dieselbe Vergrößerung überschrieben (Strg + Mausrad tat nichts).
            if (!ReferenceEquals(liste, fenster.Content))
                ListeZoomEinrichten(liste, zoom, (prozent, merken) => { if (merken) gemerkt?.Invoke(prozent); });
            // Rad-Klick-Rollen und seitlich kippen wie im Pool (HauptFenster.AutoRollen.cs)
            // 1.777 (Anwender 29.12.2026, Fenster mit mehreren Tabellen: „Autoscroll und seitliches Scrollen geht hier nicht“):
            // die Tabelle unter der Maus nehmen, nicht die erste im Fenster
            ScrollViewer? Roller() => RollerUnterMaus(liste) ?? liste as ScrollViewer ?? SucheKind<ScrollViewer>(liste);
            _fenster.AutoRollenAn(fenster, e => Drueber(liste, e) && Roller() is { } r ? (liste, r) : (null, null));
            SeitlichRollenAn(fenster, () => fenster.IsMouseOver && liste.IsMouseOver ? Roller() : null);
            // Blindfisch des Planerfensters gilt auch für dieses Fenster (wie beim Auftragspool)
            Aktiv(_fenster).BlindfischListenfensterAnmelden(fenster);
        }

        /// <summary>
        /// 1.777: innerster ScrollViewer unter der Maus (innerhalb von liste), der wirklich etwas zu rollen hat.
        /// VBA-Vergleich: vom angeklickten Steuerelement über .Parent nach oben laufen, bis ein Rahmen mit Bildlaufleiste kommt.
        /// </summary>
        private static ScrollViewer? RollerUnterMaus(FrameworkElement liste)
        {
            DependencyObject? d = Mouse.DirectlyOver as DependencyObject;
            while (d != null && !ReferenceEquals(d, liste))
            {
                if (d is ScrollViewer s && (s.ScrollableHeight > 0 || s.ScrollableWidth > 0)) return s;
                d = d is System.Windows.Media.Visual or System.Windows.Media.Media3D.Visual3D
                    ? System.Windows.Media.VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d);
            }
            return null;
        }

        public bool EintragZeigen(int einsatzId, DateOnly datum) =>
            _fenster.Dispatcher.Invoke(() => Aktiv(_fenster).EintragZeigen(einsatzId, datum, ausPool: false));

        // ---- Version 8 (1.489): Einplanen, Auftrag bearbeiten, Doppelklick --
        public void PoolEinplanen(Func<PoolAuftrag, PlanZeile, PoolAuftrag?> vorher, Action<PoolAuftrag, int> nachher) =>
            Auftraege.EinplanenHinzufuegen(vorher, nachher);

        public void PoolBearbeitenKnoepfe(Func<PoolAuftrag, IEnumerable<PoolBearbeitenKnopf>> knoepfe) =>
            Auftraege.BearbeitenKnoepfeHinzufuegen(knoepfe);

        public void PlanDoppelklick(string spalte, Func<PlanZeile, Action?> aktion) => Auftraege.DoppelklickHinzufuegen(spalte, aktion);

        // ---- Version 17 (1.671): Rückmeldung in der Spalte Erledigt ----------
        public void SpaltenMenuePunkt(string spalte, string text, string? tipp, bool fett, Func<PlanZeile, bool> aktiv, Action<PlanZeile> aktion) =>
            Rueckmeldungen.SpaltenMenueHinzufuegen(spalte, text, tipp, fett, aktiv, aktion);

        public void BeiStatusGesetzt(Action<PlanZeile, string> aktion) => Rueckmeldungen.BeiStatusHinzufuegen(aktion);

        public void RueckmeldungPflichtWenn(Func<Daten.Rueckmeldung.PlanZeileDaten, bool> pflicht)
        {
            var vorher = Daten.Rueckmeldung.ZusatzPflicht;
            Daten.Rueckmeldung.ZusatzPflicht = vorher == null ? pflicht : z => vorher(z) || pflicht(z);
        }

        public void OffeneAuftraegeDazu(Func<IReadOnlyList<OffenerPunkt>> liste) => Rueckmeldungen.OffeneHinzufuegen(liste);

        public bool EintragStatus(PlanZeile zeile, string symbol) => _fenster.Dispatcher.Invoke(() => Aktiv(_fenster).StatusAusPlugin(zeile, symbol));

        // ---- Version 18 (1.672) ----------
        // ---- Version 19 (1.680) ----------
        public void RueckmeldungNachweisFehlt(Func<PlanZeile, bool> fehlt) => Rueckmeldungen.NachweisFehltHinzufuegen(fehlt);

        // ---- Version 20 (1.692) ----------
        public void TestPunkt(string text, string? tipp, Action aktion) => TestPunkte.Hinzufuegen(text, tipp, aktion);

        // ---- Version 21 (1.720) ----------
        public void ZellZusatz(string spalte, Func<PlanZeile, string?> zusatz) => Rueckmeldungen.ZellZusatzHinzufuegen(spalte, zusatz);

        // ---- Version 22 (1.721) ----------
        public void ZellZusatzText(string spalte, Func<PlanZeile, string?> zusatz) => Rueckmeldungen.ZellZusatzHinzufuegen(spalte, zusatz, normal: true);

        public void PoolUntermenue(string text, Func<PoolAuftrag, IReadOnlyList<(string Text, string? Tipp, Action Aktion)>?> punkte) =>
            Auftraege.PoolUntermenueHinzufuegen(text, punkte);

        public void HilfeZeile(string wo, string bedienung, string wirkung) => Erweiterungen.Hilfe.ZeileHinzufuegen(PluginLader.StartetGerade ?? "Plugin", wo, bedienung, wirkung);
        public void HilfeZeile(string wo, string bedienung, string wirkung, string kapitel) => Erweiterungen.Hilfe.ZeileHinzufuegen(PluginLader.StartetGerade ?? "Plugin", wo, bedienung, wirkung, kapitel);
        public void HilfeSpalte(string feld, string erklaerung) => Erweiterungen.Hilfe.SpalteErklaeren(feld, erklaerung);

        // ---- Version 31 (1.781) ----
        public void EintragMenuePunktOben(string text, string? tipp, Func<PlanZeile, bool> aktiv, Action<PlanZeile> aktion) =>
            Auftraege.EintragMenueObenHinzufuegen(text, tipp, aktiv, aktion);

        // ---- Version 32 (1.798) ----
        public void MyPlanerTagMenuePunkt(string text, string? tipp, Action<DateOnly> aktion) =>
            Auftraege.TagMenueHinzufuegen(text, tipp, aktion);

        // ---- Version 33 (1.803) ----
        public void EintragMenuePunktSpalte(string spalte, string text, string? tipp, Func<PlanZeile, bool> aktiv, Action<PlanZeile> aktion) =>
            Auftraege.EintragMenueSpalteHinzufuegen(spalte, text, tipp, aktiv, aktion);
        public void OrtLinkVorschlag(Func<PlanZeile, string?> link) => Auftraege.OrtLinkHinzufuegen(link);
        public void EinstellungKnopf(string gruppe, string text, string? tipp, Action aktion) => EinstellungKnoepfe.Hinzufuegen(gruppe, text, tipp, aktion);
        public void OrtErgaenzen(Func<PlanZeile, string, string?> ergaenzen) => Auftraege.OrtErgaenzenHinzufuegen(ergaenzen);
        // ---- Version 36 (1.808) ----
        public void RollenHinweis(Func<RollenAenderung, RollenHinweis?> hinweis) => RollenHinweise.Hinzufuegen(hinweis);

        public void HilfeHandbuch(string text, Action oeffnen) => Erweiterungen.Hilfe.HandbuchSetzen(text, oeffnen);
        public void HilfeBuch(string titel, Func<string> html) => Erweiterungen.Hilfe.BuchSetzen(titel, html);
        public void PoolAblageHinweis(Func<Daten.PoolAuftrag, string?> hinweis) => Erweiterungen.Auftraege.AblageHinweisHinzufuegen(hinweis);
        public bool EintragOeffnen(int einsatzId, DateOnly datum, string spalte) =>
            _fenster.Dispatcher.Invoke(() => Aktiv(_fenster).EintragOeffnen(einsatzId, datum, spalte));

        // ---- Version 27 (1.745): eigene Report-Karte -------------------------
        public void ReportKarte(string name, double breite, Func<ReportAnfrage, ReportAbschnitt?> bauen) =>
            ReportErweiterung.KarteHinzufuegen(PluginLader.StartetGerade ?? "Plugin", name, breite, bauen);

        // ---- Version 28 (1.748) ------------------------------------------
        public void PoolListeBedienen(object fensterObjekt, object listeObjekt, Func<object, PoolAuftrag?> auftragAus, object? statusZeile)
        {
            if (fensterObjekt is not Window fenster || listeObjekt is not DataGrid liste) return;
            Aktiv(_fenster).PoolListeAnbinden(fenster, liste, x => x == null ? null : auftragAus(x), statusZeile as TextBlock ?? new TextBlock());
        }

        public bool DarfPlanen => _fenster.Dispatcher.Invoke(() => !Aktiv(_fenster).Plan.IsReadOnly);

        public void PlanNeuLaden() => _fenster.Dispatcher.BeginInvoke(() =>
        {
            // 1.757: wird in einem Fenster gerade getippt, dort erst danach (Plugins melden sich auch aus dem Hintergrund)
            foreach (var f in AlleFenster.ToList())
                if (f.TipptGerade) f._auffrischenOffen = true;
                else f.NeuLaden(weitersagen: false);
            Aktiv(_fenster).OffeneAuftraegeZaehlen();
        });

        public Task PoolAbgleichen() => _fenster.Dispatcher.Invoke(async () =>
        {
            if (_fenster._db is not { } db) return;
            await PoolEinlesen(db, abgleichen: true);
            PoolGeaendert?.Invoke();
        });

        public bool EintragAendern(int einsatzId, string spalte, string? wert, string was) => _fenster.Dispatcher.Invoke(() =>
        {
            if (!Erweiterungen.Nachschlagen.ErlaubteSpalten.Contains(spalte)) return false;
            foreach (var f in Application.Current.Windows.OfType<HauptFenster>().Prepend(Aktiv(_fenster)))
                if (f._alleZeilen.FirstOrDefault(z => z.EinsatzId == einsatzId) is { } zeile)
                    return f.Speichern(zeile, new (string, object?)[] { (spalte, wert) }, was) != null;
            return false;
        });
    }
}
