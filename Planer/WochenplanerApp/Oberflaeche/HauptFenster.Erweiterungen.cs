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
//  VBA-Vergleich: öffentliche Prozeduren in der Arbeitsmappe, die ein
//  Add-In aufrufen darf.
// =====================================================================

using System.Windows;
using System.Windows.Input;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Zahnrad-Punkte, die Plugins hinzugefügt haben (Text, Aktion).</summary>
    private readonly List<(string Text, Action Aktion)> _pluginPunkte = new();

    /// <summary>Einmal nach dem Öffnen des Fensters: alle geladenen Plugins starten.</summary>
    public void PluginsStarten()
    {
        // 1.257: erst jetzt laden, weil die freigegebenen Plugins in der Datenbank stehen
        PluginLader.Laden(_db);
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
        foreach (var (text, aktion) in _pluginPunkte)
        {
            var punkt = new System.Windows.Controls.MenuItem { Header = text };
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

        public void ZahnradPunkt(string text, Action aktion) => _fenster._pluginPunkte.Add((text, aktion));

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

        // ---- Version 8 (1.489): Einplanen, Auftrag bearbeiten, Doppelklick --
        public void PoolEinplanen(Func<PoolAuftrag, PlanZeile, PoolAuftrag?> vorher, Action<PoolAuftrag, int> nachher) =>
            Auftraege.EinplanenHinzufuegen(vorher, nachher);

        public void PoolBearbeitenKnoepfe(Func<PoolAuftrag, IEnumerable<PoolBearbeitenKnopf>> knoepfe) =>
            Auftraege.BearbeitenKnoepfeHinzufuegen(knoepfe);

        public void PlanDoppelklick(string spalte, Func<PlanZeile, Action?> aktion) => Auftraege.DoppelklickHinzufuegen(spalte, aktion);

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
