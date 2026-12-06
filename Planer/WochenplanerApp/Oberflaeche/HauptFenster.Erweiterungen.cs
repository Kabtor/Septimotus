// =====================================================================
//  HauptFenster.Erweiterungen.cs – was Plugins im Hauptfenster dürfen
// =====================================================================
//  Der Planer gibt jedem Plugin beim Start einen "Kontext" (IPlanerKontext,
//  Erweiterungen/PluginSchnittstelle.cs). Hier steht, was dabei passiert:
//  Statuszeile, Meldung, Punkte im Zahnrad-Menü; ab Version 2 auch Datenbank,
//  Ja/Nein-Fragen und die Tagesmarkierung "Dienst" (Erweiterungen/Dienst.cs).
//  VBA-Vergleich: öffentliche Prozeduren in der Arbeitsmappe, die ein
//  Add-In aufrufen darf.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;
using Wochenplaner.Erweiterungen;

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
    }
}
