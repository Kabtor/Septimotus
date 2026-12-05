// =====================================================================
//  StammdatenFenster.Waechter.cs – "Änderungen speichern?" (1.75)
// =====================================================================
//  Wunsch (29.11.2026): Schließt man die Grunddaten oder wechselt
//  links auf einen anderen Eintrag (oder "＋ Neu"), obwohl man etwas geändert
//  und nicht gespeichert hat, fragt das Programm:
//      Ja = speichern, Nein = verwerfen, Abbrechen = bleiben.
//  Je Reiter passt ein "Wächter" auf: er merkt sich jede Eingabe (Text,
//  Auswahlliste, Haken, Bild) – aber nicht das Füllen der Felder beim Anzeigen.
//  VBA-Vergleich: wie eine Variable "Geaendert", die jedes _Change-Ereignis
//  auf True setzt, und QueryClose fragt nach, wenn sie True ist.
// =====================================================================

using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    private readonly List<Waechter> _waechter = new();

    /// <summary>Der Wächter, dessen „Ja = speichern“ gerade läuft (sonst null).</summary>
    private Waechter? _speichertGerade;

    private Waechter NeuerWaechter(string name)
    {
        var w = new Waechter(this, name);
        _waechter.Add(w);
        return w;
    }

    private sealed class Waechter
    {
        private readonly StammdatenFenster _f;
        private readonly string _name;
        private bool _geaendert, _laden, _zurueck;
        private object? _letzte;

        /// <summary>Die Knopfleiste des Reiters (darin der Knopf „Speichern“).</summary>
        public Panel? Knoepfe { get; set; }
        /// <summary>Statt Mitzählen: selbst prüfen, ob etwas geändert ist (Reiter Einstellungen).</summary>
        public Func<bool>? IstGeaendert { get; set; }

        public Waechter(StammdatenFenster f, string name) { _f = f; _name = name; }

        public bool Geaendert => IstGeaendert?.Invoke() ?? _geaendert;

        /// <summary>Eingaben in diesem Bereich mitzählen (Text, Auswahl, Haken).</summary>
        public void Beobachten(UIElement bereich)
        {
            bereich.AddHandler(System.Windows.Controls.Primitives.TextBoxBase.TextChangedEvent,
                               new TextChangedEventHandler((_, _) => Merken()));
            bereich.AddHandler(Selector.SelectionChangedEvent, new SelectionChangedEventHandler((_, e) =>
            {
                if (e.OriginalSource is ComboBox) Merken();   // nur Auswahllisten, keine Listen/Reiter
            }));
            bereich.AddHandler(ToggleButton.CheckedEvent, new RoutedEventHandler((_, _) => Merken()));
            bereich.AddHandler(ToggleButton.UncheckedEvent, new RoutedEventHandler((_, _) => Merken()));
        }

        /// <summary>Etwas wurde geändert (auch von außen aufrufbar, z. B. neues Bild).</summary>
        public void Merken() { if (!_laden) _geaendert = true; }

        /// <summary>Nach erfolgreichem Speichern: nichts mehr offen (nur, wenn der Reiter gerade sichtbar ist).</summary>
        public void GespeichertWennIn(DependencyObject sichtbar)
        {
            if (Knoepfe != null && Knoepfe.IsDescendantOf(sichtbar)) _geaendert = false;
        }

        /// <summary>Gespeichert: nichts mehr offen.</summary>
        public void Sauber() => _geaendert = false;

        /// <summary>Felder füllen (Anzeigen eines Eintrags): zählt nicht als Änderung.</summary>
        public void Laden(Action fuellen)
        {
            _laden = true;
            try { fuellen(); }
            finally
            {
                _laden = false;
                _geaendert = false;
                // Manche Ereignisse kommen erst nach dem Füllen (z. B. Auswahllisten): danach noch einmal "sauber"
                _f.Dispatcher.BeginInvoke(() => { if (!_laden) _geaendert = false; },
                                          System.Windows.Threading.DispatcherPriority.Background);
            }
        }

        /// <summary>
        /// Vor dem Verlassen fragen. true = weitermachen (gespeichert oder verworfen),
        /// false = abgebrochen bzw. Speichern hat nicht geklappt.
        /// </summary>
        public bool Fragen()
        {
            if (!Geaendert) return true;
            var antwort = Meldung.Show(_f, $"Im Reiter „{_name}“ gibt es ungespeicherte Änderungen.\n\nJetzt speichern?",
                                       "Änderungen speichern?", MessageBoxButton.YesNoCancel, MessageBoxImage.Question, new[] { "Speichern", "Verwerfen", "Abbrechen" });
            if (antwort == MessageBoxResult.Cancel) return false;
            if (antwort == MessageBoxResult.No) { _geaendert = false; return true; }
            // Ja: den Knopf „Speichern“ des Reiters drücken lassen (gleiche Prüfungen wie von Hand)
            var knopf = Knoepfe?.Children.OfType<Button>().FirstOrDefault(b => Symbole.Text(b) == "Speichern");
            if (knopf == null) return false;
            _f._speichertGerade = this;
            try { knopf.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); }
            finally { _f._speichertGerade = null; }
            return !Geaendert;   // klappt das Speichern nicht (Fehlermeldung), bleibt man da
        }

        /// <summary>
        /// Am Anfang des SelectionChanged der linken Liste aufrufen.
        /// false = nicht anzeigen (abgebrochen, zurückgesprungen oder schon erledigt).
        /// </summary>
        public bool Wechseln(Seitenliste seite)
        {
            if (_zurueck) return false;
            var neu = seite.Box.SelectedItem;
            // neu == null: die Liste wird gerade neu gefüllt (z. B. nach dem Speichern), nicht fragen
            if (neu == null || ReferenceEquals(neu, _letzte) || !Geaendert) { _letzte = neu; return true; }
            int? ziel = seite.GewaehlteId;
            bool vorher = _geaendert;
            if (!Fragen())
            {
                // Bleiben: zurück auf den bisherigen Eintrag, ohne neu anzuzeigen
                _zurueck = true;
                try { seite.Box.SelectedItem = _letzte; }
                finally { _zurueck = false; }
                return false;
            }
            if (vorher && !_geaendert && seite.GewaehlteId != ziel)
            {
                // Gespeichert: dabei wurde die Liste neu gebaut. Jetzt den angeklickten Eintrag zeigen.
                seite.Waehle(ziel);
                return false;
            }
            _letzte = seite.Box.SelectedItem;
            return true;
        }
    }

    /// <summary>Fenster schließen (X, Esc): bei ungespeicherten Änderungen nachfragen.</summary>
    protected override void OnClosing(CancelEventArgs e)
    {
        foreach (var w in _waechter)
            if (!w.Fragen()) { e.Cancel = true; return; }
        base.OnClosing(e);
    }
}
