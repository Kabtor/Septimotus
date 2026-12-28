// =====================================================================
//  VerteilungFenster.cs – Fenster „Faire Verteilung“ (aus den Grunddaten)
// =====================================================================
//  Regeln: Regeln/ROTATION_REGELN.md (Stand 14.12.2026), Abschnitt 1.8.
//  Aufgerufen über VerteilungFenster.Oeffnen (Grunddaten › Einstellungen,
//  nur Steuerer).
//
//  Aussehen wie die Grunddaten: oben ein Reiter je Art (Spezialteam, Sonderdienst,
//  Bereitschaft). Jeder Reiter ist EINE Seite zum Durchrollen
//  (Anwender 13.12.: als Liste schneller und mit kompletter Übersicht):
//    * Ein/Aus, Eintragen, Zurücksetzen, Rückgängig
//    * Personen als Liste: Haken „In Rotation“, Wunschfaktor, Konto;
//      „Konto …“ öffnet ein kleines Fenster für Pause, Korrektur, Konto auf 0
//    * Teamregeln (nur Spezialteam), Einstellungen, die nächsten Wochen
//  „Wochen voraus“ (feste Wochen) stellt man in Grunddaten › Einstellungen ›
//  Planen und Anzeigen ein, dort sitzt auch der Knopf „Regeln für Automatik …“.
//  Gerechnet wird in Daten/Verteilung.cs, gelesen/geschrieben in
//  Daten/PlanerDatenbank.Verteilung.cs. Das Fenster zeigt nur an.
//
//  VBA-Vergleich: eine UserForm mit MultiPage (je Art eine Seite); jede
//  Seite wird nach einer Änderung komplett neu befüllt.
// =====================================================================

using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class VerteilungFenster : Window
{
    /// <summary>
    /// Öffnet das Fenster (modal). true = im Plan wurde etwas eingetragen oder zurückgesetzt,
    /// der Aufrufer soll den Plan neu laden.
    /// </summary>
    public static bool Oeffnen(PlanerDatenbank db, Window besitzer, int? benutzerId)
    {
        var fenster = new VerteilungFenster(db, besitzer, benutzerId, Datumshilfe.Heute);
        fenster.ShowDialog();
        return fenster.PlanGeaendert;
    }

    private readonly PlanerDatenbank _db;
    private readonly int? _ich;
    private readonly DateOnly _heute;
    private readonly bool _nurLesen;
    private readonly Brush _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
    private readonly Brush _leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");
    private readonly Style _knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
    private static Brush Linie => Rahmenfarben.Pinsel("MenueRand");
    private static readonly Brush Warnfarbe = new SolidColorBrush(Color.FromRgb(0xE0, 0x60, 0x50));
    private static readonly CultureInfo Deutsch = new("de-DE");

    /// <summary>Was man mit Rückgängig zurücknehmen kann (zuletzt Gemachtes oben).</summary>
    private readonly Stack<(VerteilungsArt Art, VerteilungsErgebnis Ergebnis, string Was)> _rueckgaengig = new();

    /// <summary>Je Art: Seite neu befüllen (Auswahl links bleibt).</summary>
    private readonly Dictionary<VerteilungsArt, Action> _neuFuellen = new();

    /// <summary>true = im Plan wurde etwas geändert (der Planer lädt dann neu).</summary>
    public bool PlanGeaendert { get; private set; }

    private VerteilungFenster(PlanerDatenbank db, Window besitzer, int? ich, DateOnly heute)
    {
        _db = db;
        _ich = ich;
        _heute = heute;
        _nurLesen = db.NurLesen;
        Title = "Regeln für Automatik (faire Verteilung)";
        Owner = besitzer;
        Width = 1120;
        Height = 720;
        MinWidth = 820;
        MinHeight = 520;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);

        var reiter = new TabControl
        {
            Background = Brushes.Transparent, BorderThickness = new Thickness(0, 1, 0, 0),
            BorderBrush = Linie, Padding = new Thickness(0), Margin = new Thickness(10, 6, 10, 10)
        };
        var reiterStil = (Style)Application.Current.FindResource("DunklerReiter");
        foreach (var art in new[] { VerteilungsArt.Team, VerteilungsArt.Sonderdienst, VerteilungsArt.Dienst })
        {
            var item = new TabItem { Header = Versuch(() => _db.VerteilungsName(art)) ?? art.ToString(), Style = reiterStil };
            reiter.Items.Add(item);
            var seite = new Seite(art, item);
            _neuFuellen[art] = () => SeiteFuellen(seite);
        }
        // Einen Reiter erst beim ersten Anklicken rechnen (jeder braucht einen Moment)
        reiter.SelectionChanged += (_, ev) =>
        {
            if (ev.OriginalSource == reiter && reiter.SelectedItem is TabItem { Content: null } t)
                _neuFuellen[(VerteilungsArt)reiter.Items.IndexOf(t)]();
        };
        Content = reiter;
        Loaded += (_, _) =>
        {
            if (reiter.SelectedIndex < 0) reiter.SelectedIndex = 0;
            else if (((TabItem)reiter.Items[0]).Content == null) _neuFuellen[VerteilungsArt.Team]();
        };

        // Strg + Z: das zuletzt Eingetragene / Zurückgesetzte zurücknehmen; Esc schließt
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Z && Keyboard.Modifiers == ModifierKeys.Control && e.OriginalSource is not TextBox)
            {
                Rueckgaengig();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape) Close();
        };
    }

    /// <summary>Was zu einem Reiter gehört: Art, Reiter, gewählter Listeneintrag und die geladenen Daten.</summary>
    private sealed class Seite(VerteilungsArt art, TabItem reiter)
    {
        public VerteilungsArt Art { get; } = art;
        public TabItem Reiter { get; } = reiter;
        public VerteilungsEinstellung E { get; set; } = null!;
        public VerteilungsDaten D { get; set; } = null!;
        public List<Planwoche> Plan { get; set; } = new();
        public Dictionary<int, Kontostand> Konten { get; set; } = new();
        public string Name { get; set; } = "";
    }

    // =================================================================
    //  Reiter befüllen: links die Liste, rechts das Gewählte
    // =================================================================
    private void SeiteFuellen(Seite s)
    {
        Cursor = Cursors.Wait;
        try
        {
            s.E = _db.LadeVerteilungsEinstellung(s.Art);
            s.D = _db.LadeVerteilung(s.Art, _heute, neueMerken: !_nurLesen);
            s.Plan = VerteilungsRechner.Planen(s.D).Plan;
            s.Konten = VerteilungsRechner.Konten(s.D, VerteilungsRechner.ErsterMontag(_heute));
            s.Name = _db.VerteilungsName(s.Art);
            s.Reiter.Header = s.Name;

            // Alles auf einer Seite untereinander (Anwender 13.12.: als Liste schneller und mit kompletter Übersicht)
            var inhalt = new StackPanel { Margin = new Thickness(4, 12, 14, 14) };
            UebersichtTeil(s, inhalt);
            PersonenTeil(s, inhalt);
            if (s.Art == VerteilungsArt.Team) TeamregelTeil(s, inhalt);
            EinstellungsTeil(s, inhalt);
            WochenTeil(s, inhalt);

            // Bildlauf-Stelle merken, damit die Seite nach einer Änderung nicht nach oben springt
            double alt = (s.Reiter.Content as ScrollViewer)?.VerticalOffset ?? 0;
            var rollen = new ScrollViewer { Content = inhalt, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
            s.Reiter.Content = rollen;
            if (alt > 0) rollen.Loaded += (_, _) => rollen.ScrollToVerticalOffset(alt);
        }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Faire Verteilung", fehler);
            s.Reiter.Content = new TextBlock { Text = Fehlerprotokoll.VerstaendlichKurz(fehler), Foreground = Warnfarbe,
                                               Margin = new Thickness(10), TextWrapping = TextWrapping.Wrap };
        }
        finally { Cursor = null; }
    }

    // =================================================================
    //  Personen als Liste: In Rotation, Wunschfaktor, Konto, „Konto …“
    // =================================================================
    private void PersonenTeil(Seite s, StackPanel inhalt)
    {
        bool dienst = s.Art == VerteilungsArt.Dienst;
        string einheit = dienst ? "Blöcke" : "Wochen";
        inhalt.Children.Add(Ueberschrift($"Personen ({s.D.Mitglieder.Count})"));
        inhalt.Children.Add(Text($"In Rotation aus = nur als Ersatz, wenn sonst niemand kann. Wunschfaktor 1,0 = normal, 0,8 = rund 20 % weniger, 1,1 = rund 10 % mehr. " +
                                 $"Soll = was bisher fair zusteht, Ist = was gemacht wurde (in {einheit}). Wer den größten Rückstand hat, ist als Nächstes dran.", _leise));
        var spalten = new List<(string Titel, double Breite)> { ("Name", 180) };
        if (!(s.Art == VerteilungsArt.Team)) spalten.Add(("Region", 70));
        spalten.AddRange(new (string, double)[] { ("In Rotation", 85), ("Wunsch", 70), ("", 150), ("Soll", 55), ("Ist", 55), ("Rückstand", 80) });
        if (dienst) spalten.Add(("Feiertage", 85));
        spalten.Add(("", 160));
        var raster = new Grid { Margin = new Thickness(0, 4, 0, 0) };
        foreach (var (_, breite) in spalten) raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(breite) });
        int zeile = 0;
        void Zelle(UIElement el, int spalte) { Grid.SetRow(el, zeile); Grid.SetColumn(el, spalte); raster.Children.Add(el); }
        raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        for (int i = 0; i < spalten.Count; i++)
            Zelle(new TextBlock { Text = spalten[i].Titel, Foreground = _leise, FontSize = 12, Margin = new Thickness(0, 0, 6, 4) }, i);
        raster.Children.Add(new Border { BorderBrush = Linie, BorderThickness = new Thickness(0, 0, 0, 1), IsHitTestVisible = false });
        Grid.SetColumnSpan((UIElement)raster.Children[^1], spalten.Count);

        foreach (var m in s.D.Mitglieder.OrderBy(m => m.Springer).ThenBy(m => m.Name))
        {
            zeile++;
            raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            int sp = 0;
            var k = s.Konten.GetValueOrDefault(m.Id) ?? new Kontostand();
            var farbe = m.Springer ? _leise : _schrift;
            Zelle(Zellentext(m.Name + (m.DabeiAb > _heute ? $" (ab {Datumshilfe.Anzeige(m.DabeiAb)})" : ""), farbe), sp++);
            if (s.Art != VerteilungsArt.Team) Zelle(Zellentext(m.Region ?? "–", farbe), sp++);
            var rotation = new CheckBox { IsChecked = !m.Springer, IsEnabled = !_nurLesen, VerticalAlignment = VerticalAlignment.Center,
                                          ToolTip = "An: wird regelmäßig eingeteilt. Aus: nur als Ersatz, wenn sonst niemand kann." };
            rotation.Click += (_, _) => { m.Springer = rotation.IsChecked != true; MitgliedSpeichern(s, m); };
            Zelle(rotation, sp++);
            var faktor = new TextBox { Text = Faktor(m.FaktorProzent), Width = 55, FontSize = 13, Padding = new Thickness(2), IsEnabled = !_nurLesen,
                                       HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 2, 0, 2),
                                       ToolTip = "Wunschfaktor, z. B. 0,8 oder 1,1 (Enter oder Feld verlassen speichert)" };
            void FaktorUebernehmen()
            {
                if (!double.TryParse(faktor.Text.Trim().Replace('.', ','), NumberStyles.Number, Deutsch, out double f) || f <= 0 || f > 3)
                { faktor.Text = Faktor(m.FaktorProzent); return; }
                int prozent = (int)Math.Round(f * 100);
                if (prozent == m.FaktorProzent) return;
                m.FaktorProzent = prozent;
                MitgliedSpeichern(s, m);
            }
            faktor.LostFocus += (_, _) => FaktorUebernehmen();
            faktor.KeyDown += (_, ev) => { if (ev.Key == Key.Enter) FaktorUebernehmen(); };
            Zelle(faktor, sp++);
            Zelle(Zellentext(VerteilungsMitglied.WunschText(m.FaktorProzent).Split(" – ")[0], _leise), sp++);
            Zelle(Zellentext(Zahl(k.Soll), farbe), sp++);
            Zelle(Zellentext(Zahl(k.Ist), farbe), sp++);
            Zelle(Zellentext(Vorzeichen(k.Rueckstand) + (k.Korrektur != 0 ? " *" : ""), k.Rueckstand > 1 ? Warnfarbe : farbe,
                             k.Korrektur != 0 ? $"enthält Korrekturen {Vorzeichen(k.Korrektur)}" : null), sp++);
            if (dienst) Zelle(Zellentext($"{Zahl(k.FeiertagIst)} / {Zahl(k.FeiertagSoll)}", farbe, "Feiertage: gemacht / zusteht (Tage)"), sp++);
            int angepasst = s.D.Konto.Count(x => x.MitarbeiterId == m.Id);
            var konto = Knoepfe.Klein(Knopf(angepasst > 0 ? $"Konto … ({angepasst})" : "Konto …", () => KontoFenster(s, m), true,
                                            "Konto anpassen oder zurücksetzen: Pause, Korrektur ± " + einheit + ", Konto auf 0"));
            konto.Margin = new Thickness(0, 1, 0, 1);
            Zelle(konto, sp++);
        }
        inhalt.Children.Add(raster);
    }

    private TextBlock Zellentext(string text, Brush farbe, string? hilfe = null) => new()
    {
        Text = text, Foreground = farbe, FontSize = 13, Margin = new Thickness(0, 2, 6, 2), VerticalAlignment = VerticalAlignment.Center,
        TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = hilfe ?? text,
    };

    /// <summary>Kleines Fenster für das Konto einer Person (Pause, Korrektur, Konto auf 0).</summary>
    private void KontoFenster(Seite s, VerteilungsMitglied m)
    {
        var dialog = new Window
        {
            Title = $"Konto: {m.Name} ({s.Name})", Width = 640, Height = Math.Min(620, SystemParameters.WorkArea.Height - 60),
            Owner = this, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner, Background = Background,
        };
        dialog.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(dialog);
        bool geaendert = false;
        void Fuellen()
        {
            var inhalt = new StackPanel { Margin = new Thickness(16) };
            PersonTeil(s, m, inhalt, () =>
            {
                geaendert = true;
                // Konto neu rechnen und im kleinen Fenster gleich zeigen
                s.D = _db.LadeVerteilung(s.Art, _heute, neueMerken: false);
                s.Konten = VerteilungsRechner.Konten(s.D, VerteilungsRechner.ErsterMontag(_heute));
                Fuellen();
            });
            dialog.Content = new ScrollViewer { Content = inhalt, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        }
        Fuellen();
        dialog.PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape) dialog.Close(); };
        dialog.ShowDialog();
        if (geaendert) _neuFuellen[s.Art]();
    }

    // =================================================================
    //  Übersicht: Ein/Aus, Wochen, Eintragen, Zurücksetzen
    // =================================================================
    private void UebersichtTeil(Seite s, StackPanel inhalt)
    {
        var e = s.E;
        string zustand = e.An
            ? $"Eingeschaltet. Gezählt wird seit {Datumshilfe.Anzeige(e.Start ?? _heute)}. Die festen Wochen trägt der Planer beim Start eines Steuerers selbst ein."
            : e.Start is { } st ? $"Ausgeschaltet (Zählbeginn war {Datumshilfe.Anzeige(st)})." : "Ausgeschaltet (ab Werk). Es wird nichts eingetragen.";
        inhalt.Children.Add(Text(zustand, e.An ? _schrift : _leise, 13));
        if (s.D.Mitglieder.Count == 0)
            inhalt.Children.Add(Text($"Niemand gefunden: Es hat keiner in dieser Abteilung die Fähigkeit „{e.Faehigkeit}“ (Grunddaten › Mitarbeiter).", Warnfarbe));

        var knoepfe = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        if (!_nurLesen)
        {
            knoepfe.Children.Add(e.An
                ? Knopf("Ausschalten", () => Schalten(s, false))
                : Knoepfe.Haupt(Knopf("Einschalten …", () => Schalten(s, true))));
            knoepfe.Children.Add(Knopf("Feste Wochen jetzt eintragen", () => Eintragen(s.Art), e.An,
                                       e.An ? "Trägt die festen Wochen, die noch nicht im Plan stehen, sofort ein" : "Erst einschalten"));
            knoepfe.Children.Add(Knopf("Ab Datum zurücksetzen …", () => Zuruecksetzen(s.Art), true,
                                       "Nimmt ab einem Tag alle Einträge dieser Art heraus (Strg + Z holt sie zurück)"));
            knoepfe.Children.Add(Knopf("Rückgängig (Strg + Z)", Rueckgaengig, _rueckgaengig.Count > 0,
                                       _rueckgaengig.Count > 0 ? "Nimmt zurück: " + _rueckgaengig.Peek().Was : "Noch nichts zum Zurücknehmen"));
        }
        inhalt.Children.Add(knoepfe);
    }

    // =================================================================
    //  Die nächsten Wochen (Vorschau)
    // =================================================================
    private void WochenTeil(Seite s, StackPanel inhalt)
    {
        var e = s.E;
        bool dienst = s.Art == VerteilungsArt.Dienst;
        inhalt.Children.Add(Ueberschrift(dienst ? "Die nächsten 20 Blöcke" : $"Die nächsten {s.Plan.Count} Wochen"));
        inhalt.Children.Add(Text("Fett = feste Woche (wird eingetragen und nicht mehr umgeplant). Grau = steht schon im Plan. " +
                                 "Der Rest ist Vorschau und rechnet sich laufend neu.", _leise));
        string Name(int id) => s.D.Mitglieder.FirstOrDefault(m => m.Id == id)?.Name ?? $"#{id}";
        var raster = new Grid { Margin = new Thickness(0, 4, 0, 0) };
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(70) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(170) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(330) });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        int zeile = 0;
        foreach (var w in s.Plan.Take(dienst ? 20 : s.Plan.Count))
        {
            raster.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var (kw, jahr) = Datumshilfe.Kalenderwoche(w.Montag);
            string tage = w.Tage.Count == 0 ? "–" : $"{Kurz(w.Tage.Min())} – {Kurz(w.Tage.Max())}";
            string personen = w.Personen.Count == 0 ? "niemand" : string.Join(", ", w.Personen.Select(Name));
            string stand = w.Vorhanden ? "steht im Plan" : w.Fest ? (e.An ? "wird eingetragen" : "fest, sobald eingeschaltet") : "Vorschau";
            var farbe = w.Vorhanden ? _leise : _schrift;
            var gewicht = w.Fest ? FontWeights.SemiBold : FontWeights.Normal;
            void Zelle(string text, int spalte, Brush? f = null)
            {
                var t = new TextBlock { Text = text, Foreground = f ?? farbe, FontWeight = gewicht, FontSize = 13, TextWrapping = TextWrapping.Wrap,
                                        Margin = new Thickness(0, 2, 8, 2) };
                Grid.SetRow(t, zeile); Grid.SetColumn(t, spalte);
                raster.Children.Add(t);
            }
            Zelle($"KW {kw}/{jahr % 100:00}", 0);
            Zelle(tage, 1);
            Zelle(personen, 2);
            Zelle(w.Hinweise.Count > 0 ? stand + ": " + string.Join("; ", w.Hinweise) : stand, 3, w.Hinweise.Count > 0 ? Warnfarbe : _leise);
            zeile++;
        }
        inhalt.Children.Add(raster);
    }

    private void Schalten(Seite s, bool an)
    {
        if (!an)
        {
            if (!Frage($"{s.Name} ausschalten?\n\nDie Automatik trägt dann nichts mehr ein. Schon Eingetragenes bleibt stehen, die Konten bleiben gespeichert.")) return;
            s.E.An = false;
            _db.SpeichereVerteilungsEinstellung(s.E);
        }
        else
        {
            string text = s.E.Start == null
                ? $"{s.Name} einschalten?\n\nNullstart: Alle Konten beginnen heute bei 0. Danach trägt der Planer beim Start eines Steuerers " +
                  $"die nächsten {s.E.FesteWochen} Wochen selbst ein.\n\nVorher am besten „Einstellungen“ und die Personen prüfen."
                : $"{s.Name} wieder einschalten?\n\nGezählt wird weiter ab {Datumshilfe.Anzeige(s.E.Start.Value)}.";
            if (!Frage(text)) return;
            _db.VerteilungEinschalten(s.Art, _heute);
        }
        _neuFuellen[s.Art]();
    }

    // =================================================================
    //  Einstellungen der Art
    // =================================================================
    private void EinstellungsTeil(Seite s, StackPanel inhalt)
    {
        var e = s.E;
        var art = s.Art;
        inhalt.Children.Add(Ueberschrift("Einstellungen"));
        inhalt.Children.Add(Text($"Wie viele Wochen im Voraus fest eingetragen wird (jetzt {e.FesteWochen}), steht in Grunddaten › Einstellungen › " +
                                 "Planen und Anzeigen bei „Wochen voraus“.", _leise));
        var formular = new Grid { Margin = new Thickness(0, 0, 0, 6) };
        formular.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(220) });
        formular.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        T Zeile<T>(string text, T feld, string tipp, double breite = double.NaN) where T : FrameworkElement
        {
            int nr = formular.RowDefinitions.Count;
            formular.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var label = new TextBlock { Text = text, Foreground = _leise, FontSize = 13, VerticalAlignment = VerticalAlignment.Center,
                                        Margin = new Thickness(0, 3, 8, 3), TextWrapping = TextWrapping.Wrap, ToolTip = tipp };
            Grid.SetRow(label, nr);
            formular.Children.Add(label);
            feld.Margin = new Thickness(0, 3, 0, 3);
            feld.ToolTip ??= tipp;
            feld.HorizontalAlignment = HorizontalAlignment.Left;
            if (!double.IsNaN(breite)) feld.Width = breite;
            feld.IsEnabled = !_nurLesen;
            Grid.SetRow(feld, nr); Grid.SetColumn(feld, 1);
            formular.Children.Add(feld);
            return feld;
        }
        TextBox Feld(string wert) => new() { Text = wert, FontSize = 13, Padding = new Thickness(3), VerticalContentAlignment = VerticalAlignment.Center };
        CheckBox Haken(string text, bool an) => new() { Content = text, IsChecked = an, Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center };

        TextBox? org = null, teamgroesse = null, personen = null, regionen = null;
        if (art != VerteilungsArt.Dienst)
            org = Zeile("Org, die eingetragen wird", Feld(e.Org), "Kürzel der Org, z. B. ST oder SD", 100);
        var faehigkeit = Zeile("Fähigkeit nötig", Feld(e.Faehigkeit), "Wer diese Fähigkeit hat, ist in der Verteilung (Grunddaten › Mitarbeiter)", 220);
        if (art == VerteilungsArt.Team)
            teamgroesse = Zeile("Leute pro Woche", Feld(e.Teamgroesse.ToString()), "Teamgröße", 60);
        if (art == VerteilungsArt.Dienst)
            personen = Zeile("Personen je Block", Feld(e.PersonenJeBlock.ToString()), "So viele haben gleichzeitig Dienst", 60);
        var fenster = Zeile("Vorschau (Wochen)", Feld(e.Planungsfenster.ToString()), "So viele Wochen rechnet die Vorschau voraus", 60);
        if (art != VerteilungsArt.Team)
            regionen = Zeile("Regionen", Feld(e.Regionen), "Name=Standorte, getrennt mit Strichpunkt, z. B. West=NOR; Ost=SÜD,HAF", 300);

        var tage = new List<CheckBox>();
        CheckBox? mo = null, don = null, andere = null, bevorzugen = null;
        if (art == VerteilungsArt.Dienst)
        {
            var tagZeile = new WrapPanel();
            string[] namen = { "Mo", "Di", "Mi", "Do", "Fr", "Sa", "So" };
            for (int i = 1; i <= 7; i++)
            {
                var h = Haken(namen[i - 1], e.Blocktage.Contains(i));
                h.Tag = i;
                h.Margin = new Thickness(0, 0, 10, 0);
                tagZeile.Children.Add(h);
                tage.Add(h);
            }
            Zeile("Tage eines Blocks", tagZeile, "An diesen Tagen hat man Dienst");
            mo = Zeile("", Haken("Feiertag am Montag danach kommt dazu", e.MontagFeiertagDazu), "Ist der Montag nach dem Block ein Feiertag, gehört er zum Block");
            don = Zeile("", Haken("Feiertag am Donnerstag davor kommt dazu", e.DonnerstagFeiertagDazu), "Ist der Donnerstag vor dem Block ein Feiertag, gehört er zum Block");
            andere = Zeile("", Haken("Andere Feiertage bekommen einen eigenen Dienst", e.AndereFeiertageEigenerDienst), "Regel: aus (Feiertage mitten in der Woche haben keinen Dienst)");
            bevorzugen = Zeile("", Haken("Möglichst je Region eine Person", e.RegionenBevorzugen), "Gleicher Standort nur, wenn es nicht anders geht");
        }
        inhalt.Children.Add(formular);
        if (art == VerteilungsArt.Dienst) inhalt.Children.Add(Text(Blocksatz(e), _leise, 13));
        if (_nurLesen) return;

        inhalt.Children.Add(Knoepfe.Haupt(Knopf("Speichern", () =>
        {
            int Zahl(TextBox? t, int alt, int min, int max) =>
                t != null && int.TryParse(t.Text.Trim(), out int z) ? Math.Clamp(z, min, max) : alt;
            if (org != null) e.Org = org.Text.Trim();
            e.Faehigkeit = faehigkeit.Text.Trim();
            e.Teamgroesse = Zahl(teamgroesse, e.Teamgroesse, 1, 10);
            e.Planungsfenster = Zahl(fenster, e.Planungsfenster, 4, 60);
            if (e.FesteWochen > e.Planungsfenster && art != VerteilungsArt.Dienst) e.Planungsfenster = e.FesteWochen;
            if (regionen != null) e.Regionen = regionen.Text.Trim();
            if (art == VerteilungsArt.Dienst)
            {
                e.PersonenJeBlock = Zahl(personen, e.PersonenJeBlock, 1, 10);
                var gewaehlt = tage.Where(h => h.IsChecked == true).Select(h => (int)h.Tag).ToHashSet();
                if (gewaehlt.Count == 0) { Hinweis("Bitte mindestens einen Tag für den Block wählen."); return; }
                e.Blocktage = gewaehlt;
                e.MontagFeiertagDazu = mo!.IsChecked == true;
                e.DonnerstagFeiertagDazu = don!.IsChecked == true;
                e.AndereFeiertageEigenerDienst = andere!.IsChecked == true;
                e.RegionenBevorzugen = bevorzugen!.IsChecked == true;
            }
            _db.SpeichereVerteilungsEinstellung(e);
            _neuFuellen[art]();
        })));
    }

    /// <summary>Der Satz zu den Bereitschafts-Einstellungen, damit man sofort sieht, was gilt.</summary>
    private static string Blocksatz(VerteilungsEinstellung e, bool kurz = false)
    {
        string[] namen = { "", "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag" };
        var tage = e.Blocktage.OrderBy(x => x).ToList();
        if (tage.Count == 0) return "Kein Tag gewählt.";
        bool amStueck = tage[^1] - tage[0] + 1 == tage.Count;
        string bereich = tage.Count == 1 ? namen[tage[0]]
                       : amStueck ? $"{namen[tage[0]]} bis {namen[tage[^1]]}" : string.Join(", ", tage.Select(t => namen[t]));
        if (kurz) return $"{bereich}, {e.PersonenJeBlock} Personen";
        string satz = $"Ein Block: {bereich}.";
        if (e.MontagFeiertagDazu) satz += " Ist der Montag danach ein Feiertag, kommt er dazu.";
        if (e.DonnerstagFeiertagDazu) satz += " Ist der Donnerstag davor ein Feiertag, kommt er dazu.";
        satz += e.AndereFeiertageEigenerDienst ? " Andere Feiertage haben einen eigenen Dienst." : " Andere Feiertage haben keinen Dienst.";
        satz += $" {e.PersonenJeBlock} Personen je Block" + (e.RegionenBevorzugen ? ", möglichst aus verschiedenen Regionen." : ".");
        return satz;
    }

    // =================================================================
    //  Teamregeln (nur Spezialteam)
    // =================================================================
    private void TeamregelTeil(Seite s, StackPanel inhalt)
    {
        var d = s.D;
        inhalt.Children.Add(Ueberschrift("Teamregeln"));
        inhalt.Children.Add(Text("Verboten = diese 2 oder 3 Leute nie zusammen. Bevorzugt = arbeiten gern zusammen (zählt 1,5-fach). " +
                                 "Eher vermeiden = nur wenn es nicht anders geht (zählt halb).", _leise));
        string Name(int id) => d.Mitglieder.FirstOrDefault(m => m.Id == id)?.Name ?? $"#{id}";
        foreach (var r in d.Regeln)
        {
            var zeile = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
            string wer = string.Join(" + ", new[] { r.A, r.B }.Concat(r.C is { } dritte ? new[] { dritte } : Array.Empty<int>()).Select(Name));
            if (!_nurLesen)
            {
                var weg = Knoepfe.Klein(Knopf("Entfernen", () => { _db.VerteilungsRegelLoeschen(r.Id); _neuFuellen[s.Art](); }));
                DockPanel.SetDock(weg, Dock.Right);
                zeile.Children.Add(weg);
            }
            zeile.Children.Add(new TextBlock { Text = $"{RegelText(r.Typ)}: {wer}", Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center });
            inhalt.Children.Add(zeile);
        }
        if (d.Regeln.Count == 0) inhalt.Children.Add(Text("Noch keine Teamregeln.", _leise, 13));
        if (_nurLesen) return;

        var leute = d.Mitglieder.OrderBy(m => m.Name).Select(m => new Stammwahl(m.Id, m.Name)).ToList();
        var mitLeer = new List<Stammwahl> { new(0, "– (nur zwei)") };
        mitLeer.AddRange(leute);
        ComboBox Wahl(List<Stammwahl> liste) => new() { ItemsSource = liste, DisplayMemberPath = "Text", Width = 160, FontSize = 13, Margin = new Thickness(0, 6, 6, 6) };
        var typ = new ComboBox { ItemsSource = new[] { "Verboten", "Bevorzugt", "Eher vermeiden" }, SelectedIndex = 0, Width = 130, FontSize = 13,
                                 Margin = new Thickness(0, 6, 6, 6) };
        var a = Wahl(leute); var b = Wahl(leute); var c = Wahl(mitLeer); c.SelectedIndex = 0;
        var neu = new WrapPanel();
        neu.Children.Add(typ); neu.Children.Add(a); neu.Children.Add(b); neu.Children.Add(c);
        neu.Children.Add(Knoepfe.Haupt(Knopf("Hinzufügen", () =>
        {
            if (a.SelectedItem is not Stammwahl pa || b.SelectedItem is not Stammwahl pb || pa.Id == pb.Id)
            { Hinweis("Bitte zwei verschiedene Personen wählen."); return; }
            int? pc = c.SelectedItem is Stammwahl { Id: > 0 } w ? w.Id : null;
            if (pc == pa.Id || pc == pb.Id) { Hinweis("Die dritte Person ist schon gewählt."); return; }
            string t = typ.SelectedIndex switch { 1 => "bevorzugt", 2 => "vermeiden", _ => "verboten" };
            _db.VerteilungsRegelHinzufuegen(s.Art, pa.Id, pb.Id, pc, t);
            _neuFuellen[s.Art]();
        })));
        inhalt.Children.Add(neu);
    }

    private static string RegelText(string typ) => typ switch
    {
        "verboten" => "Verboten",
        "bevorzugt" => "Bevorzugt",
        "vermeiden" => "Eher vermeiden",
        _ => typ,
    };

    // =================================================================
    //  Eine Person: Rotation, Wunschfaktor, Konto, Konto anpassen
    // =================================================================
    private void PersonTeil(Seite s, VerteilungsMitglied m, StackPanel inhalt, Action nachAenderung)
    {
        var k = s.Konten.GetValueOrDefault(m.Id) ?? new Kontostand();
        string einheit = s.Art == VerteilungsArt.Dienst ? "Blöcke" : "Wochen";
        inhalt.Children.Add(Ueberschrift(m.Name, oben: true));
        if (s.Art != VerteilungsArt.Team && m.Region != null) inhalt.Children.Add(Text("Region " + m.Region, _leise, 13));
        if (m.DabeiAb > _heute) inhalt.Children.Add(Text($"Zählt ab {Datumshilfe.Anzeige(m.DabeiAb)}.", _leise, 13));

        // ---- Konto ---------------------------------------------------------
        inhalt.Children.Add(Ueberschrift("Konto", oben: true));
        inhalt.Children.Add(Text($"Soll = was bisher fair zusteht, Ist = was gemacht wurde (in {einheit}). Rückstand = Soll − Ist (+ Korrekturen). " +
                                 "Wer den größten Rückstand hat, ist als Nächstes dran.", _leise));
        var konto = new Grid { Margin = new Thickness(0, 4, 0, 0) };
        konto.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(120) });
        konto.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        void KontoZeile(string titel, string wert, Brush? farbe = null)
        {
            int nr = konto.RowDefinitions.Count;
            konto.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var a = new TextBlock { Text = titel, Foreground = _leise, FontSize = 13, Margin = new Thickness(0, 1, 8, 1) };
            var b = new TextBlock { Text = wert, Foreground = farbe ?? _schrift, FontSize = 13, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 1, 0, 1) };
            Grid.SetRow(a, nr); Grid.SetRow(b, nr); Grid.SetColumn(b, 1);
            konto.Children.Add(a); konto.Children.Add(b);
        }
        KontoZeile("Soll", Zahl(k.Soll));
        KontoZeile("Ist", Zahl(k.Ist));
        if (k.Korrektur != 0) KontoZeile("Korrekturen", Vorzeichen(k.Korrektur));
        KontoZeile("Rückstand", Vorzeichen(k.Rueckstand), k.Rueckstand > 1 ? Warnfarbe : null);
        if (s.Art == VerteilungsArt.Dienst)
            KontoZeile("Feiertage", $"{Zahl(k.FeiertagIst)} von {Zahl(k.FeiertagSoll)} Tagen");
        if (k.Zuletzt is { } zuletzt) KontoZeile("Zuletzt dran", "Woche ab " + Datumshilfe.Anzeige(zuletzt));
        inhalt.Children.Add(konto);

        // ---- Konto anpassen ------------------------------------------------
        inhalt.Children.Add(Ueberschrift("Konto anpassen oder zurücksetzen"));
        var meine = s.D.Konto.Where(x => x.MitarbeiterId == m.Id).OrderBy(x => x.Von).ToList();
        foreach (var x in meine)
        {
            string was = x.Typ switch
            {
                "pause" => $"Pause {Datumshilfe.Anzeige(x.Von)} bis {(x.Bis is { } b ? Datumshilfe.Anzeige(b) : "offen")}",
                "korrektur" => $"Korrektur {Vorzeichen(x.Hundertstel / 100.0)} {einheit} ab {Datumshilfe.Anzeige(x.Von)}",
                "null" => $"Konto auf 0 ab {Datumshilfe.Anzeige(x.Von)}",
                _ => x.Typ,
            };
            string wer = $"{x.VonWem ?? "?"}{(x.Am is { } am ? ", " + Datumshilfe.Anzeige(DateOnly.FromDateTime(am)) : "")}";
            var zeile = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
            if (!_nurLesen)
            {
                var weg = Knoepfe.Klein(Knopf("Entfernen", () => { _db.KontoEintragLoeschen(x.Id); nachAenderung(); }));
                DockPanel.SetDock(weg, Dock.Right);
                zeile.Children.Add(weg);
            }
            zeile.Children.Add(new TextBlock { Text = was + (string.IsNullOrWhiteSpace(x.Grund) ? "" : $" – {x.Grund}"), Foreground = _schrift,
                                               FontSize = 13, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center,
                                               ToolTip = "eingetragen von " + wer });
            inhalt.Children.Add(zeile);
        }
        if (meine.Count == 0) inhalt.Children.Add(Text("Bisher nichts angepasst.", _leise, 13));
        if (_nurLesen) return;

        inhalt.Children.Add(Text("Pause = in der Zeit kein Soll (z. B. lange krank, unbezahlter Urlaub). Korrektur = Konto um ± " + einheit +
                                 " verschieben (+ heißt öfter dran). Konto auf 0 = zählt ab dem Tag neu, wie jemand Neues.", _leise));
        var typ = new ComboBox { ItemsSource = new[] { "Pause", "Korrektur ± " + einheit, "Konto auf 0" }, SelectedIndex = 0, Width = 160, FontSize = 13 };
        var von = new TextBox { Width = 95, FontSize = 13, Padding = new Thickness(3), Text = Datumshilfe.Anzeige(_heute), ToolTip = "ab (TT.MM.JJJJ)" };
        var bis = new TextBox { Width = 95, FontSize = 13, Padding = new Thickness(3), ToolTip = "bis (TT.MM.JJJJ), leer = offen" };
        var wert = new TextBox { Width = 60, FontSize = 13, Padding = new Thickness(3), ToolTip = "z. B. -2 oder 1,5" };
        var grund = new TextBox { Width = 260, FontSize = 13, Padding = new Thickness(3), ToolTip = "Grund (Pflicht), z. B. lange krank" };
        var form = new Grid();
        form.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(120) });
        form.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        var bisZeile = new List<UIElement>();
        var wertZeile = new List<UIElement>();
        void FormZeile(string titel, FrameworkElement feld, List<UIElement>? merken = null)
        {
            int nr = form.RowDefinitions.Count;
            form.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var a = new TextBlock { Text = titel, Foreground = _leise, FontSize = 13, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 3, 8, 3) };
            feld.Margin = new Thickness(0, 3, 0, 3);
            feld.HorizontalAlignment = HorizontalAlignment.Left;
            Grid.SetRow(a, nr); Grid.SetRow(feld, nr); Grid.SetColumn(feld, 1);
            form.Children.Add(a); form.Children.Add(feld);
            merken?.AddRange(new UIElement[] { a, feld });
        }
        FormZeile("Was", typ);
        FormZeile("ab", KalenderFeld.Bauen(von, null, () => _heute));
        FormZeile("bis", KalenderFeld.Bauen(bis, null, () => _heute), bisZeile);
        FormZeile(einheit, wert, wertZeile);
        FormZeile("Grund", grund);
        void Sichtbar()
        {
            foreach (var x in bisZeile) x.Visibility = typ.SelectedIndex == 0 ? Visibility.Visible : Visibility.Collapsed;
            foreach (var x in wertZeile) x.Visibility = typ.SelectedIndex == 1 ? Visibility.Visible : Visibility.Collapsed;
        }
        typ.SelectionChanged += (_, _) => Sichtbar();
        Sichtbar();
        inhalt.Children.Add(form);
        inhalt.Children.Add(Knoepfe.Haupt(Knopf("Eintragen", () =>
        {
            if (!Datumshilfe.VersucheEingabe(von.Text, _heute, out var v)) { Hinweis("Bitte ein gültiges Datum bei „ab“ eingeben (TT.MM.JJJJ)."); return; }
            DateOnly? b = null;
            if (typ.SelectedIndex == 0 && !string.IsNullOrWhiteSpace(bis.Text))
            {
                if (!Datumshilfe.VersucheEingabe(bis.Text, _heute, out var bb) || bb < v) { Hinweis("„bis“ ist kein gültiges Datum oder liegt vor „ab“."); return; }
                b = bb;
            }
            int hundertstel = 0;
            if (typ.SelectedIndex == 1)
            {
                if (!double.TryParse(wert.Text.Trim().Replace('.', ','), NumberStyles.Number, Deutsch, out double w) || w == 0)
                { Hinweis($"Bitte die {einheit} eingeben, z. B. -2 (seltener dran) oder 1,5 (öfter dran)."); return; }
                hundertstel = (int)Math.Round(w * 100);
            }
            if (string.IsNullOrWhiteSpace(grund.Text)) { Hinweis("Bitte einen Grund eintragen."); return; }
            string t = typ.SelectedIndex switch { 1 => "korrektur", 2 => "null", _ => "pause" };
            _db.KontoEintragHinzufuegen(s.Art, m.Id, t, v, b, hundertstel, grund.Text.Trim(), _ich);
            nachAenderung();
        })));
    }

    private void MitgliedSpeichern(Seite s, VerteilungsMitglied m)
    {
        try { _db.SpeichereVerteilungsMitglied(s.Art, m); }
        catch (Exception fehler) { Fehler(fehler); return; }
        Dispatcher.BeginInvoke(() => _neuFuellen[s.Art]());   // nach dem Klick neu rechnen (nicht mitten im Ereignis)
    }

    // =================================================================
    //  Eintragen, Zurücksetzen, Rückgängig
    // =================================================================
    private void Eintragen(VerteilungsArt art)
    {
        Cursor = Cursors.Wait;
        try
        {
            var d = _db.LadeVerteilung(art, _heute);
            var (plan, _) = VerteilungsRechner.Planen(d);
            var r = _db.VerteilungEintragen(d, plan, _ich);
            Cursor = null;
            if (r.Eintraege > 0)
            {
                PlanGeaendert = true;
                _rueckgaengig.Push((art, r, $"{_db.VerteilungsName(art)} eingetragen ({r.Eintraege} Einträge)"));
            }
            string text = r.Eintraege == 0 ? "Es war nichts einzutragen, die festen Wochen stehen schon im Plan."
                                           : $"{r.Eintraege} Einträge in {r.Wochen} Wochen eingetragen. Strg + Z nimmt alles zurück.";
            if (r.Warnungen.Count > 0) text += "\n\nBitte prüfen:\n" + string.Join("\n", r.Warnungen.Take(15));
            Hinweis(text);
        }
        catch (Exception fehler) { Fehler(fehler); }
        finally { Cursor = null; }
        _neuFuellen[art]();
    }

    private void Zuruecksetzen(VerteilungsArt art)
    {
        string name = _db.VerteilungsName(art);
        var datum = new TextBox { Width = 100, FontSize = 13, Padding = new Thickness(3), Text = Datumshilfe.Anzeige(VerteilungsRechner.ErsterMontag(_heute)) };
        var zaehlbeginn = new CheckBox { Content = "Zählbeginn auf diesen Tag setzen (alle Konten fangen dort bei 0 an)", Foreground = _schrift,
                                         FontSize = 13, Margin = new Thickness(0, 10, 0, 0) };
        var info = new TextBlock { Foreground = _leise, FontSize = 13, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 10, 0, 0) };
        var dialog = new Window
        {
            Title = $"{name} ab Datum zurücksetzen", Width = 520, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize,
            Owner = this, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner, Background = Background,
        };
        dialog.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(dialog);
        void Zaehlen()
        {
            if (!Datumshilfe.VersucheEingabe(datum.Text, _heute, out var ab)) { info.Text = "Bitte ein Datum eingeben (TT.MM.JJJJ)."; return; }
            var (n, wochen) = _db.VerteilungZuruecksetzenVorschau(art, ab, _heute);
            info.Text = art == VerteilungsArt.Dienst
                ? $"Ab {Datumshilfe.AnzeigeMitWochentag(ab)} werden {n} {Erweiterungen.Dienst.Name}-Tage in {wochen} Wochen gelöscht (auch von Hand eingetragene)."
                : $"Ab {Datumshilfe.AnzeigeMitWochentag(ab)} wird die Org „{_db.LadeVerteilungsEinstellung(art).Org}“ aus {n} Einträgen in {wochen} Wochen genommen " +
                  "(auch von Hand eingetragene). Zeilen, die dann leer sind, fallen weg.";
            info.Text += " Die Wochen gelten danach als nicht verteilt; ist die Verteilung an, trägt der Planer sie neu ein.";
        }
        datum.LostFocus += (_, _) => Zaehlen();
        datum.KeyUp += (_, _) => Zaehlen();
        bool los = false;
        var ok = Knoepfe.Haupt(Knopf("Zurücksetzen", () => { los = true; dialog.Close(); }));
        var abbrechen = Knopf("Abbrechen", dialog.Close);
        dialog.Content = new StackPanel
        {
            Margin = new Thickness(16),
            Children =
            {
                new TextBlock { Text = "Ab diesem Tag zurücksetzen:", Foreground = _schrift, FontSize = 13 },
                KalenderFeld.Bauen(datum, null, () => _heute, _ => Zaehlen()),
                info, zaehlbeginn,
                new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                 Margin = new Thickness(0, 14, 0, 0), Children = { ok, abbrechen } },
            },
        };
        dialog.Loaded += (_, _) => Zaehlen();
        dialog.ShowDialog();
        if (!los || !Datumshilfe.VersucheEingabe(datum.Text, _heute, out var tag)) return;
        try
        {
            var r = _db.VerteilungZuruecksetzen(art, tag, zaehlbeginn.IsChecked == true, _ich, _heute);
            PlanGeaendert = true;
            _rueckgaengig.Push((art, r, $"{name} ab {Datumshilfe.Anzeige(tag)} zurückgesetzt"));
            Hinweis($"{r.Eintraege} Einträge zurückgesetzt. Strg + Z holt sie zurück." +
                    (r.Warnungen.Count > 0 ? "\n\n" + string.Join("\n", r.Warnungen) : ""));
        }
        catch (Exception fehler) { Fehler(fehler); }
        _neuFuellen[art]();
    }

    private void Rueckgaengig()
    {
        if (_rueckgaengig.Count == 0 || _nurLesen) return;
        var (art, r, was) = _rueckgaengig.Peek();
        try
        {
            if (_db.VerteilungRueckgaengig(art, r, _ich))
            {
                _rueckgaengig.Pop();
                PlanGeaendert = true;
                Hinweis("Zurückgenommen: " + was);
            }
            else Hinweis("Zurücknehmen ging nicht: Inzwischen hat jemand diese Einträge geändert.");
        }
        catch (Exception fehler) { Fehler(fehler); }
        _neuFuellen[art]();
    }

    // =================================================================
    //  Kleine Helfer (wie in den Grunddaten)
    // =================================================================
    private TextBlock Ueberschrift(string text, bool oben = false) => new()
    {
        Text = text, Foreground = _schrift, FontSize = 15, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, oben ? 0 : 16, 0, 6),
    };

    private TextBlock Text(string text, Brush farbe, double groesse = 12) => new()
    {
        Text = text, Foreground = farbe, FontSize = groesse, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 6),
    };

    private Button Knopf(string text, Action aktion, bool an = true, string? tipp = null)
    {
        var knopf = new Button { Content = text, Style = _knopfStil, Margin = new Thickness(0, 6, 8, 6), IsEnabled = an,
                                 HorizontalAlignment = HorizontalAlignment.Left, ToolTip = tipp };
        Knoepfe.Normal(knopf);
        if (tipp != null) ToolTipService.SetShowOnDisabled(knopf, true);
        knopf.Click += (_, _) =>
        {
            try { aktion(); }
            catch (Exception fehler) { Fehler(fehler); }
        };
        return knopf;
    }

    private static string Kurz(DateOnly tag) => tag.ToString("ddd dd.MM.", Deutsch);
    private static string Zahl(double wert) => wert.ToString("0.#", Deutsch);
    private static string Vorzeichen(double wert) => (wert > 0.04 ? "+" : "") + Zahl(wert);
    private static string Faktor(int prozent) => (prozent / 100.0).ToString("0.0#", Deutsch);

    private bool Frage(string text) =>
        Meldung.Show(this, text, "Faire Verteilung", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    private void Hinweis(string text) =>
        Meldung.Show(this, text, "Faire Verteilung", MessageBoxButton.OK, MessageBoxImage.Information);

    private void Fehler(Exception fehler)
    {
        Fehlerprotokoll.Schreiben("Faire Verteilung", fehler);
        Meldung.Show(this, Fehlerprotokoll.VerstaendlichKurz(fehler), "Faire Verteilung", MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    private static T? Versuch<T>(Func<T> lesen) where T : class
    {
        try { return lesen(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return null; }
    }
}
