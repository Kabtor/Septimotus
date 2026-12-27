// =====================================================================
//  SerienFenster.cs – Fenster "Serientermin eintragen"
// =====================================================================
//  Aufgebaut wie das UserForm SerienTermin.frm aus dem alten Planer:
//
//    ┌ Daten ───────────────────────────────────────────────┐
//    │ Name            Org          Gruppe                  │
//    │ Fahrzeug                     Zeit                    │
//    │ Tätigkeit                                            │
//    │ Ort                     Auftragsnummer   Produkt     │
//    │ Hinweise                                             │
//    └──────────────────────────────────────────────────────┘
//    ┌ Datum & Serienmuster ────────────────────────────────┐
//    │ Von [Start]  [Ende]          Serienmuster [täglich▾] │
//    │  ( ) Jeden Tag                                       │
//    │  (•) Jeden Arbeitstag          (je nach Muster       │
//    │  ( ) Alle [ ] Tag(e)            andere Felder)       │
//    └──────────────────────────────────────────────────────┘
//    Vorschau: "Ergibt 9 Termine: ..."   [Abbrechen] [Termine eintragen]
//
//  Neu gegenüber dem alten Formular: Feld Zeit, "Feiertage auslassen"
//  und die Vorschau, die schon beim Ausfüllen die Tage zeigt.
//
//  Mehrere Personen: Der Knopf "＋" zwischen Name und Org klappt links
//  eine Namensliste auf (das Fenster wird nach links breiter). Dort hakt
//  man alle an, die dieselbe Serie bekommen sollen. Schnellknöpfe oben
//  (Alle, Team, NOR, SÜD, WES, SB, Steuerer, Azubis) haken eine
//  ganze Gruppe an, ein zweiter Klick nimmt sie wieder heraus.
//  Jede Person bekommt ihre eigene Serie (wie einzeln eingetragen).
//
//  Das Fenster rechnet nur und sammelt die Eingaben. Gespeichert wird im
//  Hauptfenster (HauptFenster.Serien.cs), damit "Rückgängig" dort bleibt.
//  Ganz in Code gebaut (ohne XAML), wie das LinkFenster.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

/// <summary>Für wen ist die Serie? Eine Person ODER die Infozeile eines Standorts.</summary>
public record SerienZiel(int? MitarbeiterId, int? StandortId, string Name)
{
    /// <summary>Für die Suche beim Tippen in der Liste (wie bei Auswahlwert).</summary>
    public string Text => Name;
    public override string ToString() => Name;
}

/// <summary>Schnellknopf im Teil "Mehrere Personen": Name und die IDs der Mitarbeiter.</summary>
/// <param name="Eigene">true = selbst angelegte Gruppe (aus der Tabelle einstellung)</param>
public record Schnellgruppe(string Name, IReadOnlyCollection<int> Ids, bool Eigene = false, string? Erklaerung = null);

public class SerienFenster : Window
{
    // ---- Ergebnis (gilt nur, wenn Bestaetigt = true) ----------------
    // Das Fenster ist seit 1.30 NICHT mehr modal (Show statt ShowDialog): man kann nebenher
    // im Plan weiterarbeiten. Darum gibt es statt DialogResult die Eigenschaft Bestaetigt,
    // und das Hauptfenster macht beim Schließen (Ereignis Closed) weiter.
    // VBA-Vergleich: UserForm.Show vbModeless statt .Show vbModal.
    /// <summary>true = mit "Termine eintragen"/"Anmelden" geschlossen, false = Abbrechen oder ✕.</summary>
    public bool Bestaetigt { get; private set; }
    public SerienZiel? Ziel { get; private set; }
    /// <summary>Alle Personen, die die Serie bekommen (eine, oder mehrere über "＋").</summary>
    public List<SerienZiel> Ziele { get; private set; } = new();
    public SerienRegel? Regel { get; private set; }
    public List<DateOnly> Tage { get; private set; } = new();
    public (string Spalte, object? Wert)[] Inhalt { get; private set; } = Array.Empty<(string, object?)>();

    // ---- Daten (Namen wie im alten Formular: CB_ = ComboBox, TB_ = TextBox) ----
    private readonly ComboBox CB_Name, CB_Org, CB_Gruppe, CB_Fahrzeug;
    private readonly TextBox TB_Zeit, TB_Ort, TB_Auftrag, TB_Produkt;
    // Tätigkeit und Hinweise: wie im Planer formatierbar (einzelne Wörter fett, Farbe ...).
    // Rechtsklick = Leiste mit F, K, U und Farben; Strg + Umschalt + F = fett.
    private readonly RichEditor TB_Taetigkeit, TB_Hinweise;

    // ---- Datum & Serienmuster ----
    private readonly TextBox TB_DatumStart, TB_DatumEnde;
    private readonly ComboBox CB_Serienmuster;
    // täglich
    private readonly RadioButton OB_JedenTag, OB_JedenArbeitstag, OB_AlleXTage;
    private readonly TextBox TB_AlleXTage;
    // wöchentlich
    private readonly TextBox TB_JedeAlle;
    private readonly CheckBox[] KK_Wochentag = new CheckBox[7];
    // monatlich
    private readonly RadioButton OB_MonatX, OB_MonatY;
    private readonly TextBox TB_TagX, TB_MonatX, TB_MonatY;
    private readonly ComboBox CB_TagY, CB_WochenTagY;

    private readonly Panel _taeglich, _woechentlich, _monatlich;
    private readonly CheckBox _feiertage;
    private readonly TextBlock _vorschau, _hinweis;
    private readonly Button _ok;

    // ---- Mehrere Personen (Knopf "＋") ----
    private readonly Button _plus;
    private readonly Border _mehrere;               // der Teil links, anfangs unsichtbar
    private readonly List<SerienZiel> _personen;     // nur Personen (keine Infozeilen)
    private readonly HashSet<int> _gewaehlt = new(); // angehakte Mitarbeiter-IDs
    private readonly Dictionary<int, CheckBox> _haken = new();
    private readonly WrapPanel _schnellKnoepfe = new() { Margin = new Thickness(0, 2, 0, 6) };
    private readonly TextBlock _anzahl = new() { FontSize = 12, VerticalAlignment = VerticalAlignment.Center };
    private const double BreiteMehrere = 270;
    private bool MehrereAn => _mehrere.Visibility == Visibility.Visible;

    /// <summary>Die Schnellknöpfe (setzt das Hauptfenster vor ShowDialog).</summary>
    public List<Schnellgruppe> Schnellgruppen { get; set; } = new();

    /// <summary>Speichert eine eigene Gruppe (Name, IDs); true = hat geklappt. Setzt das Hauptfenster.</summary>
    public Func<string, IReadOnlyCollection<int>, bool>? GruppeSpeichern { get; set; }

    /// <summary>Liefert die freien Feiertage eines Zeitraums (aus der Datenbank).</summary>
    private readonly Func<DateOnly, DateOnly, ISet<DateOnly>> _feiertageLaden;

    private static readonly string[] Wochentage = { "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag" };

    // Farben aus App.xaml (dunkle Leisten)
    private static Brush Schrift => (Brush)Application.Current.FindResource("LeisteSchrift");
    private static Brush SchriftLeise => (Brush)Application.Current.FindResource("LeisteSchriftLeise");

    public SerienFenster(IList<SerienZiel> ziele, SerienZiel? vorauswahl,
                         IList<Auswahlwert> orgs, IList<Auswahlwert> gruppen, IList<Auswahlwert> fahrzeuge,
                         Plan.PlanZeile? vorlage, DateOnly start,
                         Func<DateOnly, DateOnly, ISet<DateOnly>> feiertageLaden)
    {
        _feiertageLaden = feiertageLaden;

        Title = "Serientermin eintragen";
        Width = 600;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        // =============================================================
        //  Rahmen "Daten"
        // =============================================================
        CB_Name = Liste(ziele.Cast<object>().ToList());
        CB_Name.SelectedItem = vorauswahl;
        CB_Org = ListeMitLeer(orgs, vorlage?.Org);
        CB_Gruppe = ListeMitLeer(gruppen, vorlage?.Gruppe);
        CB_Fahrzeug = ListeMitLeer(fahrzeuge, vorlage?.Fahrzeug?.Split('\n')[0].Trim());
        TB_Zeit = Text(vorlage?.Zeit);
        TB_Taetigkeit = Formatierbar(vorlage?.Taetigkeit, vorlage?.TaetigkeitFormat?.Html);
        TB_Ort = Text(vorlage?.Ort);
        TB_Auftrag = Text(vorlage?.Auftrag);
        TB_Produkt = Text(vorlage?.Produkt);
        TB_Hinweise = Formatierbar(vorlage?.Hinweis, vorlage?.HinweisFormat?.Html);

        // Knopf "＋" zwischen Name und Org: mehrere Personen auswählen
        _personen = ziele.Where(z => z.MitarbeiterId != null).ToList();
        _plus = new Button
        {
            Content = "＋", Style = knopfStil, Padding = new Thickness(0, 2, 0, 2), Focusable = false,
            ToolTip = "Mehrere Personen: links eine Namensliste aufklappen, alle Angehakten bekommen dieselbe Serie"
        };
        _plus.Click += (_, _) => MehrereUmschalten();
        _mehrere = new Border { Visibility = Visibility.Collapsed, Width = BreiteMehrere, Margin = new Thickness(14, 10, 0, 14) };

        var daten = new StackPanel();
        daten.Children.Add(Reihe((182, Feld("Name", CB_Name)), (40, Feld(" ", _plus)), (130, Feld("Org", CB_Org)), (0, Feld("Gruppe", CB_Gruppe))));
        daten.Children.Add(Reihe((350, Feld("Fahrzeug", CB_Fahrzeug)), (0, Feld("Zeit", TB_Zeit))));
        daten.Children.Add(Feld("Tätigkeit", TB_Taetigkeit));
        daten.Children.Add(Reihe((0, Feld("Ort", TB_Ort)), (130, Feld("Auftragsnummer", TB_Auftrag)), (110, Feld("Produkt", TB_Produkt))));
        daten.Children.Add(Feld("Hinweise", TB_Hinweise));

        // =============================================================
        //  Rahmen "Datum & Serienmuster"
        // =============================================================
        TB_DatumStart = Text(Datumshilfe.Anzeige(start));
        TB_DatumEnde = Text(null);
        TB_DatumStart.ToolTip = TB_DatumEnde.ToolTip = "TT.MM.JJJJ, auch kurz: 5.10.26 oder 0510";
        TB_DatumEnde.ToolTip += "\nTäglich (jeden Tag / jeden Arbeitstag): leer = nur ein Tag";
        CB_Serienmuster = Liste(new List<object> { "täglich", "wöchentlich", "monatlich" });
        CB_Serienmuster.SelectedIndex = 0;

        var von = new TextBlock { Text = "Von", Foreground = Schrift, FontSize = 13,
                                  VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0, 0, 8, 7) };
        var kopf = Reihe((34, von), (140, Feld("Datum Start", MitKalender(TB_DatumStart))),
                         (150, Feld("Datum Ende", MitKalender(TB_DatumEnde))),
                         (0, new Border()), (150, Feld("Serienmuster", CB_Serienmuster)));

        // --- täglich: drei Optionen untereinander ---
        OB_JedenTag = Option("Jeden Tag", "taeglich");
        OB_JedenArbeitstag = Option("Jeden Arbeitstag", "taeglich");
        OB_AlleXTage = Option("Alle", "taeglich");
        TB_AlleXTage = Zahl("2");
        OB_JedenArbeitstag.IsChecked = true;   // wie im alten Planer
        _taeglich = new StackPanel { Margin = new Thickness(36, 8, 0, 0) };
        _taeglich.Children.Add(OB_JedenTag);
        _taeglich.Children.Add(OB_JedenArbeitstag);
        _taeglich.Children.Add(Zeile(OB_AlleXTage, TB_AlleXTage, Wort("Tag(e)")));

        // --- wöchentlich: Jede/alle X Woche(n) am  Mo Di Mi ... ---
        TB_JedeAlle = Zahl("1");
        var tage = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
        for (int i = 0; i < 7; i++)
        {
            KK_Wochentag[i] = new CheckBox
            {
                Content = Wochentage[i], Foreground = Schrift, Margin = new Thickness(0, 2, 16, 2),
                IsChecked = i == Serienmuster.WochentagNr(start) - 1   // Wochentag des Starttags vorschlagen
            };
            KK_Wochentag[i].Click += (_, _) => Aktualisieren();
            tage.Children.Add(KK_Wochentag[i]);
        }
        _woechentlich = new StackPanel { Margin = new Thickness(36, 8, 0, 0) };
        _woechentlich.Children.Add(Zeile(Wort("Jede/alle"), TB_JedeAlle, Wort("Woche(n) am:")));
        _woechentlich.Children.Add(tage);

        // --- monatlich: Am X. Tag jedes Y. Monats / Am erster Montag jedes Y. Monats ---
        OB_MonatX = Option("Am", "monatlich");
        OB_MonatY = Option("Am", "monatlich");
        OB_MonatX.IsChecked = true;
        TB_TagX = Zahl(start.Day.ToString());
        TB_MonatX = Zahl("1");
        TB_MonatY = Zahl("1");
        CB_TagY = Liste(new List<object> { "ersten", "zweiten", "dritten", "vierten", "letzten" });
        CB_TagY.Width = 95;
        CB_TagY.SelectedIndex = Math.Min(4, (start.Day - 1) / 7);
        CB_WochenTagY = Liste(Wochentage.Cast<object>().ToList());
        CB_WochenTagY.Width = 115;
        CB_WochenTagY.Margin = new Thickness(6, 0, 0, 0);
        CB_WochenTagY.SelectedIndex = Serienmuster.WochentagNr(start) - 1;
        _monatlich = new StackPanel { Margin = new Thickness(36, 8, 0, 0) };
        _monatlich.Children.Add(Zeile(OB_MonatX, TB_TagX, Wort(". Tag jedes"), TB_MonatX, Wort(". Monats")));
        _monatlich.Children.Add(Zeile(OB_MonatY, CB_TagY, CB_WochenTagY, Wort("jedes"), TB_MonatY, Wort(". Monats")));

        _feiertage = new CheckBox { Content = "Feiertage auslassen", IsChecked = true, Foreground = Schrift,
                                    Margin = new Thickness(36, 10, 0, 0) };
        _feiertage.Click += (_, _) => Aktualisieren();

        var muster = new StackPanel();
        muster.Children.Add(kopf);
        muster.Children.Add(_taeglich);
        muster.Children.Add(_woechentlich);
        muster.Children.Add(_monatlich);
        muster.Children.Add(_feiertage);

        // =============================================================
        //  Vorschau und Knöpfe
        // =============================================================
        _vorschau = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 13, Foreground = Schrift,
                                    Margin = new Thickness(2, 12, 2, 0) };
        var abbrechen = new Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil, Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        abbrechen.Click += (_, _) => Close();   // nicht modal: IsCancel allein schließt nicht (Esc löst diesen Klick aus)
        _ok = new Button { Content = "Termine eintragen", IsDefault = true, Style = knopfStil };
        Knoepfe.Haupt(_ok);
        _ok.Click += (_, _) => Uebernehmen();
        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 14, 0, 0) };
        // 1.723 (Bericht Bedienbarkeit, Punkt 28): Handlung links, „Abbrechen“ rechts wie in allen Fenstern
        knoepfe.Children.Add(_ok);
        knoepfe.Children.Add(abbrechen);
        // 1.723 (Punkt 30): Der Hinweis „Bitte einen Namen auswählen“ kommt erst nach der ersten Eingabe,
        // nicht schon beim Öffnen als Warnung. VBA-Vergleich: eine Modulvariable "SchonGetippt" im UserForm.
        PreviewKeyDown += (_, _) => ErsteEingabe();
        PreviewMouseLeftButtonDown += (_, _) => ErsteEingabe();

        // Hinweis nur bei "Serie ändern" (siehe Vorbelegen)
        _hinweis = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 12, Foreground = SchriftLeise,
                                   Margin = new Thickness(2, 0, 2, 4), Visibility = Visibility.Collapsed };

        var alles = new StackPanel { Margin = new Thickness(14, 10, 14, 14) };
        alles.Children.Add(_hinweis);
        alles.Children.Add(Rahmen("Daten", daten));
        alles.Children.Add(Rahmen("Datum & Serienmuster", muster));
        alles.Children.Add(_vorschau);
        alles.Children.Add(knoepfe);

        // Links der (anfangs unsichtbare) Teil "Mehrere Personen", rechts alles andere.
        // Der linke Teil ist immer genau so hoch wie der rechte (Binding auf ActualHeight).
        _mehrere.SetBinding(HeightProperty, new System.Windows.Data.Binding(nameof(ActualHeight)) { Source = alles });
        var raster = new Grid();
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        raster.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        raster.VerticalAlignment = VerticalAlignment.Top;
        _mehrere.VerticalAlignment = VerticalAlignment.Top;
        Grid.SetColumn(alles, 1);
        raster.Children.Add(_mehrere);
        raster.Children.Add(alles);
        Content = raster;

        // Bei jeder Änderung neu rechnen (wie die _Change-Ereignisse im UserForm)
        foreach (var liste in new[] { CB_Serienmuster, CB_TagY, CB_WochenTagY, CB_Name })
            liste.SelectionChanged += (_, _) => Aktualisieren();
        foreach (var feld in new[] { TB_DatumStart, TB_DatumEnde, TB_AlleXTage, TB_JedeAlle, TB_TagX, TB_MonatX, TB_MonatY })
            feld.TextChanged += (_, _) => Aktualisieren();

        Loaded += (_, _) => { Aktualisieren(); TB_DatumEnde.Focus(); };
    }

    /// <summary>
    /// "Serie ändern": Fenster mit einer gespeicherten Serie füllen. Die Änderung gilt ab
    /// "ab" (dem angeklickten Termin); davor bleibt alles, wie es war.
    /// </summary>
    public void Vorbelegen(SerienVorlage serie, DateOnly ab, IList<SerienZiel> ziele)
    {
        Title = "Serie ändern";
        _plus.Visibility = Visibility.Hidden;   // eine bestehende Serie gehört immer zu EINER Person
        _ok.Content = "Änderungen speichern";
        _hinweis.Text = "Die Änderung gilt ab Datum Start. Frühere Termine und von Hand geänderte Termine bleiben, wie sie sind.";
        _hinweis.Visibility = Visibility.Visible;

        CB_Name.SelectedItem = ziele.FirstOrDefault(z => serie.MitarbeiterId != null ? z.MitarbeiterId == serie.MitarbeiterId
                                                                                    : z.StandortId == serie.StandortId);
        WaehleId(CB_Org, serie.Inhalt["org_id"]);
        WaehleId(CB_Gruppe, serie.Inhalt["av_mitarbeiter_id"]);
        WaehleId(CB_Fahrzeug, serie.Inhalt["fahrzeug_id"]);
        RichText.Fuellen(TB_Taetigkeit, serie.Inhalt["taetigkeit"] as string, serie.Inhalt.GetValueOrDefault("taetigkeit_html") as string);
        TB_Ort.Text = serie.Inhalt["ort"] as string ?? "";
        RichText.Fuellen(TB_Hinweise, serie.Inhalt["hinweis"] as string, serie.Inhalt.GetValueOrDefault("hinweis_html") as string);
        TB_Zeit.Text = serie.Inhalt["zeit"] as string ?? "";
        TB_Auftrag.Text = serie.Inhalt["auftrag_nr"] as string ?? "";
        TB_Produkt.Text = serie.Inhalt["produkt"] as string ?? "";

        var r = serie.Regel;
        TB_DatumStart.Text = Datumshilfe.Anzeige(ab < r.Von ? r.Von : ab);
        TB_DatumEnde.Text = Datumshilfe.Anzeige(r.Bis);
        _feiertage.IsChecked = r.FeiertageAuslassen;
        string intervall = r.Intervall.ToString();
        switch (r.Art)
        {
            case "woechentlich":
                CB_Serienmuster.SelectedIndex = 1;
                TB_JedeAlle.Text = intervall;
                for (int i = 0; i < 7; i++) KK_Wochentag[i].IsChecked = r.Wochentage?[i] == true;
                break;
            case "monat_tag_x":
                CB_Serienmuster.SelectedIndex = 2;
                OB_MonatX.IsChecked = true;
                TB_TagX.Text = r.Monatstag?.ToString() ?? "";
                TB_MonatX.Text = intervall;
                break;
            case "monat_nter_wochentag":
                CB_Serienmuster.SelectedIndex = 2;
                OB_MonatY.IsChecked = true;
                CB_TagY.SelectedIndex = Math.Clamp((r.Nter ?? 1) - 1, 0, 4);
                CB_WochenTagY.SelectedIndex = Math.Clamp((r.Wochentag ?? 1) - 1, 0, 6);
                TB_MonatY.Text = intervall;
                break;
            default:
                CB_Serienmuster.SelectedIndex = 0;
                OB_JedenTag.IsChecked = r.Art == "jeden_tag";
                OB_AlleXTage.IsChecked = r.Art == "alle_x_tage";
                OB_JedenArbeitstag.IsChecked = r.Art == "arbeitstag";
                if (r.Art == "alle_x_tage") TB_AlleXTage.Text = intervall;
                break;
        }
    }

    /// <summary>Wählt in einer Liste den Eintrag mit dieser ID (leer = der leere Eintrag oben).</summary>
    private static void WaehleId(ComboBox liste, object? id)
    {
        int? gesucht = id == null ? null : Convert.ToInt32(id);
        liste.SelectedItem = (liste.ItemsSource as IEnumerable<object>)?.OfType<Auswahlwert>().FirstOrDefault(w => w.Id == gesucht);
        if (liste.SelectedItem == null) liste.SelectedIndex = 0;
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    // =================================================================
    //  Rechnen: Regel aus den Feldern, Tage ermitteln, Vorschau zeigen
    // =================================================================

    /// <summary>
    /// Übersetzt die Auswahl im Formular in die Art der Serie (wie in der Tabelle serientermin)
    /// und das Intervall. VBA-Vergleich: das Select Case in SerienTerminErstellen.
    /// </summary>
    private (string Art, string? IntervallText) ArtUndIntervall() => CB_Serienmuster.SelectedIndex switch
    {
        1 => ("woechentlich", TB_JedeAlle.Text),
        2 => OB_MonatY.IsChecked == true ? ("monat_nter_wochentag", TB_MonatY.Text) : ("monat_tag_x", TB_MonatX.Text),
        _ => OB_JedenTag.IsChecked == true ? ("jeden_tag", null)
           : OB_AlleXTage.IsChecked == true ? ("alle_x_tage", TB_AlleXTage.Text)
           : ("arbeitstag", null)
    };

    /// <summary>Baut die Regel aus den Feldern. null = etwas fehlt, "fehler" sagt was.</summary>
    private SerienRegel? RegelAusFeldern(out string? fehler)
    {
        fehler = null;
        var heute = Datumshilfe.Heute;
        if (!Datumshilfe.VersucheEingabe(TB_DatumStart.Text, heute, out var von)) { fehler = "Bitte Datum Start eintragen (TT.MM.JJJJ)."; return null; }
        var (art, intervallText) = ArtUndIntervall();
        DateOnly bis;
        // Täglich (jeden Tag / jeden Arbeitstag) ohne Datum Ende = nur dieser eine Tag (weniger tippen)
        if (string.IsNullOrWhiteSpace(TB_DatumEnde.Text) && art is "jeden_tag" or "arbeitstag") bis = von;
        else if (!Datumshilfe.VersucheEingabe(TB_DatumEnde.Text, heute, out bis)) { fehler = "Bitte Datum Ende eintragen (TT.MM.JJJJ)."; return null; }

        int intervall = 1;
        if (intervallText != null)
        {
            // Leeres Feld = 1 (wie im alten Planer); sonst muss es eine Zahl von 1 bis 52 sein
            if (string.IsNullOrWhiteSpace(intervallText)) intervall = 1;
            else if (!int.TryParse(intervallText.Trim(), out intervall) || intervall < 1 || intervall > 52)
            {
                fehler = "Bitte als Abstand eine Zahl von 1 bis 52 eintragen.";
                return null;
            }
        }

        return new SerienRegel(
            Art: art, Von: von, Bis: bis, Intervall: intervall,
            Wochentage: KK_Wochentag.Select(k => k.IsChecked == true).ToArray(),
            Monatstag: int.TryParse(TB_TagX.Text.Trim(), out int tag) ? tag : null,
            Nter: CB_TagY.SelectedIndex + 1,
            Wochentag: CB_WochenTagY.SelectedIndex + 1,
            FeiertageAuslassen: _feiertage.IsChecked == true);
    }

    private bool _eingegeben;

    private void ErsteEingabe()
    {
        if (_eingegeben) return;
        _eingegeben = true;
        // erst nach dem Klick/der Taste prüfen, sonst stünde die Warnung schon während des Klicks da
        Dispatcher.BeginInvoke(Aktualisieren, System.Windows.Threading.DispatcherPriority.Background);
    }

    private void Aktualisieren()
    {
        if (!IsLoaded) return;   // noch im Aufbau

        // Nur die Felder des gewählten Musters zeigen (wie CB_Serienmuster_Change)
        _taeglich.Visibility = CB_Serienmuster.SelectedIndex == 0 ? Visibility.Visible : Visibility.Collapsed;
        _woechentlich.Visibility = CB_Serienmuster.SelectedIndex == 1 ? Visibility.Visible : Visibility.Collapsed;
        _monatlich.Visibility = CB_Serienmuster.SelectedIndex == 2 ? Visibility.Visible : Visibility.Collapsed;

        Tage = new List<DateOnly>();
        Regel = RegelAusFeldern(out string? fehler);
        if (Regel != null)
        {
            var feiertage = Serienmuster.Pruefen(Regel) == null ? _feiertageLaden(Regel.Von, Regel.Bis) : null;
            Tage = Serienmuster.Tage(Regel, feiertage, out fehler);
        }
        if (MehrereAn)
        {
            _anzahl.Text = $"{_gewaehlt.Count} angehakt";
            if (_gewaehlt.Count == 0) fehler ??= "Bitte links mindestens eine Person anhaken.";
        }
        else if (CB_Name.SelectedItem == null) fehler ??= "Bitte einen Namen auswählen.";

        if (fehler != null || Tage.Count == 0)
        {
            if (!_eingegeben) { _vorschau.Text = ""; _ok.IsEnabled = false; return; }
            _vorschau.Text = "⚠ " + (fehler ?? "Kein passender Tag.");
            _vorschau.Foreground = Rahmenfarben.Pinsel("AktivFarbe");
            _ok.IsEnabled = false;
            return;
        }

        // "Ergibt 9 Termine (jeden Arbeitstag): Mo 30.11., Di 01.12., ..." (höchstens 12 zeigen)
        var kurz = Tage.Take(12).Select(t => $"{Wochentage[Serienmuster.WochentagNr(t) - 1][..2]} {t:dd.MM.}");
        _vorschau.Text = $"Ergibt {Tage.Count} Termin{(Tage.Count == 1 ? "" : "e")} ({Serienmuster.Beschreibung(Regel!)}): "
                         + string.Join(", ", kurz) + (Tage.Count > 12 ? " …" : "")
                         + (MehrereAn ? $"\nFür {_gewaehlt.Count} Personen, zusammen {Tage.Count * _gewaehlt.Count} Einträge." : "");
        _vorschau.Foreground = Schrift;
        _ok.IsEnabled = true;
    }

    /// <summary>Knopf "Termine eintragen" (wie B_Eintragen_Click).</summary>
    private void Uebernehmen()
    {
        Aktualisieren();
        if (Regel == null || Tage.Count == 0) return;
        // Für wen? Mehrere angehakte Personen, sonst die eine aus der Liste "Name"
        var ziele = MehrereAn ? _personen.Where(p => _gewaehlt.Contains(p.MitarbeiterId!.Value)).ToList()
                  : CB_Name.SelectedItem is SerienZiel einer ? new List<SerienZiel> { einer } : new List<SerienZiel>();
        if (ziele.Count == 0) return;

        object? Id(ComboBox liste) => (liste.SelectedItem as Auswahlwert)?.Id;
        Inhalt = new (string, object?)[]
        {
            ("org_id", Id(CB_Org)),
            ("av_mitarbeiter_id", Id(CB_Gruppe)),
            ("fahrzeug_id", Id(CB_Fahrzeug)),
            ("taetigkeit", NurText(TB_Taetigkeit)),
            ("taetigkeit_html", Html(TB_Taetigkeit)),
            ("ort", TB_Ort.Text),
            ("hinweis", NurText(TB_Hinweise)),
            ("hinweis_html", Html(TB_Hinweise)),
            ("zeit", TB_Zeit.Text),
            ("auftrag_nr", TB_Auftrag.Text),
            ("produkt", TB_Produkt.Text),
        };

        // Ganz ohne Inhalt wäre jede Zeile leer (leere Zeilen speichern wir nicht)
        if (Inhalt.All(w => w.Item2 is null || w.Item2 is string t && string.IsNullOrWhiteSpace(t)))
        {
            Meldung.Show("Bitte mindestens ein Feld ausfüllen (z. B. Org oder Tätigkeit).",
                            "Serientermin", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        int gesamt = Tage.Count * ziele.Count;
        if (gesamt > 100 &&
            Meldung.Show(null, $"Die Serie ergibt {gesamt} Einträge" + (ziele.Count > 1 ? $" ({ziele.Count} Personen)" : "") +
                         ". Wirklich eintragen?", "Serientermin",
                            MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { $"{gesamt} Einträge anlegen", "Abbrechen" }) != MessageBoxResult.Yes)
            return;

        Ziele = ziele;
        Ziel = ziele[0];
        Bestaetigt = true;
        Close();
    }

    // =================================================================
    //  Mehrere Personen (Knopf "＋")
    // =================================================================

    /// <summary>Klappt links die Namensliste auf bzw. zu. Das Fenster wächst nach links.</summary>
    private (double Left, double Width)? _vorAufklappen;

    private void MehrereUmschalten()
    {
        // Mit Blindfisch ist die Namensliste entsprechend breiter
        double breite = (BreiteMehrere + 14) * FensterGroesse.FaktorVon(this);
        if (!MehrereAn)
        {
            _vorAufklappen = (Left, Width);   // zum Zurückstellen merken
            if (_mehrere.Child == null) MehrereAufbauen();
            // Wer oben unter "Name" steht, ist schon angehakt
            if (CB_Name.SelectedItem is SerienZiel { MitarbeiterId: int id }) Anhaken(new[] { id }, true);
            _mehrere.Visibility = Visibility.Visible;
            Left = Math.Max(SystemParameters.VirtualScreenLeft, Left - breite);
            Width = Math.Min(Width + breite, MaxWidth);   // höchstens so breit wie der Bildschirm
            _plus.Content = "－";
            _plus.ToolTip = "Namensliste wieder zuklappen (dann gilt wieder nur der Name oben)";
            CB_Name.IsEnabled = false;
        }
        else
        {
            _mehrere.Visibility = Visibility.Collapsed;
            // genau die Größe und Lage von vor dem Aufklappen
            (Left, Width) = _vorAufklappen ?? (Left + breite, Width - breite);
            _plus.Content = "＋";
            _plus.ToolTip = "Mehrere Personen: links eine Namensliste aufklappen, alle Angehakten bekommen dieselbe Serie";
            CB_Name.IsEnabled = true;
        }
        Aktualisieren();
    }

    /// <summary>Baut den Teil "Mehrere Personen": Schnellknöpfe, Namensliste mit Haken, Anzahl.</summary>
    private void MehrereAufbauen()
    {
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        SchnellKnoepfeAufbauen();

        // Lange Namensliste mit Haken (scrollt, wenn sie nicht ganz passt)
        var namen = new StackPanel();
        foreach (var p in _personen)
        {
            int id = p.MitarbeiterId!.Value;
            var haken = new CheckBox { Content = p.Name, Foreground = Schrift, FontSize = 13, Margin = new Thickness(2, 2, 2, 2) };
            haken.Click += (_, _) => Anhaken(new[] { id }, haken.IsChecked == true);
            _haken[id] = haken;
            namen.Children.Add(haken);
        }
        var liste = new ScrollViewer
        {
            Content = namen, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Background = Rahmenfarben.Pinsel("FeldHintergrund"), Padding = new Thickness(4)
        };

        var leeren = new Button { Content = "Keinen", Style = knopfStil,
                                  Margin = new Thickness(8, 0, 0, 0), Focusable = false, ToolTip = "Alle Haken entfernen" };
        Knoepfe.Klein(leeren);
        leeren.Click += (_, _) => Anhaken(_gewaehlt.ToList(), false);
        _anzahl.Foreground = SchriftLeise;

        var fuss = new StackPanel { Margin = new Thickness(0, 6, 0, 0) };
        var zeile = new DockPanel();
        DockPanel.SetDock(leeren, Dock.Right);
        zeile.Children.Add(leeren);
        zeile.Children.Add(_anzahl);
        fuss.Children.Add(zeile);
        // "Auswahl als Gruppe merken" ist weg (Wunsch 27.11.2026: eigene Gruppen braucht es nicht)

        var teil = new DockPanel();
        var titel = new TextBlock { Text = "Mehrere Personen", Foreground = Schrift, FontSize = 14,
                                    FontWeight = FontWeights.SemiBold, Margin = new Thickness(2, 4, 0, 3) };
        DockPanel.SetDock(titel, Dock.Top);
        DockPanel.SetDock(_schnellKnoepfe, Dock.Top);
        DockPanel.SetDock(fuss, Dock.Bottom);
        teil.Children.Add(titel);
        teil.Children.Add(_schnellKnoepfe);
        teil.Children.Add(fuss);
        teil.Children.Add(liste);   // füllt den Rest
        _mehrere.Child = teil;
    }

    /// <summary>Schnellknöpfe aufbauen.</summary>
    private void SchnellKnoepfeAufbauen()
    {
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var namen = _personen.ToDictionary(p => p.MitarbeiterId!.Value, p => p.Name);
        _schnellKnoepfe.Children.Clear();
        foreach (var gruppe in Schnellgruppen)
        {
            // Nur wer in dieser Woche in der Liste steht, kann angehakt werden
            var ids = gruppe.Ids.Where(namen.ContainsKey).ToList();
            var knopf = new Button
            {
                Content = gruppe.Name, Style = knopfStil, Focusable = false,
                Padding = new Thickness(8, 2, 8, 2), Margin = new Thickness(0, 0, 4, 4),
                FontStyle = gruppe.Eigene ? FontStyles.Italic : FontStyles.Normal,
                IsEnabled = ids.Count > 0,
                ToolTip = (gruppe.Erklaerung ?? (gruppe.Eigene ? "Eigene Gruppe" : gruppe.Name)) +
                          $" ({ids.Count}): " + string.Join(", ", ids.Select(i => namen[i])) +
                          "\nKlick hakt alle an; sind schon alle angehakt, nimmt der Klick sie heraus."
            };
            // Sind schon alle angehakt -> herausnehmen, sonst alle anhaken
            knopf.Click += (_, _) => Anhaken(ids, !ids.All(_gewaehlt.Contains));
            _schnellKnoepfe.Children.Add(knopf);
        }
    }

    /// <summary>Hakt Personen an oder ab und rechnet die Vorschau neu.</summary>
    private void Anhaken(IEnumerable<int> ids, bool an)
    {
        foreach (int id in ids)
        {
            if (an) _gewaehlt.Add(id); else _gewaehlt.Remove(id);
            if (_haken.TryGetValue(id, out var haken)) haken.IsChecked = an;
        }
        Aktualisieren();
    }

    // =================================================================
    //  Kleine Bauhelfer
    // =================================================================

    /// <summary>Rahmen mit Überschrift (wie ein Frame im UserForm).</summary>
    private static FrameworkElement Rahmen(string titel, UIElement inhalt)
    {
        var teil = new StackPanel { Margin = new Thickness(0, 4, 0, 6) };
        teil.Children.Add(new TextBlock { Text = titel, Foreground = Schrift, FontSize = 14, FontWeight = FontWeights.SemiBold,
                                          Margin = new Thickness(2, 0, 0, 3) });
        teil.Children.Add(new Border
        {
            BorderBrush = Rahmenfarben.Pinsel("KnopfRand"), BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(3), Padding = new Thickness(10, 4, 10, 10), Child = inhalt
        });
        return teil;
    }

    /// <summary>Beschriftung klein über dem Feld (wie im alten Formular).</summary>
    private static FrameworkElement Feld(string text, FrameworkElement eingabe)
    {
        var teil = new StackPanel { Margin = new Thickness(0, 6, 0, 0) };
        teil.Children.Add(new TextBlock { Text = text, Foreground = SchriftLeise, FontSize = 12, Margin = new Thickness(1, 0, 0, 2) });
        teil.Children.Add(eingabe);
        return teil;
    }

    /// <summary>Mehrere Felder nebeneinander. Breite 0 = nimmt den Rest.</summary>
    private static Grid Reihe(params (double Breite, FrameworkElement Teil)[] teile)
    {
        var raster = new Grid();
        for (int i = 0; i < teile.Length; i++)
        {
            var (breite, teil) = teile[i];
            raster.ColumnDefinitions.Add(new ColumnDefinition
            {
                Width = breite > 0 ? new GridLength(breite) : new GridLength(1, GridUnitType.Star)
            });
            if (i < teile.Length - 1) teil.Margin = new Thickness(teil.Margin.Left, teil.Margin.Top, 12, teil.Margin.Bottom);
            Grid.SetColumn(teil, i);
            raster.Children.Add(teil);
        }
        return raster;
    }

    /// <summary>Teile in einer Zeile, senkrecht mittig (z. B. "( ) Alle [2] Tag(e)").</summary>
    private static StackPanel Zeile(params FrameworkElement[] teile)
    {
        var panel = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 3, 0, 3) };
        foreach (var t in teile)
        {
            t.VerticalAlignment = VerticalAlignment.Center;
            panel.Children.Add(t);
        }
        return panel;
    }

    private static TextBlock Wort(string text) => new()
    {
        Text = text, Foreground = Schrift, FontSize = 13, Margin = new Thickness(6, 0, 6, 0)
    };

    private RadioButton Option(string text, string gruppe)
    {
        var knopf = new RadioButton { Content = text, GroupName = gruppe, Foreground = Schrift, FontSize = 13,
                                      Margin = new Thickness(0, 3, 10, 3), VerticalContentAlignment = VerticalAlignment.Center };
        knopf.Checked += (_, _) => Aktualisieren();
        return knopf;
    }

    /// <summary>
    /// Feiertage für die Kalender neben den Datumsfeldern (setzt das Hauptfenster,
    /// wie beim Kalender oben im Hauptfenster). Ohne: Kalender ohne Feiertage.
    /// </summary>
    public Func<DateOnly, DateOnly, Dictionary<DateOnly, Feiertag>>? KalenderFeiertage { get; set; }

    /// <summary>
    /// Datumsfeld mit Kalenderknopf daneben. Der Knopf klappt denselben Monatskalender
    /// auf wie im Hauptfenster; ein Klick auf einen Tag trägt ihn ins Feld ein.
    /// Tippen geht weiterhin (auch kurz: 5.10.26 oder 0510).
    /// </summary>
    private FrameworkElement MitKalender(TextBox feld)
    {
        var knopf = new Button
        {
            Content = "📅", Padding = new Thickness(6, 2, 6, 2), Margin = new Thickness(4, 0, 0, 0),
            Style = (Style)Application.Current.FindResource("DunklerKnopf"), ToolTip = "Kalender: Tag auswählen",
            Focusable = false
        };
        var kalender = new Monatskalender { Margin = new Thickness(0, 2, 6, 6),
                                            Effect = new System.Windows.Media.Effects.DropShadowEffect
                                                     { BlurRadius = 8, ShadowDepth = 2, Opacity = 0.35 } };
        var popup = new System.Windows.Controls.Primitives.Popup
        {
            PlacementTarget = feld, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom,
            StaysOpen = false, AllowsTransparency = true, Child = kalender
        };
        kalender.TagGewaehlt += tag =>
        {
            popup.IsOpen = false;
            feld.Text = Datumshilfe.Anzeige(tag);   // löst TextChanged aus -> Vorschau wird neu berechnet
            feld.Focus();
            feld.SelectAll();
        };
        knopf.Click += (_, _) =>
        {
            kalender.FeiertageLaden ??= KalenderFeiertage;
            // Mit dem Monat des eingetragenen Datums öffnen, sonst heute (bzw. Datum Start)
            var heute = Datumshilfe.Heute;
            DateOnly tag = Datumshilfe.VersucheEingabe(feld.Text, heute, out var d) ? d
                         : Datumshilfe.VersucheEingabe(TB_DatumStart.Text, heute, out var s) ? s : heute;
            kalender.Zeigen(tag, Datumshilfe.Montag(tag));
            popup.IsOpen = true;
        };

        var reihe = new DockPanel();
        DockPanel.SetDock(knopf, Dock.Right);
        reihe.Children.Add(knopf);
        reihe.Children.Add(popup);
        reihe.Children.Add(feld);
        return reihe;
    }

    private static TextBox Text(string? vorgabe, bool mehrzeilig = false) => new()
    {
        Text = vorgabe ?? "", FontSize = 13, Padding = new Thickness(3),
        AcceptsReturn = mehrzeilig, TextWrapping = mehrzeilig ? TextWrapping.Wrap : TextWrapping.NoWrap,
        MaxHeight = 70, VerticalScrollBarVisibility = ScrollBarVisibility.Auto
    };

    /// <summary>
    /// Formatierbares Feld (wie die Zelle im Planer): reiner Text und HTML der Formatierung.
    /// Enter = neue Zeile (wie das alte Textfeld hier), Rechtsklick = Formatleiste.
    /// </summary>
    private static RichEditor Formatierbar(string? text, string? html)
    {
        var feld = new RichEditor
        {
            FontSize = 13, Padding = new Thickness(3), BorderThickness = new Thickness(1),
            BorderBrush = Brushes.Gray, Background = Brushes.White,
            AcceptsReturn = true, MaxHeight = 70, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            ToolTip = "Formatieren wie im Planer: Wort markieren, Rechtsklick (fett, kursiv, Farbe, Größe, Link) " +
                      "oder Strg + Umschalt + F = fett"
        };
        RichText.Fuellen(feld, text, html);
        return feld;
    }

    /// <summary>Der reine Text eines formatierbaren Felds (wie Zelle.Value).</summary>
    private static string NurText(RichEditor feld) =>
        string.Concat(RichText.Lesen(feld).Select(a => a.Text)).TrimEnd();

    /// <summary>Die Formatierung als HTML, null = nichts formatiert (wie Zelle.Characters(...).Font).</summary>
    private static string? Html(RichEditor feld) =>
        NurText(feld).Length == 0 ? null : Textformat.Schreiben(RichText.Lesen(feld));

    /// <summary>Kleines Feld für eine Zahl (Abstand, Tag im Monat).</summary>
    private static TextBox Zahl(string vorgabe) => new()
    {
        Text = vorgabe, Width = 42, FontSize = 13, Padding = new Thickness(3), HorizontalContentAlignment = HorizontalAlignment.Center
    };

    /// <summary>Auswahlliste mit leerem Eintrag oben ("nichts"); vorgabe = Text, der vorausgewählt wird.</summary>
    private static ComboBox ListeMitLeer(IList<Auswahlwert> werte, string? vorgabe)
    {
        var eintraege = new List<object> { "" };
        eintraege.AddRange(werte);
        var box = Liste(eintraege);
        box.SelectedItem = werte.FirstOrDefault(w => string.Equals(w.Text, vorgabe?.Trim(), StringComparison.OrdinalIgnoreCase));
        if (box.SelectedItem == null) box.SelectedIndex = 0;
        return box;
    }

    private static ComboBox Liste(List<object> eintraege)
    {
        var box = new ComboBox
        {
            ItemsSource = eintraege, FontSize = 13, Padding = new Thickness(4, 3, 4, 3),
            MaxDropDownHeight = 420, ItemContainerStyle = PlanSpalte.ListenEintragStil
        };
        TextSearch.SetTextPath(box, nameof(Auswahlwert.Text));
        return box;
    }
}
