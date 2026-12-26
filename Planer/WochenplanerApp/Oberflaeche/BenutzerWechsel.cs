// =====================================================================
//  BenutzerWechsel.cs – NUR ZUM TESTEN: mit Strg + X als jemand anderes
//  angemeldet sein (Wunsch 28.11.2026: "diese Funktion machen wir am
//  Ende wieder tot").
// =====================================================================
//  Strg + X im Plan öffnet eine Namensliste. Wer gewählt wird, gilt bis
//  zum Schließen des Programms als angemeldet: Rechte (Steuerer,
//  Hilfssteuerer, Monteur ...), Me-Modus, roter Strich, "Eingetragen von",
//  Urlaub beantragen. In der Datenbank ändert sich dadurch nichts.
//
//  Darunter (Wunsch 28.11.2026): wohin die Mails nach einer Urlaubs-
//  entscheidung gehen (aus / richtiger Empfänger / nur Text zeigen /
//  Testadresse), siehe UrlaubMail.cs. Gilt auch, wenn man nur "Schließen" drückt.
//
//  1.175 (Wunsch 30.11.2026): ganz unten umschalten zwischen der lokalen
//  Datenbank und der gemeinsamen Testdatenbank (z. B. auf einem Netzlaufwerk),
//  damit mehrere Leute von verschiedenen Standorten gleichzeitig testen können.
//  Steht danach in planer.einstellungen.json ("Testdatenbank", "TestSqliteDatei").
//
//  ABSCHALTEN vor der Verteilung: in HauptFenster.xaml.cs die Zeile mit
//  "BenutzerWechselEingebaut" auf false setzen (oder Datei + Aufruf löschen).
//
//  VBA-Vergleich: wie ein verstecktes Test-Makro, das Application.UserName
//  umstellt, damit man sieht, was ein anderer Benutzer sieht.
// =====================================================================
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class BenutzerWechsel : Window
{
    private readonly TextBox _filter;
    private readonly ListBox _liste;
    private readonly List<MitarbeiterDaten> _alle;

    /// <summary>Der gewählte Mitarbeiter (gilt nur, wenn ShowDialog() true liefert).</summary>
    public MitarbeiterDaten? Gewaehlt { get; private set; }

    /// <summary>Gewählte Mail-Einstellung (gilt immer, auch beim Schließen).</summary>
    public string MailModus { get; private set; }
    public string TestAdresse => _testAdresse.Text.Trim();
    private readonly TextBox _testAdresse;

    /// <summary>1.240: Knopf "Stresstest …" gedrückt; das Hauptfenster öffnet ihn nach dem Schließen.</summary>
    public bool StresstestGewuenscht { get; private set; }

    /// <summary>1.614: Knopf "Web-Mitschnitt …" gedrückt; das Hauptfenster öffnet ihn nach dem Schließen.</summary>
    public bool MitschnittGewuenscht { get; private set; }

    /// <summary>1.175: true = Datenbank wurde umgestellt, der Planer muss neu starten.</summary>
    public bool DatenbankGewechselt { get; private set; }

    /// <param name="nurMessen">
    /// 1.274: true = nur Stresstest und Messprotokoll zeigen (Recht 'stresstest' ohne 'benutzer_wechseln',
    /// z. B. Steuerer und Hilfssteuerer). Benutzerliste, Mail und Datenbank-Umschalter bleiben dann weg.
    /// </param>
    /// <summary>1.658: Rücksetzdatum der Fehlerprotokolle (null = keins, dann nur die letzten 30 Tage).</summary>
    public DateTime? FehlerAb { get; private set; }
    /// <summary>1.658: Rücksetzdatum wurde geändert; das Hauptfenster speichert es in der Datenbank.</summary>
    public bool FehlerAbGeaendert { get; private set; }
    /// <summary>1.671: „Testmodus starten“ gedrückt (Kopie anlegen, neu starten).</summary>
    public bool TestmodusStarten { get; private set; }
    /// <summary>1.671: „Testmodus beenden“ gedrückt (neu starten mit der echten Datenbank).</summary>
    public bool TestmodusBeenden { get; private set; }
    /// <summary>1.671: gespieltes „heute“ (null = echtes Datum).</summary>
    public DateOnly? TestHeute { get; private set; } = Testmodus.Heute;
    /// <summary>1.671: im laufenden Testmodus das Datum geändert (gilt sofort).</summary>
    public bool TestHeuteGeaendert { get; private set; }

    public BenutzerWechsel(List<MitarbeiterDaten> mitarbeiter, int? jetzt, string mailModus, string testAdresse, bool nurMessen = false,
                           DateTime? fehlerAb = null)
    {
        FehlerAb = fehlerAb;
        MailModus = mailModus;
        Title = nurMessen ? "Testmodus, Stresstest und Messprotokoll" : "Benutzer wechseln (nur zum Testen)";
        Width = 420;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        // Nur wer heute noch da ist, nach Namen sortiert
        var heute = Datumshilfe.Heute;
        _alle = mitarbeiter.Where(m => m.Austritt == null || m.Austritt >= heute)
                           .OrderBy(m => m.Anzeigename, StringComparer.CurrentCultureIgnoreCase).ToList();

        var inhalt = new StackPanel { Margin = new Thickness(14) };
        // 1.274: Ohne Recht 'benutzer_wechseln' landen Liste, Mail und Datenbank in einem Panel,
        // das nicht angezeigt wird (die Felder gibt es trotzdem, damit der übrige Code gleich bleibt).
        var nurAdmin = new StackPanel();
        var ganz = inhalt;
        // 1.706 (Anwender 26.12.2026): Steuerer dürfen den Testmodus einschalten und IM Testmodus
        // auch als andere Person anmelden (alles landet nur in der Testkopie, Mails gehen dort nie raus).
        // VBA-Vergleich: If IstAdmin Or (IstSteuerer And Testmodus) Then Liste zeigen.
        bool listeZeigen = !nurMessen || Testmodus.Aktiv;
        if (!listeZeigen) inhalt = nurAdmin;
        inhalt.Children.Add(new TextBlock
        {
            Text = "Als wer möchtest du angemeldet sein? Gilt bis zum Schließen des Programms. " +
                   "Rechte, Me-Modus und „Eingetragen von“ richten sich dann nach dieser Person.",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8)
        });
        _liste = new ListBox { Height = 280, FontSize = 14 };
        _filter = new TextBox { FontSize = 14, Padding = new Thickness(4, 2, 4, 2), Margin = new Thickness(0, 0, 0, 6),
                                ToolTip = "Tippen zum Eingrenzen (Name oder Rolle)" };
        _filter.TextChanged += (_, _) => Fuellen();
        // Pfeil runter springt in die Liste, Enter meldet den ersten Treffer an
        _filter.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Down && _liste.Items.Count > 0) { _liste.SelectedIndex = 0; FokusAufAuswahl(); e.Handled = true; }
            else if (e.Key == Key.Enter) { if (_liste.SelectedItem == null && _liste.Items.Count > 0) _liste.SelectedIndex = 0; Uebernehmen(); e.Handled = true; }
        };
        inhalt.Children.Add(_filter);

        _liste.MouseDoubleClick += (_, _) => Uebernehmen();
        _liste.PreviewKeyDown += (_, e) => { if (e.Key == Key.Enter) { Uebernehmen(); e.Handled = true; } };
        inhalt.Children.Add(_liste);
        if (nurMessen) inhalt = nurAdmin;   // Mail, Datenbank, Mitschnitt usw. bleiben nur für Administratoren

        // ---- Mails nach Urlaubsentscheidung (nur zum Testen) ------------
        inhalt.Children.Add(new TextBlock
        {
            Text = "E-Mail an den Antragsteller nach Genehmigen/Ablehnen", Foreground = schrift,
            FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        _testAdresse = new TextBox { Text = testAdresse, FontSize = 13, Padding = new Thickness(4, 2, 4, 2),
                                     Margin = new Thickness(20, 2, 0, 0), ToolTip = "An diese Adresse gehen die Testmails" };
        foreach (var (modus, text) in new[]
                 {
                     (UrlaubMail.Aus, "Aus (keine E-Mail)"),
                     (UrlaubMail.Echt, "An den richtigen Empfänger (E-Mail aus den Grunddaten)"),
                     (UrlaubMail.Anzeigen, "Nur den Text zeigen, nichts verschicken"),
                     (UrlaubMail.Test, "An die Testadresse:"),
                 })
        {
            var knopf = new RadioButton { Content = text, Foreground = schrift, GroupName = "Mail",
                                          IsChecked = modus == mailModus, Margin = new Thickness(0, 2, 0, 0) };
            knopf.Checked += (_, _) => { MailModus = modus; _testAdresse.IsEnabled = modus == UrlaubMail.Test; };
            inhalt.Children.Add(knopf);
        }
        _testAdresse.IsEnabled = mailModus == UrlaubMail.Test;
        inhalt.Children.Add(_testAdresse);

        // ---- 1.175: Datenbank Lokal / Testdatenbank ----------------------
        DatenbankBereich(inhalt, schrift, leise, knopfStil);
        // ---- 1.614: Web-Mitschnitt (nur Administratoren, liegt deshalb im Admin-Teil) ----
        MitschnittBereich(inhalt, schrift, leise, knopfStil);
        // ---- 1.692: Test-Knöpfe der Plugins (Erweiterungen/TestPunkte.cs) ----
        PluginTestBereich(inhalt, schrift, knopfStil);
        // ---- 1.658: Fehlerprotokolle zurücksetzen (nur Administratoren, gilt für alle PCs) ----
        FehlerprotokollBereich(inhalt, schrift, leise, knopfStil);
        // ---- 1.671: Testmodus (Kopie der Datenbank + gespieltes Datum) ----
        TestmodusBereich(ganz, schrift, leise, knopfStil);   // 1.706: auch für Steuerer sichtbar
        inhalt = ganz;
        // ---- 1.210: Messprotokoll (warum hängt der Rechner?) ---------------
        MessprotokollBereich(inhalt, schrift, knopfStil);

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                                       Margin = new Thickness(0, 10, 0, 0) };
        var ok = new Button { Content = "Anmelden", Style = knopfStil, IsDefault = true, MinWidth = 90 };
        Knoepfe.Haupt(ok);
        ok.Click += (_, _) => Uebernehmen();
        var abbrechen = new Button { Content = "Schließen", Style = knopfStil, IsCancel = true, MinWidth = 90,
                                     ToolTip = "Ohne Benutzerwechsel schließen (die E-Mail-Einstellung gilt trotzdem)",
                                     Margin = new Thickness(8, 0, 0, 0) };
        Knoepfe.Normal(abbrechen);
        if (listeZeigen) knoepfe.Children.Add(ok);
        else abbrechen.ToolTip = null;
        knoepfe.Children.Add(abbrechen);
        inhalt.Children.Add(knoepfe);
        Content = inhalt;

        Fuellen();
        // Der jetzige Benutzer ist vorgewählt
        _liste.SelectedItem = _liste.Items.OfType<ListBoxItem>().FirstOrDefault(i => (i.Tag as MitarbeiterDaten)?.Id == jetzt);
        if (_liste.SelectedItem != null) _liste.ScrollIntoView(_liste.SelectedItem);
        if (listeZeigen) Loaded += (_, _) => _filter.Focus();
    }

    /// <summary>Liste nach dem Suchtext füllen. Anzeige: "Name   (Rollen)".</summary>
    private void Fuellen()
    {
        string f = _filter.Text.Trim();
        _liste.Items.Clear();
        foreach (var m in _alle)
        {
            string text = string.IsNullOrWhiteSpace(m.Rollen) ? m.Anzeigename : $"{m.Anzeigename}   ({m.Rollen})";
            if (f.Length > 0 && text.IndexOf(f, StringComparison.CurrentCultureIgnoreCase) < 0) continue;
            _liste.Items.Add(new ListBoxItem { Content = text, Tag = m });
        }
    }

    /// <summary>
    /// 1.210: Messprotokoll ein/aus, Protokoll und Ordner öffnen. Wirkt sofort und wird in
    /// planer.einstellungen.json ("Leistungsprotokoll") gemerkt, gilt also auch beim nächsten Start.
    /// </summary>
    private void MessprotokollBereich(StackPanel inhalt, Brush schrift, Style knopfStil)
    {
        inhalt.Children.Add(new TextBlock
        {
            Text = "Messprotokoll", Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        var schalter = new CheckBox
        {
            Content = "Messprotokoll schreiben (Fenster, Speicher, Prozessor, Hänger, Ladezeiten)",
            Foreground = schrift, IsChecked = Leistungsprotokoll.An,
            ToolTip = "Schreibt alle 30 Sekunden einen Stand und jedes Hängen der Oberfläche in\n" + Leistungsprotokoll.Datei
        };
        schalter.Click += (_, _) =>
        {
            bool an = schalter.IsChecked == true;
            Leistungsprotokoll.Schalten(an);
            try { Einstellungen.Laden().WertSpeichern("Leistungsprotokoll", an ? "true" : "false"); }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        };
        inhalt.Children.Add(schalter);

        var zeile = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(20, 4, 0, 0) };
        var oeffnen = new Button { Content = "Protokoll öffnen", Style = knopfStil, MinWidth = 90 };
        Knoepfe.Normal(oeffnen);
        oeffnen.Click += (_, _) => Oeffnen(Leistungsprotokoll.Datei);
        var ordner = new Button { Content = "Ordner öffnen", Style = knopfStil, MinWidth = 90, Margin = new Thickness(6, 0, 0, 0),
                                  ToolTip = "Dort liegen leistung.log und fehler.log" };
        Knoepfe.Normal(ordner);
        ordner.Click += (_, _) => Oeffnen(Fehlerprotokoll.Ordner);
        zeile.Children.Add(oeffnen);
        zeile.Children.Add(ordner);
        // 1.240: Stresstest in eigenem Fenster (Oberflaeche/Stresstest.cs)
        var stress = new Button { Content = "Stresstest …", Style = knopfStil, MinWidth = 90, Margin = new Thickness(6, 0, 0, 0),
                                  ToolTip = "Schreibt zufällig Testeinträge in einen Monat in 6 Monaten und misst die Zeiten.\n" +
                                            "Beim Stoppen wird alles zurückgenommen." };
        Knoepfe.Normal(stress);
        stress.Click += (_, _) => { StresstestGewuenscht = true; Close(); };
        zeile.Children.Add(stress);
        inhalt.Children.Add(zeile);
    }

    /// <summary>
    /// 1.614 (Anwender 18.12.2026): Webseite öffnen und mitschreiben, was sie mit dem Server austauscht
    /// (Oberflaeche/WebMitschnitt.cs). Grundlage, um später ein Plugin für eine Webanwendung zu bauen.
    /// </summary>
    /// <summary>1.692: Knöpfe, die Plugins zum Testen anmelden. Klick schließt das Fenster und führt danach aus.</summary>
    private void PluginTestBereich(StackPanel inhalt, Brush schrift, Style knopfStil)
    {
        if (Erweiterungen.TestPunkte.Alle.Count == 0) return;
        inhalt.Children.Add(new TextBlock
        {
            Text = "Tests der Plugins", Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        var reihe = new WrapPanel();
        foreach (var (text, tipp, aktion) in Erweiterungen.TestPunkte.Alle)
        {
            var knopf = new Button { Content = text, Style = knopfStil, MinWidth = 90, Margin = new Thickness(0, 0, 6, 4), ToolTip = tipp };
            Knoepfe.Normal(knopf);
            var a = aktion;
            knopf.Click += (_, _) =>
            {
                Close();
                Application.Current.Dispatcher.BeginInvoke(() =>
                {
                    try { a(); }
                    catch (Exception f) { Fehlerprotokoll.Schreiben("Test-Knopf " + text, f); }
                });
            };
            reihe.Children.Add(knopf);
        }
        inhalt.Children.Add(reihe);
    }

    private void MitschnittBereich(StackPanel inhalt, Brush schrift, Brush leise, Style knopfStil)
    {
        inhalt.Children.Add(new TextBlock
        {
            Text = "Web-Mitschnitt", Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        inhalt.Children.Add(new TextBlock
        {
            Text = "Eine Webseite öffnen und mitschreiben, welche Daten sie mit dem Server austauscht " +
                   "(ohne Kennwörter und Cookies). Grundlage für neue Plugins.",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 4)
        });
        var knopf = new Button { Content = "Web-Mitschnitt …", Style = knopfStil, MinWidth = 90, HorizontalAlignment = HorizontalAlignment.Left,
                                 ToolTip = "Öffnet ein eigenes Fenster mit Browser. Liest nur mit, klickt und schickt nichts selbst." };
        Knoepfe.Normal(knopf);
        knopf.Click += (_, _) => { MitschnittGewuenscht = true; Close(); };
        inhalt.Children.Add(knopf);
    }

    /// <summary>
    /// 1.658 (Anwender 22.12.2026): Rücksetzdatum für die Fehlerprotokolle. Jeder Planer löscht beim
    /// nächsten Start in seinen Protokollen (und damit in der Kopie im Sammelordner) alle Einträge vor
    /// diesem Datum. Ohne Datum bleiben die letzten 30 Tage.
    /// </summary>
    private void FehlerprotokollBereich(StackPanel inhalt, Brush schrift, Brush leise, Style knopfStil)
    {
        inhalt.Children.Add(new TextBlock
        {
            Text = "Fehlerprotokolle", Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        inhalt.Children.Add(new TextBlock
        {
            Text = $"Beim Start bleiben nur die letzten {Fehlerprotokoll.BehaltenTage} Tage. Mit einem Rücksetzdatum fallen bei allen PCs " +
                   "beim nächsten Start auch die Einträge davor weg (hier sofort).",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 4)
        });
        var zeile = new StackPanel { Orientation = Orientation.Horizontal };
        zeile.Children.Add(new TextBlock { Text = "Einträge vor dem", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center,
                                           Margin = new Thickness(0, 0, 6, 0) });
        var datum = new DatePicker { SelectedDate = FehlerAb, Width = 130, ToolTip = "Leer = nur die 30-Tage-Regel" };
        zeile.Children.Add(datum);
        var setzen = new Button { Content = "löschen", Style = knopfStil, MinWidth = 70, Margin = new Thickness(6, 0, 0, 0),
                                  ToolTip = "Datum für alle PCs merken und die Protokolle hier gleich kürzen" };
        Knoepfe.Normal(setzen);
        setzen.Click += (_, _) =>
        {
            FehlerAb = datum.SelectedDate?.Date;
            FehlerAbGeaendert = true;
            setzen.Content = "✓ gemerkt";
        };
        zeile.Children.Add(setzen);
        inhalt.Children.Add(zeile);
    }

    /// <summary>
    /// 1.671 (Anwender 24.12.2026): Testmodus. Starten = Kopie der Datenbank ziehen und mit ihr neu starten,
    /// dazu ein gespieltes „heute“. Im Testmodus lässt sich das Datum hier jederzeit ändern (gilt sofort).
    /// </summary>
    private void TestmodusBereich(StackPanel inhalt, Brush schrift, Brush leise, Style knopfStil)
    {
        inhalt.Children.Add(new TextBlock
        {
            Text = Testmodus.Aktiv ? "Testmodus (läuft)" : "Testmodus", Foreground = schrift, FontWeight = FontWeights.SemiBold,
            Margin = new Thickness(0, 12, 0, 4)
        });
        inhalt.Children.Add(new TextBlock
        {
            Text = Testmodus.Aktiv
                ? "Du arbeitest in einer Kopie. Mails, Outlook und Plugins nach außen sind gesperrt."
                : "Kopie der Datenbank ziehen und damit neu starten. Nichts davon landet im echten Plan, " +
                  "es gehen keine Mails raus. Das Datum unten spielt „heute“.",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 4)
        });
        var zeile = new StackPanel { Orientation = Orientation.Horizontal };
        zeile.Children.Add(new TextBlock { Text = "Heute ist", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center,
                                           Margin = new Thickness(0, 0, 6, 0) });
        var datum = new DatePicker { SelectedDate = TestHeute?.ToDateTime(TimeOnly.MinValue), Width = 130,
                                     ToolTip = "Leer = echtes Datum" };
        zeile.Children.Add(datum);
        DateOnly? Gewaehlt() => datum.SelectedDate is { } d ? DateOnly.FromDateTime(d) : null;
        if (Testmodus.Aktiv)
        {
            var setzen = new Button { Content = "übernehmen", Style = knopfStil, MinWidth = 80, Margin = new Thickness(6, 0, 0, 0),
                                      ToolTip = "Gilt sofort (Farben und Blinken werden neu berechnet)" };
            Knoepfe.Normal(setzen);
            setzen.Click += (_, _) => { TestHeute = Gewaehlt(); TestHeuteGeaendert = true; setzen.Content = "✓"; };
            zeile.Children.Add(setzen);
            var ende = new Button { Content = "Testmodus beenden", Style = knopfStil, MinWidth = 90, Margin = new Thickness(6, 0, 0, 0),
                                    ToolTip = "Planer startet neu, mit der echten Datenbank" };
            Knoepfe.Normal(ende);
            ende.Click += (_, _) => { TestmodusBeenden = true; Close(); };
            zeile.Children.Add(ende);
        }
        else
        {
            var start = new Button { Content = "Testmodus starten …", Style = knopfStil, MinWidth = 90, Margin = new Thickness(6, 0, 0, 0),
                                     ToolTip = "Zieht eine Kopie der Datenbank (kann bei SQL Server eine Minute dauern) und startet neu" };
            Knoepfe.Normal(start);
            start.Click += (_, _) => { TestHeute = Gewaehlt(); TestmodusStarten = true; Close(); };
            zeile.Children.Add(start);
        }
        inhalt.Children.Add(zeile);
    }

    /// <summary>Datei oder Ordner mit Windows öffnen (wie ein Doppelklick im Explorer).</summary>
    private void Oeffnen(string pfad)
    {
        if (!System.IO.File.Exists(pfad) && !System.IO.Directory.Exists(pfad))
        {
            MessageBox.Show(this, "Noch nicht vorhanden:\n" + pfad + "\n\nErst das Messprotokoll einschalten.", "Messprotokoll");
            return;
        }
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(pfad) { UseShellExecute = true }); }
        catch (Exception fehler) { MessageBox.Show(this, Fehlerprotokoll.Verstaendlich(fehler), "Messprotokoll"); }
    }

    /// <summary>
    /// 1.175: Umschalter Lokal / Testdatenbank. Die Wahl wird in planer.einstellungen.json
    /// gespeichert; danach beendet sich der Planer (beim nächsten Start gilt die neue Datenbank).
    /// </summary>
    private void DatenbankBereich(StackPanel inhalt, Brush schrift, Brush leise, Style knopfStil)
    {
        Einstellungen e;
        try { e = Einstellungen.Laden(); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return; }
        if (!e.Datenbanktyp.Equals("SQLite", StringComparison.OrdinalIgnoreCase)) return;

        inhalt.Children.Add(new TextBlock
        {
            Text = "Datenbank", Foreground = schrift, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 12, 0, 4)
        });
        var lokal = new RadioButton { Content = "Lokal (eigene Arbeitskopie, nur für mich)", Foreground = schrift,
                                      GroupName = "Datenbank", IsChecked = !e.MitTestdatenbank };
        var test = new RadioButton { Content = "Gemeinsame Testdatenbank (Datei auf dem Netzlaufwerk):", Foreground = schrift,
                                     GroupName = "Datenbank", IsChecked = e.MitTestdatenbank, Margin = new Thickness(0, 2, 0, 0) };
        inhalt.Children.Add(lokal);
        inhalt.Children.Add(test);

        var zeile = new DockPanel { Margin = new Thickness(20, 2, 0, 0) };
        var pfad = new TextBox { Text = e.TestSqliteDatei, FontSize = 13, Padding = new Thickness(4, 2, 4, 2),
                                 ToolTip = "Pfad zur gemeinsamen .db-Datei, z. B. \\\\server\\freigabe\\Wochenplaner\\wochenplaner_mehrnutzer.db\n" +
                                           "Ein Netzlaufwerk, das alle Tester öffnen und beschreiben dürfen. KEIN OneDrive-/SharePoint-Sync-Ordner." };
        var suchen = new Button { Content = "…", Style = knopfStil, MinWidth = 32, Margin = new Thickness(6, 0, 0, 0),
                                  ToolTip = "Datei auswählen" };
        suchen.Click += (_, _) =>
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Title = "Gemeinsame Testdatenbank auswählen",
                Filter = "Datenbank (*.db)|*.db|Alle Dateien (*.*)|*.*"
            };
            if (dialog.ShowDialog(this) == true) { pfad.Text = dialog.FileName; test.IsChecked = true; }
        };
        // 1.177: Wer eine Adresse/Datei eintippt, will die Testdatenbank (beim Test wurde nur getippt,
        // "Lokal" blieb an, und umgeschaltet wurde auf lokal)
        pfad.TextChanged += (_, _) => { if (pfad.Text.Trim() != "") test.IsChecked = true; };
        DockPanel.SetDock(suchen, Dock.Right);
        zeile.Children.Add(suchen);
        zeile.Children.Add(pfad);
        inhalt.Children.Add(zeile);
        inhalt.Children.Add(new TextBlock
        {
            Text = "Jetzt: " + e.SqliteDateiImBetrieb(), Foreground = leise, TextWrapping = TextWrapping.Wrap,
            FontSize = 11, Margin = new Thickness(0, 4, 0, 0)
        });

        var umschalten = new Button { Content = "Datenbank umschalten", Style = knopfStil, MinWidth = 90,
                                      HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 6, 0, 0),
                                      ToolTip = "Speichert die Wahl. Der Planer beendet sich, danach einfach neu starten." };
        Knoepfe.Normal(umschalten);
        umschalten.Click += (_, _) =>
        {
            bool willTest = test.IsChecked == true;
            // 1.177: nichts geändert -> nicht schließen
            if (willTest == e.MitTestdatenbank && pfad.Text.Trim() == e.TestSqliteDatei)
            {
                Meldung.Show(willTest ? "Die Testdatenbank ist schon eingestellt." : "Es ist schon die lokale Datenbank eingestellt. " +
                             "Für die Testdatenbank oben „Gemeinsame Testdatenbank“ anklicken.", "Datenbank umschalten",
                             MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            string datei = pfad.Text.Trim().Trim('"');
            if (willTest)
            {
                if (datei == "")
                {
                    Meldung.Show("Bitte zuerst den Pfad zur gemeinsamen Testdatenbank eintragen.", "Datenbank umschalten",
                                 MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }
                if (!System.IO.File.Exists(datei))
                {
                    Meldung.Show($"Die Datei gibt es nicht oder das Netzlaufwerk ist nicht erreichbar:\n\n{datei}",
                                 "Datenbank umschalten", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
            }
            try
            {
                if (datei != e.TestSqliteDatei) e.WertSpeichern("TestSqliteDatei", System.Text.Json.JsonSerializer.Serialize(datei));
                e.WertSpeichern("Testdatenbank", willTest ? "true" : "false");
            }
            catch (Exception f)
            {
                Meldung.Show("Die Einstellung konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(f), "Datenbank umschalten",
                             MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            DatenbankGewechselt = true;
            DialogResult = false;
        };
        inhalt.Children.Add(umschalten);
    }

    private void FokusAufAuswahl()
    {
        if (_liste.ItemContainerGenerator.ContainerFromIndex(_liste.SelectedIndex) is ListBoxItem i) i.Focus();
        else _liste.Focus();
    }

    private void Uebernehmen()
    {
        if ((_liste.SelectedItem as ListBoxItem)?.Tag is not MitarbeiterDaten m) return;
        Gewaehlt = m;
        DialogResult = true;
    }
}
