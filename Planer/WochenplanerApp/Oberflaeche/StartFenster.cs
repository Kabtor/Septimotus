// =====================================================================
//  StartFenster.cs – erster Start ohne Datenbank (1.265)
// =====================================================================
//  Erscheint, wenn es noch keine planer.einstellungen.json gibt oder die
//  eingestellte Datenbankdatei fehlt. Drei Wege:
//    1) Neue Datenbank anlegen (leer, wer sie anlegt, wird Steuerer)
//    2) Vorhandene Datenbank öffnen (z. B. die Datei auf dem Netzlaufwerk)
//    3) Einstellungen importieren (.planeinstellungen von einem Kollegen):
//       liegt die Datenbank aus der Datei erreichbar da, wird sie benutzt,
//       sonst wird eine neue angelegt und bekommt die Einstellungen.
//  Danach steht der Pfad in planer.einstellungen.json, und der Planer
//  startet wie gewohnt. SQL Server folgt in 1.266.
//
//  Ganz in Code gebaut (ohne XAML), wie LinkTextFenster.cs.
//  VBA-Vergleich: ein UserForm beim Öffnen der Mappe, das fragt, mit
//  welcher Datendatei gearbeitet werden soll.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class StartFenster : Window
{
    private readonly Brush _schrift;
    private readonly Style _knopfStil;
    private readonly StackPanel _formular = new() { Visibility = Visibility.Collapsed, Margin = new Thickness(0, 6, 0, 0) };
    private readonly TextBox _abteilung, _standort, _vorname, _nachname;
    private readonly TextBlock _formularTitel;
    private readonly Button _anlegenKnopf;
    // 1.266: SQL Server
    private readonly StackPanel _sqlTeil = new() { Visibility = Visibility.Collapsed, Margin = new Thickness(0, 6, 0, 0) };
    // Fortschritt beim Übertragen (läuft im Hintergrund, das Fenster bleibt bedienbar und "hängt" nicht)
    private readonly StackPanel _fortschritt = new() { Visibility = Visibility.Collapsed, Margin = new Thickness(0, 8, 0, 0) };
    private readonly TextBlock _fortschrittText = new() { TextWrapping = TextWrapping.Wrap };
    private readonly TextBox _server, _datenbank;
    // 1.287: SQL-Anmeldung mit Benutzer und Kennwort (z. B. Azure SQL)
    private readonly TextBox _sqlBenutzer;
    private readonly PasswordBox _sqlKennwort = new() { FontSize = 13, Padding = new Thickness(3) };
    private readonly CheckBox _sqlMerken = new() { Content = "Kennwort auf diesem PC merken (verschlüsselt mit deinem Windows-Konto)", FontSize = 12, Margin = new Thickness(140, 0, 0, 8) };
    /// <summary>true = das Formular legt die neue Datenbank auf dem SQL Server an (sonst als Datei).</summary>
    private bool _neuAufSqlServer;

    /// <summary>Kommt aus einer importierten Datei: nach dem Anlegen in die neue Datenbank schreiben.</summary>
    private EinstellungsPaket? _paket;

    /// <summary>
    /// Zeigt das Fenster, wenn nötig. Rückgabe false = Benutzer hat abgebrochen (Programm beenden).
    /// </summary>
    public static bool BeiBedarfZeigen()
    {
        string? grund;
        try
        {
            var e = Einstellungen.Laden();
            // 1.327: Datenbank nicht erreichbar (Netz weg)? Dann die Offline-Kopie anbieten (nur lesen)
            if (OfflineFragen(e)) return true;
            // 1.287: SQL Server mit Benutzer und Kennwort: erst anmelden (Abbrechen = Programm beenden)
            if (!KennwortFenster.BeiBedarfFragen(e)) return false;
            if (Uebungsmodus.Aktiv) return true;   // 1.475: im Anmeldefenster "Beispieldatenbank ausprobieren" gewählt
            if (!e.DatenbankFehlt()) return true;
            grund = "Die eingestellte Datenbank wurde nicht gefunden:\n" + e.SqliteDateiImBetrieb();
        }
        catch (FileNotFoundException) { grund = null; }   // noch nie eingerichtet
        catch (Exception f)
        {
            // Datei kaputt o. Ä.: das Hauptfenster zeigt den Fehler wie bisher
            Fehlerprotokoll.Schreiben("Startfenster", f);
            return true;
        }
        return new StartFenster(grund).ShowDialog() == true;
    }

    /// <summary>
    /// 1.327 (Wunsch 04.12.2026: "Ist das Netz weg, kann ich immer noch alles lesen"):
    /// Gibt es eine Offline-Kopie und ist die Datenbank nicht erreichbar, fragen, ob die Kopie
    /// nur zum Lesen geöffnet werden soll. Rückgabe true = ja, Offline-Kopie (OfflineKopie.Modus).
    /// </summary>
    private static bool OfflineFragen(Einstellungen e)
    {
        // 1.475: auch ohne Offline-Kopie fragen, dann mit "Beispieldatenbank ausprobieren" (Übungsmodus)
        bool mitKopie = OfflineKopie.Vorhanden && OfflineKopie.Stand() is not null;
        while (OfflineKopie.Erreichbar(e) == false)
        {
            string text = "Die Datenbank ist gerade nicht erreichbar (kein Netz, kein VPN?).\n\n";
            if (mitKopie && OfflineKopie.Stand() is var (stand, _))
                text += $"Auf diesem Rechner gibt es eine Offline-Kopie vom {stand:ddd dd.MM.yyyy, HH:mm} Uhr. Sie lässt sich nur lesen, nicht ändern.\n\n";
            text += "Zum Ausprobieren gibt es eine Beispieldatenbank mit erfundenen Daten. Nichts davon landet im echten Plan.";
            var antwort = mitKopie
                ? Meldung.Show(null, text, "Wochenplaner – keine Verbindung", MessageBoxButton.YesNoCancel, MessageBoxImage.Warning,
                               new[] { "Offline-Kopie lesen", "Nochmal versuchen", "Trotzdem starten", "Beispieldatenbank ausprobieren" })
                : Meldung.Show(null, text, "Wochenplaner – keine Verbindung", MessageBoxButton.YesNoCancel, MessageBoxImage.Warning,
                               new[] { "Beispieldatenbank ausprobieren", "Nochmal versuchen", "Trotzdem starten" });
            // Ohne Kopie steht die Übung auf dem ersten Knopf (Ja), mit Kopie auf dem vierten (OK)
            bool uebung = mitKopie ? antwort == MessageBoxResult.OK : antwort == MessageBoxResult.Yes;
            if (uebung)
            {
                if (Uebungsmodus.Starten() is string fehler)
                {
                    Meldung.Show("Die Beispieldatenbank ließ sich nicht anlegen:\n\n" + fehler, "Wochenplaner", MessageBoxButton.OK, MessageBoxImage.Warning);
                    continue;
                }
                return true;
            }
            if (mitKopie && antwort == MessageBoxResult.Yes) { OfflineKopie.Modus = true; return true; }
            if (antwort == MessageBoxResult.Cancel) return false;
        }
        return false;
    }

    public StartFenster(string? grund)
    {
        Title = "Wochenplaner – Start";
        Width = 560;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        _knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var alles = new StackPanel { Margin = new Thickness(18) };
        alles.Children.Add(new TextBlock
        {
            Text = "Willkommen", FontSize = 20, FontWeight = FontWeights.SemiBold, Foreground = _schrift, Margin = new Thickness(0, 0, 0, 6)
        });
        alles.Children.Add(Text(grund ?? "Es ist noch keine Datenbank eingerichtet. Womit soll der Planer arbeiten?"));

        alles.Children.Add(Weg("Neue Datenbank anlegen …",
            "Eine leere Datenbank, z. B. für eine neue Abteilung. Du wirst der erste Steuerer.",
            () => FormularZeigen(null)));
        alles.Children.Add(_formular);
        alles.Children.Add(Weg("Vorhandene Datenbank öffnen …",
            "Die Datei (.db) gibt es schon, z. B. auf dem Netzlaufwerk der Abteilung.",
            VorhandeneOeffnen));
        alles.Children.Add(Weg("Beispieldatenbank zum Ausprobieren …",
            "Erfundene Leute, Standorte, Fahrzeuge und Einträge für diese und die nächsten zwei Wochen. Du bist Steuerer „Muster E.“.",
            BeispielAnlegen));
        alles.Children.Add(Weg("Einstellungen importieren …",
            "Eine Datei „" + EinstellungsPaket.Endung + "“ von einem Kollegen: Datenbank, Einstellungen und Plugins in einem Schritt.",
            Importieren));
        alles.Children.Add(Weg("SQL Server …",
            "Die Datenbank liegt auf einem SQL Server (z. B. von der IT): verbinden, neu anlegen oder eine .db-Datei dorthin übertragen.",
            () => { _sqlTeil.Visibility = Visibility.Visible; _server!.Focus(); }));
        alles.Children.Add(_sqlTeil);

        // Teil für SQL Server
        _sqlTeil.Children.Add(Text("Server z. B. „SERVERNAME\\SQLEXPRESS“, auf dem eigenen Rechner „.\\SQLEXPRESS“, " +
                                   "Azure z. B. „name.database.windows.net“. Benutzer leer = Anmeldung mit deinem Windows-Konto " +
                                   "(kein Kennwort nötig). Sonst Benutzer und Kennwort der SQL-Server-Anmeldung (wie in SSMS)."));
        _server = Feld(_sqlTeil, "Server", ".\\SQLEXPRESS");
        _datenbank = Feld(_sqlTeil, "Datenbank", "Wochenplaner");
        _sqlBenutzer = Feld(_sqlTeil, "Benutzer (SQL)", "");
        _sqlTeil.Children.Add(Zeile("Kennwort", _sqlKennwort));
        _sqlMerken.Foreground = _schrift;
        _sqlTeil.Children.Add(_sqlMerken);
        var sqlKnoepfe = new WrapPanel();
        sqlKnoepfe.Children.Add(KleinerKnopf("Verbinden", SqlVerbinden));
        sqlKnoepfe.Children.Add(KleinerKnopf("Neu anlegen …", () => FormularZeigen(_paket, sqlServer: true)));
        sqlKnoepfe.Children.Add(KleinerKnopf("Daten aus .db-Datei übertragen …", SqlUebertragen));
        sqlKnoepfe.Children.Add(KleinerKnopf("Datenbank leeren …", SqlLeeren));
        _sqlTeil.Children.Add(sqlKnoepfe);
        _fortschrittText.Foreground = _schrift;
        _fortschritt.Children.Add(_fortschrittText);
        _fortschritt.Children.Add(new ProgressBar { IsIndeterminate = true, Height = 8, Margin = new Thickness(0, 4, 0, 0) });
        _sqlTeil.Children.Add(_fortschritt);

        // Formular für "Neue Datenbank"
        _formularTitel = Text("");
        _formular.Children.Add(_formularTitel);
        _abteilung = Feld(_formular, "Abteilung", "Meine Abteilung");
        _standort = Feld(_formular, "Erster Standort", "Standort 1");
        _vorname = Feld(_formular, "Dein Vorname", "");
        _nachname = Feld(_formular, "Dein Nachname", "");
        _formular.Children.Add(Text($"Angemeldet wirst du über deine Windows-Kennung „{Environment.UserName}“."));
        _anlegenKnopf = new Button { Content = "Speicherort wählen und anlegen …", Style = _knopfStil, IsDefault = true, HorizontalAlignment = HorizontalAlignment.Left };
        Knoepfe.Haupt(_anlegenKnopf);
        _anlegenKnopf.Click += (_, _) => { if (_neuAufSqlServer) NeuAufSqlServer(); else NeuAnlegen(); };
        _formular.Children.Add(_anlegenKnopf);

        var beenden = new Button { Content = "Beenden", Style = _knopfStil, IsCancel = true,
                                   HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 16, 0, 0) };
        Knoepfe.Normal(beenden);
        alles.Children.Add(beenden);
        Content = alles;
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    // ---- Bausteine ------------------------------------------------------

    private TextBlock Text(string text) => new()
    {
        Text = text, Foreground = _schrift, Opacity = 0.85, FontSize = 13, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8)
    };

    private FrameworkElement Weg(string titel, string erklaerung, Action klick)
    {
        var k = new Button { Style = _knopfStil, Padding = new Thickness(12, 8, 12, 8), Margin = new Thickness(0, 6, 0, 0),
                             HorizontalContentAlignment = HorizontalAlignment.Left };
        var inhalt = new StackPanel();
        inhalt.Children.Add(new TextBlock { Text = titel, FontSize = 14, FontWeight = FontWeights.SemiBold });
        inhalt.Children.Add(new TextBlock { Text = erklaerung, FontSize = 12, TextWrapping = TextWrapping.Wrap, Opacity = 0.8 });
        k.Content = inhalt;
        k.Click += (_, _) => klick();
        return k;
    }

    private Button KleinerKnopf(string text, Action klick)
    {
        var k = new Button { Content = text, Style = _knopfStil, Margin = new Thickness(0, 0, 8, 6) };
        Knoepfe.Normal(k);
        k.Click += (_, _) => klick();
        return k;
    }

    /// <summary>Beschriftung links, beliebiges Feld rechts (wie Feld, z. B. für das Kennwort).</summary>
    private Grid Zeile(string beschriftung, Control feld)
    {
        var zeile = new Grid { Margin = new Thickness(0, 0, 0, 6) };
        zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(140) });
        zeile.ColumnDefinitions.Add(new ColumnDefinition());
        zeile.Children.Add(new TextBlock { Text = beschriftung + ":", Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center });
        Grid.SetColumn(feld, 1);
        zeile.Children.Add(feld);
        return zeile;
    }

    private TextBox Feld(Panel ziel, string beschriftung, string vorgabe)
    {
        var zeile = new Grid { Margin = new Thickness(0, 0, 0, 6) };
        zeile.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(140) });
        zeile.ColumnDefinitions.Add(new ColumnDefinition());
        zeile.Children.Add(new TextBlock { Text = beschriftung + ":", Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center });
        var feld = new TextBox { Text = vorgabe, FontSize = 13, Padding = new Thickness(3), MaxLength = 60 };
        Grid.SetColumn(feld, 1);
        zeile.Children.Add(feld);
        ziel.Children.Add(zeile);
        return feld;
    }

    private void Hinweis(string text, MessageBoxImage bild = MessageBoxImage.Information) =>
        Meldung.Show(this, text, "Wochenplaner – Start", MessageBoxButton.OK, bild);

    // ---- Die drei Wege ----------------------------------------------------

    private void FormularZeigen(EinstellungsPaket? paket, bool sqlServer = false)
    {
        _paket = paket;
        _neuAufSqlServer = sqlServer;
        if (sqlServer && string.IsNullOrWhiteSpace(_server.Text)) { Hinweis("Bitte zuerst den Server eintragen."); _server.Focus(); return; }
        _anlegenKnopf.Content = sqlServer ? $"Auf {_server.Text.Trim()} als „{_datenbank.Text.Trim()}“ anlegen" : "Speicherort wählen und anlegen …";
        _formularTitel.Text = (paket == null
            ? "Neue Datenbank"
            : "Die Datenbank aus der Datei ist hier nicht erreichbar. Es wird eine neue angelegt und bekommt die Einstellungen aus der Datei")
            + (sqlServer ? " auf dem SQL Server:" : ":");
        _formular.Visibility = Visibility.Visible;
        _nachname.Focus();
    }

    private void NeuAnlegen()
    {
        if (string.IsNullOrWhiteSpace(_nachname.Text)) { Hinweis("Bitte deinen Nachnamen eintragen."); _nachname.Focus(); return; }
        string ordner = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Wochenplaner");
        string name = new string(_abteilung.Text.Trim().Select(z => Path.GetInvalidFileNameChars().Contains(z) ? '_' : z).ToArray());
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Wo soll die neue Datenbank liegen?",
            Filter = "SQLite-Datenbank (*.db)|*.db",
            InitialDirectory = Directory.Exists(ordner) ? ordner : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            FileName = (name.Length > 0 ? name : "wochenplaner") + ".db",
            OverwritePrompt = false   // überschrieben wird nie, NeueDatenbank meldet das selbst
        };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            NeueDatenbank.Anlegen(dialog.FileName,
                new NeueDatenbankAngaben(_abteilung.Text, _standort.Text, _vorname.Text, _nachname.Text, Environment.UserName));
            string zusatz = "";
            if (_paket != null)
            {
                var (werte, erw) = PaketEinspielen(dialog.FileName, _paket);
                zusatz = $"\n\nAus der Datei übernommen: {werte} Einstellungen, {erw} Erweiterungen.";
            }
            Einstellungen.AufSqliteDateiUmstellen(dialog.FileName);
            Hinweis("Die Datenbank ist angelegt:\n" + dialog.FileName + zusatz +
                    "\n\nJetzt in den Grunddaten Mitarbeiter, Fahrzeuge und Standorte eintragen.");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Neue Datenbank", f, vonHand: true);
            Hinweis("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning);
        }
    }

    private void VorhandeneOeffnen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Vorhandene Datenbank öffnen",
            Filter = "SQLite-Datenbank (*.db)|*.db|Alle Dateien (*.*)|*.*"
        };
        if (dialog.ShowDialog(this) != true) return;
        DateiBenutzen(dialog.FileName);
    }

    private void DateiBenutzen(string datei)
    {
        try
        {
            // Kurz prüfen, ob es wirklich eine Planer-Datenbank ist
            var probe = new PlanerDatenbank(new Einstellungen
            {
                SqliteDatei = datei, Ordner = Path.GetDirectoryName(datei) ?? "", NurLesen = true, Arbeitskopie = false
            });
            probe.LadeEinstellungen();
            Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
            Einstellungen.AufSqliteDateiUmstellen(datei);
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Datenbank öffnen", f, vonHand: true);
            Hinweis("Diese Datei lässt sich nicht als Planer-Datenbank öffnen:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning);
        }
    }

    private void Importieren()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Einstellungen importieren",
            Filter = $"Planer-Einstellungen (*{EinstellungsPaket.Endung})|*{EinstellungsPaket.Endung}|Alle Dateien (*.*)|*.*"
        };
        if (dialog.ShowDialog(this) != true) return;
        EinstellungsPaket paket;
        try { paket = EinstellungsPaket.Laden(dialog.FileName); }
        catch (Exception f) { Hinweis(Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning); return; }

        if (paket.Datenbank is { } ort && !ort.Typ.Equals("SQLite", StringComparison.OrdinalIgnoreCase))
        {
            // 1.266: SQL Server. Erreichbar und eingerichtet: damit arbeiten. Sonst Server/Name vorbelegen.
            _paket = paket;
            var (server, name) = ort.SqlServer is { Length: > 0 } v ? SqlServer.ServerUndDatenbank(v) : ("", "Wochenplaner");
            _server.Text = server;
            _datenbank.Text = name;
            _sqlTeil.Visibility = Visibility.Visible;
            if (ort.SqlServer is { Length: > 0 } && SqlPruefen(SqlServer.Verbindungstext(server, name), still: true))
            {
                if (Meldung.Show(this, (paket.Beschreibung is { Length: > 0 } b ? b + "\n\n" : "") +
                                 $"Die Datenbank „{name}“ auf {server} ist erreichbar.\n\nMit dieser Datenbank arbeiten?",
                                 "Einstellungen importieren", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Damit arbeiten", "Abbrechen" }) == MessageBoxResult.Yes)
                    SqlVerbinden();
                return;
            }
            Hinweis("In der Datei steht:\n" + paket.Inhaltsangabe() + "\n\nDie Datenbank ist von hier aus nicht erreichbar. " +
                    "Server und Name sind unten eingetragen: „Verbinden“ (z. B. nach dem Einrichten durch die IT) oder „Neu anlegen“.");
            return;
        }
        if (paket.Datenbank?.Datei is { Length: > 0 } datei && File.Exists(datei))
        {
            // Weg 1: Datenbank ist erreichbar, darin steht schon alles
            if (Meldung.Show(this, (paket.Beschreibung is { Length: > 0 } b ? b + "\n\n" : "") +
                             "Die Datenbank aus der Datei ist erreichbar:\n" + datei + "\n\nMit dieser Datenbank arbeiten?",
                             "Einstellungen importieren", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Damit arbeiten", "Abbrechen" }) == MessageBoxResult.Yes)
                DateiBenutzen(datei);
            return;
        }
        // Weg 2: neue Datenbank mit den Einstellungen aus der Datei
        Hinweis("In der Datei steht:\n" + paket.Inhaltsangabe());
        FormularZeigen(paket);
    }

    /// <summary>Einstellungen und Erweiterungen in die gerade angelegte Datenbank schreiben.</summary>
    private static (int, int) PaketEinspielen(string datei, EinstellungsPaket paket) =>
        PaketEinspielen(new Einstellungen { SqliteDatei = datei, Ordner = Path.GetDirectoryName(datei) ?? "", NurLesen = false, Arbeitskopie = false }, paket);

    private static (int, int) PaketEinspielen(Einstellungen ort, EinstellungsPaket paket)
    {
        var db = new PlanerDatenbank(ort);
        db.SchemaErgaenzen();   // erst ergänzen, damit die Werte aus der Datei die Vorgaben überschreiben
        var ich = db.SucheBenutzer(Environment.UserName, null);
        var ergebnis = paket.In(db, ich?.Id);
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        return ergebnis;
    }

    // ---- 1.266: SQL Server ------------------------------------------------

    /// <summary>
    /// Verbindungstext aus den Feldern. 1.287: Mit Benutzer kommt das Kennwort nur in den
    /// Speicher (SqlServer.Kennwort), der Text selbst bleibt ohne Kennwort.
    /// </summary>
    private string SqlVerbindungstext()
    {
        bool mitBenutzer = !string.IsNullOrWhiteSpace(_sqlBenutzer.Text);
        SqlServer.Kennwort = mitBenutzer ? _sqlKennwort.Password : null;
        return SqlServer.Verbindungstext(_server.Text, _datenbank.Text, _sqlBenutzer.Text);
    }

    /// <summary>1.287: Nach dem Umstellen: Kennwort verschlüsselt merken, wenn angehakt (sonst vergessen).</summary>
    private void KennwortMerken()
    {
        KennwortFenster.Merken(_sqlMerken.IsChecked == true ? SqlServer.Kennwort : null);
    }

    /// <summary>Benutzer angegeben, aber kein Kennwort? Dann Hinweis statt Verbindungsfehler.
    /// 1.618: Azure SQL ohne Benutzer: gar nicht erst mit Windows-Anmeldung versuchen (geht dort nie, Fehler 40607).</summary>
    private bool KennwortFehlt()
    {
        if (SqlServer.IstAzure(_server.Text) && string.IsNullOrWhiteSpace(_sqlBenutzer.Text))
        {
            Hinweis("Azure SQL kennt keine Windows-Anmeldung: bitte SQL-Benutzer und Kennwort eintragen.");
            _sqlBenutzer.Focus();
            return true;
        }
        if (string.IsNullOrWhiteSpace(_sqlBenutzer.Text) || _sqlKennwort.Password.Length > 0) return false;
        Hinweis("Bitte das Kennwort für den SQL-Benutzer eintragen.");
        _sqlKennwort.Focus();
        return true;
    }

    /// <summary>Kann man sich verbinden, und ist es eine Planer-Datenbank? still = ohne Meldung.</summary>
    private bool SqlPruefen(string verbindung, bool still = false)
    {
        try
        {
            var probe = new PlanerDatenbank(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = verbindung, NurLesen = true });
            probe.LadeEinstellungen();
            return true;
        }
        catch (Exception f)
        {
            if (!still)
            {
                Fehlerprotokoll.Schreiben("SQL Server verbinden", f, vonHand: true);
                Hinweis("Die Verbindung hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f) +
                        "\n\nStimmen Server und Name? Ist die Datenbank leer, erst „Neu anlegen“ oder „Daten übertragen“.",
                        MessageBoxImage.Warning);
            }
            return false;
        }
    }

    private void SqlVerbinden()
    {
        if (string.IsNullOrWhiteSpace(_server.Text) || string.IsNullOrWhiteSpace(_datenbank.Text)) { Hinweis("Bitte Server und Datenbank eintragen."); return; }
        if (KennwortFehlt()) return;
        string verbindung = SqlVerbindungstext();
        bool ok;
        using (new Wartezeiger(this)) ok = SqlPruefen(verbindung);
        if (!ok) return;
        try
        {
            Einstellungen.AufSqlServerUmstellen(verbindung);
            KennwortMerken();
            DialogResult = true;
        }
        catch (Exception f) { Hinweis("Speichern in planer.einstellungen.json hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning); }
    }

    private void NeuAufSqlServer()
    {
        if (string.IsNullOrWhiteSpace(_nachname.Text)) { Hinweis("Bitte deinen Nachnamen eintragen."); _nachname.Focus(); return; }
        if (KennwortFehlt()) return;
        string verbindung = SqlVerbindungstext();
        try
        {
            using (new Wartezeiger(this))
                NeueDatenbank.AnlegenSqlServer(verbindung,
                    new NeueDatenbankAngaben(_abteilung.Text, _standort.Text, _vorname.Text, _nachname.Text, Environment.UserName));
            string zusatz = "";
            if (_paket != null)
            {
                var (werte, erw) = PaketEinspielen(new Einstellungen { Datenbanktyp = "SqlServer", SqlServerVerbindung = verbindung, NurLesen = false }, _paket);
                zusatz = $"\n\nAus der Datei übernommen: {werte} Einstellungen, {erw} Erweiterungen.";
            }
            Einstellungen.AufSqlServerUmstellen(verbindung);
            KennwortMerken();
            Hinweis($"Die Datenbank „{_datenbank.Text.Trim()}“ ist auf {_server.Text.Trim()} angelegt." + zusatz +
                    "\n\nJetzt in den Grunddaten Mitarbeiter, Fahrzeuge und Standorte eintragen. " +
                    "Kollegen bekommen Zugriff über die Rechte auf dem SQL Server (IT).");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Neue Datenbank SQL Server", f, vonHand: true);
            Hinweis("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning);
        }
    }

    /// <summary>Alle Daten einer .db-Datei in eine neue, leere SQL-Server-Datenbank übertragen.</summary>
    private async void SqlUebertragen()
    {
        if (string.IsNullOrWhiteSpace(_server.Text) || string.IsNullOrWhiteSpace(_datenbank.Text)) { Hinweis("Bitte Server und Datenbank eintragen."); return; }
        if (KennwortFehlt()) return;
        string? vorschlag = null;
        try
        {
            var e = Einstellungen.Laden();
            if (!e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase))
            {
                vorschlag = e.SqliteDateiImBetrieb();
                // 1.287 (Wunsch 04.12.2026): Bei der gemeinsamen Testdatenbank auf dem Netzlaufwerk
                // trotzdem die lokale Datei im Programmordner vorschlagen. Von Original und
                // Arbeitskopie die zuletzt geänderte (dort stehen die eigenen Änderungen).
                if (e.MitTestdatenbank)
                {
                    string lokal = e.LokaleSqliteDatei();
                    string kopie = Path.Combine(Path.GetDirectoryName(lokal) ?? "",
                                                Path.GetFileNameWithoutExtension(lokal) + "_arbeitskopie" + Path.GetExtension(lokal));
                    vorschlag = new[] { lokal, kopie }.Where(File.Exists)
                                                       .OrderByDescending(File.GetLastWriteTime)
                                                       .FirstOrDefault() ?? lokal;
                }
            }
        }
        catch (FileNotFoundException) { /* 1.618: noch keine planer.einstellungen.json, beim ersten Start normal */ }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Title = "Welche Datenbankdatei soll auf den SQL Server?",
            Filter = "SQLite-Datenbank (*.db)|*.db|Alle Dateien (*.*)|*.*"
        };
        if (vorschlag != null && File.Exists(vorschlag))
        {
            dialog.InitialDirectory = Path.GetDirectoryName(vorschlag);
            dialog.FileName = Path.GetFileName(vorschlag);
        }
        if (dialog.ShowDialog(this) != true) return;
        string verbindung = SqlVerbindungstext();
        if (Meldung.Show(this, $"Alle Daten aus\n{dialog.FileName}\nkommen in die neue Datenbank „{_datenbank.Text.Trim()}“ auf {_server.Text.Trim()}.\n\n" +
                         "Die Datei selbst bleibt unverändert. Was danach noch in der Datei eingetragen wird, kommt nicht mit: " +
                         "am besten, wenn gerade niemand plant.\n\nÜbertragen?",
                         "Daten übertragen", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Übertragen", "Abbrechen" }) != MessageBoxResult.Yes) return;
        // Das Übertragen läuft im Hintergrund (Task.Run). Vorher lief es im Fenster selbst, dann
        // zeigte Windows "Keine Rückmeldung". Jetzt: Fenster gesperrt, aber lebendig, mit Fortschritt.
        // VBA-Vergleich: wie DoEvents plus Application.StatusBar = "Tabelle 3 von 35 …".
        string datei = dialog.FileName;
        var inhalt = Content as UIElement;
        try
        {
            _fortschrittText.Text = "Verbinde …";
            _fortschritt.Visibility = Visibility.Visible;
            if (inhalt != null) inhalt.IsEnabled = false;
            Cursor = System.Windows.Input.Cursors.Wait;
            var start = DateTime.Now;
            var ergebnis = await Task.Run(() => SqlServer.Umziehen(datei, verbindung,
                text => Dispatcher.BeginInvoke(() => _fortschrittText.Text = text + $"   ({(DateTime.Now - start).TotalSeconds:0} s)")));
            Einstellungen.AufSqlServerUmstellen(verbindung);
            KennwortMerken();
            int zeilen = ergebnis.Where(e => e.Zeilen > 0).Sum(e => e.Zeilen);
            var breiter = ergebnis.Where(e => e.Zeilen < 0).Select(e => e.Tabelle).ToList();
            Hinweis($"Übertragen: {zeilen:N0} Zeilen aus {ergebnis.Count(e => e.Zeilen >= 0)} Tabellen." +
                    (breiter.Count > 0 ? "\n\nDiese Spalten wurden breiter gemacht (in der Datei standen längere Texte):\n" + string.Join("\n", breiter) : "") +
                    "\n\nDer Planer arbeitet ab jetzt mit dem SQL Server.");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Daten übertragen", f, vonHand: true);
            // 1.618: "Es wurde nichts gespeichert" stimmt hier nicht ganz: die (leeren) Tabellen legt das
            // Übertragen schon vorher an. Dann zum Wiederholen erst leeren.
            string text = Fehlerprotokoll.Verstaendlich(f).Replace(" Es wurde nichts gespeichert.", "");
            bool schonTabellen = f is InvalidOperationException && f.Message.Contains("stehen schon Tabellen");
            if (!schonTabellen)
                text += "\n\nAuf dem SQL Server können dabei schon leere Tabellen angelegt worden sein. " +
                        "Zum Wiederholen bitte erst „Datenbank leeren …“ und dann noch einmal übertragen.";
            else
                text += "\n\nWar das ein früherer, abgebrochener Versuch: erst „Datenbank leeren …“, dann noch einmal übertragen.";
            Hinweis("Das Übertragen hat nicht geklappt:\n\n" + text + "\n\nEinzelheiten: " + Fehlerprotokoll.Datei, MessageBoxImage.Warning);
        }
        finally
        {
            _fortschritt.Visibility = Visibility.Collapsed;
            if (inhalt != null) inhalt.IsEnabled = true;
            Cursor = null;
        }
    }

    /// <summary>
    /// 04.12.2026 (Wunsch): SQL-Server-Datenbank wieder leer machen (zum Beispiel, um das Übertragen
    /// zu wiederholen). Zur Sicherheit muss man den Namen der Datenbank abtippen.
    /// </summary>
    private async void SqlLeeren()
    {
        if (string.IsNullOrWhiteSpace(_server.Text) || string.IsNullOrWhiteSpace(_datenbank.Text)) { Hinweis("Bitte Server und Datenbank eintragen."); return; }
        if (KennwortFehlt()) return;
        string name = _datenbank.Text.Trim();
        var antwort = Eingabe.Frage(this,
            $"ACHTUNG: Alle Tabellen und Daten in der Datenbank „{name}“ auf {_server.Text.Trim()} werden gelöscht. " +
            "Das kann man nicht rückgängig machen. Die leere Datenbank bleibt stehen.\n\n" +
            "Arbeitet gerade niemand mehr damit? Dann zur Bestätigung den Namen der Datenbank eintippen:",
            "Datenbank leeren");
        if (antwort == null) return;
        if (!string.Equals(antwort.Trim(), name, StringComparison.OrdinalIgnoreCase)) { Hinweis("Der Name stimmt nicht, es wurde nichts gelöscht."); return; }
        string verbindung = SqlVerbindungstext();
        var inhalt = Content as UIElement;
        try
        {
            _fortschrittText.Text = "Leere die Datenbank …";
            _fortschritt.Visibility = Visibility.Visible;
            if (inhalt != null) inhalt.IsEnabled = false;
            Cursor = System.Windows.Input.Cursors.Wait;
            int tabellen = await Task.Run(() => SqlServer.Leeren(verbindung));
            Hinweis($"Die Datenbank „{name}“ ist jetzt leer ({tabellen} Tabellen gelöscht). " +
                    "Mit „Daten aus .db-Datei übertragen …“ oder „Neu anlegen …“ kann sie wieder gefüllt werden.");
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Datenbank leeren", f, vonHand: true);
            Hinweis("Das Leeren hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning);
        }
        finally
        {
            _fortschritt.Visibility = Visibility.Collapsed;
            if (inhalt != null) inhalt.IsEnabled = true;
            Cursor = null;
        }
    }

    /// <summary>Sanduhr, solange etwas dauert (wie Application.Cursor = xlWait in VBA).</summary>
    private sealed class Wartezeiger : IDisposable
    {
        private readonly Window _fenster;
        public Wartezeiger(Window fenster) { _fenster = fenster; fenster.Cursor = System.Windows.Input.Cursors.Wait; }
        public void Dispose() => _fenster.Cursor = null;
    }

    // ---- 1.267: Beispieldatenbank ------------------------------------------

    private void BeispielAnlegen()
    {
        string ordner = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Wochenplaner");
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Wo soll die Beispieldatenbank liegen?",
            Filter = "SQLite-Datenbank (*.db)|*.db",
            InitialDirectory = Directory.Exists(ordner) ? ordner : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            FileName = "Beispiel.db",
            OverwritePrompt = false
        };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            using (new Wartezeiger(this)) Beispieldatenbank.Anlegen(dialog.FileName, Environment.UserName);
            Einstellungen.AufSqliteDateiUmstellen(dialog.FileName);
            Hinweis("Die Beispieldatenbank ist angelegt:\n" + dialog.FileName +
                    "\n\nAlle Namen sind erfunden. Ausprobieren, ändern, löschen: es geht nichts kaputt. " +
                    "Mit „Andere Datenbank wählen …“ in den Grunddaten kommst du wieder weg.");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Beispieldatenbank", f, vonHand: true);
            Hinweis("Das hat nicht geklappt:\n\n" + Fehlerprotokoll.Verstaendlich(f), MessageBoxImage.Warning);
        }
    }
}
