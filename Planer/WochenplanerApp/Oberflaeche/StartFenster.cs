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
    private readonly TextBox _server, _datenbank;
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
            () => { _sqlTeil.Visibility = Visibility.Visible; _server.Focus(); }));
        alles.Children.Add(_sqlTeil);

        // Teil für SQL Server
        _sqlTeil.Children.Add(Text("Anmeldung mit deinem Windows-Konto (kein Kennwort nötig). " +
                                   "Server z. B. „SERVERNAME\\SQLEXPRESS“, auf dem eigenen Rechner „.\\SQLEXPRESS“."));
        _server = Feld(_sqlTeil, "Server", ".\\SQLEXPRESS");
        _datenbank = Feld(_sqlTeil, "Datenbank", "Wochenplaner");
        var sqlKnoepfe = new WrapPanel();
        sqlKnoepfe.Children.Add(KleinerKnopf("Verbinden", SqlVerbinden));
        sqlKnoepfe.Children.Add(KleinerKnopf("Neu anlegen …", () => FormularZeigen(_paket, sqlServer: true)));
        sqlKnoepfe.Children.Add(KleinerKnopf("Daten aus .db-Datei übertragen …", SqlUebertragen));
        _sqlTeil.Children.Add(sqlKnoepfe);

        // Formular für "Neue Datenbank"
        _formularTitel = Text("");
        _formular.Children.Add(_formularTitel);
        _abteilung = Feld(_formular, "Abteilung", "Meine Abteilung");
        _standort = Feld(_formular, "Erster Standort", "Standort 1");
        _vorname = Feld(_formular, "Dein Vorname", "");
        _nachname = Feld(_formular, "Dein Nachname", "");
        _formular.Children.Add(Text($"Angemeldet wirst du über deine Windows-Kennung „{Environment.UserName}“."));
        _anlegenKnopf = new Button { Content = "Speicherort wählen und anlegen …", Style = _knopfStil, IsDefault = true,
                                     Padding = new Thickness(14, 5, 14, 5), HorizontalAlignment = HorizontalAlignment.Left };
        _anlegenKnopf.Click += (_, _) => { if (_neuAufSqlServer) NeuAufSqlServer(); else NeuAnlegen(); };
        _formular.Children.Add(_anlegenKnopf);

        var beenden = new Button { Content = "Beenden", Style = _knopfStil, IsCancel = true, Padding = new Thickness(14, 5, 14, 5),
                                   HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 16, 0, 0) };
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
        var k = new Button { Content = text, Style = _knopfStil, Padding = new Thickness(12, 5, 12, 5), Margin = new Thickness(0, 0, 8, 6) };
        k.Click += (_, _) => klick();
        return k;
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
            Fehlerprotokoll.Schreiben("Neue Datenbank", f);
            Hinweis("Das hat nicht geklappt:\n\n" + f.Message, MessageBoxImage.Warning);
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
            Fehlerprotokoll.Schreiben("Datenbank öffnen", f);
            Hinweis("Diese Datei lässt sich nicht als Planer-Datenbank öffnen:\n\n" + f.Message, MessageBoxImage.Warning);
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
        catch (Exception f) { Hinweis(f.Message, MessageBoxImage.Warning); return; }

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
                                 "Einstellungen importieren", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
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
                             "Einstellungen importieren", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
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

    private string SqlVerbindungstext() => SqlServer.Verbindungstext(_server.Text, _datenbank.Text);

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
                Fehlerprotokoll.Schreiben("SQL Server verbinden", f);
                Hinweis("Die Verbindung hat nicht geklappt:\n\n" + f.Message +
                        "\n\nStimmen Server und Name? Ist die Datenbank leer, erst „Neu anlegen“ oder „Daten übertragen“.",
                        MessageBoxImage.Warning);
            }
            return false;
        }
    }

    private void SqlVerbinden()
    {
        if (string.IsNullOrWhiteSpace(_server.Text) || string.IsNullOrWhiteSpace(_datenbank.Text)) { Hinweis("Bitte Server und Datenbank eintragen."); return; }
        string verbindung = SqlVerbindungstext();
        bool ok;
        using (new Wartezeiger(this)) ok = SqlPruefen(verbindung);
        if (!ok) return;
        try
        {
            Einstellungen.AufSqlServerUmstellen(verbindung);
            DialogResult = true;
        }
        catch (Exception f) { Hinweis("Speichern in planer.einstellungen.json hat nicht geklappt:\n\n" + f.Message, MessageBoxImage.Warning); }
    }

    private void NeuAufSqlServer()
    {
        if (string.IsNullOrWhiteSpace(_nachname.Text)) { Hinweis("Bitte deinen Nachnamen eintragen."); _nachname.Focus(); return; }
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
            Hinweis($"Die Datenbank „{_datenbank.Text.Trim()}“ ist auf {_server.Text.Trim()} angelegt." + zusatz +
                    "\n\nJetzt in den Grunddaten Mitarbeiter, Fahrzeuge und Standorte eintragen. " +
                    "Kollegen bekommen Zugriff über die Rechte auf dem SQL Server (IT).");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Neue Datenbank SQL Server", f);
            Hinweis("Das hat nicht geklappt:\n\n" + f.Message, MessageBoxImage.Warning);
        }
    }

    /// <summary>Alle Daten einer .db-Datei in eine neue, leere SQL-Server-Datenbank übertragen.</summary>
    private void SqlUebertragen()
    {
        if (string.IsNullOrWhiteSpace(_server.Text) || string.IsNullOrWhiteSpace(_datenbank.Text)) { Hinweis("Bitte Server und Datenbank eintragen."); return; }
        string? vorschlag = null;
        try { var e = Einstellungen.Laden(); if (!e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase)) vorschlag = e.SqliteDateiImBetrieb(); }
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
                         "Daten übertragen", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
        try
        {
            List<(string Tabelle, int Zeilen)> ergebnis;
            using (new Wartezeiger(this)) ergebnis = SqlServer.Umziehen(dialog.FileName, verbindung);
            Einstellungen.AufSqlServerUmstellen(verbindung);
            int zeilen = ergebnis.Where(e => e.Zeilen > 0).Sum(e => e.Zeilen);
            var breiter = ergebnis.Where(e => e.Zeilen < 0).Select(e => e.Tabelle).ToList();
            Hinweis($"Übertragen: {zeilen:N0} Zeilen aus {ergebnis.Count(e => e.Zeilen >= 0)} Tabellen." +
                    (breiter.Count > 0 ? "\n\nDiese Spalten wurden breiter gemacht (in der Datei standen längere Texte):\n" + string.Join("\n", breiter) : "") +
                    "\n\nDer Planer arbeitet ab jetzt mit dem SQL Server.");
            DialogResult = true;
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Daten übertragen", f);
            Hinweis("Das Übertragen hat nicht geklappt:\n\n" + f.Message, MessageBoxImage.Warning);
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
            Fehlerprotokoll.Schreiben("Beispieldatenbank", f);
            Hinweis("Das hat nicht geklappt:\n\n" + f.Message, MessageBoxImage.Warning);
        }
    }
}
