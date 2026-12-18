// =====================================================================
//  KennwortFenster.cs – Kennwort für die SQL-Server-Anmeldung (1.287)
// =====================================================================
//  Arbeitet der Planer mit einem SQL Server über Benutzer und Kennwort
//  (z. B. Azure SQL), fragt er beim Start einmal nach dem Kennwort.
//  Es steht nie im Klartext in einer Datei. Mit dem Haken "merken" wird
//  es mit dem Windows-Konto verschlüsselt in der json abgelegt
//  (KennwortFenster.Merken), dann fragt der Planer nicht mehr.
//
//  VBA-Vergleich: ein kleines UserForm mit einem Textfeld, dessen
//  PasswordChar = "*" ist.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Data.SqlClient;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class KennwortFenster : Window
{
    private readonly PasswordBox _kennwort = new() { FontSize = 13, Padding = new Thickness(3), Width = 260, HorizontalAlignment = HorizontalAlignment.Left };
    private readonly CheckBox _merken;
    private readonly TextBlock _fehler;
    private readonly string _verbindung;

    private KennwortFenster(string verbindung, string? fehler)
    {
        _verbindung = verbindung;
        var (server, datenbank) = SqlServer.ServerUndDatenbank(verbindung);
        string benutzer = new SqlConnectionStringBuilder(verbindung).UserID;

        Title = "Wochenplaner – Anmeldung SQL Server";
        SizeToContent = SizeToContent.WidthAndHeight;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");

        var alles = new StackPanel { Margin = new Thickness(18), MaxWidth = 420 };
        alles.Children.Add(new TextBlock
        {
            Text = $"Kennwort für „{benutzer}“\nDatenbank „{datenbank}“ auf {server}",
            Foreground = schrift, FontSize = 13, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 10)
        });
        alles.Children.Add(_kennwort);
        _merken = new CheckBox
        {
            Content = "Auf diesem PC merken (verschlüsselt, nur mit deinem Windows-Konto lesbar)",
            Foreground = schrift, FontSize = 12, Margin = new Thickness(0, 8, 0, 0)
        };
        alles.Children.Add(_merken);
        _fehler = new TextBlock
        {
            Text = fehler ?? "", Foreground = Brushes.OrangeRed, FontSize = 12, TextWrapping = TextWrapping.Wrap,
            Margin = new Thickness(0, 8, 0, 0), Visibility = fehler == null ? Visibility.Collapsed : Visibility.Visible
        };
        alles.Children.Add(_fehler);

        var knoepfe = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        var ok = new Button { Content = "Anmelden", Style = knopfStil, IsDefault = true, Margin = new Thickness(0, 0, 8, 0) };
        Knoepfe.Haupt(ok);
        ok.Click += (_, _) => Anmelden();
        var abbrechen = new Button { Content = "Abbrechen", Style = knopfStil, IsCancel = true };
        Knoepfe.Normal(abbrechen);
        knoepfe.Children.Add(ok);
        knoepfe.Children.Add(abbrechen);
        alles.Children.Add(knoepfe);

        // 1.475: Wer noch kein Kennwort hat (oder der Server nicht antwortet), kann trotzdem ausprobieren
        var uebung = new Button { Content = "Beispieldatenbank ausprobieren", Style = knopfStil, HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 14, 0, 0) };
        Knoepfe.Normal(uebung);
        uebung.ToolTip = "Erfundene Daten, nur für diesen Start. Nichts davon landet im echten Plan, die Einstellungen bleiben, wie sie sind.";
        uebung.Click += (_, _) =>
        {
            if (Uebungsmodus.Starten() is string f) { Zeigen("Die Beispieldatenbank ließ sich nicht anlegen:\n" + f); return; }
            DialogResult = true;
        };
        alles.Children.Add(uebung);
        Content = alles;
        Loaded += (_, _) => _kennwort.Focus();
    }

    /// <summary>Kennwort ausprobieren. Klappt es, merken (falls gewünscht) und Fenster zu.</summary>
    private void Anmelden()
    {
        string k = _kennwort.Password;
        if (k.Length == 0) { Zeigen("Bitte das Kennwort eintragen."); return; }
        string? fehler;
        System.Windows.Input.Mouse.OverrideCursor = System.Windows.Input.Cursors.Wait;
        try { fehler = Probieren(_verbindung, k); }
        finally { System.Windows.Input.Mouse.OverrideCursor = null; }
        if (fehler != null) { Zeigen(fehler); _kennwort.SelectAll(); _kennwort.Focus(); return; }
        SqlServer.Kennwort = k;
        Merken(_merken.IsChecked == true ? k : null);
        DialogResult = true;
    }

    private void Zeigen(string text)
    {
        _fehler.Text = text;
        _fehler.Visibility = Visibility.Visible;
    }

    /// <summary>Verbindung mit diesem Kennwort öffnen. Rückgabe: Fehlertext oder null (= klappt).</summary>
    /// <summary>1.598: War der letzte Fehlschlag von Probieren nur "kein Netz"?</summary>
    private static bool _letzterWarNetz;

    /// <summary>
    /// 1.598 (Anwender 17.12.2026: direkt nach dem Windows-Neustart kam das Kennwort-Fenster, weil
    /// Netz/VPN noch nicht da waren): gemerktes Kennwort bei "kein Netz" bis zu 90 Sekunden still
    /// immer wieder probieren, mit Hinweis im Startbild. Rückgabe wie Probieren.
    /// VBA-Vergleich: Do ... Application.Wait Now + TimeValue("0:00:03") ... Loop Until ok Or Zeit um.
    /// </summary>
    private static string? ProbierenMitGeduld(string verbindung, string kennwort)
    {
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        while (true)
        {
            _letzterWarNetz = false;
            string? hinweis = Probieren(verbindung, kennwort);
            if (hinweis == null || !_letzterWarNetz || uhr.Elapsed > TimeSpan.FromSeconds(90)) return hinweis;
            Startbild.Zeigen();
            Startbild.Melden("Warte auf Netz bzw. VPN …");
            System.Threading.Thread.Sleep(3000);
        }
    }

    private static string? Probieren(string verbindung, string kennwort)
    {
        try
        {
            var b = new SqlConnectionStringBuilder(verbindung) { Password = kennwort };
            using var v = new SqlConnection(b.ConnectionString);
            v.Open();
            return null;
        }
        catch (SqlException f) when (f.Number == 18456)
        {
            return "Benutzer oder Kennwort stimmt nicht.";
        }
        catch (Exception f) when (Fehlerprotokoll.IstVerbindungsfehler(f))
        {
            // 1.592: Netz weg sah aus wie ein falsches Kennwort (Kollege 17.12.2026)
            _letzterWarNetz = true;
            Fehlerprotokoll.Schreiben("SQL-Anmeldung", f);
            return "Keine Verbindung zum Datenbank-Server (Netz, VPN oder Mobilfunk weg?).\n" +
                   "Das Kennwort wurde gar nicht geprüft. Bitte Netz prüfen und noch einmal „OK“ drücken.";
        }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("SQL-Anmeldung", f);
            return "Die Verbindung hat nicht geklappt:\n" + Fehlerprotokoll.VerstaendlichKurz(f);
        }
    }

    /// <summary>
    /// Kennwort verschlüsselt in der json merken (null = vergessen). Verschlüsselt mit dem
    /// Windows-Konto (DPAPI): Nur derselbe Windows-Benutzer auf demselben PC kann es lesen.
    /// VBA-Vergleich: wie ein Wert in der Registry, den nur du selbst lesen kannst.
    /// </summary>
    public static void Merken(string? kennwort)
    {
        try
        {
            string wert = kennwort is { Length: > 0 }
                ? Convert.ToBase64String(System.Security.Cryptography.ProtectedData.Protect(
                    System.Text.Encoding.UTF8.GetBytes(kennwort), null, System.Security.Cryptography.DataProtectionScope.CurrentUser))
                : "";
            Einstellungen.SqlKennwortSpeichern(wert);
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("SQL-Kennwort merken", f); }
    }

    /// <summary>Gemerktes Kennwort entschlüsseln (null = keins oder nicht lesbar, z. B. anderer PC).</summary>
    private static string? Gemerktes(Einstellungen e)
    {
        if (string.IsNullOrWhiteSpace(e.SqlServerKennwort)) return null;
        try
        {
            return System.Text.Encoding.UTF8.GetString(System.Security.Cryptography.ProtectedData.Unprotect(
                Convert.FromBase64String(e.SqlServerKennwort), null, System.Security.Cryptography.DataProtectionScope.CurrentUser));
        }
        catch (Exception f) { Fehlerprotokoll.Schreiben("SQL-Kennwort lesen", f); return null; }
    }

    /// <summary>
    /// Beim Start: Braucht die eingestellte Datenbank ein Kennwort? Erst das gemerkte probieren,
    /// sonst fragen. Rückgabe false = abgebrochen (Programm beenden).
    /// </summary>
    public static bool BeiBedarfFragen(Einstellungen e)
    {
        if (!e.Datenbanktyp.Equals("SqlServer", StringComparison.OrdinalIgnoreCase)) return true;
        if (!SqlServer.BrauchtKennwort(e.SqlServerVerbindung)) return true;

        string? hinweis = null;
        // 06.12.2026: Kennwort des Kollegen-Zugangs aus planer.datenbank.json (nur wenn die Vorgabe zu dieser Anmeldung passt)
        if (e.VorgabeKennwort() is { Length: > 0 } vorgabe)
        {
            hinweis = ProbierenMitGeduld(e.SqlServerVerbindung, vorgabe);
            if (hinweis == null) { SqlServer.Kennwort = vorgabe; return true; }
            if (_letzterWarNetz && OfflineKopie.Vorhanden && OfflineKopie.Stand() is not null)
            {
                SqlServer.Kennwort = vorgabe;   // 1.598: kein Netz, siehe unten
                OfflineKopie.Modus = true;
                return true;
            }
            hinweis = "Das Kennwort aus der Vorgabe hat nicht geklappt. " + hinweis;
        }
        if (Gemerktes(e) is { Length: > 0 } gemerkt)
        {
            hinweis = ProbierenMitGeduld(e.SqlServerVerbindung, gemerkt);
            if (hinweis == null) { SqlServer.Kennwort = gemerkt; return true; }
            // 1.598: nach 90 s immer noch kein Netz: nicht nach dem Kennwort fragen (es ist ja nicht falsch),
            // sondern die Offline-Kopie nur lesen, wenn es eine gibt (roter Hinweis im Planer)
            if (_letzterWarNetz && OfflineKopie.Vorhanden && OfflineKopie.Stand() is not null)
            {
                SqlServer.Kennwort = gemerkt;
                OfflineKopie.Modus = true;
                return true;
            }
            hinweis = "Das gemerkte Kennwort hat nicht geklappt. " + hinweis;
        }
        Startbild.Schliessen();   // 1.598: falls beim Warten gezeigt, sonst läge es über dem Fenster
        return new KennwortFenster(e.SqlServerVerbindung, hinweis).ShowDialog() == true;
    }
}
