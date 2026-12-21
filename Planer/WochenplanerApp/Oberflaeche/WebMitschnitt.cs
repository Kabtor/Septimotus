// =====================================================================
//  WebMitschnitt.cs – NUR FÜR ADMINISTRATOREN (Strg + X, 1.614):
//  eine Webseite im eingebauten Browser öffnen und mitschreiben, was sie
//  mit ihrem Server austauscht.
// =====================================================================
//  Wozu? Um später ein Plugin zu bauen, das eine Webanwendung bedient
//  (Beispiel: Stunden aus dem Planer in eine Zeiterfassung eintragen).
//  Man macht im Fenster EINMAL von Hand vor, was das Plugin später tun
//  soll. Der Mitschnitt zeigt danach, welche Adressen die Seite aufruft
//  und welche Felder sie schickt und zurückbekommt.
//
//  Was in die Datei kommt:
//    * jede Anfrage der Seite (Adresse, Art GET/POST, Status) ohne
//      Bilder, Schriften, Skripte und Stilvorlagen,
//    * bei Daten-Anfragen (OData/JSON/XML) auch der Inhalt, gekürzt,
//    * die Beschreibung einer Schnittstelle ($metadata) vollständig,
//    * auf Knopfdruck: die Eingabefelder und Knöpfe der Maske und eine
//      eigene Markierung ("jetzt klicke ich Speichern").
//
//  Was NIE in die Datei kommt: Kennwörter, Cookies, Anmelde-Schlüssel
//  (Authorization, CSRF-Token, SAML), Inhalte von Anmeldeseiten. Von den
//  Kopfzeilen stehen nur die Namen drin. Die Datei enthält aber die
//  eigenen Daten, die die Seite zeigt (z. B. eigene Buchungen): vor dem
//  Weitergeben selbst durchlesen.
//
//  Der Mitschnitt liest nur. Er klickt nichts und schickt nichts selbst.
//
//  Datei: %LOCALAPPDATA%\Wochenplaner\Mitschnitt\mitschnitt_JJJJMMTT_HHMMSS.txt
//  Die zuletzt benutzte Adresse steht in ...\Mitschnitt\adresse.txt
//  (bewusst nicht im Programmcode, der Kern ist öffentlich).
//
//  VBA-Vergleich: wie der Makrorekorder, nur für eine Webseite. Man macht
//  es einmal vor, und hinterher steht in der Datei, was passiert ist.
// =====================================================================
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public sealed class WebMitschnitt : Window
{
    /// <summary>Ordner für Mitschnitte, Adresse und Browser-Anmeldung (getrennt von den Plugins).</summary>
    public static string Ordner => Path.Combine(Fehlerprotokoll.Ordner, "Mitschnitt");
    private static string AdressDatei => Path.Combine(Ordner, "adresse.txt");

    // Höchstlängen, damit die Datei lesbar bleibt (Zeichen)
    private const int MaxInhalt = 60_000;
    private const int MaxMetadata = 3_000_000;

    private readonly WebView2 _browser = new();
    private readonly TextBox _adresse = new() { FontSize = 13, Padding = new Thickness(4, 2, 4, 2), VerticalContentAlignment = VerticalAlignment.Center };
    private readonly TextBlock _status = new() { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 0) };
    private readonly string _datei;
    private readonly object _sperre = new();
    private int _anzahl;
    private bool _bereit;

    public WebMitschnitt()
    {
        Title = "Web-Mitschnitt (nur lesen, nur für Administratoren)";
        Width = 1300; Height = 900;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = Application.Current.TryFindResource("LeisteSchriftLeise") as Brush ?? schrift;
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        _status.Foreground = schrift;

        Directory.CreateDirectory(Ordner);
        _datei = Path.Combine(Ordner, $"mitschnitt_{DateTime.Now:yyyyMMdd_HHmmss}.txt");
        try { _adresse.Text = File.Exists(AdressDatei) ? File.ReadAllText(AdressDatei).Trim() : ""; }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Mitschnitt-Adresse lesen", stillerFehler); }

        // ---- Kopfbereich: Adresse und Knöpfe ----
        Button Knopf(string text, string tipp, RoutedEventHandler klick)
        {
            var k = new Button { Content = text, Style = knopfStil, ToolTip = tipp, Margin = new Thickness(6, 0, 0, 0) };
            Knoepfe.Klein(k);
            k.Click += klick;
            return k;
        }
        var zeile = new DockPanel();
        var oeffnen = Knopf("Öffnen", "Adresse im Browser unten öffnen und mitschreiben", (_, _) => Oeffnen());
        oeffnen.IsDefault = true;
        var rechts = new StackPanel { Orientation = Orientation.Horizontal };
        rechts.Children.Add(oeffnen);
        rechts.Children.Add(Knopf("Markierung …", "Eigene Notiz in den Mitschnitt schreiben, z. B. „jetzt klicke ich Speichern“",
                                  (_, _) => Markieren()));
        rechts.Children.Add(Knopf("Maske aufschreiben", "Eingabefelder, Beschriftungen und Knöpfe der Seite in den Mitschnitt schreiben",
                                  async (_, _) => await MaskeAufschreiben()));
        rechts.Children.Add(Knopf("Mitschnitt öffnen", "Die Datei im Editor öffnen (vor dem Weitergeben durchlesen)",
                                  (_, _) => WindowsOeffnen(_datei)));
        rechts.Children.Add(Knopf("Ordner", "Ordner mit allen Mitschnitten öffnen", (_, _) => WindowsOeffnen(Ordner)));
        DockPanel.SetDock(rechts, Dock.Right);
        zeile.Children.Add(rechts);
        zeile.Children.Add(new TextBlock { Text = "Adresse:", Foreground = schrift, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 6, 0) });
        zeile.Children.Add(_adresse);

        var kopf = new StackPanel { Margin = new Thickness(10, 10, 10, 6) };
        kopf.Children.Add(zeile);
        kopf.Children.Add(new TextBlock
        {
            Text = "Anmelden, dann einmal von Hand das machen, was später automatisch gehen soll. " +
                   "Kennwörter, Cookies und Anmeldeschlüssel werden nicht mitgeschrieben. " +
                   "Die Datei enthält aber deine eigenen Daten aus der Seite: vor dem Weitergeben durchlesen.",
            Foreground = leise, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 0)
        });
        kopf.Children.Add(_status);

        var ganz = new DockPanel();
        DockPanel.SetDock(kopf, Dock.Top);
        ganz.Children.Add(kopf);
        ganz.Children.Add(_browser);
        Content = ganz;

        Schreiben($"Web-Mitschnitt, Planer {Programmversion.Text}, begonnen {DateTime.Now:dd.MM.yyyy HH:mm:ss}");
        _status.Text = "Mitschnitt: " + _datei;
        Loaded += async (_, _) => await Vorbereiten();
        Closed += (_, _) => Schreiben($"=== Ende {DateTime.Now:dd.MM.yyyy HH:mm:ss}, {_anzahl} Einträge ===");
    }

    /// <summary>Browser starten und die Mithörer anmelden. Die Seite selbst öffnet erst der Knopf "Öffnen".</summary>
    private async Task Vorbereiten()
    {
        try
        {
            // Eigener Browser-Ordner, Windows-Anmeldung erlaubt (wie in Edge, falls die Seite das kann)
            var umgebung = await CoreWebView2Environment.CreateAsync(null, Path.Combine(Ordner, "Browser"),
                new CoreWebView2EnvironmentOptions { AllowSingleSignOnUsingOSPrimaryAccount = true });
            await _browser.EnsureCoreWebView2Async(umgebung);
            var kern = _browser.CoreWebView2;
            // Inhalte von POST/PUT/MERGE kommen über ein kleines Skript in der Seite (der Browser selbst gibt
            // den Inhalt einer Anfrage nicht heraus). Es meldet nur, es verändert nichts.
            await kern.AddScriptToExecuteOnDocumentCreatedAsync(SeitenSkript);
            kern.WebMessageReceived += NachrichtBekommen;
            kern.WebResourceResponseReceived += AntwortBekommen;
            kern.NavigationStarting += (_, e) => Schreiben($"\n>>> Seite: {AdresseOhneGeheimes(e.Uri)}");
            // Unterfenster (window.open) im selben Browser öffnen, damit sie mitgeschrieben werden
            kern.NewWindowRequested += (_, e) => { e.Handled = true; kern.Navigate(e.Uri); };
            _bereit = true;
            if (_adresse.Text.Length > 0) Oeffnen();
            else _status.Text = "Adresse oben eintragen und „Öffnen“ klicken. Mitschnitt: " + _datei;
        }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Web-Mitschnitt starten", fehler);
            _status.Text = "Der eingebaute Browser startet nicht: " + Fehlerprotokoll.VerstaendlichKurz(fehler);
        }
    }

    private void Oeffnen()
    {
        if (!_bereit) return;
        string text = _adresse.Text.Trim();
        if (!text.Contains("://")) text = "https://" + text;
        if (!Uri.TryCreate(text, UriKind.Absolute, out var ziel) || (ziel.Scheme != "https" && ziel.Scheme != "http"))
        {
            _status.Text = "Das ist keine gültige Adresse.";
            return;
        }
        try { File.WriteAllText(AdressDatei, ziel.ToString()); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Mitschnitt-Adresse merken", stillerFehler); }
        Schreiben($"\n=== Öffne {AdresseOhneGeheimes(ziel.ToString())} ({DateTime.Now:HH:mm:ss}) ===");
        _browser.CoreWebView2.Navigate(ziel.ToString());
        _status.Text = "Schreibt mit: " + _datei;
    }

    // ------------------------------------------------------------------
    //  Antworten (alle Anfragen der Seite, auch aus eingebetteten Rahmen)
    // ------------------------------------------------------------------
    private async void AntwortBekommen(object? sender, CoreWebView2WebResourceResponseReceivedEventArgs e)
    {
        try
        {
            string url = e.Request.Uri;
            if (IstNebensache(url)) return;
            string art = e.Request.Method;
            int status = e.Response.StatusCode;
            string typ = Kopf(e.Response.Headers, "Content-Type");
            var sb = new StringBuilder();
            sb.AppendLine($"\n--- {DateTime.Now:HH:mm:ss}  {art} {status}  {AdresseOhneGeheimes(url)}");
            sb.AppendLine("    Anfrage-Kopfzeilen (nur Namen): " + string.Join(", ", e.Request.Headers.Select(k => k.Key).Distinct()));
            string sapKopf = string.Join(", ", e.Request.Headers.Where(k => IstHarmloserSapKopf(k.Key)).Select(k => $"{k.Key}={k.Value}"));
            if (sapKopf.Length > 0) sb.AppendLine("    Anfrage-Kopfzeilen (Werte): " + sapKopf);
            sb.AppendLine($"    Antwort: {typ}   Kopfzeilen (nur Namen): " + string.Join(", ", e.Response.Headers.Select(k => k.Key).Distinct()));

            // Inhalt nur bei Daten (OData, JSON, XML, Multipart von $batch) und nie bei Anmeldeseiten
            bool daten = typ.Contains("json", StringComparison.OrdinalIgnoreCase) || typ.Contains("xml", StringComparison.OrdinalIgnoreCase)
                         || typ.Contains("multipart", StringComparison.OrdinalIgnoreCase)
                         || url.Contains("/odata", StringComparison.OrdinalIgnoreCase) || url.Contains("/sap/opu/", StringComparison.OrdinalIgnoreCase);
            if (daten && !IstAnmeldung(url) && status != 204 && art != "OPTIONS")
            {
                string inhalt = "";
                try
                {
                    using var strom = await e.Response.GetContentAsync();
                    if (strom != null)
                    {
                        using var leser = new StreamReader(strom);
                        inhalt = await leser.ReadToEndAsync();
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { inhalt = "(Inhalt nicht lesbar)"; }
                int max = url.Contains("$metadata", StringComparison.OrdinalIgnoreCase) ? MaxMetadata : MaxInhalt;
                sb.AppendLine("    Antwort-Inhalt:");
                sb.AppendLine(Einruecken(Kuerzen(OhneGeheimes(inhalt), max)));
            }
            Schreiben(sb.ToString());
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Web-Mitschnitt Antwort", fehler); }
    }

    // ------------------------------------------------------------------
    //  Meldungen aus der Seite (Inhalte von Anfragen, Maske)
    // ------------------------------------------------------------------
    private void NachrichtBekommen(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        try
        {
            using var dok = JsonDocument.Parse(e.TryGetWebMessageAsString());
            var w = dok.RootElement;
            if (w.GetProperty("typ").GetString() != "anfrage") return;
            string url = w.GetProperty("url").GetString() ?? "";
            string art = w.GetProperty("methode").GetString() ?? "";
            string inhalt = w.GetProperty("inhalt").GetString() ?? "";
            if (inhalt.Length == 0) return;
            var sb = new StringBuilder();
            sb.AppendLine($"\n+++ {DateTime.Now:HH:mm:ss}  Seite schickt {art}  {AdresseOhneGeheimes(url)}");
            sb.AppendLine("    Anfrage-Inhalt:");
            sb.AppendLine(IstAnmeldung(url) || SiehtNachAnmeldungAus(inhalt)
                ? "    (ausgelassen: Anmeldung)"
                : Einruecken(Kuerzen(OhneGeheimes(inhalt), MaxInhalt)));
            Schreiben(sb.ToString());
        }
        catch (Exception fehler) { Fehlerprotokoll.Schreiben("Web-Mitschnitt Nachricht", fehler); }
    }

    /// <summary>Knopf "Markierung …": eigene Notiz in die Datei (z. B. was man gerade klickt).</summary>
    private void Markieren()
    {
        string? text = Eingabe.Frage(this, "Was machst du als Nächstes? (z. B. „jetzt Speichern“)", "Markierung");
        if (string.IsNullOrWhiteSpace(text)) return;
        Schreiben($"\n##### MARKIERUNG {DateTime.Now:HH:mm:ss}: {text.Trim()} #####");
        _status.Text = "Markierung geschrieben: " + text.Trim();
    }

    /// <summary>
    /// Knopf "Maske aufschreiben": alle sichtbaren Eingabefelder (mit Beschriftung, Id, Typ, Wert) und Knöpfe
    /// der Seite, auch in eingebetteten Rahmen derselben Adresse. Kennwortfelder ohne Wert.
    /// </summary>
    private async Task MaskeAufschreiben()
    {
        if (!_bereit) return;
        try
        {
            string json = await _browser.CoreWebView2.ExecuteScriptAsync(MaskenSkript);
            // ExecuteScriptAsync liefert den Text als JSON-Zeichenkette, also einmal auspacken
            string text = JsonSerializer.Deserialize<string>(json) ?? "";
            Schreiben($"\n##### MASKE {DateTime.Now:HH:mm:ss}  {AdresseOhneGeheimes(_browser.CoreWebView2.Source)} #####\n" + text);
            _status.Text = "Maske aufgeschrieben (" + text.Split('\n').Length + " Zeilen).";
        }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Web-Mitschnitt Maske", fehler);
            _status.Text = "Maske ließ sich nicht lesen: " + Fehlerprotokoll.VerstaendlichKurz(fehler);
        }
    }

    // ------------------------------------------------------------------
    //  Hilfen
    // ------------------------------------------------------------------
    /// <summary>In die Datei anhängen (sofort, damit bei einem Absturz nichts fehlt).</summary>
    private void Schreiben(string text)
    {
        lock (_sperre)
        {
            try { File.AppendAllText(_datei, text + Environment.NewLine, Encoding.UTF8); _anzahl++; }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben("Web-Mitschnitt schreiben", stillerFehler); }
        }
    }

    /// <summary>Bilder, Schriften, Skripte, Stilvorlagen und Sprachdateien interessieren nicht.</summary>
    private static bool IstNebensache(string url)
    {
        string pfad = url.Split('?')[0].ToLowerInvariant();
        string[] enden = { ".js", ".css", ".png", ".jpg", ".jpeg", ".gif", ".svg", ".ico", ".woff", ".woff2", ".ttf", ".eot",
                           ".properties", ".map", ".html", ".htm" };
        if (enden.Any(pfad.EndsWith)) return true;
        return pfad.Contains("/resources/") && !pfad.Contains("/sap/opu/") || pfad.StartsWith("data:") || pfad.StartsWith("blob:");
    }

    /// <summary>Anmelde-Adressen (SAML, OAuth, Login) bekommen nie einen Inhalt in die Datei.</summary>
    private static bool IstAnmeldung(string url) =>
        Regex.IsMatch(url, @"login|logon|saml|oauth|/adfs/|authorize|/token|sso|kerberos|negotiate|password|kennwort",
                      RegexOptions.IgnoreCase);

    private static bool SiehtNachAnmeldungAus(string inhalt) =>
        Regex.IsMatch(inhalt, @"pass(word)?|kennwort|SAMLResponse|SAMLRequest|j_username|sap-user|client_secret|refresh_token",
                      RegexOptions.IgnoreCase);

    /// <summary>
    /// Werte in der Adresse, die nach Schlüssel aussehen (token, code, ticket, saml, sig …), durch *** ersetzen.
    /// VBA-Vergleich: wie Replace mit einem Muster (RegExp-Objekt).
    /// </summary>
    private static string AdresseOhneGeheimes(string? url) =>
        Regex.Replace(url ?? "", @"([?&;](?:[^=&]*(?:token|code|ticket|saml|sig|pass|secret|session|sso|auth|state|nonce)[^=&]*)=)[^&#]*",
                      "$1***", RegexOptions.IgnoreCase);

    /// <summary>In Inhalten JSON-Felder und Kopfzeilen mit Schlüsseln leeren (z. B. "__csrf": "…", MYSAPSSO2=…).</summary>
    private static string OhneGeheimes(string text)
    {
        text = Regex.Replace(text, @"(""[^""]*(?:token|password|kennwort|secret|cookie|authorization|sso2?)[^""]*""\s*:\s*)""[^""]*""",
                             "$1\"***\"", RegexOptions.IgnoreCase);
        text = Regex.Replace(text, @"^((?:x-csrf-token|cookie|set-cookie|authorization|mysapsso2)\s*:\s*).*$", "$1***",
                             RegexOptions.IgnoreCase | RegexOptions.Multiline);
        return Regex.Replace(text, @"(MYSAPSSO2|SAP_SESSIONID[^=]*|sap-contextid)=[^;&\s""]*", "$1=***", RegexOptions.IgnoreCase);
    }

    /// <summary>SAP-Kopfzeilen ohne Geheimnisse, deren Wert beim Nachbauen hilft (z. B. DataServiceVersion, sap-client).</summary>
    private static bool IstHarmloserSapKopf(string name) =>
        name.Equals("DataServiceVersion", StringComparison.OrdinalIgnoreCase) || name.Equals("MaxDataServiceVersion", StringComparison.OrdinalIgnoreCase)
        || name.Equals("sap-client", StringComparison.OrdinalIgnoreCase) || name.Equals("sap-language", StringComparison.OrdinalIgnoreCase)
        || name.Equals("Content-Type", StringComparison.OrdinalIgnoreCase) || name.Equals("Accept", StringComparison.OrdinalIgnoreCase)
        || name.Equals("X-HTTP-Method", StringComparison.OrdinalIgnoreCase) || name.Equals("sap-cancel-on-close", StringComparison.OrdinalIgnoreCase)
        || name.Equals("sap-contextid-accept", StringComparison.OrdinalIgnoreCase);

    private static string Kopf(CoreWebView2HttpResponseHeaders kopf, string name)
    {
        try { return kopf.Contains(name) ? kopf.GetHeader(name) : ""; }
        catch (Exception) { return ""; }
    }

    private static string Kuerzen(string text, int max) =>
        text.Length <= max ? text : text[..max] + $"\n… (gekürzt, insgesamt {text.Length} Zeichen)";

    private static string Einruecken(string text) => "    " + text.Replace("\n", "\n    ");

    private void WindowsOeffnen(string pfad)
    {
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(pfad) { UseShellExecute = true }); }
        catch (Exception fehler) { _status.Text = Fehlerprotokoll.VerstaendlichKurz(fehler); }
    }

    // ------------------------------------------------------------------
    //  Skripte, die IN der Seite laufen (JavaScript)
    // ------------------------------------------------------------------
    /// <summary>
    /// Meldet den Inhalt jeder Anfrage mit Inhalt (POST, PUT, MERGE, PATCH, $batch) ans Programm.
    /// Hängt sich nur dazwischen und reicht alles unverändert weiter.
    /// </summary>
    private const string SeitenSkript = """
        (function () {
          if (window.__mitschnitt) return; window.__mitschnitt = true;
          function melden(m, u, b) {
            try {
              if (typeof b !== 'string' || b.length === 0) return;
              window.chrome.webview.postMessage(JSON.stringify({ typ: 'anfrage', methode: String(m || ''), url: String(u || ''), inhalt: b.slice(0, 200000) }));
            } catch (e) {}
          }
          var o = XMLHttpRequest.prototype.open, s = XMLHttpRequest.prototype.send;
          XMLHttpRequest.prototype.open = function (m, u) { this.__mm = m; this.__mu = u; return o.apply(this, arguments); };
          XMLHttpRequest.prototype.send = function (b) { melden(this.__mm, this.__mu, b); return s.apply(this, arguments); };
          var f = window.fetch;
          if (f) window.fetch = function (eingabe, init) {
            try {
              var u = typeof eingabe === 'string' ? eingabe : (eingabe && eingabe.url) || '';
              melden((init && init.method) || 'GET', u, init && init.body);
            } catch (e) {}
            return f.apply(this, arguments);
          };
        })();
        """;

    /// <summary>Liest Felder und Knöpfe (auch in Rahmen derselben Adresse) und gibt sie als Text zurück.</summary>
    private const string MaskenSkript = """
        (function () {
          var zeilen = [];
          function sichtbar(el) { var r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; }
          function beschriftung(doc, el) {
            var t = el.getAttribute('aria-label') || '';
            var lb = el.getAttribute('aria-labelledby');
            if (!t && lb) t = lb.split(' ').map(function (i) { var x = doc.getElementById(i); return x ? x.innerText : ''; }).join(' ');
            if (!t && el.id) { var l = doc.querySelector('label[for="' + el.id + '"]'); if (l) t = l.innerText; }
            return (t || el.getAttribute('placeholder') || el.getAttribute('title') || '').replace(/\s+/g, ' ').trim();
          }
          function lesen(doc, rahmen) {
            var felder = doc.querySelectorAll('input, select, textarea, [contenteditable="true"], [role="combobox"], [role="textbox"]');
            felder.forEach(function (el) {
              if (!sichtbar(el) || el.type === 'hidden') return;
              var wert = el.type === 'password' ? '(Kennwortfeld, kein Wert)' : (el.value !== undefined ? el.value : el.innerText);
              zeilen.push(rahmen + 'FELD  "' + beschriftung(doc, el) + '"  tag=' + el.tagName.toLowerCase() + ' type=' + (el.type || '') +
                          ' id=' + (el.id || '') + ' name=' + (el.name || '') + '  wert="' + String(wert || '').slice(0, 200) + '"');
            });
            doc.querySelectorAll('button, [role="button"], a[href], [role="tab"], [role="menuitem"]').forEach(function (el) {
              if (!sichtbar(el)) return;
              var t = (el.innerText || beschriftung(doc, el) || '').replace(/\s+/g, ' ').trim();
              if (t) zeilen.push(rahmen + 'KNOPF "' + t.slice(0, 80) + '"  id=' + (el.id || ''));
            });
            doc.querySelectorAll('iframe, frame').forEach(function (fr, i) {
              try { if (fr.contentDocument) lesen(fr.contentDocument, rahmen + '[Rahmen ' + (i + 1) + ' ' + (fr.id || fr.name || '') + '] '); }
              catch (e) { zeilen.push(rahmen + '[Rahmen ' + (i + 1) + ': fremde Adresse, nicht lesbar ' + (fr.src || '') + ']'); }
            });
          }
          lesen(document, '');
          return zeilen.join('\n');
        })()
        """;
}
