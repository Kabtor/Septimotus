// =====================================================================
//  HilfeFenster.cs – die Hilfe (F1) als Handbuch mit Inhalt und Suche
//
//  Das Fenster zeigt eine Seite im eingebauten Browser (WebView2): links
//  der Inhaltsbaum, rechts das Kapitel, oben
//  Suche, Zurück/Vor und „Handbuch als PDF“. Die Seite baut
//  Erweiterungen/Hilfe.cs aus der Vorlage (HilfeVorlage.html), dem
//  Handbuch-Text eines Plugins und den Seiten „Bedienung im Programm“.
//
//  Ablauf:
//    1. Seite als Datei nach %LOCALAPPDATA%\Wochenplaner\Hilfe\Ansicht
//       schreiben (der Browser liest sie unter https://hilfe.planer/).
//    2. Browser starten und die Seite öffnen, mit #ort=spalte:Zeit
//       (F1 in der Spalte Zeit) springt sie gleich ans passende Kapitel.
//    3. Ist das Fenster schon offen, springt ein weiteres F1 nur um.
//
//  Klappt der Browser nicht (z. B. WebView2 fehlt), meldet das Fenster
//  sich über Fehlgeschlagen und schließt; dann zeigt das Hauptfenster
//  die einfache Tastenliste wie bis 1.774.
//
//  VBA-Vergleich: ein UserForm mit einem WebBrowser-Steuerelement, das
//  eine HTML-Hilfedatei an einer Sprungmarke öffnet.
// =====================================================================

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Media;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public sealed class HilfeFenster : Window
{
    private const string Host = "hilfe.planer";
    private readonly WebView2 _browser = new();
    private readonly string _datei;
    private string _ort;
    private bool _bereit;

    // 1.778: Hilfe-Ort je Fenster (F1 in einem anderen Fenster als dem Planer)
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Window, string> Orte = new();

    /// <summary>
    /// 1.778 (Anwender 29.12.2026: „im Störung erfassen öffnet F1 keine Hilfe“): Wohin F1 in diesem Fenster springt,
    /// z. B. "report". Das Handbuch ordnet den Ort einem Kapitel zu. Ohne Aufruf gilt „fenster:“ + Fenstertitel.
    /// </summary>
    public static void OrtSetzen(Window fenster, string ort) => Orte.AddOrUpdate(fenster, ort);

    /// <summary>Hilfe-Ort dieses Fensters (null = keiner gesetzt).</summary>
    public static string? OrtVon(Window fenster) => Orte.TryGetValue(fenster, out var o) ? o : null;

    /// <summary>Der Browser startet nicht: das Hauptfenster zeigt stattdessen die einfache Liste.</summary>
    public event Action<Exception>? Fehlgeschlagen;

    /// <summary>Ordner für die Seite und die Browser-Daten der Hilfe.</summary>
    public static string Ordner => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wochenplaner", "Hilfe");

    public HilfeFenster(Window besitzer, string seite, string ort, double faktor)
    {
        Title = "Hilfe";
        Owner = besitzer;
        ShowInTaskbar = true;   // Hilfe bleibt gern neben dem Plan offen, also auch über die Taskleiste erreichbar
        Width = Math.Min(1280, SystemParameters.WorkArea.Width * 0.85);
        Height = Math.Min(900, SystemParameters.WorkArea.Height * 0.88);
        MinWidth = 600; MinHeight = 400;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = Brushes.White;
        Icon = besitzer.Icon;
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);
        _ort = ort;

        // Die Seite als Datei: so gehen Sprungmarken (#…), Zurück/Vor und große Seiten (NavigateToString kann nur 2 MB)
        string ansicht = Path.Combine(Ordner, "Ansicht");
        Directory.CreateDirectory(ansicht);
        _datei = Path.Combine(ansicht, "hilfe.html");
        File.WriteAllText(_datei, seite, new System.Text.UTF8Encoding(false));

        _browser.DefaultBackgroundColor = System.Drawing.Color.White;
        _browser.ZoomFactor = faktor;
        Content = _browser;
        Loaded += async (_, _) => await Starten();
        // 1.796 (F5): Beim Schließen den eingebauten Browser gleich beenden. Sonst liefen seine Hilfsprozesse weiter,
        // bis Windows irgendwann aufräumt. VBA-Vergleich: Set ie = Nothing reicht nicht, man braucht ie.Quit.
        Closed += (_, _) =>
        {
            _zu = true;
            try { _browser.Dispose(); }
            catch (Exception f) { Fehlerprotokoll.Schreiben("Hilfe-Fenster schließen", f); }
        };
    }

    private bool _zu;

    private async Task Starten()
    {
        try
        {
            var umgebung = await CoreWebView2Environment.CreateAsync(null, Path.Combine(Ordner, "Browser"));
            await _browser.EnsureCoreWebView2Async(umgebung);
            var kern = _browser.CoreWebView2;
            kern.Settings.AreDevToolsEnabled = false;
            kern.Settings.IsStatusBarEnabled = false;
            kern.Settings.AreDefaultContextMenusEnabled = true;   // Kopieren per Rechtsklick
            kern.Settings.IsZoomControlEnabled = true;            // Strg + Mausrad
            kern.SetVirtualHostNameToFolderMapping(Host, Path.GetDirectoryName(_datei)!, CoreWebView2HostResourceAccessKind.DenyCors);
            kern.WebMessageReceived += NachrichtBekommen;
            // Nur die eigene Seite im Fenster; alles andere (Links ins Netz) im normalen Browser
            kern.NavigationStarting += (_, e) =>
            {
                if (e.Uri.StartsWith($"https://{Host}/", StringComparison.OrdinalIgnoreCase)) return;
                e.Cancel = true;
                Extern(e.Uri);
            };
            kern.NewWindowRequested += (_, e) => { e.Handled = true; Extern(e.Uri); };
            kern.Navigate(Adresse(_ort));
            _bereit = true;
        }
        catch (Exception) when (_zu) { /* zugemacht, bevor der Browser fertig war */ }
        catch (Exception fehler)
        {
            Fehlerprotokoll.Schreiben("Hilfe-Fenster starten", fehler);
            Fehlgeschlagen?.Invoke(fehler);
            Close();
        }
    }

    // Die Seite wird bei jedem Öffnen neu geschrieben. Der Zeitstempel „?v=…“ macht die Adresse jedes Mal neu,
    // damit der Browser nach einem Update nie die alte Seite aus seinem Zwischenspeicher zeigt
    // (wie in VBA ein frisches Workbooks.Open statt einer noch offenen alten Kopie).
    private static readonly long Stand = DateTime.Now.Ticks;
    private static string Adresse(string ort) => $"https://{Host}/hilfe.html?v={Stand}#ort={Uri.EscapeDataString(ort)}";

    /// <summary>F1 bei schon offener Hilfe: zur neuen Stelle springen und nach vorn holen.</summary>
    public void ZeigeOrt(string ort)
    {
        _ort = ort;
        if (WindowState == WindowState.Minimized) WindowState = WindowState.Normal;
        Activate();
        if (!_bereit) return;   // Starten öffnet die Seite gleich mit dem neuen Ort
        string js = "window.hilfeOrt && window.hilfeOrt(" + System.Text.Json.JsonSerializer.Serialize(ort) + ");";
        _ = _browser.CoreWebView2.ExecuteScriptAsync(js);
        _browser.Focus();
    }

    private void NachrichtBekommen(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        string was;
        try { was = e.TryGetWebMessageAsString(); } catch (ArgumentException) { return; }
        if (was == "schliessen") Close();
        else if (was == "bereit") _browser.Focus();
        else if (was == "pdf" && Erweiterungen.Hilfe.Handbuch is { } hb)
        {
            try { hb.Oeffnen(); }
            catch (Exception f) { Meldung.Fehler(this, "Das Handbuch ließ sich nicht öffnen. " + Fehlertext.Grund(f), f, "Hilfe"); }
        }
        else if (was.StartsWith("extern:", StringComparison.Ordinal)) Extern(was[7..]);
    }

    /// <summary>Links ins Netz und Mail-Adressen im normalen Browser bzw. Mailprogramm öffnen.</summary>
    private void Extern(string adresse)
    {
        if (!Uri.TryCreate(adresse, UriKind.Absolute, out var u) || (u.Scheme != "https" && u.Scheme != "http" && u.Scheme != "mailto")) return;
        try { Process.Start(new ProcessStartInfo(u.ToString()) { UseShellExecute = true }); }
        catch (Exception f) { Meldung.Fehler(this, "Der Link ließ sich nicht öffnen. " + Fehlertext.Grund(f), f, "Hilfe"); }
    }

    /// <summary>Farben des aktuellen Designs für die Leiste der Hilfe (als CSS-Variablen).</summary>
    public static string Farben()
    {
        static string Hex(string schluessel, string vorgabe) =>
            Application.Current.TryFindResource(schluessel) is SolidColorBrush b ? $"#{b.Color.R:X2}{b.Color.G:X2}{b.Color.B:X2}" : vorgabe;
        string leiste = Hex("LeisteHintergrund", "#2B3440"), schrift = Hex("LeisteSchrift", "#FFFFFF");
        // Akzent fürs Hervorheben im weißen Inhaltsbereich: zu helle Akzente (z. B. Neon) wären auf Weiß kaum lesbar
        // Der Akzent wird so wenig wie nötig dunkler gemacht, bis er auf den hellen Gründen des Inhalts
        // (Weiß, Hellblau von Kasten und Baum) mindestens 4,5 : 1 Kontrast hat (Schrift, Links).
        // Vorher wurde nur die Helligkeit geprüft, dadurch blieben z. B. mittlere Blautöne zu blass.
        string[] hell = { "#FFFFFF", "#F6F8FA", "#F7F9FC", "#EEF3FB", "#E3EBF7" };
        string akzent = Rahmenfarben.Mindestens(Hex("Akzent", "#2B5DFF"), 4.5, hell);
        // Fokusrahmen: Die Leiste behält die Design-Fokusfarbe. Inhalt und Inhaltsbaum bekommen eine eigene,
        // die auf Weiß mindestens 3 : 1 hat, damit man den Rahmen sieht (VBA-Vergleich: zwei Farbkonstanten statt einer).
        string fokus = Hex("FokusFarbe", "#FFBF47");
        string fokusInhalt = Rahmenfarben.Mindestens(fokus, 3.0, hell);
        return $"--leiste:{leiste}; --leiste-schrift:{schrift}; --leiste-rand:color-mix(in srgb, {schrift} 40%, transparent); " +
               $"--leiste-hover:color-mix(in srgb, {schrift} 14%, transparent); --akzent:{akzent}; --fokus:{fokus}; --fokus-inhalt:{fokusInhalt};";
    }
}
