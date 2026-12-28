// =====================================================================
//  Taskleiste.cs – unser Symbol in der Windows-Taskleiste festschreiben
// =====================================================================
//  Problem (Anwender, 06.12.2026): In der Taskleiste stand manchmal kein
//  Planer-Symbol, sondern ein leeres Fenster-Symbol. Der Planer läuft über
//  "dotnet", und Windows sucht das Symbol der Taskleisten-Gruppe nicht im
//  Fenster, sondern beim Programm (dotnet.exe) oder bei einer Verknüpfung
//  mit derselben Kennung. Beides passt bei uns nicht.
//
//  Lösung: An jedes Fenster hängen wir vier Angaben, die Windows für die
//  Gruppe liest: Kennung, Symbol-Datei, Anzeigename und Startbefehl
//  (für "an Taskleiste anheften"). Die Symbol-Datei schreiben wir einmal
//  nach %LOCALAPPDATA%\Wochenplaner\septimotus.ico, weil Windows einen
//  echten Dateipfad braucht.
//
//  VBA-Vergleich: wie Declare-Aufrufe in die Windows-API, nur dass hier
//  ein "Eigenschaften-Speicher" des Fensters beschrieben wird.
// =====================================================================

using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace Wochenplaner.Oberflaeche;

public static class Taskleiste
{
    /// <summary>Kennung, Symbol, Name und Startbefehl an dieses Fenster hängen. Fehler nur ins Protokoll.</summary>
    public static void Festlegen(Window fenster, string kennung)
    {
        try
        {
            IntPtr hwnd = new WindowInteropHelper(fenster).Handle;
            if (hwnd == IntPtr.Zero) return;
            string? symbol = SymbolDatei();
            var iid = typeof(IPropertyStore).GUID;
            if (SHGetPropertyStoreForWindow(hwnd, ref iid, out var speicher) != 0 || speicher == null) return;
            try
            {
                // Startbefehl und Anzeigename gehören laut Microsoft immer zusammen, die Kennung zuletzt
                Setzen(speicher, 2, Startbefehl());
                Setzen(speicher, 4, _mitMarke ? "Wochenplaner" : "Septimotus");
                if (symbol != null) Setzen(speicher, 3, symbol + ",0");
                // 1.769: mit Plugin-Logo eine eigene Kennung. Windows merkt sich das Symbol je Kennung sehr hartnäckig
                // (Symbol-Zwischenspeicher); unter der alten Kennung blieb deshalb das Programmsymbol stehen.
                Setzen(speicher, 5, _mitMarke ? MarkenKennung : kennung);
                speicher.Commit();
            }
            finally { Marshal.ReleaseComObject(speicher); }
        }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Symbol", f); }
    }

    private static string? _symbolDatei;
    private static string? _markenDatei;
    private static bool _mitMarke;

    /// <summary>
    /// 1.770 (Anwender 28.12.2026: „lieber wieder das alte Wochenplaner-Symbol“): Ein Plugin-Logo macht nur dann ein eigenes
    /// Fenster- und Taskleistensymbol, wenn das Plugin das will (true). Sonst bleibt das Programmsymbol; die eigene
    /// Taskleisten-Kennung (MarkenKennung) gilt trotzdem, damit kein zwischengespeichertes fremdes Symbol mehr kommt.
    /// </summary>
    public static bool SymbolAusLogo { get; set; }

    /// <summary>1.769: Taskleisten-Kennung, wenn ein Plugin ein Logo mitbringt (eigene Gruppe mit eigenem Symbol).</summary>
    public const string MarkenKennung = "Wochenplaner.Marke";

    /// <summary>
    /// 1.768: Fenstersymbol aus dem Logo eines Plugins (null = keins, dann das Programmsymbol).
    /// Eingefroren, damit es auch das Startbild (eigener Faden) benutzen kann.
    /// </summary>
    public static ImageSource? MarkenSymbol { get; private set; }

    /// <summary>
    /// 1.768 (Anwender 28.12.2026: „in der Taskleiste taucht öfter mal das Septimotus-Symbol auf“): Bringt ein Plugin ein
    /// Logo mit (Firmen-Branding, DesignPakete.LogoVonPlugin), bekommen Taskleiste und Fenster ein Symbol aus diesem
    /// Logo: weißes Logo auf blauem, abgerundetem Quadrat. Ohne Plugin-Logo bleibt alles wie bisher.
    /// Wird beim Start mit dem gemerkten Logo gerufen (vor dem ersten Fenster) und noch einmal, wenn die Plugins geladen
    /// sind; dann bekommen auch die schon offenen Fenster das neue Symbol.
    /// VBA-Vergleich: wie ein Add-In, das beim Laden Application.Caption und das Symbol der Arbeitsmappe umstellt.
    /// </summary>
    public static void MarkeSetzen(string? logo)
    {
        try
        {
            string datei = Path.Combine(Wochenplaner.Daten.Fehlerprotokoll.Ordner, "marke.ico");
            _mitMarke = !string.IsNullOrWhiteSpace(logo);
            if (!_mitMarke || !SymbolAusLogo) { _markenDatei = null; MarkenSymbol = null; }
            else
            {
                var form = Geometry.Parse(logo);
                form.Freeze();
                byte[] png = MarkeZeichnen(form, 256);
                byte[] ico = AlsIco(png, 256);
                if (!File.Exists(datei) || !File.ReadAllBytes(datei).AsSpan().SequenceEqual(ico))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(datei)!);
                    File.WriteAllBytes(datei, ico);
                }
                var bild = new BitmapImage();
                bild.BeginInit();
                bild.CacheOption = BitmapCacheOption.OnLoad;
                bild.StreamSource = new MemoryStream(png);
                bild.EndInit();
                bild.Freeze();
                _markenDatei = datei;
                MarkenSymbol = bild;
            }
            // schon offene Fenster (dieses Fadens) gleich umstellen
            if (Application.Current is { } app && app.Dispatcher.CheckAccess())
                foreach (Window w in app.Windows)
                {
                    if (MarkenSymbol != null) w.Icon = MarkenSymbol;
                    Festlegen(w, App.TaskleistenKennung);
                }
        }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Symbol aus dem Logo", f); }
    }

    /// <summary>Logo weiß, mittig, auf einem blauen Quadrat mit runden Ecken; als PNG.</summary>
    private static byte[] MarkeZeichnen(Geometry form, int groesse)
    {
        var sicht = new DrawingVisual();
        using (var dc = sicht.RenderOpen())
        {
            var blau = new SolidColorBrush(Color.FromRgb(0x2B, 0x5D, 0xFF));
            blau.Freeze();
            dc.DrawRoundedRectangle(blau, null, new Rect(0, 0, groesse, groesse), groesse * 0.18, groesse * 0.18);
            Rect r = form.Bounds;
            if (r.Width > 0 && r.Height > 0)
            {
                double platz = groesse * 0.78;
                double faktor = Math.Min(platz / r.Width, platz / r.Height);
                var umformen = new TransformGroup();
                umformen.Children.Add(new TranslateTransform(-r.X - r.Width / 2, -r.Y - r.Height / 2));
                umformen.Children.Add(new ScaleTransform(faktor, faktor));
                umformen.Children.Add(new TranslateTransform(groesse / 2.0, groesse / 2.0));
                dc.PushTransform(umformen);
                dc.DrawGeometry(Brushes.White, null, form);
                dc.Pop();
            }
        }
        var bitmap = new RenderTargetBitmap(groesse, groesse, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(sicht);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(bitmap));
        using var ziel = new MemoryStream();
        png.Save(ziel);
        return ziel.ToArray();
    }

    /// <summary>Eine .ico-Datei mit genau einem PNG-Bild (so speichert auch Windows große Symbole).</summary>
    private static byte[] AlsIco(byte[] png, int groesse)
    {
        using var ziel = new MemoryStream();
        using var w = new BinaryWriter(ziel);
        w.Write((ushort)0); w.Write((ushort)1); w.Write((ushort)1);          // Kopf: reserviert, Typ Symbol, 1 Bild
        w.Write((byte)(groesse >= 256 ? 0 : groesse)); w.Write((byte)(groesse >= 256 ? 0 : groesse));   // 0 = 256
        w.Write((byte)0); w.Write((byte)0); w.Write((ushort)1); w.Write((ushort)32);
        w.Write((uint)png.Length); w.Write((uint)(6 + 16));                 // Länge und Beginn der Bilddaten
        w.Write(png);
        w.Flush();
        return ziel.ToArray();
    }

    /// <summary>Unser Symbol einmal als Datei ablegen (Windows will einen Pfad). null = ging nicht.</summary>
    private static string? SymbolDatei()
    {
        if (_markenDatei != null) return _markenDatei;   // 1.768: Logo vom Plugin hat Vorrang
        if (_symbolDatei != null) return _symbolDatei;
        try
        {
            string ordner = Wochenplaner.Daten.Fehlerprotokoll.Ordner;
            string datei = Path.Combine(ordner, "septimotus.ico");
            var quelle = Application.GetResourceStream(new Uri("pack://application:,,,/Bilder/wochenplaner.ico", UriKind.Absolute));
            if (quelle == null) return null;
            using var lesen = quelle.Stream;
            using var puffer = new MemoryStream();
            lesen.CopyTo(puffer);
            byte[] inhalt = puffer.ToArray();
            // Nur schreiben, wenn sie fehlt oder anders ist (neues Symbol nach einem Update)
            if (!File.Exists(datei) || !File.ReadAllBytes(datei).AsSpan().SequenceEqual(inhalt))
            {
                Directory.CreateDirectory(ordner);
                File.WriteAllBytes(datei, inhalt);
            }
            return _symbolDatei = datei;
        }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Symbol als Datei", f); return null; }
    }

    /// <summary>Wie Windows den Planer wieder startet (angeheftet): die .exe direkt oder "dotnet Wochenplaner.dll".</summary>
    private static string Startbefehl()
    {
        string prozess = Environment.ProcessPath ?? "";
        if (Path.GetFileNameWithoutExtension(prozess).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            return $"\"{prozess}\" \"{Path.Combine(AppContext.BaseDirectory, "Wochenplaner.dll")}\"";
        return $"\"{prozess}\"";
    }

    // ---- Windows-Schnittstelle (shell32, propsys) -------------------------

    /// <summary>System.AppUserModel.* – Nummer 2 Startbefehl, 3 Symbol, 4 Anzeigename, 5 Kennung.</summary>
    private static readonly Guid AppUserModel = new("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");

    private static void Setzen(IPropertyStore speicher, uint nummer, string text)
    {
        var schluessel = new PropertyKey { fmtid = AppUserModel, pid = nummer };
        var wert = new PropVariant { vt = 31 /* VT_LPWSTR */, p = Marshal.StringToCoTaskMemUni(text) };
        try { speicher.SetValue(ref schluessel, ref wert); }
        finally { Marshal.FreeCoTaskMem(wert.p); }
    }

    [DllImport("shell32.dll")]
    private static extern int SHGetPropertyStoreForWindow(IntPtr hwnd, ref Guid iid,
        [MarshalAs(UnmanagedType.Interface)] out IPropertyStore speicher);

    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyStore
    {
        [PreserveSig] int GetCount(out uint anzahl);
        [PreserveSig] int GetAt(uint index, out PropertyKey schluessel);
        [PreserveSig] int GetValue(ref PropertyKey schluessel, out PropVariant wert);
        [PreserveSig] int SetValue(ref PropertyKey schluessel, ref PropVariant wert);
        [PreserveSig] int Commit();
    }

    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    private struct PropertyKey { public Guid fmtid; public uint pid; }

    [StructLayout(LayoutKind.Explicit)]
    private struct PropVariant
    {
        [FieldOffset(0)] public ushort vt;
        [FieldOffset(8)] public IntPtr p;
        [FieldOffset(16)] private IntPtr _rest;   // volle Größe wie in Windows (24 Byte reichen sicher)
    }
}
