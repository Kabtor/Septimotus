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
                Setzen(speicher, 4, "Septimotus");
                if (symbol != null) Setzen(speicher, 3, symbol + ",0");
                Setzen(speicher, 5, kennung);
                speicher.Commit();
            }
            finally { Marshal.ReleaseComObject(speicher); }
        }
        catch (Exception f) { Wochenplaner.Daten.Fehlerprotokoll.Schreiben("Taskleisten-Symbol", f); }
    }

    private static string? _symbolDatei;

    /// <summary>Unser Symbol einmal als Datei ablegen (Windows will einen Pfad). null = ging nicht.</summary>
    private static string? SymbolDatei()
    {
        if (_symbolDatei != null) return _symbolDatei;
        try
        {
            string ordner = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wochenplaner");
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
