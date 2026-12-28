// =====================================================================
//  TabellenKopieren.cs – Strg + C / „Kopieren (für Excel)“ aus jeder Tabelle (DataGrid) als reiner Text
// ---------------------------------------------------------------------
//  1.764 (Anwender 28.12.2026: „Microsoft Excel kann die Daten nicht einfügen“): Das eingebaute Kopieren
//  einer WPF-Tabelle legt neben Text auch HTML und CSV in die Zwischenablage. Das HTML-Format rechnet
//  seine Längenangaben in Zeichen statt in Bytes; mit Umlauten oder ß stimmen sie nicht, und Excel
//  verweigert das Einfügen. Darum fängt der Planer das Kopieren jeder Tabelle ab und legt NUR Text mit
//  Tabulatoren und Zeilenumbrüchen ab. Das versteht Excel immer.
//  VBA-Vergleich: statt Selection.Copy ein eigenes Makro, das die Zellen mit vbTab/vbCrLf zu einem Text
//  zusammenbaut und per DataObject.SetText in die Zwischenablage legt.
// =====================================================================

using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public static class TabellenKopieren
{
    /// <summary>Einmal beim Start: gilt dann für jede Tabelle in jedem Fenster (auch in Plugins).</summary>
    public static void Einrichten() =>
        EventManager.RegisterClassHandler(typeof(DataGrid), CommandManager.PreviewExecutedEvent,
            new ExecutedRoutedEventHandler(Kopieren));

    private static void Kopieren(object sender, ExecutedRoutedEventArgs e)
    {
        if (e.Command != ApplicationCommands.Copy || sender is not DataGrid tabelle) return;
        if (tabelle.ClipboardCopyMode == DataGridClipboardCopyMode.None) return;
        // Ist eine Textbox in einer Zelle in Bearbeitung, kopiert sie selbst (markierter Text).
        if (e.OriginalSource is TextBox) return;
        try
        {
            string text = AlsText(tabelle);
            if (text.Length == 0) return;
            Clipboard.SetText(text);
            e.Handled = true;
        }
        catch (Exception f)
        {
            // Klappt das nicht (Zwischenablage gerade belegt), läuft das eingebaute Kopieren wie bisher.
            Fehlerprotokoll.Schreiben("Tabelle kopieren", f);
        }
    }

    /// <summary>Markierte Zeilen (bzw. Zellen) als Text: Spalten mit Tab, Zeilen mit CRLF, Überschrift wie eingestellt.</summary>
    public static string AlsText(DataGrid tabelle)
    {
        var spalten = tabelle.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).ToList();
        // markierte Zellen je Zeile (bei Zeilenauswahl sind das alle Zellen der Zeile)
        var zellen = tabelle.SelectedCells.Where(z => z.Column != null && z.Item != null).ToList();
        if (zellen.Count == 0 || spalten.Count == 0) return "";
        var genutzt = spalten.Where(s => zellen.Any(z => z.Column == s)).ToList();
        var zeilen = zellen.Select(z => z.Item).Distinct().OrderBy(i => tabelle.Items.IndexOf(i)).ToList();
        var sb = new StringBuilder();
        if (tabelle.ClipboardCopyMode == DataGridClipboardCopyMode.IncludeHeader)
            sb.Append(string.Join("\t", genutzt.Select(s => Sauber(s.Header)))).Append("\r\n");
        foreach (var item in zeilen)
        {
            var werte = genutzt.Select(s => zellen.Any(z => z.Item == item && z.Column == s) ? Sauber(s.OnCopyingCellClipboardContent(item)) : "");
            sb.Append(string.Join("\t", werte)).Append("\r\n");
        }
        return sb.ToString();
    }

    /// <summary>Tabs und Zeilenumbrüche im Wert würden Excel-Zellen verschieben: durch Leerzeichen ersetzen.</summary>
    private static string Sauber(object? wert) =>
        (Convert.ToString(wert) ?? "").Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Replace('\t', ' ').Trim();
}
