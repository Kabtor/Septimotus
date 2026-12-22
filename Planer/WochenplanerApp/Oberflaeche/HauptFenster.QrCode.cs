// =====================================================================
//  HauptFenster.QrCode.cs – QR-Code fürs Handy im Plan (1.636)
// =====================================================================
//  Anwender 22.12.2026:
//    * „Produkt“ hat keinen eigenen Link, öffnet per Doppelklick aber den
//      Auftragsordner im OneDrive. Der Tooltip zeigt jetzt den QR-Code der
//      Web-Adresse dieses Ordners, damit man ihn am Handy öffnen kann.
//    * Tooltips gehen mit dem Finger nicht auf. Darum gibt es im Rechts-
//      klickmenü (Finger: lange drücken) „QR-Code zeigen“: ein kleines
//      Fenster mit großem QR-Code, für Links und für „Produkt“.
//  VBA-Vergleich: ein zusätzlicher Eintrag in CommandBars("Cell"), der
//  ein UserForm mit einem Bild öffnet.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private MenuItem? _menueQr;
    private string? _qrLink;
    private string _qrTitel = "";

    /// <summary>Spalte „Produkt“ bekommt den QR-Tooltip (beim Einrichten des Plans).</summary>
    private void QrEinrichten()
    {
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>().Where(s => s.Feld == "Produkt"))
            spalte.QrLiefern = z => ("Auftragsordner fürs Handy", AuftragsordnerWebLink(z));
    }

    /// <summary>
    /// Beim Öffnen des Rechtsklickmenüs: Gibt es unter der Maus einen Link fürs Handy?
    /// Reihenfolge: Link mitten im Text, Link-Zelle (Ort, Auftrag), „Produkt“.
    /// </summary>
    private void QrMenueVorbereiten(DependencyObject element, DataGridCell zelle, PlanZeile zeile)
    {
        if (_menueQr == null && Plan.ContextMenu is { } menue)
        {
            _menueQr = new MenuItem { Header = "QR-Code zeigen …", ToolTip = "Großer QR-Code zum Abfotografieren mit dem Handy" };
            _menueQr.Click += (_, _) => { if (_qrLink != null) QrFensterZeigen(_qrTitel, _qrLink); };
            int stelle = menue.Items.IndexOf(MenueLink);
            menue.Items.Insert(stelle >= 0 ? stelle + 1 : menue.Items.Count, _menueQr);
        }
        if (_menueQr == null) return;

        _qrLink = null;
        if (SucheEltern<System.Windows.Documents.Hyperlink>(element) is { Tag: string textLink })
            (_qrTitel, _qrLink) = ("Link", textLink);
        else if (zelle.Column is PlanSpalte { LinkFeld: not null } && zelle.Content is TextBlock { Tag: string zellLink })
            (_qrTitel, _qrLink) = ("Link", zellLink);
        else if (zelle.Column is PlanSpalte { Feld: "Produkt" })
        {
            try { (_qrTitel, _qrLink) = ("Auftragsordner", AuftragsordnerWebLink(zeile)); }
            catch (Exception f) { Fehlerprotokoll.Schreiben(f); }
        }
        _menueQr.IsEnabled = QrCode.FuersHandy(_qrLink);
    }

    /// <summary>Kleines Fenster mit großem QR-Code. Schließen: Esc, Klick oder ✕.</summary>
    private void QrFensterZeigen(string titel, string link)
    {
        var bild = LinkTipp.QrBild(link, 320);
        if (bild == null)
        {
            Meldung.Show("Diese Adresse ist zu lang für einen QR-Code.", "Wochenplaner");
            return;
        }
        var stapel = new StackPanel { Margin = new Thickness(16), Background = Brushes.White };
        stapel.Children.Add(bild);
        stapel.Children.Add(new TextBlock
        {
            Text = link, TextWrapping = TextWrapping.Wrap, MaxWidth = 340, FontSize = 11,
            Foreground = Brushes.DimGray, Margin = new Thickness(0, 6, 0, 0), HorizontalAlignment = HorizontalAlignment.Center
        });
        var fenster = new Window
        {
            Title = "QR-Code – " + titel,
            Content = stapel,
            SizeToContent = SizeToContent.WidthAndHeight,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            Background = Brushes.White,
            ShowInTaskbar = false
        };
        fenster.KeyDown += (_, e) => { if (e.Key == Key.Escape) fenster.Close(); };
        fenster.MouseLeftButtonUp += (_, _) => fenster.Close();
        fenster.TouchUp += (_, _) => fenster.Close();
        fenster.Show();
    }
}
