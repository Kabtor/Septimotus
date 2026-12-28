// =====================================================================
//  HauptFenster.PoolBearbeiten.cs – Doppelklick im Auftragspool (1.489)
// =====================================================================
//  Wunsch Anwender 08.12.2026 (im Testprogramm Auftragspool_test 1.487.21
//  ausprobiert): Doppelklick auf einen Auftrag trägt nicht mehr ein,
//  sondern öffnet "Auftrag bearbeiten": Auftrags-/Bestellnummer (v. a. für
//  Ordner ohne Nummer), Ort, Zusatz, Tätigkeit, Notiz, Ordner öffnen und
//  der Haken "Nicht im Auftragspool zeigen" (Spalte auftrag.ausgeblendet,
//  bleibt beim Einlesen; Status-Filter "Ausgeblendet").
//  Plugins können Knöpfe dazugeben (Auftraege.BearbeitenKnoepfe).
//  Eintragen geht weiter mit Ziehen oder dem Knopf "In markierte Zeile".
//  VBA-Vergleich: eine kleine UserForm mit Textfeldern und OK/Abbrechen.
// =====================================================================

using System.Windows;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Fenster zum Bearbeiten eines Pool-Auftrags. true = gespeichert.</summary>
    private bool PoolBearbeiten(Window besitzer, PlanerDatenbank db, PoolAuftrag a)
    {
        var schrift = (System.Windows.Media.Brush)Application.Current.FindResource("LeisteSchrift");
        var leise = (System.Windows.Media.Brush)Application.Current.FindResource("LeisteSchriftLeise");
        var knopfStil = (Style)Application.Current.FindResource("DunklerKnopf");
        var f = new Window
        {
            Title = "Auftrag bearbeiten", Width = 560, SizeToContent = SizeToContent.Height, Owner = besitzer,
            WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false, ResizeMode = ResizeMode.NoResize,
            Background = (System.Windows.Media.Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        f.SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(f);
        var raster = new System.Windows.Controls.Grid { Margin = new Thickness(14) };
        raster.ColumnDefinitions.Add(new System.Windows.Controls.ColumnDefinition { Width = new GridLength(130) });
        raster.ColumnDefinitions.Add(new System.Windows.Controls.ColumnDefinition());
        int z = 0;
        void Zeile(string name, UIElement feld)
        {
            raster.RowDefinitions.Add(new System.Windows.Controls.RowDefinition { Height = GridLength.Auto });
            var t = new System.Windows.Controls.TextBlock { Text = name, Foreground = leise, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 4, 8, 4) };
            System.Windows.Controls.Grid.SetRow(t, z); raster.Children.Add(t);
            System.Windows.Controls.Grid.SetRow(feld, z); System.Windows.Controls.Grid.SetColumn(feld, 1); raster.Children.Add(feld);
            // Nachttest 28.12.2026 (Punkt 58): Feld für Bildschirmleser nach seiner Beschriftung benennen
            if (feld is System.Windows.Controls.Control) System.Windows.Automation.AutomationProperties.SetName(feld, name);
            z++;
        }
        System.Windows.Controls.TextBox Feld(string? wert, bool mehrzeilig = false) => new()
        {
            Text = wert ?? "", FontSize = 13, Padding = new Thickness(3), Margin = new Thickness(0, 3, 0, 3),
            AcceptsReturn = mehrzeilig, TextWrapping = mehrzeilig ? TextWrapping.Wrap : TextWrapping.NoWrap, MinHeight = mehrzeilig ? 54 : 0
        };
        var ordner = new System.Windows.Controls.TextBlock
        {
            Text = string.IsNullOrWhiteSpace(a.OrdnerName) ? "(kein Ordner)" : $"{a.Bereich}: {a.OrdnerName}",
            Foreground = schrift, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 4)
        };
        var auftragNr = Feld(a.AuftragNr);
        var bestellNr = Feld(a.BestellNr);
        var ort = Feld(a.Ort);
        var zusatz = Feld(a.OrtZusatz);
        var taetigkeit = Feld(a.Taetigkeit);
        var notiz = Feld(a.Planungsnotiz, mehrzeilig: true);
        var aus = new System.Windows.Controls.CheckBox
        {
            Content = "Nicht im Auftragspool zeigen", IsChecked = a.Ausgeblendet, Foreground = schrift, Margin = new Thickness(0, 8, 0, 4),
            ToolTip = "Bleibt auch beim neuen Einlesen der Ordner ausgeblendet. Wieder sichtbar unter Status „Ausgeblendet“."
        };
        Zeile("Ordner", ordner);
        if (!string.IsNullOrWhiteSpace(a.ListenNr)) Zeile(PoolAuftrag.ListenNrKopf, new System.Windows.Controls.TextBlock { Text = a.ListenNr, Foreground = schrift, Margin = new Thickness(0, 4, 0, 4) });
        Zeile("Auftragsnummer", auftragNr);
        Zeile("Bestellnummer", bestellNr);
        Zeile("Ort", ort);
        Zeile("Zusatz", zusatz);
        Zeile("Tätigkeit", taetigkeit);
        Zeile("Notiz (Planung)", notiz);
        Zeile("", aus);

        var speichern = new System.Windows.Controls.Button { Content = "Speichern", IsDefault = true, Style = knopfStil, Padding = new Thickness(14, 5, 14, 5) };
        var oeffnen = new System.Windows.Controls.Button { Content = "Ordner öffnen", Style = knopfStil, Padding = new Thickness(14, 5, 14, 5), Margin = new Thickness(8, 0, 0, 0),
                                                           IsEnabled = a.OrdnerPfad is { } op && System.IO.Directory.Exists(op) };
        var abbrechen = new System.Windows.Controls.Button { Content = "Abbrechen", IsCancel = true, Style = knopfStil, Padding = new Thickness(14, 5, 14, 5), Margin = new Thickness(8, 0, 0, 0) };
        var leiste = new System.Windows.Controls.StackPanel { Orientation = System.Windows.Controls.Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 12, 0, 0) };
        leiste.Children.Add(speichern); leiste.Children.Add(oeffnen); leiste.Children.Add(abbrechen);

        // Knöpfe der Plugins (Firma: Ordner in A-N/A-S anlegen, "Neu bei der PF" wegmachen):
        // ein Klick speichert, schließt und führt danach die Aktion aus
        Action? danach = null;
        var pluginLeiste = new System.Windows.Controls.WrapPanel { Margin = new Thickness(0, 10, 0, 0) };
        foreach (var pk in Erweiterungen.Auftraege.BearbeitenKnoepfe(a))
        {
            var k = new System.Windows.Controls.Button
            {
                Content = pk.Text, Style = knopfStil, Padding = new Thickness(10, 4, 10, 4), Margin = new Thickness(0, 0, 8, 4), ToolTip = pk.Tipp
            };
            k.Click += (_, _) => { danach = pk.Nachher; speichern.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent)); };
            pluginLeiste.Children.Add(k);
        }
        if (pluginLeiste.Children.Count > 0) Zeile(PoolAuftrag.ExternQuelle != null ? PoolAuftrag.ExternName : "Weiteres", pluginLeiste);
        Zeile("", leiste);
        f.Content = raster;

        static string? Leer(string? t) => string.IsNullOrWhiteSpace(t) ? null : t.Trim();
        oeffnen.Click += (_, _) =>
        {
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(a.OrdnerPfad!) { UseShellExecute = true }); }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Pool-Ordner öffnen", fehler); }
        };
        bool gespeichert = false;
        speichern.Click += (_, _) =>
        {
            try
            {
                var n = a.Kopie();
                n.AuftragNr = Leer(auftragNr.Text); n.BestellNr = Leer(bestellNr.Text);
                n.Ort = Leer(ort.Text); n.OrtZusatz = Leer(zusatz.Text); n.Taetigkeit = Leer(taetigkeit.Text);
                n.Planungsnotiz = Leer(notiz.Text); n.Ausgeblendet = aus.IsChecked == true;
                db.PoolSpeichern(n);
                db.PoolNotizSpeichern(n.Id, n.Planungsnotiz);
                // Neue/geänderte Nummer: gleich mit der externen Liste verknüpfen (wie in der Spalte Bestellung)
                if (n.AuftragNr != a.AuftragNr || n.BestellNr != a.BestellNr) db.PoolMitExternVerknuepfen(n);
                a.AuftragNr = n.AuftragNr; a.BestellNr = n.BestellNr; a.Ort = n.Ort; a.OrtZusatz = n.OrtZusatz;
                a.Taetigkeit = n.Taetigkeit; a.Planungsnotiz = n.Planungsnotiz; a.Ausgeblendet = n.Ausgeblendet;
                gespeichert = true;
                f.Close();
            }
            catch (Exception fehler)
            {
                Fehlerprotokoll.Schreiben("Pool-Auftrag bearbeiten", fehler);
                Meldung.Show(f, "Konnte nicht gespeichert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler), "Auftrag bearbeiten",
                             MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        };
        f.Loaded += (_, _) => { (string.IsNullOrWhiteSpace(a.AuftragNr) ? auftragNr : taetigkeit).Focus(); };
        f.ShowDialog();
        if (gespeichert && danach != null)
        {
            try { danach(); }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Knopf Auftrag bearbeiten (Plugin)", fehler); }
        }
        return gespeichert;
    }
}
