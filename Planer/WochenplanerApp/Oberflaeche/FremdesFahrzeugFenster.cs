// =====================================================================
//  FremdesFahrzeugFenster.cs – Fahrzeug einer anderen Abteilung (1.285)
// =====================================================================
//  Rechtsklick auf ein Fahrzeug einer anderen Abteilung in der
//  aufgeklappten Fahrzeugliste öffnet dieses kleine Fenster im Stil des
//  Skill Trees: Bild, Daten, Merkmale und wo es in dieser Woche steht.
//  Nur zum Ansehen; ändern kann es nur die Abteilung, der es gehört.
//  VBA-Vergleich: eine UserForm mit Labels, ohne Speichern-Knopf.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public class FremdesFahrzeugFenster : Window
{
    private readonly Brush _schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
    private readonly Brush _leise = (Brush)Application.Current.FindResource("LeisteSchriftLeise");

    public FremdesFahrzeugFenster(FahrzeugBlatt f, string bilderOrdner, DateOnly montag)
    {
        Title = "Fahrzeug: " + f.Bezeichnung + (f.Abteilung != null ? "  (Abteilung " + f.Abteilung + ")" : "");
        Width = 560;
        SizeToContent = SizeToContent.Height;
        MaxHeight = SystemParameters.WorkArea.Height - 40;
        ResizeMode = ResizeMode.CanResizeWithGrip;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = (Brush)Application.Current.FindResource("LeisteHintergrund");
        SourceInitialized += (_, _) => DunkleTitelleiste.Anwenden(this);

        var stapel = new StackPanel { Margin = new Thickness(18, 14, 18, 14) };
        stapel.Children.Add(new TextBlock
        {
            Text = f.Bezeichnung, Foreground = _schrift, FontSize = 20, FontWeight = FontWeights.SemiBold
        });
        stapel.Children.Add(new TextBlock
        {
            Text = "Gehört zur Abteilung " + (f.Abteilung ?? "?") + ". Hier nur zum Ansehen.",
            Foreground = _leise, FontSize = 12, Margin = new Thickness(0, 2, 0, 8)
        });

        // Bild (falls eins hinterlegt ist), sonst nichts
        if (!string.IsNullOrWhiteSpace(f.Bild))
        {
            try
            {
                string datei = System.IO.Path.IsPathRooted(f.Bild) ? f.Bild : System.IO.Path.Combine(bilderOrdner, f.Bild);
                if (System.IO.File.Exists(datei))
                {
                    var bild = new BitmapImage();
                    bild.BeginInit();
                    bild.CacheOption = BitmapCacheOption.OnLoad;   // Datei nicht sperren
                    bild.UriSource = new Uri(datei);
                    bild.EndInit();
                    stapel.Children.Add(new Image { Source = bild, MaxHeight = 180, HorizontalAlignment = HorizontalAlignment.Left,
                                                    Margin = new Thickness(0, 0, 0, 8) });
                }
            }
            catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        }

        var info = new Grid();
        info.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(150) });
        info.ColumnDefinitions.Add(new ColumnDefinition());
        void Info(string text, string? wert)
        {
            if (string.IsNullOrWhiteSpace(wert)) return;
            int nr = info.RowDefinitions.Count;
            info.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var a = new TextBlock { Text = text, Foreground = _leise, FontSize = 13, Margin = new Thickness(0, 2, 8, 2) };
            var b = new TextBlock { Text = wert, Foreground = _schrift, FontSize = 13, Margin = new Thickness(0, 2, 0, 2), TextWrapping = TextWrapping.Wrap };
            Grid.SetRow(a, nr); Grid.SetRow(b, nr); Grid.SetColumn(b, 1);
            info.Children.Add(a); info.Children.Add(b);
        }
        Info("Kennzeichen", f.Kennzeichen);
        Info("Standort", f.Standort);
        Info("Fahrzeuggruppe", f.Gruppe);
        Info("Führerschein", f.Fuehrerschein);
        Info("Fähigkeit nötig", f.Qualifikation);
        Info("Primärer Fahrer", f.Fahrer);
        Info("Zul. Gesamtgewicht", f.Gewicht is int kg ? $"{kg:N0} kg" : null);
        Info("Allrad", f.Allrad == true ? "ja" : null);
        Info("Arbeitshöhe", f.Hoehe is decimal h ? $"{h:0.##} m" : null);
        Info("Kran-Reichweite", f.Kran is decimal k ? $"{k:0.##} m" : null);
        foreach (var m in f.Merkmale) { var t = m.Split(':', 2); Info(t[0].Trim(), t.Length > 1 ? t[1].Trim() : "ja"); }
        Info("Bemerkung", f.Bemerkung);
        stapel.Children.Add(info);

        // Belegung der angezeigten Woche (alle Abteilungen)
        stapel.Children.Add(new TextBlock
        {
            Text = $"Belegt in der Woche ab {Datumshilfe.Anzeige(montag)}", Foreground = _schrift, FontSize = 15,
            FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 14, 0, 6)
        });
        if (f.Belegung.Count == 0)
            stapel.Children.Add(new TextBlock { Text = "frei", Foreground = _leise, FontSize = 13 });
        foreach (var (tag, wer, abteilung) in f.Belegung)
            stapel.Children.Add(new TextBlock
            {
                Text = $"{Datumshilfe.Wochentag(tag)[..2]} {Datumshilfe.Anzeige(tag)}   {wer}   ({abteilung})",
                Foreground = _schrift, FontSize = 13, Margin = new Thickness(0, 1, 0, 1)
            });

        var zu = new Button { Content = "Schließen", Padding = new Thickness(14, 3, 14, 3), Margin = new Thickness(0, 14, 0, 0),
                              HorizontalAlignment = HorizontalAlignment.Right, IsCancel = true, IsDefault = true };
        if (Application.Current.TryFindResource("DunklerKnopf") is Style stil) zu.Style = stil;
        zu.Click += (_, _) => Close();
        stapel.Children.Add(zu);

        Content = new ScrollViewer { Content = stapel, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
    }
}
