// =====================================================================
//  StammdatenFenster.Bild.cs – Bild bei Fahrzeugen, Anhängern und Geräten
// =====================================================================
//  Wunsch (28.11.2026, geändert 29.11.2026 / Version 1.68):
//  Rechts neben den Feldern zwischen Bezeichnung und Bemerkung ist Platz
//  für ein Bild. Bemerkung und Bezeichnung bleiben volle Breite.
//  Der Ordner für die Bilder steht in den Einstellungen (bilder_ordner,
//  Standard: Ordner "Bilder" neben der Datenbank). "Bild wählen …" kopiert
//  die Datei in diesen Ordner; in der Datenbank steht nur der Dateiname.
//  Das Bild ist so groß wie möglich (Seitenverhältnis bleibt), wird bei
//  schmalem Fenster kleiner und verschwindet zuletzt. Keine Knöpfe: ein
//  Klick oder Rechtsklick aufs Bild öffnet ein Menü (wählen, groß anzeigen,
//  entfernen). Strg + Mausrad zoomt, Klicken und Ziehen verschiebt (1.72);
//  der Ausschnitt wird seit 1.75 mit „Speichern“ gespeichert (Spalte bild_ausschnitt).
//
//  VBA-Vergleich: wie ein Image-Steuerelement in der UserForm, dessen
//  .Picture = LoadPicture(Ordner & Dateiname) gesetzt wird.
// =====================================================================

using Wochenplaner.Daten;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Kleiner als das (Breite oder Höhe) lohnt kein Bild mehr: dann ausblenden.</summary>
    private const double BildMindestens = 60;
    /// <summary>Abstand zwischen den Feldern und dem Bild.</summary>
    private const double BildAbstand = 14;
    /// <summary>Diese Dateien nimmt das Bildfeld beim Hineinziehen an.</summary>
    private static readonly HashSet<string> BildEndungen = new() { ".jpg", ".jpeg", ".png", ".bmp", ".gif" };

    /// <summary>Das Bild-Feld eines Formulars: Dateiname lesen/setzen.</summary>
    private sealed class BildFeld
    {
        public string? Datei { get; private set; }
        public Action<string?> Setzen = _ => { };
        public void Merken(string? datei) => Datei = datei;
        /// <summary>Wird gerufen, wenn der Benutzer ein Bild wählt/zieht/entfernt (für „Änderungen speichern?“).</summary>
        public Action Geaendert = () => { };
        /// <summary>
        /// Gespeicherter Ausschnitt (Zoom und Verschiebung) als Text "zoom;x;y" (1.75), null = ganzes Bild.
        /// x/y sind Anteile der Bildgröße, darum passt der Ausschnitt bei jeder Fenstergröße.
        /// </summary>
        public string? Ausschnitt { get; set; }
        public Action<string?> AusschnittSetzen = _ => { };
    }

    /// <summary>
    /// Baut rechts neben den Zeilen vonFeld .. bisFeld eine dritte Spalte mit dem Bild ein
    /// (Version 1.68, Wunsch vom 29.11.2026):
    ///  * Das Bild nutzt den ganzen Platz zwischen dem längsten Feld dieser Zeilen und dem
    ///    Fensterrand, in der Höhe alle Zeilen von vonFeld bis bisFeld.
    ///  * Seitenverhältnis bleibt; das Bild wird so groß wie möglich eingepasst.
    ///  * Wird das Fenster schmaler, wird das Bild kleiner und verschwindet zuletzt ganz.
    ///  * Keine Knöpfe: ein Klick aufs Bild (oder auf „Kein Bild“) öffnet ein kleines Menü
    ///    mit „Bild wählen …“, „Groß anzeigen“ und „Entfernen“.
    /// Alle anderen Zeilen (Bezeichnung, Bemerkung ...) gehen über die ganze Breite.
    /// art = Anfang des Dateinamens ("Fahrzeug", "Anhaenger" ...).
    /// VBA-Vergleich: ein Image-Steuerelement mit PictureSizeMode = Zoom,
    /// dessen Größe man beim Resize der UserForm neu setzt.
    /// </summary>
    private BildFeld BildEinbauen(Formular f, FrameworkElement vonFeld, FrameworkElement bisFeld, Func<string> art)
    {
        var bild = new BildFeld();
        int von = Grid.GetRow(vonFeld), bis = Grid.GetRow(bisFeld);
        var gitter = f.Gitter;
        var bildSpalte = new ColumnDefinition { Width = new GridLength(0) };
        gitter.ColumnDefinitions.Add(bildSpalte);
        // Felder außerhalb der Bild-Zeilen (Bezeichnung, Bemerkung, Merkmale ...) gehen bis ganz rechts
        foreach (var feld in gitter.Children.OfType<FrameworkElement>().Where(c => Grid.GetColumn(c) == 1).ToList())
            if (Grid.GetRow(feld) < von || Grid.GetRow(feld) > bis) Grid.SetColumnSpan(feld, 2);
        // Die Felder in den Bild-Zeilen (für "wie breit ist das längste Feld?")
        var felderDaneben = gitter.Children.OfType<FrameworkElement>()
            .Where(c => Grid.GetColumn(c) == 1 && Grid.GetRow(c) >= von && Grid.GetRow(c) <= bis).ToList();

        var anzeige = new Image { Stretch = Stretch.Uniform, HorizontalAlignment = HorizontalAlignment.Left,
                                  VerticalAlignment = VerticalAlignment.Top };
        var ansicht = new MatrixTransform();   // Zoom/Verschieben (siehe unten)
        anzeige.RenderTransform = ansicht;
        // Ausschnitt in Anteilen (zoom 1 = ganzes Bild). Daraus wird bei jeder Größe die Matrix gebaut.
        double zZoom = 1, zX = 0, zY = 0;
        var leer = new TextBlock { Text = "Kein Bild\n(klicken oder Bild hierher ziehen)", Foreground = _leise, HorizontalAlignment = HorizontalAlignment.Center,
                                   VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap,
                                   TextAlignment = TextAlignment.Center, Margin = new Thickness(8) };
        var rahmen = new Border
        {
            Child = leer, Background = Rahmenfarben.Pinsel("FeldHintergrund"), Cursor = Cursors.Hand,
            BorderBrush = Rahmenfarben.Pinsel("KnopfRand"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(3)
        };
        var flaeche = new Grid { Margin = new Thickness(0, 3, 0, 3), Cursor = Cursors.Hand,
                                 Background = Brushes.Transparent,   // damit auch der leere Rand klickbar ist
                                 ToolTip = "Klicken: Bild wählen, groß anzeigen oder entfernen. Oder ein Bild aus dem Explorer hierher ziehen." };
        flaeche.Children.Add(rahmen);
        flaeche.Children.Add(anzeige);
        // Hülle, die bei der Höhe nichts verlangt: so bleiben die Zeilen so hoch wie ohne Bild,
        // und das Bild bekommt genau den Platz, den die Zeilen von..bis ohnehin haben.
        var huelle = new OhneEigeneGroesse { Child = flaeche, Margin = new Thickness(BildAbstand, 0, 0, 0) };
        Grid.SetRow(huelle, von);
        Grid.SetRowSpan(huelle, bis - von + 1);
        Grid.SetColumn(huelle, 2);
        gitter.Children.Add(huelle);

        void Zeigen(string? datei)
        {
            bild.Merken(datei);
            zZoom = 1; zX = zY = 0; bild.Ausschnitt = null; Anwenden();   // neues Bild: ganz zeigen
            anzeige.Source = null;
            rahmen.Visibility = Visibility.Visible;
            leer.Text = "Kein Bild\n(klicken oder Bild hierher ziehen)";
            if (datei == null) return;
            string pfad = Path.Combine(_db.BilderOrdner(), datei);
            if (!File.Exists(pfad)) { leer.Text = "Bild nicht gefunden:\n" + pfad; return; }
            try
            {
                // OnLoad: Datei gleich ganz lesen und wieder freigeben (sonst wäre sie gesperrt)
                var b = new BitmapImage();
                b.BeginInit();
                b.UriSource = new Uri(pfad);
                b.CacheOption = BitmapCacheOption.OnLoad;
                b.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
                b.DecodePixelWidth = 1200;   // reicht auch für große Fenster, spart Speicher bei Fotos
                b.EndInit();
                anzeige.Source = b;
                rahmen.Visibility = Visibility.Collapsed;   // mit Bild kein Rahmen, das Bild selbst ist die Fläche
            }
            catch (Exception fehler) { leer.Text = "Bild lässt sich nicht öffnen:\n" + Fehlerprotokoll.VerstaendlichKurz(fehler); }
        }
        bild.Setzen = Zeigen;

        void Waehlen()
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Title = "Bild wählen", Filter = "Bilder|*.jpg;*.jpeg;*.png;*.bmp;*.gif|Alle Dateien|*.*"
            };
            if (dialog.ShowDialog(this) != true) return;
            Uebernehmen(dialog.FileName);
        }

        // Datei in den Bilderordner kopieren und anzeigen (aus "Bild wählen …" oder per Ziehen aus dem Explorer)
        void Uebernehmen(string quelle)
        {
            try
            {
                string ordner = _db.BilderOrdner();
                Directory.CreateDirectory(ordner);
                // Eigener, eindeutiger Name, damit nichts überschrieben wird
                string name = $"{art()}_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(quelle).ToLowerInvariant()}";
                File.Copy(quelle, Path.Combine(ordner, name), overwrite: false);
                Zeigen(name);
                bild.Geaendert();
            }
            catch (Exception fehler)
            {
                Meldung.Show(this, "Das Bild konnte nicht in den Bilderordner kopiert werden:\n\n" + Fehlerprotokoll.Verstaendlich(fehler) +
                                   "\n\nDer Ordner steht in Grunddaten › Einstellungen › Ordner für Bilder.",
                             "Bild", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        void GrossOeffnen()
        {
            if (bild.Datei == null) return;
            string pfad = Path.Combine(_db.BilderOrdner(), bild.Datei);
            if (!File.Exists(pfad)) return;
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(pfad) { UseShellExecute = true }); }
            catch (Exception fehler) { Meldung.Show(this, Fehlerprotokoll.Verstaendlich(fehler), "Bild", MessageBoxButton.OK, MessageBoxImage.Warning); }
        }

        // Bild aus dem Explorer auf die Fläche ziehen (1.71, Wunsch).
        // VBA-Vergleich: wie OLEDragDrop bei einem Steuerelement mit OLEDropMode = Manual.
        string? GezogenesBild(DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetData(DataFormats.FileDrop) is not string[] dateien) return null;
            return dateien.FirstOrDefault(d => BildEndungen.Contains(Path.GetExtension(d).ToLowerInvariant()) && File.Exists(d));
        }
        flaeche.AllowDrop = true;
        void Ziehen(object _, DragEventArgs e)
        {
            bool ok = GezogenesBild(e) != null;
            e.Effects = ok ? DragDropEffects.Copy : DragDropEffects.None;
            rahmen.BorderBrush = Farbumwandler.Pinsel(ok ? "#FFC000" : "#55555A");   // gelb = hier loslassen
            if (ok) rahmen.Visibility = Visibility.Visible;
            e.Handled = true;
        }
        flaeche.DragEnter += Ziehen;
        flaeche.DragOver += Ziehen;
        flaeche.DragLeave += (_, _) =>
        {
            rahmen.BorderBrush = Rahmenfarben.Pinsel("KnopfRand");
            if (anzeige.Source != null) rahmen.Visibility = Visibility.Collapsed;
        };
        flaeche.Drop += (_, e) =>
        {
            rahmen.BorderBrush = Rahmenfarben.Pinsel("KnopfRand");
            if (GezogenesBild(e) is { } datei) Uebernehmen(datei);
            else if (anzeige.Source != null) rahmen.Visibility = Visibility.Collapsed;
            e.Handled = true;
        };

        // ---- Zoomen und Verschieben (1.72, Wunsch) --------------------
        // Strg + Mausrad zoomt um die Mausstelle, Klicken und Halten verschiebt den Ausschnitt.
        // Seit 1.75 wird der Ausschnitt mit „Speichern“ gespeichert. Neues Bild = wieder ganz zu sehen.
        // Technik: eine Matrix (Verschiebung + Vergrößerung) als RenderTransform auf dem Bild,
        // die Fläche schneidet alles ab, was hinausragt (ClipToBounds).
        flaeche.ClipToBounds = true;
        void Anwenden()
        {
            double w = anzeige.ActualWidth, h = anzeige.ActualHeight;
            ansicht.Matrix = zZoom <= 1.0001 || w <= 0 || h <= 0
                ? Matrix.Identity : new Matrix(zZoom, 0, 0, zZoom, zX * w, zY * h);
        }
        anzeige.SizeChanged += (_, _) => Anwenden();   // Fenster größer/kleiner: gleicher Ausschnitt
        // Nach Zoomen/Verschieben: Matrix übernehmen und als Text merken (wird mit „Speichern“ gespeichert)
        void AusschnittMerken(Matrix m, bool vomBenutzer = true)
        {
            double w = anzeige.ActualWidth, h = anzeige.ActualHeight;
            if (m.M11 <= 1.0001 || w <= 0 || h <= 0) { zZoom = 1; zX = zY = 0; }
            else { zZoom = m.M11; zX = m.OffsetX / w; zY = m.OffsetY / h; }
            Anwenden();
            var c = System.Globalization.CultureInfo.InvariantCulture;
            bild.Ausschnitt = zZoom <= 1.0001 ? null
                : string.Format(c, "{0:0.####};{1:0.####};{2:0.####}", zZoom, zX, zY);
            if (vomBenutzer) bild.Geaendert();
        }
        void AnsichtZuruecksetzen() => AusschnittMerken(Matrix.Identity);
        bild.AusschnittSetzen = text =>
        {
            zZoom = 1; zX = zY = 0;
            var teile = (text ?? "").Split(';');
            var c = System.Globalization.CultureInfo.InvariantCulture;
            if (teile.Length == 3 && double.TryParse(teile[0], System.Globalization.NumberStyles.Float, c, out var z)
                && double.TryParse(teile[1], System.Globalization.NumberStyles.Float, c, out var x)
                && double.TryParse(teile[2], System.Globalization.NumberStyles.Float, c, out var y) && z > 1)
            { zZoom = Math.Min(z, 10); zX = Math.Clamp(x, 1 - zZoom, 0); zY = Math.Clamp(y, 1 - zZoom, 0); }
            bild.Ausschnitt = zZoom > 1.0001 ? text : null;
            Anwenden();
        };
        // Bild nicht so weit wegschieben, dass Leere im Rahmen entsteht
        Matrix Begrenzen(Matrix m)
        {
            double s = m.M11;
            if (s <= 1.0001) return Matrix.Identity;
            double w = anzeige.ActualWidth, h = anzeige.ActualHeight;
            m.OffsetX = Math.Clamp(m.OffsetX, w - w * s, 0);
            m.OffsetY = Math.Clamp(m.OffsetY, h - h * s, 0);
            return m;
        }
        flaeche.PreviewMouseWheel += (_, e) =>
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) == 0 || anzeige.Source == null) return;
            e.Handled = true;   // sonst zoomt/scrollt das ganze Fenster mit
            var m = ansicht.Matrix;
            double faktor = e.Delta > 0 ? 1.2 : 1 / 1.2;
            double neu = Math.Clamp(m.M11 * faktor, 1, 10);
            faktor = neu / m.M11;
            var p = e.GetPosition(anzeige);           // Stelle im Bild (ohne Zoom gerechnet)
            p = m.Transform(p);                        // ... und wo sie gerade zu sehen ist
            m.ScaleAt(faktor, faktor, p.X, p.Y);       // um diese Stelle herum vergrößern
            AusschnittMerken(Begrenzen(m));
        };

        // Kleines Menü (statt Knöpfen): Linksklick ohne Ziehen oder Rechtsklick.
        // Placement RelativePoint + Mausposition: das Menü erscheint genau an der Maus.
        void MenueZeigen(Point wo)
        {
            var menue = new ContextMenu
            {
                PlacementTarget = flaeche, Placement = System.Windows.Controls.Primitives.PlacementMode.RelativePoint,
                HorizontalOffset = wo.X, VerticalOffset = wo.Y
            };
            var w = new MenuItem { Header = bild.Datei == null ? "Bild wählen …" : "Anderes Bild wählen …" };
            w.Click += (_, _) => Waehlen();
            var g = new MenuItem { Header = "Groß anzeigen", IsEnabled = anzeige.Source != null };
            g.Click += (_, _) => GrossOeffnen();
            var z = new MenuItem { Header = "Ganzes Bild zeigen", IsEnabled = ansicht.Matrix.M11 > 1.0001,
                                   ToolTip = "Zoom zurücksetzen (Zoomen: Strg + Mausrad, Verschieben: klicken und ziehen). Danach „Speichern“." };
            z.Click += (_, _) => AnsichtZuruecksetzen();
            var r = new MenuItem { Header = "Entfernen", IsEnabled = bild.Datei != null,
                                   ToolTip = "Nimmt das Bild weg (die Datei im Ordner bleibt). Danach „Speichern“." };
            r.Click += (_, _) => { Zeigen(null); bild.Geaendert(); };
            menue.Items.Add(w);
            menue.Items.Add(g);
            menue.Items.Add(z);
            menue.Items.Add(r);
            menue.IsOpen = true;
        }

        Point? druckPunkt = null;      // wo die linke Maustaste gedrückt wurde
        Matrix druckMatrix = Matrix.Identity;
        bool verschoben = false;
        flaeche.MouseLeftButtonDown += (_, e) =>
        {
            druckPunkt = e.GetPosition(flaeche);
            druckMatrix = ansicht.Matrix;
            verschoben = false;
            flaeche.CaptureMouse();
            e.Handled = true;
        };
        flaeche.MouseMove += (_, e) =>
        {
            if (druckPunkt is not { } start || e.LeftButton != MouseButtonState.Pressed) return;
            var jetzt = e.GetPosition(flaeche);
            if (!verschoben && (Math.Abs(jetzt.X - start.X) > 4 || Math.Abs(jetzt.Y - start.Y) > 4)) verschoben = true;
            if (!verschoben || druckMatrix.M11 <= 1.0001) return;   // ohne Zoom gibt es nichts zu verschieben
            var m = druckMatrix;
            m.Translate(jetzt.X - start.X, jetzt.Y - start.Y);
            AusschnittMerken(Begrenzen(m));
            flaeche.Cursor = Cursors.SizeAll;
        };
        flaeche.MouseLeftButtonUp += (_, e) =>
        {
            if (druckPunkt == null) return;
            druckPunkt = null;
            flaeche.ReleaseMouseCapture();
            flaeche.Cursor = Cursors.Hand;
            e.Handled = true;
            if (!verschoben) MenueZeigen(e.GetPosition(flaeche));
        };
        flaeche.MouseRightButtonUp += (_, e) => { e.Handled = true; MenueZeigen(e.GetPosition(flaeche)); };

        // Breite: ganzer Platz rechts vom längsten Feld. Höhe: die Zeilen von..bis (über die Hülle).
        // Bild.Stretch = Uniform passt es mit Seitenverhältnis so groß wie möglich ein.
        void Einpassen()
        {
            double beschriftung = gitter.ColumnDefinitions[0].ActualWidth;
            double laengstes = felderDaneben.Where(x => x.Visibility == Visibility.Visible)
                .Select(x => (double.IsNaN(x.Width) ? x.DesiredSize.Width : x.Width + x.Margin.Left + x.Margin.Right))
                .DefaultIfEmpty(0).Max();
            double frei = Math.Floor(gitter.ActualWidth - beschriftung - laengstes - BildAbstand);
            bool passt = frei >= BildMindestens;
            double spalte = passt ? frei + BildAbstand : 0;
            if (Math.Abs(bildSpalte.Width.Value - spalte) > 0.5) bildSpalte.Width = new GridLength(spalte);
            huelle.Visibility = passt ? Visibility.Visible : Visibility.Collapsed;
        }
        gitter.SizeChanged += (_, e) => { if (e.WidthChanged) Einpassen(); };
        gitter.Loaded += (_, _) => Dispatcher.BeginInvoke(Einpassen, System.Windows.Threading.DispatcherPriority.Loaded);
        return bild;
    }
}

/// <summary>
/// Hülle, die beim Messen "ich brauche keinen Platz" meldet, beim Anordnen aber den ganzen
/// zugeteilten Platz an ihren Inhalt gibt. So kann das Bild die Höhe der Zeilen nutzen,
/// ohne sie größer zu machen (vorher wuchsen die Felder mit dem Bild mit).
/// VBA-Vergleich: ein Steuerelement, das man nachträglich auf die Größe eines Bereichs zieht.
/// </summary>
internal sealed class OhneEigeneGroesse : Decorator
{
    // 1.73: Der Inhalt wird NUR beim Anordnen gemessen (mit der echten Größe).
    // In 1.70–1.72 wurde er zweimal mit verschiedenen Größen gemessen; jede Messung
    // meldete eine andere Wunschgröße, das löste wieder eine Messung aus – eine
    // Endlosschleife. Folge: das Fenster wurde nie "fertig", Menüs und Auswahllisten
    // erschienen oben links, die Markierung in der Liste sprang nicht mit.
    protected override Size MeasureOverride(Size verfuegbar) => new(0, 0);

    protected override Size ArrangeOverride(Size endgroesse)
    {
        if (Child != null)
        {
            Child.Measure(endgroesse);
            Child.Arrange(new Rect(endgroesse));
        }
        return endgroesse;
    }

    // Ändert der Inhalt seine Wunschgröße (z. B. Bild geladen), NICHT neu messen lassen
    // (wir melden ja immer 0), nur neu anordnen.
    protected override void OnChildDesiredSizeChanged(UIElement kind) => InvalidateArrange();
}
