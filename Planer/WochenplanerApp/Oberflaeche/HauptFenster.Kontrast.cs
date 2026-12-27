// =====================================================================
//  HauptFenster.Kontrast.cs – Kontrast in vier Stufen (Rechtsklick-Menü)
// =====================================================================
//  Wunsch (28.11.2026): neben "Größe" (die A-Knöpfe) eine
//  Reihe "Kontrast" mit gleich vielen Stufen:
//    0  normal (wie das gewählte Design), Me-Linie 2 Pixel wie früher
//    1  Linien dunkler, Me-Linie 3 Pixel
//    2  Linien dunkler und fetter (2 Pixel), Schrift kräftiger, Me-Linie 4 Pixel
//    3  dazu Schrift deutlich kräftiger, helle Hintergründe heller, Me-Linie 5 Pixel
//  Markierung: Stufe 1-2 hellblau wie früher, Stufe 3 kräftiger, Stufe 4 türkis.
//  Version 1.64 (Wunsch): NICHT heller werden Tagesfarben, dunkle Hintergründe
//  mit weißer Schrift (z. B. Org) und die Spalten Bereitschaft und Erledigt.
//  Gilt je Fenster und wird in planer.ansicht.json gemerkt.
//
//  VBA-Vergleich: wie Rahmenlinien über den ganzen Bereich auf "dick"
//  stellen und die Füllfarben aufhellen, nur ohne die Daten anzufassen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private int _kontrast;
    private const double KontrastAufhellen = 0.35;   // Stufe 3: 35 % Richtung Weiß

    private void KontrastKnopf_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { Tag: string t } || !int.TryParse(t, out int stufe)) return;
        KontrastSetzen(stufe);
        AnsichtSpeichern();
    }

    /// <summary>Stufe setzen und alles neu zeichnen.</summary>
    private void KontrastSetzen(int stufe)
    {
        int alt = _kontrast;
        _kontrast = Math.Clamp(stufe, 0, 3);
        LinienSetzen();
        if (Resources["Farbe"] is Farbumwandler farbe)
            farbe.Aufhellen = _kontrast >= 3 ? KontrastAufhellen : 0;
        Resources["MeStrichHoehe"] = 2.0 + _kontrast;
        // Markierung: Stufe 1-2 hellblau wie früher, Stufe 3 kräftiger, Stufe 4 türkis
        var markier = new SolidColorBrush((Color)ColorConverter.ConvertFromString(
            _kontrast switch { 2 => "#A6E0F5", 3 => "#7FD8EA", _ => "#CCE8FF" }));
        markier.Freeze();
        Resources["MarkierFarbe"] = markier;
        // Rahmen um die Zeile mit dem Cursor: in Stufe 4 kräftig blau und dicker,
        // damit er sich von den schwarzen Linien abhebt (Wunsch, 1.65)
        ZeilenRahmen.BorderBrush = Farbumwandler.Pinsel(_kontrast >= 3 ? "#0A6CFF" : "#1F3864");
        ZeilenRahmen.BorderThickness = _kontrast >= 3 ? new Thickness(0, 3, 0, 3) : new Thickness(0, 2, 0, 2);
        MarkierungenEigen();   // eigene Farben/Breiten darüber (HauptFenster.EigenesDesign.cs, 1.83)
        int staerke = _kontrast switch { 2 => 1, 3 => 2, _ => 0 };
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>()) spalte.Schriftstaerke = staerke;
        KontrastKnoepfeMarkieren();
        // Hintergrundfarben und Schrift kommen über Bindungen/Zellaufbau: neu zeichnen
        if (alt != _kontrast) PlanAuffrischen();   // 1.542: sicher neu zeichnen (HauptFenster.TagRand.cs)
    }

    /// <summary>Linienfarbe und -dicke aus Design und Kontraststufe (auch von DesignAnwenden aufgerufen).</summary>
    private void LinienSetzen()
    {
        var d = AktuellesDesign;   // HauptFenster.Design.cs (mit eigenen Einstellungen)
        Resources["ZellLinie"] = _kontrast == 0 ? Farbumwandler.Pinsel(d.Linie) : Dunkler(d.Linie, 0.55);
        Resources["ZellLinienDicke"] = Wirksam?.GitterAus == true ? new Thickness(0)   // Gitternetz aus (1.83)
                                     : _kontrast >= 2 ? new Thickness(0, 0, 2, 2) : new Thickness(0, 0, 1, 1);
        DreiDSetzen();
    }

    /// <summary>Die 3D-Farben aus dem XAML (beim ersten Mal gemerkt), damit "flach" wieder zurück kann.</summary>
    private (object Rand, object Licht, object Schatten)? _dreiD;

    /// <summary>
    /// 1.88: 3D-Kanten an oder aus ("flach" wie im alten Excel, Komplett-Design Old Robert)
    /// und der senkrechte Wochentag im Farbstreifen.
    /// </summary>
    /// <summary>1.102: Eckbild aus dem Design, sonst das Maskottchen des Rahmenstils.</summary>
    private void EckbildSetzen()
    {
        // 1.110: Bild fest aus dem eigenen Rahmenstil dieses Fensters setzen (nicht über DynamicResource).
        // Sonst konnte beim Start ein Fenster kurz das Maskottchen eines anderen Fensters
        // aus den Programm-Ressourcen erwischen.
        Maskottchen.Source = Wirksam?.Eckbild is { } wert
            ? Eckbild.Laden(wert)
            : Resources.Contains("Maskottchen") ? Resources["Maskottchen"] as System.Windows.Media.ImageSource : null;
        Maskottchen.Visibility = Maskottchen.Source == null ? Visibility.Collapsed : Visibility.Visible;
        Maskottchen.InvalidateVisual();
    }

    private void DreiDSetzen()
    {
        _dreiD ??= (Resources["Rand3D"], Resources["Licht3D"], Resources["Schatten3D"]);
        bool flach = Wirksam?.Flach == true;
        if (flach)
        {
            // Infozeilen bekommen ganz normale Zelllinien; Tageszeile und Streifen statt
            // Licht/Schatten einen Rahmen in Linienfarbe (1.92: im Excel schwarz umrandet)
            Resources["Rand3D"] = Resources["ZellLinie"];
            Resources["Rand3DDicke"] = Resources["ZellLinienDicke"];
            Resources["Licht3D"] = Resources["ZellLinie"];
            Resources["Schatten3D"] = Resources["ZellLinie"];
            Resources["KopfRand"] = Resources["ZellLinie"];          // 1.96: Spaltenköpfe wie im Excel umrandet
            // 1.109: unten wie im Excel kräftiger schwarz und darunter eine ganz leichte graue Linie
            Resources["KopfRandDicke"] = new Thickness(0, 0, 1, 2);
            Resources["KopfUnterlinie"] = Farbumwandler.Pinsel("#D0D0D0");
            Resources["KopfUnterlinieDicke"] = new Thickness(0, 0, 0, 1);
            Resources["KopfGewicht"] = FontWeights.Bold;
            Resources["AussenLinie"] = Brushes.Transparent;
            var linie = (Thickness)Resources["ZellLinienDicke"];
            Resources["LetzteZeileDicke"] = linie.Bottom > 0 ? new Thickness(linie.Left, linie.Top, linie.Right, linie.Bottom + 1) : linie;
        }
        else
        {
            Resources["Rand3D"] = _dreiD.Value.Rand;
            bool stark = Wirksam?.DreiDStark == true;   // 1.97: Jump & Run, Klötzchenwelt
            bool sehr = Wirksam?.DreiDSehrStark == true;   // 1.142: Klötzchenwelt einen Tick stärker
            Resources["Rand3DDicke"] = sehr ? new Thickness(0, 3, 0, 5) : stark ? new Thickness(0, 2, 0, 4) : new Thickness(0, 1, 0, 2);
            Resources["Licht3D"] = sehr ? Farbumwandler.Pinsel("#D0FFFFFF") : stark ? Farbumwandler.Pinsel("#B0FFFFFF") : _dreiD.Value.Licht;
            Resources["Schatten3D"] = sehr ? Farbumwandler.Pinsel("#E8000000") : stark ? Farbumwandler.Pinsel("#D0000000") : _dreiD.Value.Schatten;
            Resources["KopfRand"] = Farbumwandler.Pinsel("#55555A");
            Resources["KopfRandDicke"] = new Thickness(0, 0, 1, 0);
            Resources["KopfUnterlinie"] = Brushes.Transparent;
            Resources["KopfUnterlinieDicke"] = new Thickness(0);
            Resources["KopfGewicht"] = FontWeights.SemiBold;
            Resources["AussenLinie"] = Wirksam?.TagBlockRahmen > 0 ? Brushes.Transparent : Resources["Licht3D"];
            Resources["LetzteZeileDicke"] = Resources["ZellLinienDicke"];
        }
        // 1.89 Old Robert: Datum senkrecht am Rand (HauptFenster.TagRand.cs), Tageskopf wie im Excel
        bool senkrecht = Wirksam?.TagSenkrecht == true;
        Resources["TagKopfNormalSichtbar"] = senkrecht ? Visibility.Collapsed : Visibility.Visible;
        Resources["TagKopfLangSichtbar"] = senkrecht ? Visibility.Visible : Visibility.Collapsed;
        Resources["TagEndeSichtbar"] = senkrecht ? Visibility.Visible : Visibility.Collapsed;   // 1.94 Schlusszeile
        if (senkrecht) TagOben.Visibility = Visibility.Collapsed;   // 1.94: kein stehender Tagesbalken, wie im Excel
        SpalteRandRechts.Visibility = Wirksam?.RandRechts == true ? Visibility.Visible : Visibility.Collapsed;
        // 1.187 Old Robert: Zeilen, Spaltenkopf und großes Datum so hoch wie im Excel
        Plan.MinRowHeight = Wirksam?.ZeilenMindesthoehe ?? 0;
        Plan.ColumnHeaderHeight = Wirksam?.KopfHoehe ?? double.NaN;
        double? tagGroesse = Wirksam?.TagKopfGroesse;
        Resources["TagKopfGroesse"] = tagGroesse ?? 26.0;
        Resources["TagKopfLangRand"] = tagGroesse != null ? new Thickness(0) : new Thickness(0, 4, 0, 4);
        AusrichtungSetzen();
        KopfTextSetzen();          // 1.108
        DesignBreitenSetzen();     // 1.115
        DickeLinienSetzen();       // 1.117
        ExcelMarkierungSetzen();   // 1.101
        EckbildSetzen();           // 1.102
        RandSchattenSetzen();      // 1.127
        MenuebandSetzen();         // 1.189 (HauptFenster.Menueband.cs)
        Resources["GruppenAbstand"] = Math.Max(1, Wirksam?.GruppenAbstand ?? 0);   // 1.190
        if (IsLoaded) { FuellerAnpassen(); TagRandPlanen(); }
    }

    /// <summary>Farbe mit Schwarz mischen (anteil 0..1).</summary>
    private static Brush Dunkler(string farbe, double anteil)
    {
        var c = (Farbumwandler.Pinsel(farbe) as SolidColorBrush)?.Color ?? Colors.Gray;
        byte M(byte w) => (byte)Math.Round(w * (1 - anteil));
        var p = new SolidColorBrush(Color.FromRgb(M(c.R), M(c.G), M(c.B)));
        p.Freeze();
        return p;
    }

    /// <summary>Der Knopf der aktuellen Stufe bekommt einen orangen Rand (wie "ausgewählt").</summary>
    private void KontrastKnoepfeMarkieren()
    {
        foreach (var k in KontrastKnoepfe.Children.OfType<Button>())
        {
            bool aktiv = k.Tag is string t && t == _kontrast.ToString();
            if (aktiv) { k.BorderBrush = AktivSchrift; k.BorderThickness = new Thickness(2); }
            else { k.ClearValue(BorderBrushProperty); k.ClearValue(BorderThicknessProperty); }
        }
    }
    /// <summary>
    /// Zahnrad › „Größe und Kontrast“ (Bericht Bedienbarkeit Punkt 6): dieselben Stufen wie die Knöpfe im
    /// Rechtsklick, hier als Haken-Punkte, damit man sie auch ohne markierte Zelle findet.
    /// </summary>
    private MenuItem GroesseKontrastMenue()
    {
        var haupt = new MenuItem { Header = "Größe und Kontrast" };
        string[] groessen = { "Normale Größe", "Große Ansicht 1 (120 %)", "Große Ansicht 2 (140 %)", "Große Ansicht 3 (165 %)" };
        string[] kontraste = { "Kontrast normal", "Kontrast 1: Linien dunkler", "Kontrast 2: Linien dunkler und fetter", "Kontrast 3: dazu Hintergründe heller" };
        for (int i = 0; i < groessen.Length; i++)
        {
            int stufe = i;
            var p = new MenuItem { Header = groessen[i], IsCheckable = true, IsChecked = _blindStufe == i };
            p.Click += (_, _) => { BlindfischSetzen(stufe); AnsichtSpeichern(); };
            haupt.Items.Add(p);
        }
        haupt.Items.Add(new Separator());
        for (int i = 0; i < kontraste.Length; i++)
        {
            int stufe = i;
            var p = new MenuItem { Header = kontraste[i], IsCheckable = true, IsChecked = _kontrast == i };
            p.Click += (_, _) => { KontrastSetzen(stufe); AnsichtSpeichern(); };
            haupt.Items.Add(p);
        }
        return haupt;
    }
    /// <summary>
    /// 1.723 (Bericht Bedienbarkeit, Punkt 14): Ist beim Start der Windows-Kontrastmodus an, einmal fragen, ob das
    /// Design „Maulwurf dunkel“ (große, klare Schrift, hell auf dunkel) passt. Gemerkt wird je PC in einer kleinen Datei,
    /// damit die Frage nicht bei jedem Start kommt. VBA-Vergleich: If Application.HighContrast Then MsgBox … (einmalig per Registry-Flag).
    /// </summary>
    private void KontrastmodusAnbieten()
    {
        if (!IstHauptfenster || !SystemParameters.HighContrast || _design == "Maulwurf dunkel") return;
        string merk = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wochenplaner", "kontrastmodus_gefragt.txt");
        try
        {
            if (System.IO.File.Exists(merk)) return;
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(merk)!);
            System.IO.File.WriteAllText(merk, DateTime.Now.ToString("dd.MM.yyyy HH:mm"));
        }
        catch (Exception) { return; }   // lieber nicht fragen als bei jedem Start
        var wahl = Meldung.Show(this, "In Windows ist der Kontrastmodus an. Soll der Planer das Design „Maulwurf dunkel“ nehmen?\n\n" +
                                      "Große, klare Schrift, hell auf dunkel. Zurück geht es jederzeit über Zahnrad › Designs.",
                                "Kontrastmodus", MessageBoxButton.YesNo, MessageBoxImage.Question, new[] { "Maulwurf dunkel nehmen", "So lassen" });
        if (wahl != MessageBoxResult.Yes || KomplettDesigns.Finde("Maulwurf dunkel") is not { } kd) return;
        _eigen = null;
        DesignAnwenden(kd.Name);
        KontrastSetzen(_kontrast);
        NeuLaden(weitersagen: false);
        RahmenSetzen(kd.Werte.Rahmen ?? _rahmen, speichern: true);
        AnsichtSpeichern();
    }
}
