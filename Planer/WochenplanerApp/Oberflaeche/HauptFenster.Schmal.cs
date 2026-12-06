// =====================================================================
//  HauptFenster.Schmal.cs – sehr schmales Fenster: Spalte B weg, Rand dünn
// =====================================================================
//  Wunsch (28.11.2026): Wird der Planer sehr schmal geschoben
//  und brauchen die Spalten B, Name und ID zusammen mehr als 25 % der
//  Breite, dann
//    - wird die Spalte B (Bereitschaft) ausgeblendet. Die Bereitschaft sieht
//      man trotzdem: der Name ist dann rot und fett.
//    - wird der Rand links mit der Tagesfarbe nur noch ein schmaler Strich.
//  Wird das Fenster wieder breiter, kommt beides zurück.
//
//  Gerechnet wird immer mit der VOLLEN Breite (Rand 16 + B + Name + ID),
//  auch wenn B gerade weg ist. Sonst würde B beim Ausblenden sofort wieder
//  "passen" und die Spalte flackerte hin und her.
//
//  VBA-Vergleich: wie in Worksheet_Resize Columns("B").Hidden = True
//  und Columns("A").ColumnWidth = 0.5 setzen.
// =====================================================================

using System.Windows;
using System.Windows.Controls;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    private const double RandSchmal = 4;
    /// <summary>Breite des Farbstreifens links: 16, beim senkrechten Wochentag (Old Robert, 1.89) 30.</summary>
    private double RandBreit => Wirksam?.TagSenkrecht == true ? 43 : 16;   // 1.115: 43 wie Excel-Spalte A (Screenshot 29.11.)   // 1.92: wie Excel Spalte A+B (35 px)
    private const double SchmalAnteil = 0.25;   // 25 % der Breite
    private bool _schmal;

    /// <summary>Rechtsklick › Bereitschaft eintragen/austragen (nur bei ausgeblendeter Spalte B).</summary>
    private void Menue_Bereitschaft(object sender, RoutedEventArgs e)
    {
        if (ZeileAmCursor is { } zeile) DienstUmschalten(zeile);   // wie Doppelklick auf die Dienst-Spalte
    }

    private PlanSpalte? Spalte(string feld) => Plan.Columns.OfType<PlanSpalte>().FirstOrDefault(s => s.Feld == feld);

    /// <summary>Prüft die Breite und schaltet B und den Rand um (aufgerufen von FuellerAnpassen).</summary>
    private void SchmalAnpassen()
    {
        var b = Spalte("Bereitschaft");
        var name = Spalte("Name");
        var id = Spalte("IdNummer");
        if (b == null || name == null || id == null || Plan.ActualWidth <= 0) return;

        static double Breite(DataGridColumn s) => s.ActualWidth > 0 ? s.ActualWidth : s.Width.Value;
        double links = RandBreit + b.Width.Value + Breite(name) + (id.Visibility == Visibility.Visible ? Breite(id) : 0);
        bool schmal = links > SchmalAnteil * Plan.ActualWidth;

        if (schmal != _schmal)
        {
            _schmal = schmal;
            b.Visibility = schmal ? Visibility.Collapsed : Visibility.Visible;
        }
        // Breite des Rands: auch prüfen, wenn sich nur das Design geändert hat (senkrechter Wochentag)
        double rand = _schmal ? RandSchmal : RandBreit;
        if (Math.Abs(SpalteRand.Width.Value - rand) > 0.5 || SpalteRand.MinWidth != rand)
        {
            SpalteRand.MinWidth = SpalteRand.MaxWidth = rand;   // MinWidth/MaxWidth halten den Rand genau so breit
            SpalteRand.Width = new DataGridLength(rand);
            // Die 3D-Kante der Tageszeile beginnt dort, wo der Rand aufhört (siehe TagKopfVorlage)
            Resources["TagKopfKante"] = new Thickness(rand - 2, 0, 0, 0);
        }

        // Der Wochentag in der Tageszeile endet genau am Ende der Namensspalte
        // (bisher fest 184 = Rand 16 + B 24 + Name 150 - 6). Jetzt passend gerechnet,
        // auch wenn die Namensspalte breiter gezogen wurde oder B weg ist.
        double tagBreite = Math.Max(60, SpalteRand.Width.Value + (_schmal ? 0 : b.Width.Value) + Breite(name) - 6);
        if (Resources["TagNameBreite"] is not double alt || Math.Abs(alt - tagBreite) >= 1)
        {
            Resources["TagNameBreite"] = tagBreite;
            MusterLageSetzen();
        }
    }
}
