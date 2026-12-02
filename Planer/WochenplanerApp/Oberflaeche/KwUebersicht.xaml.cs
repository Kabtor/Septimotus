// =====================================================================
//  KwUebersicht.xaml.cs – füllt die Liste und meldet die gewählte Woche
// =====================================================================
//  VBA-Vergleich: UserForm_Initialize füllt die ListBox, ListBox1_DblClick
//  springt. Statt "Sheets(Blattname).Activate" gibt das Fenster hier nur
//  zurück, welcher Montag gewählt wurde; das Hauptfenster zeigt die Woche.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class KwUebersicht : Window
{
    /// <summary>Der Montag der gewählten Woche (nach "Springe zu").</summary>
    public DateOnly? GewaehlterMontag { get; private set; }

    /// <param name="von">erster Tag der Liste</param>
    /// <param name="bis">letzter Tag der Liste</param>
    /// <param name="angezeigt">diese Woche ist beim Öffnen markiert</param>
    /// <param name="heute">diese Woche steht fett</param>
    public KwUebersicht(DateOnly von, DateOnly bis, DateOnly angezeigt, DateOnly heute)
    {
        InitializeComponent();

        DateOnly heuteMontag = Datumshilfe.Montag(heute);
        DateOnly angezeigtMontag = Datumshilfe.Montag(angezeigt);
        ListBoxItem? markiert = null;

        for (DateOnly montag = Datumshilfe.Montag(von); montag <= bis; montag = montag.AddDays(7))
        {
            var (kw, jahr) = Datumshilfe.Kalenderwoche(montag);

            // Wie die Blattnamen im alten Planer: im laufenden Jahr nur die KW ("48"),
            // sonst mit Jahr davor ("27-1" = KW 1 im Jahr 2027)
            string name = jahr == heute.Year ? $"{kw}" : $"{jahr % 100:00}-{kw}";

            var eintrag = new ListBoxItem
            {
                Content = $"{Datumshilfe.Anzeige(montag)} - {name}",
                Tag = montag,     // Tag = "Ablage": welcher Montag gehört zur Zeile
                FontWeight = montag == heuteMontag ? FontWeights.Bold : FontWeights.Normal
            };
            Liste.Items.Add(eintrag);
            if (montag == angezeigtMontag) markiert = eintrag;
        }

        // Angezeigte Woche markieren und in die Mitte holen, sobald das Fenster steht
        if (markiert != null)
        {
            Liste.SelectedItem = markiert;
            Loaded += (_, _) =>
            {
                Liste.ScrollIntoView(markiert);
                markiert.Focus();
            };
        }
    }

    /// <summary>Ein Klick auf eine Zeile springt sofort (in Excel war es ein Doppelklick).</summary>
    private void Liste_Klick(object sender, MouseButtonEventArgs e)
    {
        // ContainerFromElement findet die Zeile, in der geklickt wurde (oder null,
        // z. B. bei einem Klick auf die Bildlaufleiste)
        if (ItemsControl.ContainerFromElement(Liste, (DependencyObject)e.OriginalSource) is ListBoxItem zeile)
        {
            Liste.SelectedItem = zeile;
            Uebernehmen();
        }
    }

    /// <summary>Enter springt in die markierte Woche.</summary>
    private void Liste_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            Uebernehmen();
            e.Handled = true;
        }
    }

    /// <summary>Titelleiste dunkel wie im Hauptfenster.</summary>
    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        DunkleTitelleiste.Anwenden(this);
    }

    private void Uebernehmen()
    {
        if (Liste.SelectedItem is ListBoxItem { Tag: DateOnly montag })
        {
            GewaehlterMontag = montag;
            Schliessen();          // das Hauptfenster springt im Ereignis "Closed" hin
        }
    }

    // -----------------------------------------------------------------
    //  Schließen, sobald man woanders hinklickt.
    //  Das Fenster ist dafür nicht mehr "modal" (ShowDialog), sondern ein
    //  normales Fenster (Show). Ein modales Fenster sperrt das Hauptfenster,
    //  dann käme der Klick daneben gar nicht an.
    //  "Deactivated" meldet: ein anderes Fenster ist jetzt vorne.
    //  VBA-Vergleich: UserForm mit .Show vbModeless und Unload Me.
    // -----------------------------------------------------------------
    private bool _schliesstSchon;

    private void Fenster_Deaktiviert(object? sender, EventArgs e) => Schliessen();

    private void Abbrechen_Click(object sender, RoutedEventArgs e) => Schliessen();

    private void Fenster_Taste(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape) { Schliessen(); e.Handled = true; }
    }

    /// <summary>Auch beim Schließen über das X oben rechts merken, dass es schon zugeht.</summary>
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        _schliesstSchon = true;
        base.OnClosing(e);
    }

    /// <summary>Schließt genau einmal (Close während des Schließens wäre ein Fehler).</summary>
    private void Schliessen()
    {
        if (_schliesstSchon) return;
        _schliesstSchon = true;
        Close();
    }
}
