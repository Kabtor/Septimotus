// =====================================================================
//  HauptFenster.Verlauf.cs – Änderungen einer Zeile ansehen (1.289)
// =====================================================================
//  Wunsch 04.12.2026: In "Eingetragen von" bleibt alles, wie es ist.
//   * Maus über dem Namen: Tooltip mit den Änderungen dieser Zeile
//     (wann, wer, was, vorher → nachher), neueste zuerst.
//   * Doppelklick auf den Namen: Fenster mit allen Änderungen.
//   * Tooltips im Plan werden mit dem Zoom größer.
//  Die Daten kommen aus PlanerDatenbank.Verlauf.cs.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;
using Wochenplaner.Plan;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>So viele Änderungen zeigt der Tooltip, den Rest das Fenster (Doppelklick).</summary>
    private const int VerlaufImTipp = 12;

    /// <summary>Spalte "Eingetragen von" holt ihren Tooltip hier.</summary>
    private void VerlaufEinrichten()
    {
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>().Where(s => s.Feld == "EingetragenVon"))
            spalte.TippLiefern = VerlaufTipp;
        // 1.681: Erledigt zeigt beim Überfahren, wer den Status gesetzt hat
        foreach (var spalte in Plan.Columns.OfType<PlanSpalte>().Where(s => s.Feld == "Erledigt"))
            spalte.TippLiefern = ErledigtTippLaden;
    }

    /// <summary>Text für den Tooltip (Zeilen, "**" am Anfang = fett, siehe PlanSpalte.Tipp).</summary>
    private string? VerlaufTipp(PlanZeile zeile)
    {
        if (_db == null || zeile.EinsatzId is not int id) return null;
        var verlauf = _db.LadeVerlauf(id, _darfUrlaub);
        if (verlauf.Count == 0) return null;
        var zeilen = new List<string> { "**Änderungen in dieser Zeile (neueste zuerst)" };
        zeilen.AddRange(verlauf.AsEnumerable().Reverse().Take(VerlaufImTipp).Select(VerlaufZeile));
        if (verlauf.Count > VerlaufImTipp) zeilen.Add($"… und {verlauf.Count - VerlaufImTipp} ältere");
        zeilen.Add("Doppelklick: alle Änderungen in einem Fenster");
        return string.Join("\n", zeilen);
    }

    /// <summary>"04.12.2026 16:20  Anwender K.  Tätigkeit: „alt“ → „neu“"</summary>
    private static string VerlaufZeile(VerlaufEintrag v)
    {
        string wann = v.Zeitpunkt == DateTime.MinValue ? "" : v.Zeitpunkt.ToString("dd.MM.yyyy HH:mm");
        return $"{wann}   {v.Wer}   {VerlaufWas(v, 40)}";
    }

    /// <summary>"Tätigkeit: „alt“ → „neu“" (lange Texte gekürzt).</summary>
    private static string VerlaufWas(VerlaufEintrag v, int laenge)
    {
        string K(string? t) => t == null ? "(leer)" : "„" + (t.Length > laenge ? t[..(laenge - 1)] + "…" : t) + "“";
        if (v.Alt == null && v.Neu == null) return v.Feld;
        if (v.Feld.StartsWith("Hervorhebung")) return $"{v.Feld} {v.Neu}";
        if (v.Feld == "Eintrag gelöscht") return $"{v.Feld}: {K(v.Alt)}";
        return $"{v.Feld}: {K(v.Alt)} → {K(v.Neu)}";
    }

    /// <summary>Doppelklick auf "Eingetragen von": Fenster mit allen Änderungen der Zeile.</summary>
    private void VerlaufZeigen(int einsatzId, PlanZeile zeile)
    {
        if (_db == null) return;
        List<VerlaufEintrag> verlauf;
        try { verlauf = _db.LadeVerlauf(einsatzId, _darfUrlaub); }
        catch (Exception f)
        {
            Fehlerprotokoll.Schreiben("Verlauf laden", f);
            Statuszeile.Text = BenutzerText() + "Die Änderungen konnten nicht geladen werden: " + Fehlerprotokoll.VerstaendlichKurz(f);
            return;
        }
        var schrift = (Brush)Application.Current.FindResource("LeisteSchrift");
        var fenster = new Window
        {
            Title = $"Änderungen – {zeile.Name} am {zeile.Datum:dd.MM.yyyy}",
            Owner = this, Width = 900, Height = 520, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund"),
        };
        var gitter = new Grid { Margin = new Thickness(14) };
        foreach (var breite in new[] { 130.0, 150.0, 150.0, 0, 0 })
            gitter.ColumnDefinitions.Add(new ColumnDefinition { Width = breite > 0 ? new GridLength(breite) : new GridLength(1, GridUnitType.Star) });
        void Zelle(int reihe, int spalte, string? text, bool fett = false)
        {
            var t = new TextBlock
            {
                Text = text ?? "", Foreground = schrift, FontSize = 13, TextWrapping = TextWrapping.Wrap,
                FontWeight = fett ? FontWeights.SemiBold : FontWeights.Normal, Margin = new Thickness(0, 2, 12, 4)
            };
            Grid.SetRow(t, reihe); Grid.SetColumn(t, spalte);
            gitter.Children.Add(t);
        }
        gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        string[] koepfe = { "Wann", "Wer", "Was", "Vorher", "Nachher" };
        for (int i = 0; i < koepfe.Length; i++) Zelle(0, i, koepfe[i], fett: true);
        int r = 1;
        foreach (var v in verlauf.AsEnumerable().Reverse())   // neueste zuerst
        {
            gitter.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            Zelle(r, 0, v.Zeitpunkt == DateTime.MinValue ? "" : v.Zeitpunkt.ToString("dd.MM.yyyy HH:mm"));
            Zelle(r, 1, v.Wer);
            Zelle(r, 2, v.Feld);
            Zelle(r, 3, v.Alt);
            Zelle(r, 4, v.Feld.StartsWith("Hervorhebung") ? v.Neu : v.Neu);
            r++;
        }
        if (verlauf.Count == 0) { gitter.RowDefinitions.Add(new RowDefinition()); Zelle(1, 0, "Noch keine Änderungen bekannt."); Grid.SetColumnSpan(gitter.Children[^1], 5); }
        fenster.Content = new ScrollViewer { Content = gitter, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        FensterGroesse.Anpassen(fenster, BlindFaktor);   // im Blindfischmodus größer
        fenster.Show();
    }

    /// <summary>
    /// Tooltips im Plan so groß wie der Zoom (nie kleiner als normal), im Blindfischmodus noch größer.
    /// Ein Stil für alle ToolTips im Plan; bei jeder Zoomstufe ein neuer (eingefrorene Stile kann man nicht ändern).
    /// VBA-Vergleich: wie ActiveWindow.Zoom, das auch die Kommentarfelder mitwachsen lässt.
    /// </summary>
    private void TippGroesseSetzen()
    {
        double faktor = Math.Max(1.0, _zoomProzent / 100.0) * BlindFaktor;
        var stil = new Style(typeof(ToolTip), Application.Current.TryFindResource(typeof(ToolTip)) as Style);
        if (faktor != 1.0) stil.Setters.Add(new Setter(LayoutTransformProperty, new ScaleTransform(faktor, faktor)));
        Plan.Resources[typeof(ToolTip)] = stil;
    }
}
