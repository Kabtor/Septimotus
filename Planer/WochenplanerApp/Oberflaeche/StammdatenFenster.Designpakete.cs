// =====================================================================
//  StammdatenFenster.Designpakete.cs – Designs im Reiter "Erweiterungen"
// =====================================================================
//  Etappe 2b: Komplett-Designs sowie Rahmen und Knöpfe als Dateien.
//    * Einspielen: eine .plandesign- oder .planpaket-Datei in die Datenbank.
//    * Freigeben/Sperren, Entfernen, Als Datei speichern.
//    * Paket zusammenstellen: vorhandene Designs ankreuzen und als Datei
//      speichern oder gleich einspielen.
//  Anders als Plugins wirken Designs sofort in diesem Planer (sie sind
//  nur Daten, kein Programmcode); bei anderen beim nächsten Start.
//  Aufbau der Datei: DesignPakete.cs.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Abschnitt "Designs für alle" im Reiter Erweiterungen.</summary>
    private void DesignAbschnitt(StackPanel inhalt, bool darf)
    {
        inhalt.Children.Add(Ueberschrift("Designs für alle"));
        inhalt.Children.Add(Hinweis("Komplett-Designs sowie Rahmen und Knöpfe als Datei (.plandesign) oder als Paket mit " +
                                    "mehreren Designs (.planpaket). Freigegebene Designs erscheinen bei allen in der Design-Auswahl, " +
                                    "hier sofort, bei anderen beim nächsten Start. Ein Design mit demselben Namen wie ein " +
                                    "eingebautes ersetzt das eingebaute.", 13));
        var knoepfe = new WrapPanel();
        var einspielen = Knopf("Design oder Paket einspielen …", () => { if (DesignEinspielen()) ErweiterungenNeuBauen(); },
            "Eine .plandesign- oder .planpaket-Datei in die Datenbank laden und für alle freigeben.");
        einspielen.IsEnabled = darf;
        knoepfe.Children.Add(einspielen);
        knoepfe.Children.Add(Knopf("Paket zusammenstellen …", () => { if (PaketZusammenstellen(darf)) ErweiterungenNeuBauen(); },
            "Vorhandene Designs ankreuzen und als Datei speichern (zum Weitergeben) oder einspielen."));
        var reihenfolge = Knopf("Reihenfolge festlegen …", DesignReihenfolge,
            "In welcher Reihenfolge die Designs bei allen in der Design-Auswahl stehen.");
        reihenfolge.IsEnabled = darf;
        knoepfe.Children.Add(reihenfolge);
        inhalt.Children.Add(knoepfe);

        var pakete = _db.HatErweiterungen ? Sicher(() => _db.LadeErweiterungen("design")) ?? new() : new();
        if (_db.HatErweiterungen && pakete.Count == 0)
            inhalt.Children.Add(Hinweis("Es sind keine Design-Pakete eingespielt. Es gelten nur die eingebauten Designs.", 13));
        foreach (var e in pakete)
            inhalt.Children.Add(DesignKasten(e, darf));
    }

    /// <summary>Ein Design-Paket aus der Datenbank: Freigabe, Inhalt, Knöpfe.</summary>
    private FrameworkElement DesignKasten(Erweiterung e, bool darf)
    {
        var kasten = new StackPanel { Margin = new Thickness(0, 4, 0, 10) };
        var haken = Haken($"{e.Name}" + (e.Version != null ? $"  (Stand {e.Version})" : "") + "  – für alle freigegeben", e.Aktiv,
                          darf ? "Haken weg = bei niemandem mehr anzeigen" : "Nur mit dem Recht „Erweiterungen verwalten“");
        haken.FontWeight = FontWeights.SemiBold;
        haken.IsEnabled = darf;
        haken.Click += (_, _) =>
        {
            bool an = haken.IsChecked == true;
            if (!Sicher(() => _db.ErweiterungFreigeben(e.Id, an))) { haken.IsChecked = !an; return; }
            Gespeichert();
            DesignPakete.Laden(_db, neu: true);
            Meldung.Show(this, $"„{e.Name}“ ist {(an ? "für alle freigegeben" : "gesperrt")}. Hier gilt das sofort " +
                               "(Design-Auswahl neu öffnen), bei anderen beim nächsten Start.",
                         "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
        };
        kasten.Children.Add(haken);
        if (e.Beschreibung != null) kasten.Children.Add(Hinweis(e.Beschreibung, 13));

        DesignPaket? paket = null;
        try { paket = DesignPakete.Lesen(_db.ErweiterungInhalt(e.Id) ?? Array.Empty<byte>()); }
        catch (Exception f)
        {
            var kaputt = Hinweis("Inhalt nicht lesbar: " + Fehlerprotokoll.VerstaendlichKurz(f));
            kaputt.Foreground = Brushes.IndianRed;
            kasten.Children.Add(kaputt);
        }
        if (paket != null)
        {
            if (paket.KomplettNamen.Any()) kasten.Children.Add(Hinweis("Komplett-Designs: " + string.Join(", ", paket.KomplettNamen), 13));
            if (paket.RahmenNamen.Any()) kasten.Children.Add(Hinweis("Rahmen und Knöpfe: " + string.Join(", ", paket.RahmenNamen), 13));
            if (paket.Bilder.Count > 0) kasten.Children.Add(Hinweis("Bilder: " + string.Join(", ", paket.Bilder.Keys)));
        }
        kasten.Children.Add(Hinweis($"Herausgeber: {e.Herausgeber ?? "–"}   ·   Datei: {e.DateiName}"));
        kasten.Children.Add(Hinweis($"Eingespielt von {e.EingespieltVon ?? "–"}" +
                                    (e.EingespieltAm is DateTime am ? $" am {am:dd.MM.yyyy HH:mm}" : "") +
                                    $"   ·   Prüfsumme: {e.Pruefsumme[..16]}…"));

        var zeile = new WrapPanel();
        zeile.Children.Add(Knopf("Als Datei speichern …", () =>
        {
            var dialog = new Microsoft.Win32.SaveFileDialog { FileName = e.DateiName, Filter = DesignPakete.DateiFilter };
            if (dialog.ShowDialog(this) != true) return;
            Sicher(() => File.WriteAllBytes(dialog.FileName, _db.ErweiterungInhalt(e.Id) ?? Array.Empty<byte>()));
        }));
        if (darf)
            zeile.Children.Add(Knopf("Entfernen …", () =>
            {
                if (!FrageMit("Entfernen", $"„{e.Name}“ ganz aus der Datenbank entfernen?\n\nDie Designs darin fehlen dann bei allen. " +
                           "Wer eins davon gewählt hat, bekommt das Standard-Design. Nur sperren geht auch über den Haken.",
                           "Erweiterungen")) return;
                if (!Sicher(() => _db.ErweiterungEntfernen(e.Id))) return;
                Gespeichert();
                DesignPakete.Laden(_db, neu: true);
                ErweiterungenNeuBauen();
            }));
        kasten.Children.Add(zeile);
        return kasten;
    }

    /// <summary>Datei auswählen, prüfen, Inhalt zeigen und einspielen. true = eingespielt.</summary>
    private bool DesignEinspielen()
    {
        var dialog = new Microsoft.Win32.OpenFileDialog { Title = "Design oder Paket einspielen", Filter = DesignPakete.DateiFilter };
        if (dialog.ShowDialog(this) != true) return false;
        byte[] inhalt;
        DesignPaket p;
        try
        {
            inhalt = File.ReadAllBytes(dialog.FileName);
            p = DesignPakete.Lesen(inhalt);
        }
        catch (Exception f)
        {
            Fehler(new InvalidOperationException("Diese Datei lässt sich nicht als Design einspielen:\n\n" + Fehlerprotokoll.Verstaendlich(f)));
            return false;
        }
        return DesignPaketEinspielen(p, inhalt, Path.GetFileName(dialog.FileName));
    }

    /// <summary>Gelesenes Paket nach Rückfrage einspielen und sofort laden.</summary>
    private bool DesignPaketEinspielen(DesignPaket p, byte[] inhalt, string datei)
    {
        var eingebautK = KomplettDesigns.Alle.Where(k => DesignPakete.Paket(k.Name, rahmen: false) == null).Select(k => k.Name).ToHashSet();
        var eingebautR = Rahmenfarben.Alle.Where(r => DesignPakete.Paket(r.Name, rahmen: true) == null).Select(r => r.Name).ToHashSet();
        var ersetzt = p.KomplettNamen.Where(eingebautK.Contains).Concat(p.RahmenNamen.Where(eingebautR.Contains)).Distinct().ToList();
        bool gibtEs = (_db.LadeErweiterungen("design")).Any(x => x.DateiName.Equals(datei, StringComparison.OrdinalIgnoreCase));
        string text = $"{p.Name}" + (p.Herausgeber != null ? $"\nHerausgeber: {p.Herausgeber}" : "") +
                      (p.Beschreibung != null ? $"\n{p.Beschreibung}" : "") + "\n\n" +
                      (p.KomplettNamen.Any() ? "Komplett-Designs: " + string.Join(", ", p.KomplettNamen) + "\n" : "") +
                      (p.RahmenNamen.Any() ? "Rahmen und Knöpfe: " + string.Join(", ", p.RahmenNamen) + "\n" : "") +
                      (p.Bilder.Count > 0 ? $"Bilder: {p.Bilder.Count}\n" : "") +
                      $"\nDatei: {datei}\nPrüfsumme: {PlanerDatenbank.Pruefsumme(inhalt)[..16]}…\n\n" +
                      (gibtEs ? "Ein Paket mit diesem Dateinamen gibt es schon. Es wird ersetzt.\n\n" : "") +
                      (ersetzt.Count > 0 ? "Diese eingebauten Designs werden ersetzt: " + string.Join(", ", ersetzt) + "\n\n" : "") +
                      "Einspielen und für alle freigeben?";
        if (!FrageMit("Einspielen", text, "Design einspielen")) return false;
        if (!Sicher(() => _db.ErweiterungEinspielen("design", p.Name, p.Version, p.Herausgeber, p.Beschreibung,
                                                    datei, inhalt, aktiv: true, BenutzerId))) return false;
        Gespeichert();
        DesignPakete.Laden(_db, neu: true);
        Meldung.Show(this, $"„{p.Name}“ ist eingespielt und für alle freigegeben. Hier steht es sofort in der Design-Auswahl, " +
                           "bei anderen nach dem nächsten Start.",
                     "Erweiterungen", MessageBoxButton.OK, MessageBoxImage.Information);
        return true;
    }

    /// <summary>
    /// Fenster zum Zusammenstellen: Designs ankreuzen, Name eingeben, als Datei speichern
    /// oder (mit Recht) gleich einspielen. true = eingespielt.
    /// </summary>
    private bool PaketZusammenstellen(bool darf)
    {
        var fenster = new Window
        {
            Title = "Design-Paket zusammenstellen", Width = 720, Height = 640, ShowInTaskbar = false, Owner = this,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        Wischen.Einschalten(fenster);   // Bildlauf mit dem Finger
        fenster.SourceInitialized += (_, _) => Rahmenfarben.Titelleiste(fenster, anders: true);

        var name = Textfeld("", 100);
        var beschreibung = Textfeld("", 1000);
        var herausgeber = Textfeld("", 200);
        var komplettHaken = new List<(CheckBox Haken, KomplettDesign Design)>();
        var rahmenHaken = new List<(CheckBox Haken, Rahmenstil Stil)>();

        string Herkunft(string? paket) => paket == null ? "" : $"  (aus „{paket}“)";
        var liste = new StackPanel();
        liste.Children.Add(Ueberschrift("Komplett-Designs"));
        liste.Children.Add(Hinweis("Zu jedem Komplett-Design kommen seine Rahmen und Knöpfe automatisch mit."));
        foreach (var k in KomplettDesigns.Alle)
        {
            var h = Haken(k.Name + (k.Gruppe != null ? $"  [{k.Gruppe}]" : "") + Herkunft(DesignPakete.Paket(k.Name, false)), tipp: k.Beschreibung);
            komplettHaken.Add((h, k));
            liste.Children.Add(h);
        }
        liste.Children.Add(Ueberschrift("Rahmen und Knöpfe"));
        foreach (var r in Rahmenfarben.Alle)
        {
            var h = Haken(r.Name + (r.Gruppe != null ? $"  [{r.Gruppe}]" : "") + Herkunft(DesignPakete.Paket(r.Name, true)));
            rahmenHaken.Add((h, r));
            liste.Children.Add(h);
        }

        DesignPaket? Bauen()
        {
            var k = komplettHaken.Where(x => x.Haken.IsChecked == true).Select(x => x.Design).ToList();
            var r = rahmenHaken.Where(x => x.Haken.IsChecked == true).Select(x => x.Stil).ToList();
            if (k.Count + r.Count == 0)
            {
                Fehler(new InvalidOperationException("Bitte mindestens ein Design ankreuzen."));
                return null;
            }
            string n = name.Text.Trim();
            if (n.Length == 0) n = k.Count + r.Count == 1 ? (k.FirstOrDefault()?.Name ?? r[0].Name) : "Design-Paket";
            return DesignPakete.Zusammenstellen(n, beschreibung.Text.Trim() is { Length: > 0 } b ? b : null,
                                                herausgeber.Text.Trim() is { Length: > 0 } h ? h : null, k, r);
        }
        string DateiName(DesignPaket p)
        {
            string sicher = string.Concat(p.Name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
            return sicher + (p.Designs.Count(d => d.Art == "komplett") <= 1 && p.Designs.Count <= 2
                             ? DesignPakete.EndungEinzeln : DesignPakete.EndungPaket);
        }

        bool eingespielt = false;
        var speichern = Knopf("Als Datei speichern …", () =>
        {
            if (Bauen() is not { } p) return;
            var dialog = new Microsoft.Win32.SaveFileDialog { FileName = DateiName(p), Filter = DesignPakete.DateiFilter };
            if (dialog.ShowDialog(fenster) != true) return;
            if (Sicher(() => File.WriteAllBytes(dialog.FileName, DesignPakete.Speichern(p))))
                Meldung.Show(fenster, $"Gespeichert: {dialog.FileName}\n\n{p.Designs.Count} Designs, {p.Bilder.Count} Bilder.",
                             "Design-Paket", MessageBoxButton.OK, MessageBoxImage.Information);
        }, "Zum Weitergeben oder Aufheben. Einspielen geht später über „Design oder Paket einspielen“.");
        var einspielen = Knopf("Gleich einspielen …", () =>
        {
            if (Bauen() is not { } p) return;
            if (DesignPaketEinspielen(p, DesignPakete.Speichern(p), DateiName(p))) { eingespielt = true; fenster.Close(); }
        }, "In die Datenbank laden und für alle freigeben.");
        einspielen.IsEnabled = darf;
        var schliessen = Knopf("Schließen", fenster.Close);

        var formular = new Grid { Margin = new Thickness(0, 0, 0, 8) };
        formular.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(120) });
        formular.ColumnDefinitions.Add(new ColumnDefinition());
        void Zeile(string text, Control feld)
        {
            int i = formular.RowDefinitions.Count;
            formular.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var t = new TextBlock { Text = text, Foreground = _schrift, FontSize = 13, VerticalAlignment = VerticalAlignment.Center };
            feld.Margin = new Thickness(0, 2, 0, 2);
            Grid.SetRow(t, i); Grid.SetRow(feld, i); Grid.SetColumn(feld, 1);
            formular.Children.Add(t); formular.Children.Add(feld);
        }
        Zeile("Name", name);
        Zeile("Beschreibung", beschreibung);
        Zeile("Herausgeber", herausgeber);

        var unten = new WrapPanel { Margin = new Thickness(0, 10, 0, 0) };
        unten.Children.Add(speichern);
        unten.Children.Add(einspielen);
        unten.Children.Add(schliessen);

        var aussen = new DockPanel { Margin = new Thickness(14) };
        DockPanel.SetDock(formular, Dock.Top);
        DockPanel.SetDock(unten, Dock.Bottom);
        aussen.Children.Add(formular);
        aussen.Children.Add(unten);
        aussen.Children.Add(new ScrollViewer { Content = liste, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        fenster.Content = aussen;
        fenster.ShowDialog();
        return eingespielt;
    }

    /// <summary>
    /// Reihenfolge der Designs für alle festlegen (Einstellungen design_reihenfolge und
    /// rahmen_reihenfolge_1, _2 ..., Namen mit "|" getrennt). Die Designs stehen als Kacheln da wie im
    /// Designs-Fenster und werden mit der Maus an ihren Platz gezogen. Nicht genannte Designs
    /// kommen danach in der Reihenfolge ab Werk.
    /// VBA-Vergleich: wie Zeilen in Excel per Ziehen umsortieren und die Liste am Ende in eine Zelle schreiben.
    /// </summary>
    private void DesignReihenfolge()
    {
        var fenster = new Window
        {
            Title = "Reihenfolge der Designs", Width = 1000, Height = 720, ShowInTaskbar = false, Owner = this,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Background = (Brush)Application.Current.FindResource("LeisteHintergrund")
        };
        fenster.SourceInitialized += (_, _) => Rahmenfarben.Titelleiste(fenster, anders: true);

        var komplett = KomplettDesigns.Alle.Where(k => k.Gruppe == null).Select(k => k.Name).ToList();
        var rahmen = Rahmenfarben.Alle.Where(r => r.Gruppe == null).Select(r => r.Name).ToList();
        bool zeigtKomplett = true;
        List<string> Aktuell() => zeigtKomplett ? komplett : rahmen;

        var auswahl = new ComboBox { Margin = new Thickness(0, 0, 0, 8), FontSize = 13, HorizontalAlignment = HorizontalAlignment.Left, MinWidth = 220 };
        auswahl.Items.Add("Komplett-Designs");
        auswahl.Items.Add("Rahmen und Knöpfe");
        auswahl.SelectedIndex = 0;
        var kacheln = new WrapPanel { AllowDrop = true, Background = Brushes.Transparent };
        var rollen = new ScrollViewer { Content = kacheln, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };

        // Eine Kachel wie im Designs-Fenster (Leistenfarbe, Name, bei Komplett-Designs die Tagesfarben)
        Border Kachel(string name)
        {
            var inhalt = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            Rahmenstil stil;
            Brush oben;
            if (zeigtKomplett && KomplettDesigns.Alle.FirstOrDefault(k => k.Name == name) is { } kd)
            {
                stil = Rahmenfarben.Alle.FirstOrDefault(r => r.Name == kd.Werte.Rahmen) ?? Rahmenfarben.Alle[0];
                oben = KomplettDesigns.KopfPinsel(kd.Werte) ?? Farbumwandler.Pinsel(kd.Werte.Kopf ?? stil.Akzent) ?? Brushes.Gray;
                inhalt.Children.Add(new TextBlock { Text = name, FontSize = 12, HorizontalAlignment = HorizontalAlignment.Center,
                                                    Foreground = Farbumwandler.Pinsel(stil.Schrift), TextTrimming = TextTrimming.CharacterEllipsis });
                var tage = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 5, 0, 0) };
                foreach (var t in new[] { "farbe_montag", "farbe_dienstag", "farbe_mittwoch", "farbe_donnerstag", "farbe_freitag", "farbe_samstag", "farbe_sonntag" })
                    tage.Children.Add(new Border { Width = 10, Height = 6, Margin = new Thickness(1, 0, 1, 0),
                                                   Background = Farbumwandler.Pinsel(kd.Werte.Farben.GetValueOrDefault(t, "#FFFFFF")) });
                inhalt.Children.Add(tage);
            }
            else
            {
                stil = Rahmenfarben.Alle.FirstOrDefault(r => r.Name == name) ?? Rahmenfarben.Alle[0];
                oben = Farbumwandler.Pinsel(stil.Akzent) ?? Brushes.Gray;
                inhalt.Children.Add(new TextBlock { Text = name, FontSize = 12, HorizontalAlignment = HorizontalAlignment.Center,
                                                    Foreground = Farbumwandler.Pinsel(stil.Schrift), TextTrimming = TextTrimming.CharacterEllipsis });
                inhalt.Children.Add(new Border { Height = 5, Width = 60, Margin = new Thickness(0, 5, 0, 0), CornerRadius = new CornerRadius(2),
                                                 Background = Farbumwandler.Pinsel(stil.Knopf), BorderBrush = Farbumwandler.Pinsel(stil.Akzent),
                                                 BorderThickness = new Thickness(0, 0, 0, 2) });
            }
            return new Border
            {
                Width = 150, Height = 56, Margin = new Thickness(0, 0, 6, 6), Tag = name, Child = inhalt,
                Background = Farbumwandler.Pinsel(stil.Leiste), BorderBrush = oben, BorderThickness = new Thickness(0, 4, 0, 0),
                Cursor = System.Windows.Input.Cursors.SizeAll, ToolTip = name + "\n\nMit der Maus an den gewünschten Platz ziehen."
            };
        }

        void Fuellen()
        {
            kacheln.Children.Clear();
            foreach (var n in Aktuell()) kacheln.Children.Add(Kachel(n));
        }
        auswahl.SelectionChanged += (_, _) => { zeigtKomplett = auswahl.SelectedIndex == 0; Fuellen(); };

        // ---- Ziehen mit der Maus ----
        // Maus gedrückt auf einer Kachel: merken. Bewegt sie sich ein Stück, beginnt das Ziehen.
        // Beim Loslassen wird die Kachel vor (linke Hälfte) oder hinter (rechte Hälfte) der Zielkachel eingefügt.
        Point? start = null;
        Border? gezogen = null;
        Border? ziel = null;
        Brush? zielRandAlt = null;
        Thickness zielDickeAlt = default;
        var markierung = Rahmenfarben.Pinsel("AktivFarbe");

        Border? KachelUnter(DependencyObject? d)
        {
            while (d != null && !(d is Border b && b.Tag is string && b.Parent == kacheln))
                d = VisualTreeHelper.GetParent(d);
            return d as Border;
        }
        void ZielZuruecksetzen()
        {
            if (ziel == null) return;
            ziel.BorderBrush = zielRandAlt;
            ziel.BorderThickness = zielDickeAlt;
            ziel = null;
        }
        kacheln.PreviewMouseLeftButtonDown += (_, e) =>
        {
            gezogen = KachelUnter(e.OriginalSource as DependencyObject);
            start = gezogen != null ? e.GetPosition(kacheln) : null;
        };
        kacheln.PreviewMouseMove += (_, e) =>
        {
            if (start == null || gezogen == null || e.LeftButton != System.Windows.Input.MouseButtonState.Pressed) return;
            var weg = e.GetPosition(kacheln) - start.Value;
            if (Math.Abs(weg.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(weg.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            start = null;
            gezogen.Opacity = 0.4;
            DragDrop.DoDragDrop(gezogen, (string)gezogen.Tag, DragDropEffects.Move);
            if (gezogen != null) gezogen.Opacity = 1;
            ZielZuruecksetzen();
        };
        kacheln.DragOver += (_, e) =>
        {
            e.Effects = DragDropEffects.Move;
            e.Handled = true;
            var ueber = KachelUnter(e.OriginalSource as DependencyObject);
            if (ueber != ziel)
            {
                ZielZuruecksetzen();
                if (ueber != null && ueber != gezogen)
                {
                    ziel = ueber; zielRandAlt = ueber.BorderBrush; zielDickeAlt = ueber.BorderThickness;
                }
            }
            if (ziel != null)
            {
                // dicker Strich links oder rechts zeigt, wo die Kachel landet
                bool rechts = e.GetPosition(ziel).X > ziel.ActualWidth / 2;
                ziel.BorderBrush = markierung;
                ziel.BorderThickness = rechts ? new Thickness(0, 0, 5, 0) : new Thickness(5, 0, 0, 0);
            }
            // am Rand automatisch weiterrollen
            double y = e.GetPosition(rollen).Y;
            if (y < 30) rollen.ScrollToVerticalOffset(rollen.VerticalOffset - 12);
            else if (y > rollen.ActualHeight - 30) rollen.ScrollToVerticalOffset(rollen.VerticalOffset + 12);
        };
        kacheln.DragLeave += (_, _) => ZielZuruecksetzen();
        kacheln.Drop += (_, e) =>
        {
            if (e.Data.GetData(typeof(string)) is not string name) return;
            var auf = KachelUnter(e.OriginalSource as DependencyObject);
            bool rechts = auf != null && e.GetPosition(auf).X > auf.ActualWidth / 2;
            ZielZuruecksetzen();
            var l = Aktuell();
            l.Remove(name);
            int platz = auf?.Tag is string zielName && zielName != name ? l.IndexOf(zielName) + (rechts ? 1 : 0) : l.Count;
            l.Insert(Math.Clamp(platz, 0, l.Count), name);
            double offset = rollen.VerticalOffset;
            gezogen = null;
            Fuellen();
            rollen.ScrollToVerticalOffset(offset);
            e.Handled = true;
        };

        // Leere Stücke nur schreiben, wo es die Einstellung schon gibt (sonst entstehen leere Zeilen)
        List<(string, string?)> NurNoetige(IEnumerable<(string Schluessel, string? Wert)> werte)
        {
            var da = _db.LadeEinstellungswerte();
            return werte.Where(w => w.Wert != null || da.ContainsKey(w.Schluessel)).Select(w => (w.Schluessel, w.Wert)).ToList();
        }

        bool gespeichert = false;
        var speichern = Knoepfe.Haupt(Knopf("Für alle speichern", () =>
        {
            if (!Sicher(() => _db.EinstellungenSpeichern(NurNoetige(DesignPakete.FolgeWerte("design_reihenfolge", komplett)
                    .Concat(DesignPakete.FolgeWerte("rahmen_reihenfolge", rahmen)))))) return;
            gespeichert = true;
            fenster.Close();
        }, "Gilt hier sofort, bei den anderen beim nächsten Start."));
        var werk = Knopf("Wie ab Werk", () =>
        {
            if (Meldung.Show(fenster, "Die festgelegte Reihenfolge für alle löschen? Dann gilt wieder die Reihenfolge ab Werk.",
                             "Reihenfolge der Designs", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
            if (!Sicher(() => _db.EinstellungenSpeichern(NurNoetige(DesignPakete.FolgeWerte("design_reihenfolge", null)
                    .Concat(DesignPakete.FolgeWerte("rahmen_reihenfolge", null)))))) return;
            gespeichert = true;
            fenster.Close();
        }, "Festgelegte Reihenfolge entfernen");
        var abbrechen = Knopf("Abbrechen", fenster.Close);

        var unten = new WrapPanel { Margin = new Thickness(0, 10, 0, 0) };
        unten.Children.Add(speichern);
        unten.Children.Add(werk);
        unten.Children.Add(abbrechen);

        var oben = new StackPanel();
        oben.Children.Add(Hinweis("So stehen die Designs bei allen in der Design-Auswahl. Kachel mit der Maus an den " +
                                  "gewünschten Platz ziehen: der farbige Strich zeigt, wo sie landet. " +
                                  "Neue Designs, die später dazukommen, stehen hinten.", 13));
        oben.Children.Add(auswahl);

        var aussen = new DockPanel { Margin = new Thickness(14) };
        DockPanel.SetDock(oben, Dock.Top);
        DockPanel.SetDock(unten, Dock.Bottom);
        aussen.Children.Add(oben);
        aussen.Children.Add(unten);
        aussen.Children.Add(rollen);
        fenster.Content = aussen;
        Fuellen();
        fenster.ShowDialog();

        if (!gespeichert) return;
        Gespeichert();
        DesignPakete.Laden(_db, neu: true);
        Meldung.Show(this, "Die Reihenfolge ist gespeichert. Hier gilt sie sofort (Design-Auswahl neu öffnen), " +
                           "bei den anderen beim nächsten Start.", "Reihenfolge der Designs", MessageBoxButton.OK, MessageBoxImage.Information);
    }
}
