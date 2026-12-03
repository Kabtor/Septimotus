// =====================================================================
//  StammdatenFenster.Verfuegbar.cs – Grund für "nicht verfügbar" (1.74)
// =====================================================================
//  Unter dem Haken "Verfügbar" (Fahrzeuge, Anhänger/Geräte) steht ein Feld
//  "Grund", das nur aktiv ist, wenn der Haken draußen ist. Darunter steht
//  klein, wer es wann gesetzt hat. Gespeichert wird mit "Speichern".
//  1.76: darunter "ab" und "bis". bis leer = unbegrenzt; ist der Tag nach
//  "bis" erreicht, setzt das Programm beim Start wieder auf verfügbar.
// =====================================================================

using System.Windows;
using System.Windows.Controls;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class StammdatenFenster
{
    /// <summary>Wer gerade angemeldet ist (für „gesetzt von“). Setzt das Hauptfenster.</summary>
    public int? BenutzerId { get; init; }

    // ---- 1.269: Was nur Administratoren dürfen ---------------------------
    /// <summary>Rolle, die nur ein Administrator vergeben oder wegnehmen darf.</summary>
    internal const string AdminRolle = "Administrator";
    /// <summary>Rechte, die nur ein Administrator einer Rolle geben oder nehmen darf.</summary>
    internal static readonly string[] AdminRechte = { "benutzer_wechseln", "erweiterungen" };
    /// <summary>
    /// Darf die Rolle Administrator und die Admin-Rechte ändern: wer selbst das Recht 'erweiterungen'
    /// hat, oder (nur solange es noch keinen Administrator gibt) wer Rollen vergeben darf.
    /// 1.283: nicht mehr für die ganze Fensterzeit gemerkt (ein einziger Lesefehler, z. B. „Datenbank gesperrt“,
    /// hat sonst bis zum Schließen „nein“ ergeben). Der Grund für ein Nein steht in AdminGrund.
    /// </summary>
    private bool DarfAdmin()
    {
        AdminGrund = "";
        if (BenutzerId is not int b) { AdminGrund = "Das Programm weiß nicht, wer angemeldet ist (Windows-Kennung keiner Person zugeordnet)."; return false; }
        if (!_darfRollen) { AdminGrund = "Du hast das Recht „rollen_vergeben“ nicht (wird beim Start des Planers geladen)."; return false; }
        try
        {
            if (_db.HatRecht(b, "erweiterungen")) return true;
            if (!_db.GibtEsAdministrator()) return true;
            string wer = Sicher(() => _db.LadeMitarbeiterStamm().FirstOrDefault(m => m.Id == b)?.Anzeigename) ?? "?";
            AdminGrund = $"Angemeldet als „{wer}“ (Id {b}). Diese Person hat heute keine Rolle mit dem Recht „erweiterungen“ " +
                         "(Reiter „Rollen und Rechte“ › Administrator).";
        }
        catch (Exception fehler)
        {
            AdminGrund = "Die Rechte konnten gerade nicht gelesen werden: " + Fehlerprotokoll.Verstaendlich(fehler);
        }
        return false;
    }

    /// <summary>Warum DarfAdmin() zuletzt „nein“ gesagt hat (für die Meldung).</summary>
    private string AdminGrund { get; set; } = "";

    /// <summary>Meldungstext, wenn jemand ohne Admin-Recht die Rolle Administrator vergeben will.</summary>
    private string NurAdminText() => "Die Rolle „Administrator“ darf nur ein Administrator vergeben." +
                                     (AdminGrund.Length > 0 ? "\n\n" + AdminGrund : "");

    /// <summary>Ist das eine Admin-Rolle (hat sie ein Admin-Recht)? Dann ändert sie nur ein Administrator.</summary>
    private bool IstAdminRolle(int rolleId)
    {
        try { return _db.LadeRollenRechte(rolleId).Overlaps(AdminRechte); }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); return false; }
    }

    private sealed class GrundFeld
    {
        public readonly StackPanel Teil = new();
        private readonly TextBox _grund;
        private readonly TextBlock _wer;
        private readonly TextBox _ab, _bis;
        private readonly FrameworkElement _abTeil, _bisTeil;
        private readonly CheckBox _haken;
        private readonly string _tabelle;
        private readonly StammdatenFenster _f;

        public GrundFeld(StammdatenFenster f, Formular formular, CheckBox haken, string tabelle)
        {
            _f = f; _haken = haken; _tabelle = tabelle;
            _grund = f.Textfeld(maxLaenge: 200);
            _grund.ToolTip = "Warum nicht verfügbar? z. B. „Werkstatt bis 05.12.“ oder „TÜV-Prüfung“. Steht im Planer bei der Warnung.";
            _wer = f.Hinweis("", 11);
            _wer.Margin = new Thickness(0, 1, 0, 0);
            Teil.Children.Add(_grund);
            Teil.Children.Add(_wer);
            formular.Zeile("Grund (nicht verfügbar)", Teil, null, 260);
            _ab = f.Textfeld();
            _bis = f.Textfeld();
            _abTeil = formular.Zeile("Nicht verfügbar ab", f.Datumsfeld(_ab),
                                     "leer = ab sofort. Im Planer wird nur an Tagen ab hier gewarnt.", 190);
            _bisTeil = formular.Zeile("Nicht verfügbar bis", f.Datumsfeld(_bis),
                                      "leer = unbegrenzt. Mit Datum: nach diesem Tag wieder automatisch verfügbar.", 190);
            haken.Click += (_, _) => Umschalten();
        }

        private void Umschalten()
        {
            bool nicht = _haken.IsChecked != true;
            _grund.IsEnabled = nicht;
            _abTeil.IsEnabled = nicht;
            _bisTeil.IsEnabled = nicht;
            if (nicht && string.IsNullOrEmpty(_grund.Text)) _grund.Focus();
        }

        /// <summary>Beim Anzeigen eines Eintrags (id null = neu).</summary>
        public void Zeigen(int? id)
        {
            var nv = id is int i ? _f.Sicher(() => _f._db.VerfuegbarkeitLaden(_tabelle, i)) : null;
            _grund.Text = nv?.Grund ?? "";
            _ab.Text = nv?.Ab is { } ab ? Datumshilfe.Anzeige(ab) : "";
            _bis.Text = nv?.Bis is { } bis ? Datumshilfe.Anzeige(bis) : "";
            _wer.Text = nv?.Seit is { } seit
                ? $"gesetzt von {nv.Von ?? "unbekannt"} am {seit:dd.MM.yyyy}"
                : "";
            _wer.Visibility = _wer.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
            Umschalten();
        }

        /// <summary>Nach dem Speichern des Eintrags (in derselben Aktion).</summary>
        public void Speichern(int id)
        {
            bool verfuegbar = _haken.IsChecked == true;
            DateOnly? ab = verfuegbar ? null : _f.DatumVon(_ab, "Nicht verfügbar ab");
            DateOnly? bis = verfuegbar ? null : _f.DatumVon(_bis, "Nicht verfügbar bis");
            _f._db.VerfuegbarkeitSpeichern(_tabelle, id, verfuegbar, _grund.Text, _f.BenutzerId, ab, bis);
            if (verfuegbar) { _ab.Text = ""; _bis.Text = ""; }
        }
    }
}
