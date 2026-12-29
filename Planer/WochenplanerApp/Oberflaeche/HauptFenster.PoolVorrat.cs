// =====================================================================
//  HauptFenster.PoolVorrat.cs – Auftragspool im Hintergrund vorladen (1.480)
// =====================================================================
//  Wunsch (08.12.2026): Der Pool brauchte beim Öffnen sehr lange (Ordner auf
//  OneDrive durchsuchen, Plugin-Listen lesen, Pool dreimal aus der Datenbank
//  laden). Jetzt:
//    * 90 Sekunden nach dem Start und dann alle 10 Minuten liest der Planer
//      den Pool still im Hintergrund ein (Ordner + Plugin-Quellen abgleichen,
//      danach die Liste laden) und merkt sie sich ("Vorrat").
//    * Öffnet man den Pool, steht die gemerkte Liste sofort da. Gleichzeitig
//      wird im Hintergrund aufgefrischt; was sich geändert hat, kommt dazu.
//    * Läuft gerade ein Einlesen, wartet das Pool-Fenster auf genau dieses
//      (kein zweites gleichzeitig).
//  Nur wer planen darf; nicht im Übungsmodus, nicht in der Offline-Kopie, nicht nur lesen.
//  VBA-Vergleich: Application.OnTime, das eine Liste in einer versteckten
//  Tabelle vorbereitet; die UserForm zeigt beim Öffnen sofort diese Tabelle.
// =====================================================================

using System.IO;
using System.Windows;
using System.Windows.Threading;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

public partial class HauptFenster
{
    /// <summary>Der zuletzt eingelesene Pool (gilt nur für Datenbank + Abteilung in _poolVorratSchluessel).</summary>
    private static List<PoolAuftrag>? _poolVorrat;
    private static string? _poolVorratSchluessel;
    /// <summary>Wann der Vorrat zuletzt geladen wurde.</summary>
    private static DateTime _poolVorratStand = DateTime.MinValue;
    /// <summary>Wann Ordner/Quellen zuletzt abgeglichen wurden.</summary>
    private static DateTime _poolAbgeglichenUm = DateTime.MinValue;
    /// <summary>Das gerade laufende Einlesen (null = keins). Ergebnis: Meldungen für die Statuszeile.</summary>
    private static Task<string?>? _poolEinlesenLaeuft;
    private static DispatcherTimer? _poolTakt;
    private static readonly TimeSpan PoolVorratAbstand = TimeSpan.FromMinutes(10);

    /// <summary>Gemerkte Liste, wenn sie zu dieser Datenbank/Abteilung gehört.</summary>
    private static List<PoolAuftrag>? PoolVorratFuer(PlanerDatenbank db) =>
        _poolVorrat != null && _poolVorratSchluessel == db.PoolSchluessel ? _poolVorrat : null;

    /// <summary>Takt für das Vorladen einrichten (einmal für das ganze Programm).</summary>
    private void PoolVorratEinrichten()
    {
        if (_poolTakt != null || _db == null) return;
        if (Uebungsmodus.Aktiv || Testmodus.Aktiv || OfflineKopie.Modus || _db.NurLesen) return;
        _poolTakt = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromSeconds(90) };
        _poolTakt.Tick += (_, _) =>
        {
            _poolTakt!.Interval = PoolVorratAbstand;
            // Nur wer planen darf (Plan nicht schreibgeschützt): Monteure lesen den Pool nicht, das spart Datenbank-Last
            var db = Application.Current.Windows.OfType<HauptFenster>().Where(f => !f.Plan.IsReadOnly)
                                .Select(f => f._db).FirstOrDefault(d => d != null);
            if (db == null || db.NurLesen || db.Einstellungen.OfflineGeoeffnet || Verbindungslage.Weg) return;
            if (DateTime.Now - _poolAbgeglichenUm < PoolVorratAbstand) return;   // gerade erst (z. B. vom offenen Fenster)
            _ = PoolEinlesen(db, abgleichen: true);
        };
        _poolTakt.Start();
    }

    /// <summary>
    /// Pool einlesen und als Vorrat merken. abgleichen = Ordner und Plugin-Quellen vorher mit der
    /// Datenbank abgleichen (sonst nur die Liste neu laden). Läuft schon eins, wird darauf gewartet.
    /// Muss im Fenster-Thread aufgerufen werden (die Arbeit selbst läuft im Hintergrund).
    /// </summary>
    private static Task<string?> PoolEinlesen(PlanerDatenbank db, bool abgleichen)
    {
        if (_poolEinlesenLaeuft is { IsCompleted: false } laeuft)
        {
            // Läuft nur ein Laden, aber Abgleichen ist gewünscht: danach abgleichen
            if (abgleichen && !_poolLaeuftMitAbgleich) return Danach(laeuft);
            return laeuft;
        }
        var quellen = abgleichen && !db.NurLesen ? Erweiterungen.Auftraege.PoolQuellen.ToList() : new();
        bool ordner = abgleichen && !db.NurLesen;
        var aufgabe = Task.Run(() => PoolEinlesenArbeit(db, ordner, quellen));
        _poolEinlesenLaeuft = aufgabe;
        _poolLaeuftMitAbgleich = ordner || quellen.Count > 0;
        return aufgabe;

        async Task<string?> Danach(Task<string?> vorher)
        {
            try { await vorher; } catch (Exception) { /* Fehler meldet schon, wer darauf wartet */ }
            return await PoolEinlesen(db, abgleichen: true);
        }
    }
    private static bool _poolLaeuftMitAbgleich;

    /// <summary>1.784: Wie viele Pool-Einlesen gerade laufen (die Offline-Kopie wartet, bis es 0 ist).</summary>
    private static int _poolArbeitLaeuft;
    internal static bool PoolArbeitLaeuft => Volatile.Read(ref _poolArbeitLaeuft) > 0;

    /// <summary>Die eigentliche Arbeit (Hintergrund-Thread, keine Fenster).</summary>
    private static string? PoolEinlesenArbeit(PlanerDatenbank db, bool ordner, List<(string Schluessel, string Anzeige, Func<string?> Einlesen)> quellen)
    {
        if (!db.HatAuftragspool) return null;
        Interlocked.Increment(ref _poolArbeitLaeuft);
        try { return PoolEinlesenArbeitInnen(db, ordner, quellen); }
        finally { Interlocked.Decrement(ref _poolArbeitLaeuft); }
    }

    private static string? PoolEinlesenArbeitInnen(PlanerDatenbank db, bool ordner, List<(string Schluessel, string Anzeige, Func<string?> Einlesen)> quellen)
    {
        using var messung = Leistungsprotokoll.Messen(ordner ? "Auftragspool einlesen (Hintergrund)" : "Auftragspool laden (Hintergrund)");
        var meldungen = new List<string>();
        if (ordner)
        {
            try
            {
                var bereiche = PoolBereiche(db.LadeEinstellungswerte());
                var da = bereiche.Where(b => Directory.Exists(b.Pfad)).ToList();
                var fehlen = bereiche.Except(da).Select(b => b.Pfad).ToList();
                if (da.Count > 0)
                {
                    var gefunden = da.SelectMany(b => Auftragspool.OrdnerEinlesen(b.Pfad, b.Name)).ToList();
                    var (n, g, w) = db.PoolOrdnerAbgleichen(gefunden, da.Select(b => b.Pfad).ToList());
                    if (n + g + w > 0) meldungen.Add($"Ordner: {n} neu, {g} geändert, {w} nicht mehr da.");
                }
                if (fehlen.Count > 0) meldungen.Add("Ordner nicht gefunden: " + string.Join(", ", fehlen) + " (Einstellung auftragspool_bereiche).");
            }
            catch (Exception fehler) { Fehlerprotokoll.Schreiben("Auftragspool Ordner einlesen", fehler); meldungen.Add("Die Ordner wurden nicht eingelesen. " + Fehlertext.Grund(fehler)); }
        }
        foreach (var q in quellen)   // 1.263: z. B. eine Excel-Liste aus einem Plugin
        {
            try { if (q.Einlesen() is { Length: > 0 } m) meldungen.Add(m); }
            catch (Exception fehler)
            {
                Fehlerprotokoll.Schreiben("Pool-Quelle " + q.Anzeige, fehler);
                meldungen.Add($"{q.Anzeige}: {Fehlerprotokoll.VerstaendlichKurz(fehler)}");
            }
        }
        if (ordner) _poolAbgeglichenUm = DateTime.Now;
        // Danach die Liste (mit "Im Plan") einmal laden und merken
        var liste = db.PoolLaden(mitPlan: true);
        _poolVorrat = liste;
        _poolVorratSchluessel = db.PoolSchluessel;
        _poolVorratStand = DateTime.Now;
        return meldungen.Count > 0 ? string.Join("  ", meldungen) : null;
    }
}
