// =====================================================================
//  OutlookOrdnerMerker.cs – freigegebene Outlook-Kalender ohne
//  Outlook-Sicherheitsfrage öffnen (1.595, Anwender 17.12.2026)
// =====================================================================
//  Outlook fragt "Ein Programm versucht, auf Ihre E-Mail-Adressinformationen
//  zuzugreifen …", wenn ein Programm eine Adresse auflöst (CreateRecipient +
//  Resolve) und Outlook den Virenschutz gerade nicht als aktuell erkennt.
//  Das passiert vor allem direkt nach dem Windows-Start. Die Frage verunsichert.
//
//  Darum:
//   1. Ist ein Kalender einmal gefunden, merkt sich der Planer seine Kennung
//      (EntryID + StoreID) in %LOCALAPPDATA%\Wochenplaner\outlook_ordner.txt
//      und öffnet ihn danach mit GetFolderFromID. Das fragt nie.
//   2. Adressen auflösen nur, wenn Windows schon 10 Minuten läuft.
//      Vorher wird es einfach beim nächsten Takt nachgeholt.
//
//  VBA-Vergleich: wie Session.GetFolderFromID(EntryID, StoreID) statt
//  Session.GetSharedDefaultFolder(Session.CreateRecipient(adresse), 9).
// =====================================================================

using System.IO;
using Wochenplaner.Daten;

namespace Wochenplaner.Oberflaeche;

internal static class OutlookOrdnerMerker
{
    private static readonly object _sperre = new();
    private static Dictionary<string, (string Eintrag, string Speicher)>? _ids;

    private static string Datei => Path.Combine(Fehlerprotokoll.Ordner, "outlook_ordner.txt");

    /// <summary>Darf jetzt eine Adresse aufgelöst werden? Erst 10 Minuten nach dem Windows-Start.</summary>
    public static bool AdressenAufloesenOk => Environment.TickCount64 > 10L * 60 * 1000;

    /// <summary>
    /// 1.596 (Anwender 17.12.2026: ein Rechner zeigte "Profil auswählen"): Läuft Outlook schon?
    /// Hintergrund-Abfragen holen Outlook nur, wenn es schon offen ist. Sonst startet COM ein
    /// unsichtbares Outlook, und das fragt bei mehreren Profilen nach dem Profil.
    /// VBA-Vergleich: GetObject(, "Outlook.Application") statt CreateObject.
    /// </summary>
    /// <summary>
    /// 1.604 (Anwender 17.12.2026): Darf der Planer Outlook jetzt ansprechen? Läuft es schon: ja.
    /// Sonst erst 3 Minuten nach dem Windows-Start (dann startet COM es wie bis 1.595 unsichtbar).
    /// Direkt nach dem Hochfahren kam sonst die Outlook-Sicherheitsfrage. Wer Outlook-Termine im Plan
    /// oder den Kalender-Abgleich eingeschaltet hat, will Outlook ohnehin offen haben.
    /// </summary>
    /// <remarks>1.801 (Anwender 31.12.2026/01.01.2027: "Profil auswählen" nach dem Aufwachen aus dem Ruhezustand):
    /// Die Windows-Uhr seit dem Start läuft im Ruhezustand weiter, die 3 Minuten waren deshalb nach dem
    /// Aufwachen sofort um. Jetzt zusätzlich 3 Minuten nach dem Aufwachen warten (App.xaml.cs meldet es).</remarks>
    public static bool OutlookDarfStarten() =>
        OutlookLaeuft() || (Environment.TickCount64 > 3L * 60 * 1000 && DateTime.UtcNow - _aufgewacht > TimeSpan.FromMinutes(3));

    /// <summary>1.801: Zeitpunkt des letzten Aufwachens aus dem Ruhezustand (MinValue = seit dem Start nicht geschlafen).</summary>
    private static DateTime _aufgewacht = DateTime.MinValue;

    /// <summary>1.801: Der Rechner ist gerade aufgewacht (App.xaml.cs, PowerModes.Resume).</summary>
    public static void AufgewachtMerken() => _aufgewacht = DateTime.UtcNow;

    public static bool OutlookLaeuft()
    {
        try
        {
            var p = System.Diagnostics.Process.GetProcessesByName("OUTLOOK");
            foreach (var x in p) x.Dispose();
            return p.Length > 0;
        }
        catch { return false; }
    }

    private static Dictionary<string, (string, string)> Ids()
    {
        if (_ids != null) return _ids;
        var d = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        try
        {
            if (File.Exists(Datei))
                foreach (var zeile in File.ReadAllLines(Datei))
                {
                    var t = zeile.Split('\t');
                    if (t.Length == 3) d[t[0]] = (t[1], t[2]);
                }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
        return _ids = d;
    }

    /// <summary>Gemerkten Ordner öffnen (ohne Sicherheitsfrage). null = nicht gemerkt oder geht nicht mehr.</summary>
    public static dynamic? Gemerkt(dynamic ns, string schluessel)
    {
        (string Eintrag, string Speicher) id;
        lock (_sperre) if (!Ids().TryGetValue(schluessel, out id)) return null;
        try { return ns.GetFolderFromID(id.Eintrag, id.Speicher); }
        catch { return null; }   // z. B. Kalender nicht mehr freigegeben: dann wieder über die Adresse suchen
    }

    /// <summary>Kennung eines gefundenen Ordners merken.</summary>
    public static void Merken(string schluessel, dynamic ordner)
    {
        try
        {
            string eintrag = (string)ordner.EntryID, speicher = (string)ordner.StoreID;
            lock (_sperre)
            {
                var d = Ids();
                if (d.TryGetValue(schluessel, out var alt) && alt == (eintrag, speicher)) return;
                d[schluessel] = (eintrag, speicher);
                Directory.CreateDirectory(Fehlerprotokoll.Ordner);
                File.WriteAllLines(Datei, d.Select(p => $"{p.Key}\t{p.Value.Item1}\t{p.Value.Item2}"));
            }
        }
        catch (Exception stillerFehler) { Fehlerprotokoll.Schreiben(stillerFehler); }
    }
}
