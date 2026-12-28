// =====================================================================
//  Auftragspool.cs – alle Aufträge an einer Stelle (1.199)
// =====================================================================
//  Woher die Aufträge kommen:
//    1) Ordner in den Bereichsordnern (Einstellung auftragspool_bereiche).
//       Welcher Ordner ein Auftrag ist und was im Namen steht, sagt
//       Erweiterungen/Auftraege.cs (ohne Plugin: Ordner mit einer Nummer
//       im Namen). Unterordner mit "fertig" im Namen = fertig.
//    2) seit 1.263 alles Weitere über Plugins (Pool-Quellen, eigene Knöpfe),
//       z. B. Excel-Listen oder heruntergeladene Bestell-Zips.
//  Im Pool steht ALLES, was bekannt ist, auch was der Wochenplan (noch)
//  nicht nutzt.
//
//  Diese Datei kennt kein WPF und keine Datenbank (die steht in
//  PlanerDatenbank.Auftragspool.cs). VBA-Vergleich: ein Modul mit Functions.
// =====================================================================

using System.IO;
using System.Text.RegularExpressions;

namespace Wochenplaner.Daten;

/// <summary>Ein Auftrag im Pool (eine Zeile der Tabelle auftrag).</summary>
public sealed class PoolAuftrag
{
    public int Id { get; set; }
    /// <summary>"ordner", "zip" (über Downloads angelegt) oder "aus_liste".</summary>
    public string Quelle { get; set; } = "ordner";
    /// <summary>Ablage: Name des Bereichsordners (oder was ein Plugin meldet).</summary>
    public string? Bereich { get; set; }
    /// <summary>Unterordner zwischen Bereich und Auftragsordner, z. B. "2 - Fertig N" (leer = direkt im Bereich).</summary>
    public string? Ablage { get; set; }
    /// <summary>"offen", "fertig" oder "weg" (Ordner/Zeile nicht mehr gefunden).</summary>
    public string Status { get; set; } = "offen";
    public string? OrdnerName { get; set; }
    public string? OrdnerPfad { get; set; }

    public string? AuftragNr { get; set; }
    public string? BestellNr { get; set; }
    /// <summary>Nummer aus einer Auftragsliste, die ein Plugin einliest (Spalte aus_nr).</summary>
    public string? ListenNr { get; set; }
    /// <summary>1.269: So heißt die Listen-Nummer in der Anzeige (ein Plugin kann es ändern).</summary>
    public static string ListenNrName { get; set; } = "Listen-Nummer";
    /// <summary>1.488: Kopf der eigenen Pool-Spalte für die Listen-Nummer (kurz; null = ListenNrName).</summary>
    public static string? ListenNrKopfKurz { get; set; }
    public static string ListenNrKopf => ListenNrKopfKurz ?? ListenNrName;

    public string? Ort { get; set; }
    public string? OrtZusatz { get; set; }
    public string? Plz { get; set; }
    /// <summary>Ort aus dem Orientierungsplan ("Ort: Birkland"), oft ein Ortsteil.</summary>
    public string? PlanOrt { get; set; }
    public string? Taetigkeit { get; set; }
    public string? Beschreibung { get; set; }
    public string? Leistungsart { get; set; }
    public string? Kunde { get; set; }
    public string? Betreiber { get; set; }
    public string? BetreiberTel { get; set; }
    public string? Ansprechpartner { get; set; }
    public string? AnsprechpartnerTel { get; set; }
    /// <summary>Datum aus dem Arbeitsauftrag (erstellt), Text wie im PDF.</summary>
    public string? AuftragDatum { get; set; }
    public DateOnly? AusfuehrungVon { get; set; }
    public DateOnly? AusfuehrungBis { get; set; }
    public string? Prioritaet { get; set; }
    public string? Firmen { get; set; }
    public string? Bemerkung { get; set; }
    public string? WeitereHinweise { get; set; }
    public string? VerbundenerAuftrag { get; set; }
    public string? Unterlagen { get; set; }
    public string? Arbeitsmethode { get; set; }
    /// <summary>Notizen aus den PDFs (z. B. rote Textfelder im Orientierungsplan), je Zeile eine.</summary>
    public string? Notizen { get; set; }
    public string? Leitung { get; set; }
    public string? OrtLink { get; set; }
    public string? SapLink { get; set; }
    public string? SteuererKuerzel { get; set; }
    public DateOnly? OrdnerDatum { get; set; }
    /// <summary>Von einem Plugin markiert (Spalte ist_aus), z. B. eine besondere Auftragsart.</summary>
    public bool Markiert { get; set; }
    /// <summary>1.269: Text in der Spalte für markierte Aufträge (ein Plugin setzt ihn, z. B. die Auftragsart).</summary>
    public static string MarkierungName { get; set; } = "markiert";
    /// <summary>Ganzer Text aller PDFs bzw. alle Spalten einer Liste (für die Suche).</summary>
    public string? Volltext { get; set; }
    public DateTime? EingelesenAm { get; set; }
    /// <summary>1.201: erkannte Masten, z. B. "HM 10, LP 2" (aus Ordnername, Tätigkeit, Arbeitsauftrag).</summary>
    public string? Masten { get; set; }
    /// <summary>1.201: erkannte Stationsnummern, z. B. "665J, A632E5".</summary>
    public string? Stationen { get; set; }
    /// <summary>1.201: Notiz zur Planung/Steuerung (von Hand, wird beim Einlesen nie überschrieben).</summary>
    public string? Planungsnotiz { get; set; }
    /// <summary>1.623: Formatierung der Planungsnotiz (fett, Farbe … wie im Plan) als HTML; passt sie nicht zum Text, gilt der reine Text.</summary>
    public string? PlanungsnotizHtml { get; set; }
    /// <summary>Masten|Stationen, wie sie in der Datenbank stehen (zum Erkennen, ob neu gespeichert werden muss).</summary>
    public string? AnlagenGespeichert { get; set; }
    public string AnlagenSchluessel => Masten + "|" + Stationen;

    // ---- 1.488: Werte aus einer externen Bestellliste (vom Plugin) ----
    /// <summary>Phase in der externen Liste, z. B. "Neu", "In Planung", "In Abrechnung".</summary>
    public string? ExternPhase { get; set; }
    /// <summary>Dort noch ungelesen? null = unbekannt.</summary>
    public bool? ExternUngelesen { get; set; }
    /// <summary>Kürzel in der externen Liste (z. B. wer dort zuständig ist).</summary>
    public string? ExternKuerzel { get; set; }
    /// <summary>1.489 (Anwender): im Pool nicht zeigen (nur unter Status "Ausgeblendet"/"Alle"), bleibt beim Einlesen.</summary>
    public bool Ausgeblendet { get; set; }
    /// <summary>Text für die Pool-Spalte der externen Liste: Phase, bei ungelesen mit Punkt davor.
    /// Offene Aufträge ohne Treffer dort: "✗ nicht in …" (zum Nachverknüpfen über die Bestellnummer).</summary>
    public string ExternText => ExternPhase != null ? (ExternUngelesen == true ? "● " : "") + ExternPhase
        : ExternBenutzt && ExternQuelle != null && Quelle != ExternQuelle && Status == "offen" ? "✗ nicht in " + ExternName : "";

    /// <summary>Schlüssel der externen Quelle (PoolAuftrag.Quelle), null = kein Plugin liefert eine.</summary>
    public static string? ExternQuelle { get; set; }
    /// <summary>Anzeigename der externen Quelle (Spaltenkopf), z. B. der Name eines Web-Portals.</summary>
    public static string ExternName { get; set; } = "Extern";
    /// <summary>Gibt es im Pool überhaupt Aufträge aus der externen Quelle? (Sonst bleibt die Spalte leer.)</summary>
    public static bool ExternBenutzt { get; set; }

    /// <summary>1.488: Spalte "Ordner" – zeigt, ob es im OneDrive schon einen Auftragsordner gibt (Klick öffnet ihn).</summary>
    public string OrdnerText => string.IsNullOrWhiteSpace(OrdnerPfad) ? "" : "📁 öffnen";

    // ---- nur Anzeige (aus einsatz, nicht gespeichert) ----
    public int Eingeplant { get; set; }
    public DateOnly? ErsterTag { get; set; }
    public DateOnly? LetzterTag { get; set; }

    /// <summary>Ort wie in der Plan-Spalte "Ort": "Peiting, Aichen".</summary>
    public string OrtText
    {
        get => string.Join(", ", new[] { Ort, OrtZusatz }.Where(t => !string.IsNullOrWhiteSpace(t)));
        // 1.488 (Anwender: Zusatz gehört zum Ort): in der Liste eine Spalte "Ort";
        // beim Ändern wird am ersten Komma wieder in Ort und Zusatz geteilt (wie beim Ordnernamen)
        set
        {
            var teile = (value ?? "").Split(',', 2);
            Ort = string.IsNullOrWhiteSpace(teile[0]) ? null : teile[0].Trim();
            OrtZusatz = teile.Length > 1 && !string.IsNullOrWhiteSpace(teile[1]) ? teile[1].Trim() : null;
        }
    }

    /// <summary>Nummer für die Plan-Spalte "Auftrag": Auftragsnummer, sonst Bestellnummer, sonst Listen-Nummer.</summary>
    public string? PlanNummer => AuftragNr ?? BestellNr ?? ListenNr;

    /// <summary>Nachttest 28.12.2026 (Punkt 58): Bildschirmleser lasen bei leeren Zellen „Wochenplaner.Daten.PoolAuftrag“.</summary>
    public override string ToString() => string.Join(", ", new[] { PlanNummer, OrtText }.Where(t => !string.IsNullOrWhiteSpace(t)));

    // ---- Texte für die Liste im Pool-Fenster ----
    public string AusfuehrungText => (AusfuehrungVon, AusfuehrungBis) switch
    {
        (null, null) => "",
        ({ } v, { } b) => $"{v:dd.MM.yy} – {b:dd.MM.yy}",
        ({ } v, null) => $"ab {v:dd.MM.yy}",
        (null, { } b) => $"bis {b:dd.MM.yy}"
    };
    public string ImPlanText => Eingeplant == 0 ? "" : ErsterTag == LetzterTag ? $"{Eingeplant}× am {ErsterTag:dd.MM.yy}" : $"{Eingeplant}× {ErsterTag:dd.MM.yy} – {LetzterTag:dd.MM.yy}";
    public string NummernText => string.Join(" / ", new[] { ListenNr, AuftragNr, BestellNr }.Where(n => !string.IsNullOrEmpty(n)));
    /// <summary>1.204: Spalte "Auftrag" (Auftragsnummer bzw. Listen-Nummer); die Bestellnummer hat eine eigene Spalte.</summary>
    public string AuftragText => string.Join(" / ", new[] { ListenNr, AuftragNr }.Where(n => !string.IsNullOrEmpty(n)));
    /// <summary>Passt diese Nummer zum Auftrag (Auftrags-, Bestell- oder Listen-Nummer)?</summary>
    public bool HatNummer(string? nr) => !string.IsNullOrWhiteSpace(nr)
        && new[] { AuftragNr, BestellNr, ListenNr }.Any(n => string.Equals(n?.Trim(), nr.Trim(), StringComparison.OrdinalIgnoreCase));
    public string DatumText => OrdnerDatum is { } d ? d.ToString("dd.MM.yy") : "";

    /// <summary>
    /// Platzhalter statt einer echten Nummer (z. B. „folgt“ oder ein Kürzel für „noch keine Nummer“): keine Folge von
    /// mindestens 4 Ziffern. Platzhalter verbinden keine Plan-Einträge mit dem Auftrag, sonst zählten alle Einträge
    /// mit demselben Platzhalter bei jedem Auftrag mit. VBA-Vergleich: Not (Text Like "*####*").
    /// </summary>
    public static bool IstPlatzhalter(string? nr) => string.IsNullOrWhiteSpace(nr) || !Regex.IsMatch(nr, @"\d{4}");

    /// <summary>Wörter eines Textes, wie eine Listen-Nummer darin stehen kann (Buchstaben, Ziffern, Bindestrich).</summary>
    public static IEnumerable<string> NummernWoerter(string? text) =>
        string.IsNullOrEmpty(text) ? Array.Empty<string>() : Regex.Split(text, @"[^\w-]+").Where(w => w.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase);
    public string MarkierungText => Markiert ? MarkierungName : "";

    /// <summary>
    /// 1.589: Heißen Markierung und Listen-Nummer gleich (z. B. beide „Spezialteam“), gibt es nur EINE Spalte:
    /// die Listen-Nummer, bei markierten Aufträgen ohne Nummer ein ✓.
    /// </summary>
    public static bool MarkierungInListenSpalte => string.Equals(MarkierungName, ListenNrKopf, StringComparison.OrdinalIgnoreCase);
    public string ListenNrText => !string.IsNullOrWhiteSpace(ListenNr) ? ListenNr! : Markiert && MarkierungInListenSpalte ? "✓" : "";
    /// <summary>
    /// 1.496 (Anwender): In einer Plugin-Liste ist derselbe Auftrag als erledigt markiert.
    /// Wird nur beim Laden gerechnet, nicht gespeichert (der Ordner bleibt, wo er ist).
    /// </summary>
    public bool ListeErledigt { get; set; }
    /// <summary>Status für Anzeige und Filter: offen, aber in der Liste erledigt = "fertig".</summary>
    public string AnzeigeStatus => Status == "offen" && ListeErledigt ? "fertig" : Status;

    /// <summary>1.734: Hinweis eines Plugins (z. B. „Nummer steht im Archiv“); dann steht die Ablage rot. Nur Anzeige, nicht gespeichert.</summary>
    public string? AblageHinweis { get; set; }
    public bool AblageRot => !string.IsNullOrEmpty(AblageHinweis);
    /// <summary>1.735: Sortieren nach Ablage: rote zuerst (aufsteigend), dann nach Name. VBA-Vergleich: Hilfsspalte zum Sortieren.</summary>
    public string AblageSortierung => (AblageRot ? "0 " : "1 ") + Bereich;
    /// <summary>1.201: "neu" = offen und noch nie im Plan.</summary>
    public string StatusText => AnzeigeStatus == "offen" && Eingeplant == 0 ? "neu" : AnzeigeStatus;
    /// <summary>Masten und Stationen für die Spalte "Anlage".</summary>
    public string AnlagenText => string.Join(" · ", new[] { Stationen is { } st ? "Stat. " + st : null, Masten }.Where(t => t != null));

    public PoolAuftrag Kopie() => (PoolAuftrag)MemberwiseClone();
}

public static class Auftragspool
{
    // =================================================================
    //  Bereichsordner einlesen
    // =================================================================

    /// <summary>Ist dieser Unterordner eine Ablage für fertige Aufträge?</summary>
    public static bool IstFertigAblage(string ablage) =>
        ablage.Split('\\', '/').Any(t => Regex.IsMatch(t, @"fertig", RegexOptions.IgnoreCase));

    /// <summary>
    /// Alle Auftragsordner unter einem Bereichsordner. Ordner, die wie ein Auftrag heißen,
    /// sind Aufträge; andere ("1 - Zamschreiben", "3 - AV\Person\Aufträge") werden durchsucht (bis maxTiefe).
    /// Dateien werden dabei NICHT geöffnet (OneDrive lädt sonst alles herunter).
    /// </summary>
    public static List<PoolAuftrag> OrdnerEinlesen(string bereichPfad, string bereichName, int maxTiefe = 4)
    {
        var liste = new List<PoolAuftrag>();
        void Suche(string pfad, string ablage, int tiefe)
        {
            IEnumerable<string> unter;
            try { unter = Directory.EnumerateDirectories(pfad).ToList(); }
            catch (Exception) { return; }   // kein Zugriff: überspringen
            foreach (var o in unter)
            {
                string name = Path.GetFileName(o);
                if (Erweiterungen.Auftraege.OrdnerZerlegen(name) is { } a)
                {
                    a.OrdnerName ??= name;
                    a.Quelle = "ordner";
                    a.Bereich = bereichName;
                    a.Ablage = ablage.Length > 0 ? ablage : null;
                    a.OrdnerPfad = o;
                    a.Status = IstFertigAblage(ablage) ? "fertig" : "offen";
                    liste.Add(a);
                }
                else if (tiefe < maxTiefe) Suche(o, ablage.Length > 0 ? ablage + "\\" + name : name, tiefe + 1);
            }
        }
        if (Directory.Exists(bereichPfad)) Suche(bereichPfad, "", 1);
        return liste;
    }

    // =================================================================
    //  1.201: Masten und Stationsnummern erkennen (Wunsch)
    // =================================================================
    //  Beispiele aus den echten Ordnernamen:
    //    Stationen: "Stat. 665J", "Stat. 71E1", "Stat.250C", "Stat 185G", "Station 366C", "Stat. 708 A",
    //               "Stat. A632E5", ohne "Stat.": "642D Ulmenweg", "Stationswartung A221Q3"
    //    Masten:    "HM 10", "HM Nr. 10", "HM 2 & 4", "Mast 1+4", "LP Nr. 1", "LP3", "NS-BM 95",
    //               "Stp. 431", "HM 12m Nr. 480" (12m = Höhe, Nummer 480)
    //  VBA-Vergleich: wie "Like"-Muster, nur mächtiger (Regex).

    // Mit "Stat."/"Station" davor: 3 Ziffern, ggf. A davor, Buchstabe (auch mit Leerzeichen) und Ziffern danach
    private static readonly Regex StationMitWort = new(
        @"(?i:\bStat(?:ion)?)\.?\s*(A?\d{2,3}(?:\s?[A-Z]\d{0,2})?)(?![A-Za-z\d])", RegexOptions.Compiled);
    // Ohne Wort: nur die eindeutige Form "665J"/"A632E5" (nicht V, A, W: 400V, 630A, 100W)
    private static readonly Regex StationOhneWort = new(
        @"(?<![\w.])(A?\d{3}[B-UX-Z]\d{0,2})(?![\w])", RegexOptions.Compiled);
    private static readonly Regex Mast = new(
        @"(?i)\b(HM|BM|LP|Mast|Stp)(?:\b|(?=\d))\.?\s*(?:\d{1,2}\s*m\s+)?(?:Nr\.?\s*)?(\d{1,4})(?!\d|m\b|\s*kV)((?:\s*(?:&|\+|u\.|und)\s*\d{1,4}(?!\d|m\b|\s*kV))*)",
        RegexOptions.Compiled);

    /// <summary>Sucht Masten und Stationen in Ordnername, Ort-Zusatz, Tätigkeit und den Feldern des Arbeitsauftrags.</summary>
    public static void AnlagenErkennen(PoolAuftrag a)
    {
        var (masten, stationen) = AnlagenIn(string.Join("\n", new[]
        {
            a.OrdnerName, a.OrtZusatz, a.Taetigkeit, a.Beschreibung, a.Leitung, a.Bemerkung, a.WeitereHinweise, a.Notizen
        }.Where(t => !string.IsNullOrWhiteSpace(t))));
        a.Masten = masten.Count > 0 ? string.Join(", ", masten) : null;
        a.Stationen = stationen.Count > 0 ? string.Join(", ", stationen) : null;
    }

    /// <summary>Masten ("HM 10") und Stationen ("665J") in einem Text, ohne Doppelte, in Reihenfolge.</summary>
    public static (List<string> Masten, List<string> Stationen) AnlagenIn(string text)
    {
        var masten = new List<string>();
        var stationen = new List<string>();
        void Neu(List<string> l, string t) { if (!l.Contains(t, StringComparer.OrdinalIgnoreCase)) l.Add(t); }

        foreach (Match m in StationMitWort.Matches(text)) Neu(stationen, m.Groups[1].Value.Replace(" ", "").ToUpperInvariant());
        foreach (Match m in StationOhneWort.Matches(text)) Neu(stationen, m.Groups[1].Value);
        foreach (Match m in Mast.Matches(text))
        {
            string art = m.Groups[1].Value.ToUpperInvariant() switch { "MAST" => "Mast", "STP" => "Stp", var x => x };
            Neu(masten, $"{art} {int.Parse(m.Groups[2].Value)}");
            foreach (Match z in Regex.Matches(m.Groups[3].Value, @"\d{1,4}")) Neu(masten, $"{art} {int.Parse(z.Value)}");
        }
        return (masten, stationen);
    }
}
