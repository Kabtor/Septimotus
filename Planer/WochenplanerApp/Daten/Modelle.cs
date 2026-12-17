// =====================================================================
//  Modelle.cs – die "Datensätze", die aus der Datenbank kommen
// =====================================================================
//  Ein "record" ist eine kleine Klasse, die nur Werte trägt.
//  VBA-Vergleich: wie ein benutzerdefinierter Typ
//      Type Einsatz
//          Id As Long
//          Taetigkeit As String
//      End Type
//  Das "?" hinter einem Typ (string?, int?) heißt: darf leer (NULL) sein.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>Ein Abschnitt im Tagesplan (Westbrück, Nordhafen, Südtal, Steuerung, SB, Ausbildung).</summary>
public record Plangruppe(
    int Id,
    string Name,
    int? StandortId,       // gefüllt = Standort-Gruppe (hat eine Infozeile)
    string? Farbe,         // Hintergrundfarbe, z. B. "#FCE4D6"
    int Sortierung,
    bool Infozeile = true); // 1.533: leere Infozeile zeigen (nur Standort-Gruppen; Einträge darin stehen immer da)

/// <summary>Eine Person, die an einem bestimmten Tag im Plan steht (Ergebnis von Beispielabfrage 1).</summary>
public record PlanPerson(
    int MitarbeiterId,
    string Name,
    int PlangruppeId,
    string Plangruppe,
    int PlangruppeSortierung,
    string Standort,
    int? StandortId,       // für die Fahrzeugliste: Fahrzeuge des eigenen Standorts zuerst
    string? Farbe,         // Namensfarbe: Rollenfarbe (z. B. Ausbilder) oder Farbe der Plangruppe
    bool IstTemporaer,
    string? IdNummer);     // QS-Nummer (Spalte "ID")

/// <summary>Ein Eintrag im Plan (eine Zeile der Tabelle einsatz, mit Klartext statt IDs).</summary>
public record Einsatz(
    int Id,
    DateOnly Datum,
    int? MitarbeiterId,    // gefüllt = Eintrag einer Person
    int? StandortId,       // gefüllt = Infozeile eines Standorts
    int Reihenfolge,
    string? Name,          // Name der Person (für Personen, die an dem Tag nicht im Plan stehen)
    string? Org,
    string? OrgFarbe,
    string? OrgSchrift,
    bool OrgFett,
    string? NameSchrift,   // so sieht der Name bei dieser Org aus (z. B. Sonderdienst blau) ...
    string? NameHintergrund,
    bool NameFett,
    bool IstAbwesend,      // ... und bei Abwesend wird die Farbe der Gruppe blasser
    bool IstAv,            // Org ist "AV": diese Person kann anderen als Gruppe zugeteilt werden
    string? GruppeAv,      // Name des Arbeitsverantwortlichen
    string? GruppeAvId,    // seine QS-Nummer (steht wie in Excel in der Spalte "Gruppe")
    int? FahrzeugId,       // zum Erkennen von Doppelbelegungen
    string? Fahrzeug,
    string? FahrzeugFarbe,
    string? Taetigkeit,
    string? Ort,
    string? OrtLink,       // z. B. Google Maps
    string? Hinweis,
    string? Zeit,
    string? AuftragNr,
    string? AuftragLink,
    string? Produkt,
    string? EingetragenVon,
    DateTime? EingetragenAm,
    string? Erledigt,
    string? ErledigtFarbe,
    string? ErledigtSchrift,
    bool ErledigtFett,
    string? Gruende,
    long? Version,         // Versionsnummer (1.185): erkennt, ob jemand anderes inzwischen gespeichert hat
    int? SerienterminId,   // gefüllt = Termin einer Serie (Rechtsklick › Serie entfernen)
    string? InfoTitel = null,   // nur Infozeilen: eigener Name statt "Info Nordhafen"
    int? AvMitarbeiterId = null,   // Gruppe: wer ist der AV (zum Auflisten seiner Leute)
    int? UrlaubsantragId = null,   // gehört zu einem Urlaubsantrag (Version 6)
    string? UrlaubStatus = null)   // 'beantragt', 'genehmigt' (abgelehnte Tage gibt es nicht mehr)
{
    /// <summary>Noch nicht genehmigter Urlaub: nur Steuerer und der Antragsteller sehen ihn.</summary>
    public bool UrlaubBeantragt => UrlaubStatus == PlanerDatenbank.UrlaubBeantragt;

    /// <summary>Urlaubsantrag: wann er gestellt wurde (Steuerer sehen es im Hinweis).</summary>
    public DateTime? BeantragtAm { get; init; }

    /// <summary>1.128: Grund bei "neu planen" ("ausgefallen" / "nicht fertig"), bleibt bei späterem "Termin✓".</summary>
    public string? NeuPlanenGrund { get; init; }
    /// <summary>1.128: Der Erledigt-Wert ist ein "neu planen".</summary>
    public bool ErledigtNeuPlanen { get; init; }
    /// <summary>1.261: Die Org bildet ein Team (alle mit dieser Org am Tag gehören zusammen, z. B. "Team").</summary>
    public bool IstTeam { get; init; }

    /// <summary>
    /// Gefüllt = vertrauliche Org (Urlaub, Krank). Wer nicht das Recht 'urlaub' hat,
    /// sieht stattdessen dieses Aussehen ("Abwesend"). Siehe Wochenplan.UrlaubAnpassen.
    /// </summary>
    public OrgTarnung? Tarnung { get; init; }

    /// <summary>1.285: Eintrag einer anderen Abteilung (Name der Abteilung), null = eigene Abteilung.
    /// Solche Einträge zeigt der Plan nur an (orange, kursiv), ändern geht nur in ihrer Abteilung.</summary>
    public string? FremdeAbteilung { get; init; }

    /// <summary>1.285: Wer hat den fremden Eintrag eingetragen (für den Hinweis "heute bei Abteilung ...").</summary>
    public int? FremdVonId { get; init; }
}

/// <summary>So sieht eine vertrauliche Org (Urlaub, Krank) für alle ohne Recht 'urlaub' aus: wie "Abwesend".</summary>
public record OrgTarnung(string Org, string? Farbe, string? Schrift, bool Fett,
                         string? NameSchrift, string? NameHintergrund, bool NameFett);

/// <summary>
/// Hervorhebung von Hand für ein Feld eines Eintrags (Tabelle einsatz_format),
/// z. B. ein roter Hinweis. VBA-Vergleich: .Font.Bold / .Font.Color einer Zelle.
/// </summary>
public record Hervorhebung(bool Fett, bool Kursiv, string? Schrift, string? Hintergrund,
                           bool Unterstrichen = false,
                           int? Groesse = null,       // Schriftgröße in Pixel, null = normal (12)
                           string? Html = null)       // einzelne Wörter formatiert, siehe Textformat.cs
{
    /// <summary>Steht überhaupt etwas drin? (Sonst braucht es keine Zeile in einsatz_format.)</summary>
    public bool IstLeer => !Fett && !Kursiv && !Unterstrichen && Schrift == null && Hintergrund == null
                           && Groesse == null && Html == null;

    /// <summary>"Keine Hervorhebung". Wird statt null benutzt, damit die Anzeige nie ins Leere greift.</summary>
    public static readonly Hervorhebung Keine = new(false, false, null, null);
}

/// <summary>Ein Feiertag oder besonderer Tag. IstFrei = false heißt "nur Hinweis" (z. B. Fasching).</summary>
public record Feiertag(DateOnly Datum, string Name, bool IstFrei);

/// <summary>
/// Ein Eintrag einer Auswahlliste (Org, Fahrzeug, Erledigt, Gruppe).
/// Text = was in der Zelle steht ("AV"), Erklaerung = Zusatz in der Liste
/// ("Arbeitsverantwortlicher"). VBA-Vergleich: eine Zeile einer Datenüberprüfungs-Liste.
/// </summary>
public record Auswahlwert(int Id, string Text, string? Erklaerung = null, int? StandortId = null, string? Farbe = null)
{
    /// <summary>So erscheint der Eintrag in der aufgeklappten Liste.</summary>
    public override string ToString() =>
        string.IsNullOrWhiteSpace(Erklaerung) ? Text : $"{Text}   ({Erklaerung})";

    /// <summary>Text in der aufgeklappten Liste (für die Vorlage mit dem Strich, siehe PlanSpalte).</summary>
    public string Anzeige => ToString();

    /// <summary>
    /// Fahrzeugliste: bei wem das Fahrzeug an diesem Tag schon eingetragen ist (z. B. "Huber, Info NOR"),
    /// sonst null. Dann zeigt die Liste vorne einen dicken senkrechten Strich.
    /// </summary>
    public string? VerplantBei { get; init; }

    /// <summary>
    /// 1.290: Liste "Gruppe": diese Person ist an dem Tag KEIN AV. Wählt man sie, wird die Person
    /// der Zeile zum AV und die gewählte ihr erster Mitarbeiter (HauptFenster.Gruppe.cs).
    /// </summary>
    public bool KeinAv { get; init; }

    /// <summary>1.438: Liste "Gruppe": diese Person IST an dem Tag AV (wird in der Liste fett gezeigt).</summary>
    public bool Av { get; init; }

    /// <summary>1.345: kurzer roter Hinweis hinter dem Namen (Terminfenster im My-Planer), sonst null.</summary>
    public string? BelegtHinweis =>
        NichtVerfuegbar ? "nicht verfügbar"
        : VerplantBei != null ? "schon bei " + VerplantBei
        : FremdVerplantBei != null ? "✖ andere Abteilung: " + FremdVerplantBei
        : null;

    /// <summary>true = an diesem Tag schon verplant (Strich in der Liste).</summary>
    public bool Verplant => VerplantBei != null;

    /// <summary>
    /// Fahrzeugliste (1.76): Zeitraum, in dem das Fahrzeug nicht verfügbar ist (Werkstatt ...),
    /// sonst null. Ob es am Tag der Zeile betroffen ist, sagt <see cref="NichtVerfuegbar"/>.
    /// </summary>
    public Ausfall? Ausfall { get; init; }

    /// <summary>true = am Tag der Zeile nicht verfügbar: dunkelroter Text in der Liste.</summary>
    public bool NichtVerfuegbar { get; init; }

    /// <summary>Fahrzeugliste: Daten des Fahrzeugs (Kennzeichen, Führerschein ...), mehrzeilig.</summary>
    public string? Info { get; init; }

    /// <summary>1.285: Zu welcher Abteilung gehört der Eintrag (Fahrzeug über seinen Standort, Person über ihren)?</summary>
    public int? AbteilungId { get; init; }

    /// <summary>1.285: Eintrag einer anderen Abteilung. Die Liste zeigt ihn erst, wenn man deren Zeile aufklappt.</summary>
    public bool Fremd { get; init; }

    /// <summary>1.285: Kopfzeile "Abteilung X ▸" (zum Aufklappen), kein echter Wert. AbteilungId = welche.</summary>
    public bool Kopf { get; init; }

    /// <summary>1.285: an diesem Tag in einer ANDEREN Abteilung verplant (z. B. "Huber, Abteilung Netz"):
    /// dann steht statt des Strichs ein dickes X.</summary>
    public string? FremdVerplantBei { get; init; }

    /// <summary>true = dickes X statt Strich.</summary>
    public bool FremdVerplant => FremdVerplantBei != null;

    /// <summary>Hintergrund in der Liste, solange nichts anderes gilt (fremde Fahrzeuge: eigene Farbe).</summary>
    public bool KeinStrich => !Verplant && !FremdVerplant;

    /// <summary>1.285: Person einer anderen Abteilung (Liste Gruppe): kursiv in der Fremd-Farbe.</summary>
    public bool FremdName { get; init; }

    /// <summary>Maus länger über einem Eintrag: Daten + "An diesem Tag schon bei ...". null = kein Hinweis.</summary>
    public string? Tipp
    {
        get
        {
            var teile = new List<string>();
            if (!string.IsNullOrWhiteSpace(Info)) teile.Add(Text + "\n" + Info);
            if (VerplantBei != null) teile.Add("An diesem Tag schon bei: " + VerplantBei);
            if (FremdVerplantBei != null) teile.Add("An diesem Tag in einer anderen Abteilung verplant: " + FremdVerplantBei);
            if (NichtVerfuegbar && Ausfall != null) teile.Add("An diesem Tag NICHT verfügbar: " + Ausfall.Text);
            return teile.Count == 0 ? null : string.Join("\n\n", teile);
        }
    }
}
