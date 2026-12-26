// =====================================================================
//  PlanZeile.cs – eine Zeile, wie sie im Wochenplan angezeigt wird
// =====================================================================
//  Die Datenbank kennt nur Einsätze. Im Plan stehen aber auch Personen
//  ohne Eintrag (leere Zeile) und die Infozeile jedes Standorts. Eine
//  PlanZeile ist deshalb "das, was in einer Excel-Zeile stand".
//
//  Die Tabelle im Fenster zeigt eine Liste solcher Zeilen an. Jede
//  Eigenschaft hier ist eine Spalte (oder eine Farbe für eine Spalte).
//  Farben stehen als Text "#RRGGBB"; das Fenster macht daraus Farben.
//
//  Diese Klasse kennt kein WPF. So lässt sich der Planaufbau auch ohne
//  Fenster testen (das habe ich mit den echten Daten gemacht).
// =====================================================================

using Wochenplaner.Daten;

namespace Wochenplaner.Plan;

/// <summary>Welche Sorte Zeile ist es?</summary>
public enum Zeilenart
{
    Tageskopf,   // Überschrift eines Tages ("Montag, 05.10.2026"), geht über die ganze Breite
    Person,      // normale Zeile einer Person (mit oder ohne Eintrag)
    Info,        // Infozeile eines Standorts (Sommerfest, Baustelle ...)
    NichtImPlan  // Eintrag einer Person, die an dem Tag laut Rolle/Standort nicht im Plan steht
}

/// <summary>
/// "record" statt "class": Zwei PlanZeilen mit gleichen Werten gelten als gleich.
/// Das nutzt das Fenster nach dem Speichern: Es baut die Woche neu und tauscht
/// nur die Zeilen aus, die sich wirklich geändert haben. Der Rest bleibt
/// stehen, die Tabelle springt nicht. (Damit zwei leere Zeilen derselben
/// Person nicht "gleich" sind, gibt es die Laufnummer.)
/// </summary>
public record PlanZeile
{
    // ---- Zu welchem Tag gehört die Zeile? ---------------------------
    public DateOnly Datum { get; init; }
    /// <summary>Datum in der Tagesüberschrift, z. B. "05.10.2026" (der Wochentag steht in TagName).</summary>
    public string TagKopf { get; init; } = "";
    /// <summary>Name des Feiertags oder besonderen Tags, sonst null.</summary>
    public string? Feiertag { get; init; }
    /// <summary>Farbe des Feiertags-Schilds: rot = frei, orange = nur Hinweis (Fasching ...).</summary>
    public string TagKopfFarbe { get; init; } = "#C00000";
    public string TagKopfSchrift { get; init; } = "#FFFFFF";

    /// <summary>Wochentag ausgeschrieben: "Montag".</summary>
    public string TagName { get; init; } = "";
    /// <summary>Kurzer Wochentag für den farbigen Streifen links: "Mo", "Di" ...</summary>
    public string TagKurz { get; init; } = "";
    /// <summary>Farbe des Wochentags (Excel: Spalte A), z. B. Montag lila.</summary>
    public string TagFarbe { get; init; } = "#808080";
    /// <summary>Schwarz oder Weiß, je nachdem, was auf TagFarbe besser lesbar ist.</summary>
    public string TagSchrift { get; init; } = "#FFFFFF";

    /// <summary>Nur Tageskopf: Farbe des Vortags für die Schlusszeile über der Überschrift
    /// (Old Robert, wie die farbige Leerzeile am Ende jedes Tages im Excel, 1.94). Null am Montag.</summary>
    public string? VorTagFarbe { get; init; }
    /// <summary>Nur Tageskopf: Datum und Schriftfarbe des Vortags für die Schlusszeile (1.96).</summary>
    public string? VorTagLang { get; init; }
    public string VorTagSchrift { get; init; } = "#FFFFFF";
    /// <summary>Letzte Zeile eines Tages (direkt vor dem nächsten Tageskopf oder am Ende der Woche).
    /// Old Robert zeichnet darunter die Linie dicker, wie den Tagesrahmen im Excel.</summary>
    public bool TagLetzte { get; init; }

    // ---- Wer? ---------------------------------------------------------
    public Zeilenart Art { get; init; }
    public int? MitarbeiterId { get; init; }
    public int? EinsatzId { get; init; }          // leer = Person ohne Eintrag
    /// <summary>Der Eintrag hat eine Abwesend-Org (Abwesend, Urlaub, Krank, Kurs ...).</summary>
    public bool Abwesend { get; init; }
    /// <summary>Bei Infozeilen: zu welchem Standort ein neuer Eintrag gehört.</summary>
    public int? StandortId { get; init; }
    /// <summary>Die wievielte Zeile dieser Person (oder Infozeile) an diesem Tag: 0, 1, 2 ...</summary>
    public int Laufnummer { get; init; }
    /// <summary>Org dieses Eintrags ist "AV": erscheint in der Auswahl der Spalte Gruppe.</summary>
    public bool IstAv { get; init; }
    /// <summary>Org dieses Eintrags bildet ein Team (Haken "Team" bei der Org, z. B. "Team").</summary>
    public bool IstTeamOrg { get; init; }
    /// <summary>geaendert_am beim Laden; beim Speichern wird geprüft, ob es noch stimmt.</summary>
    public long? Version { get; init; }
    /// <summary>Gehört der Eintrag zu einer Serie? Dann bietet der Rechtsklick "Serie entfernen" an.</summary>
    public int? SerienterminId { get; init; }
    /// <summary>Gehört zu einem Urlaubsantrag; UrlaubBeantragt = noch nicht genehmigt (Org zeigt "beantragt").</summary>
    public int? UrlaubsantragId { get; init; }
    public bool UrlaubBeantragt { get; init; }
    /// <summary>1.161: Zeile mit meinen Outlook-Terminen (nur Anzeige, nicht in der Datenbank).</summary>
    public bool IstOutlook { get; init; }
    /// <summary>Schrift bei "Eingetragen von": blau, wenn der Eintrag aus einer Serie stammt.</summary>
    public string? EingetragenSchrift => SerienterminId != null ? "#2E5FA8" : null;
    /// <summary>Stammt aus einer Serie (dann bei "Eingetragen von" Datum und Uhrzeit kursiv).</summary>
    public bool IstSerie => SerienterminId != null;
    public string Plangruppe { get; init; } = "";

    /// <summary>1.285: Eintrag aus einer anderen Abteilung (deren Name). Nur Anzeige, ändern geht dort.</summary>
    public string? FremdeAbteilung { get; init; }
    /// <summary>1.285: Wer hat den fremden Eintrag eingetragen (der bekommt keinen Hinweis).</summary>
    public int? FremdVonId { get; init; }
    /// <summary>1.285: Name kursiv in der Farbe für fremde Abteilungen (Person oder Eintrag von dort).</summary>
    public bool NameFremd { get; init; }
    /// <summary>1.285: Zeile einer Person aus einer anderen Abteilung, die nur wegen der AV-Zuteilung da ist:
    /// erscheint nur in der Gruppenansicht und im Me-Modus.</summary>
    public bool NurInGruppen { get; init; }
    /// <summary>1.285: feste Infozeile (Grunddaten › Infozeilen): neue Einträge bekommen diesen Namen.</summary>
    public string? InfoTitelFest { get; init; }

    /// <summary>Hintergrund der ganzen Zeile = Farbe der Plangruppe (wie in Excel B:P).</summary>
    public string? ZeilenFarbe { get; init; }

    /// <summary>Infozeile mit Inhalt: dunkler und mit 3D-Rand, als wäre die Leiste erhöht.</summary>
    public bool Erhoeht { get; init; }
    /// <summary>1.190: unter dieser Zeile ein kleiner Abstand, weil danach eine andere Plangruppe kommt
    /// (Design Old Robert, wie die schmale Leerzeile zwischen den Orten im Excel). Nur Anzeige.</summary>
    public bool AbstandUnten { get; init; }
    /// <summary>1.192: Farbe des Abstands, wenn die Zeile selbst anders gefärbt ist als ihre Gruppe
    /// (Ausbilder ganz gelb, der Abstand darunter bleibt in der Gruppenfarbe wie im Excel). null = Zeilenfarbe.</summary>
    public string? AbstandFarbe { get; init; }
    /// <summary>1.193: Schrift der Infozeile in Name und ID (Old Robert: Arial Narrow wie im Excel). null = wie der Plan.</summary>
    public string? InfoSchriftart { get; init; }
    public double? InfoNameGroesse { get; init; }
    public double? InfoIdGroesse { get; init; }
    public string? InfoFarbe { get; init; }

    /// <summary>1.89: ganzes Datum wie im alten Excel, z. B. "Sonntag, 29. November 2026".</summary>
    public string TagLang => Datum.ToString("dddd, d. MMMM yyyy", System.Globalization.CultureInfo.GetCultureInfo("de-DE"));

    // ---- Die Spalten wie im alten Planer -----------------------------
    public string Bereitschaft { get; init; } = "";   // Buchstabe der Tagesmarkierung "Dienst" (Erweiterungen/Dienst.cs)
    public bool HatDienst { get; init; }
    public string Name { get; init; } = "";
    public string? NameFarbe { get; init; }       // Hintergrund
    public string? NameSchrift { get; init; }     // Schriftfarbe (Bereitschaft rot, Abwesend grau, Sonderdienst blau)
    public bool NameFett { get; init; }
    public bool NameKursiv { get; init; }
    /// <summary>1.710: Rückmeldung seit über 3 Arbeitstagen offen: rotes „!“ hinter dem Namen (in allen Zeilen der Person).
    /// 1.712: Anzahl der fehlenden Rückmeldungen (0 = kein Zeichen), steht als rote Zahl dahinter.</summary>
    public int NameWarnung { get; init; }
    public string? IdNummer { get; init; }        // QS-Nummer
    /// <summary>1.290: ID einer Person aus einer anderen Abteilung in der Fremd-Farbe, kursiv (wie der Name).</summary>
    public string? IdSchrift { get; init; }
    public bool IdKursiv { get; init; }

    public string? Org { get; init; }
    public string? OrgFarbe { get; init; }
    public string? OrgSchrift { get; init; }
    public bool OrgFett { get; init; }

    public string? Gruppe { get; init; }          // AV: seine ID wie in Excel
    /// <summary>1.290: Der AV in "Gruppe" gehört zu einer anderen Abteilung (ID kursiv in der Fremd-Farbe).</summary>
    public bool GruppeFremd { get; init; }
    public string? GruppeSchrift { get; init; }
    public bool GruppeKursiv { get; init; }
    /// <summary>Wem ist der Eintrag zugeteilt (Spalte Gruppe)? Für Gruppenmodus und Me-Modus.</summary>
    public int? AvMitarbeiterId { get; init; }
    /// <summary>Zugeteilter AV ist an dem Tag gar nicht AV (z. B. weggezogen): Name und Gruppe orange umrandet.</summary>
    public bool OhneAv { get; init; }
    /// <summary>Zeile des angemeldeten Benutzers: roter Strich unten (man findet sich schnell).</summary>
    public bool RandIch { get; init; }
    /// <summary>Zeile des eigenen AV: roter Strich unten bei Name, ID, Org und Gruppe.</summary>
    public bool RandMeinAv { get; init; }
    /// <summary>Gruppenmodus: steht unter seinem AV, Name rechtsbündig (der AV bleibt links).</summary>
    public bool NameRechts { get; init; }
    /// <summary>Gruppenmodus: Person gehört heute zu einer Team-Org, Name mittig (Plan/Anordnung.cs).</summary>
    public bool NameMitte { get; init; }
    public string? GruppeName { get; init; }      // AV: sein Name (erscheint, wenn die Maus darauf steht)
    /// <summary>Bei einer Team-Org: das ganze Team des Tages (für den Tooltip über Org).</summary>
    public string? TeamTipp { get; init; }
    /// <summary>Beim zugeteilten Mitarbeiter: die Gruppe seines AV (AV und alle seine Leute).</summary>
    public string? AvGruppeTipp { get; init; }
    /// <summary>Tooltip über "Org": beim AV die Liste seiner Leute, bei einer Team-Org das Team,
    /// beim zugeteilten Mitarbeiter die Gruppe seines AV.</summary>
    public string? OrgTipp => IstAv ? GruppeName : TeamTipp ?? AvGruppeTipp;
    public string? Fahrzeug { get; init; }        // Fahrzeug, darunter Anhänger/Geräte
    public string? FahrzeugFarbe { get; init; }
    public string? FahrzeugSchrift { get; init; } // rot, wenn doppelt belegt
    public string? FahrzeugHinweis { get; init; } // Erklärung zur Doppelbelegung/Berechtigung (Tooltip)
    public bool FahrzeugWarnung { get; init; }
    public bool FahrzeugDoppelt { get; init; }    // 1.114: für den Excel-Look (Old Robert)    // Führerschein oder Kran-/Bühnenschein fehlt
    /// <summary>Standort der Person an dem Tag (für die Fahrzeugliste: eigene Fahrzeuge zuerst).</summary>
    public int? PersonStandortId { get; init; }
    public string? Taetigkeit { get; init; }
    public string? Ort { get; init; }
    public string? OrtLink { get; init; }
    /// <summary>1.641: OrtLink kommt nicht aus der Datenbank, sondern aus der Adresse im Ort (Daten/Adresse.cs). Wird nie gespeichert.</summary>
    public bool OrtLinkAutomatisch { get; init; }
    public string? Hinweis { get; init; }
    public string? Zeit { get; init; }
    public string? Auftrag { get; init; }
    public string? AuftragLink { get; init; }
    public string? Produkt { get; init; }
    /// <summary>Zwei Zeilen wie im alten Planer: Name, darunter "18.11.26 - 12:40".</summary>
    public string? EingetragenVon { get; init; }

    public string? Erledigt { get; init; }
    public string? ErledigtFarbe { get; init; }
    public string? ErledigtSchrift { get; init; }
    public bool ErledigtFett { get; init; }
    /// <summary>1.128: Tooltip der Erledigt-Zelle, z. B. "neu planen: ausgefallen" (im Plan steht nur "neu planen").</summary>
    public string? ErledigtTipp { get; init; }

    public string? Gruende { get; init; }

    /// <summary>1.671: Rückmeldung fehlt seit 1, 2 oder 3+ Arbeitstagen (0 = nicht fällig oder schon gemeldet). Daten/Rueckmeldung.cs</summary>
    public int RueckmeldungStufe { get; init; }
    /// <summary>1.671: Der angemeldete Benutzer muss diese Rückmeldung geben (nur bei ihm roter Rand und Blinken).</summary>
    public bool RueckmeldungIch { get; init; }
    /// <summary>1.671: Blinkstufe für die Zelle Erledigt: 0 = nicht blinken, sonst 1 (langsam) bis 3 (schnell).</summary>
    public int RueckmeldungBlink => RueckmeldungIch ? RueckmeldungStufe : 0;
    /// <summary>1.680: roter Rand für alle (Tag erledigt, aber Aufmaß fehlt noch).</summary>
    public bool RueckmeldungRand { get; init; }

    // ---- Hervorhebungen von Hand (fett, kursiv, rot ...) -----------------
    // Eine pro Spalte. "Keine" statt null, damit die Anzeige nie ins Leere greift.
    // Die Spalte im Fenster findet ihre Hervorhebung über den Namen
    // (Spalte "Hinweis" -> HinweisFormat), siehe Oberflaeche/PlanSpalte.cs.
    public Hervorhebung OrgFormat         { get; init; } = Hervorhebung.Keine;
    public Hervorhebung GruppeFormat      { get; init; } = Hervorhebung.Keine;
    public Hervorhebung FahrzeugFormat    { get; init; } = Hervorhebung.Keine;
    public Hervorhebung TaetigkeitFormat  { get; init; } = Hervorhebung.Keine;
    public Hervorhebung OrtFormat         { get; init; } = Hervorhebung.Keine;
    public Hervorhebung HinweisFormat     { get; init; } = Hervorhebung.Keine;
    public Hervorhebung ZeitFormat        { get; init; } = Hervorhebung.Keine;
    public Hervorhebung AuftragFormat     { get; init; } = Hervorhebung.Keine;
    public Hervorhebung ProduktFormat     { get; init; } = Hervorhebung.Keine;
    public Hervorhebung EingetragenVonFormat { get; init; } = Hervorhebung.Keine;
    public Hervorhebung GruendeFormat     { get; init; } = Hervorhebung.Keine;
}
