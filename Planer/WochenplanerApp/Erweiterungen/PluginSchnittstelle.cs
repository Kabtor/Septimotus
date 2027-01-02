// =====================================================================
//  Erweiterungen/PluginSchnittstelle.cs – was ein Plugin kann und darf
// =====================================================================
//  Ein Plugin ist eine eigene DLL im Ordner "Plugins". Der Planer lädt sie
//  beim Start, sucht darin eine Klasse, die IPlanerPlugin erfüllt, und ruft
//  deren Starten(...) auf. Über den Kontext kann das Plugin dem Planer
//  etwas hinzufügen (z. B. einen Punkt im Zahnrad-Menü).
//
//  Diese Datei ist der "Vertrag" zwischen Planer und Plugin. Was hier steht,
//  darf sich später nur erweitern, nicht ändern: sonst passen alte Plugins
//  nicht mehr. Wird der Vertrag erweitert, steigt SchnittstellenVersion.
//
//  VBA-Vergleich: wie ein Excel-Add-In (.xlam), das man über "Verweise"
//  einbindet. Das Add-In kennt die Funktionen der Arbeitsmappe, und die
//  Arbeitsmappe ruft beim Öffnen eine bestimmte Prozedur im Add-In auf.
// =====================================================================

namespace Wochenplaner.Erweiterungen;

/// <summary>Versionsnummer des Vertrags. Steigt, wenn IPlanerKontext neue Möglichkeiten bekommt.</summary>
public static class PlanerSchnittstelle
{
    public const int Version = 36;   // 2 (1.260): Datenbank, Frage, Tagesmarkierung "Dienst"; 3 (1.262): Auswahl, ZumTag, Nachschlagen, Report-Abschnitt; 4 (1.263): Aufträge und Pool; 5 (1.439): WortWahl; 6 (1.475): Tastenkürzel; 7 (1.488): externe Pool-Quelle, Pool neu zeigen; 8 (1.489): Einplanen, Auftrag bearbeiten, Doppelklick, Eintrag ändern; 9 (1.495): F5; 10 (1.551): Rechtsklick am Eintrag, Pool-Knopf neben „Ordner öffnen“, Einstellung, Pool-Bereiche; 11 (1.564): Liste bedienen wie im Pool, zum Eintrag im Plan springen; 12 (1.567): Zahnrad-Punkt beim Auftragspool; 13 (1.589): eigene Spalte im Pool; 14 (1.628): Pool-Spalte mit Tooltip; 15 (1.633): eigener Punkt im Pool-Rechtsklick; 16 (1.637): eigene Tabellen für Plugins (PlanerDatenbank.Plugins.cs); 17 (1.671): Spalten-Menü, Status gesetzt, Rückmeldung, offene Aufträge; 18 (1.672): DarfPlanen; 19 (1.680): Nachweis fehlt (Tag erledigt ohne Aufmaß); 20 (1.692): Knopf im Strg + X-Fenster; 21 (1.720): Zusatz in einer Zelle, Org-Variante anlegen; 22 (1.721): Zusatz als normaler Text, Untermenü im Pool-Rechtsklick; 23 (1.723): Zeilen und Handbuch-Knopf im Hilfe-Fenster (F1); 24 (1.733): Org nur in eine Zeile ohne Org (EintragsWerte.OrgNurWennLeer, NachschlagErgebnis.OrgWennLeer); 25 (1.734): rote Ablage mit Hinweis im Pool; 26 (1.735): Eintrag öffnen wie per Doppelklick; 27 (1.745): eigene Report-Karte; 28 (1.748): Pool-Rechtsklick und Ziehen für eigene Auftragslisten; 29 (1.775): Handbuch als Hilfe im Hilfe-Fenster (F1); 30 (1.780): Hilfe-Zeile mit Link ins Handbuch, Erklärsatz je Spalte; 31 (1.781): Punkt ganz oben im Rechtsklickmenü; 32 (1.798): Punkt im Rechtsklick eines My-Planer-Tags; 33 (1.803): Rechtsklick-Punkt nur in einer Spalte, Ort-Link aus dem Plugin; 34 (1.804): Knopf in Grunddaten › Einstellungen › Sonstiges; 35 (1.807): Ort nach dem Tippen ergänzen; 36 (1.808): Hinweis beim Vergeben/Beenden einer Rolle
}

/// <summary>
/// Das muss jedes Plugin haben. Der Planer braucht einen öffentlichen Konstruktor ohne Parameter.
/// </summary>
public interface IPlanerPlugin
{
    /// <summary>Name, wie er in Grunddaten › Erweiterungen steht.</summary>
    string Name { get; }

    /// <summary>Version des Plugins, z. B. "1.0".</summary>
    string Version { get; }

    /// <summary>Wer das Plugin gemacht hat.</summary>
    string Herausgeber { get; }

    /// <summary>Ein Satz, was das Plugin tut.</summary>
    string Beschreibung { get; }

    /// <summary>
    /// Für welche Version des Vertrags das Plugin gebaut ist. Standard: die beim Bauen aktuelle.
    /// Ist sie höher als die des Planers, lädt der Planer das Plugin nicht (Planer zu alt).
    /// </summary>
    int Schnittstelle => PlanerSchnittstelle.Version;

    /// <summary>Wird einmal beim Programmstart aufgerufen, nachdem das Hauptfenster da ist.</summary>
    void Starten(IPlanerKontext kontext);
}

/// <summary>
/// Was der Planer einem Plugin anbietet (Version 1). Neue Möglichkeiten kommen später dazu.
/// </summary>
public interface IPlanerKontext
{
    /// <summary>Versionsnummer des Planers, z. B. "1.256".</summary>
    string Programmversion { get; }

    /// <summary>Text unten in der Statusleiste zeigen.</summary>
    void Hinweis(string text);

    /// <summary>Ein Meldungsfenster mit OK zeigen.</summary>
    void Meldung(string text);

    /// <summary>
    /// Einen Punkt im Zahnrad-Menü hinzufügen (unten, im Abschnitt der Erweiterungen).
    /// Die Aktion läuft, wenn man ihn anklickt.
    /// </summary>
    void ZahnradPunkt(string text, Action aktion);

    // ---- ab Version 2 (1.260) -----------------------------------------

    /// <summary>Die geöffnete Datenbank (null, wenn keine offen ist). Zum Lesen und für eigene Abfragen.</summary>
    Daten.PlanerDatenbank? Datenbank { get; }

    /// <summary>Ja/Nein-Frage im Meldungsfenster. true = Ja.</summary>
    bool Frage(string text, string titel);

    /// <summary>
    /// Die Tagesmarkierung "Dienst" umbenennen, z. B. ("Bereitschaft", "B", "Bereitschaften").
    /// Wirkt auf Spalte, Menüs und Meldungen (Erweiterungen/Dienst.cs).
    /// </summary>
    void DienstBenennen(string name, string kurz, string? mehrzahl);

    /// <summary>
    /// Regel für die Tagesmarkierung einhängen. Sie wird bei jedem Ein- und Ausschalten gefragt und liefert
    /// null = nicht ändern, oder weitere Tage, die mit geändert werden (leer = nur dieser Tag).
    /// </summary>
    void DienstRegel(Func<DienstAenderung, IEnumerable<DateOnly>?> regel);

    // ---- ab Version 3 (1.262) -----------------------------------------

    /// <summary>Auswahl aus einer Liste (Doppelklick oder Enter wählt, Esc bricht ab). null = abgebrochen.</summary>
    T? Auswahl<T>(string titel, string text, IReadOnlyList<T> eintraege, Func<T, string> anzeige) where T : class;

    /// <summary>Im Planer zu diesem Tag springen (Woche laden, Tag zeigen).</summary>
    void ZumTag(DateOnly tag);

    /// <summary>
    /// Eigene Nummern nachschlagen (Erweiterungen/Nachschlagen.cs): erkennt = "ist das meine Nummer?",
    /// suchen = Werte für die Zeile liefern (null = nichts übernehmen; Meldungen macht das Plugin selbst).
    /// </summary>
    void Nachschlagen(Func<string, bool> erkennt, Func<NachschlagAnfrage, NachschlagErgebnis?> suchen);

    /// <summary>Eigenen Abschnitt unter jeder Team-Org im Report anhängen (Erweiterungen/ReportErweiterung.cs).</summary>
    void ReportAbschnitt(Func<ReportAnfrage, ReportAbschnitt?> bauen);

    // ---- ab Version 4 (1.263) -----------------------------------------

    /// <summary>Id des angemeldeten Mitarbeiters (null = niemand angemeldet).</summary>
    int? BenutzerId { get; }

    /// <summary>
    /// Eigenes Muster für Auftragsordner (Erweiterungen/Auftraege.cs): Ordnername -> Auftrag mit Ort,
    /// Tätigkeit, Nummer ... null = kein Auftragsordner (der Planer sucht darin weiter).
    /// </summary>
    void Ordnermuster(Func<string, Daten.PoolAuftrag?> zerlegen);

    /// <summary>Name eines Bereichsordners für die Spalte "Ablage" (Pfad -> Name).</summary>
    void Bereichsname(Func<string, string> name);

    /// <summary>Was beim Eintragen eines Auftrags (Pool oder Ordner) zusätzlich in die Zeile kommt.</summary>
    void PoolWerte(Func<Daten.PoolAuftrag, EintragsWerte?> werte);

    /// <summary>
    /// Weitere Aufträge für den Pool. einlesen läuft im Hintergrund (keine Fenster!), wenn der Pool
    /// abgleicht, und liefert eine kurze Meldung für die Statuszeile (null = nichts zu melden).
    /// schluessel = Wert in PoolAuftrag.Quelle, anzeige = wie die Quelle im Pool heißt.
    /// </summary>
    void PoolQuelle(string schluessel, string anzeige, Func<string?> einlesen);

    /// <summary>
    /// Eigener Knopf oben im Pool-Fenster. beschriftung wird beim Laden neu gefragt,
    /// klick bekommt das Pool-Fenster (als Besitzer für eigene Fenster) und liefert,
    /// wie viele Aufträge neu angelegt wurden.
    /// </summary>
    void PoolKnopf(Func<string> beschriftung, Func<object, int> klick);

    // ---- ab Version 5 (1.439) -----------------------------------------

    /// <summary>
    /// Wenige Wörter als Knöpfe zur Wahl: ein Klick wählt, Esc bricht ab (null).
    /// </summary>
    string? WortWahl(string titel, string text, IReadOnlyList<string> woerter);

    // ---- ab Version 6 (1.475) -----------------------------------------

    /// <summary>
    /// Ein Tastenkürzel im Hauptfenster anmelden (Erweiterungen/Tastenkuerzel.cs), z. B.
    /// TastenkuerzelAnmelden("Strg+Umschalt+F7", "Mein Fenster öffnen", Oeffnen, "erweiterungen").
    /// tasten: Text wie "Strg+Umschalt+F7" (Strg, Umschalt, Alt; Taste allein nur F1 bis F24).
    /// recht: nur wer dieses Recht hat, löst die Aktion aus (null = jeder).
    /// Gehört das Kürzel schon dem Planer oder einem anderen Plugin, gilt es nicht: Rückgabe false,
    /// Grund im Fehlerprotokoll. Die Aktion läuft im Fenster-Thread; Fehler darin fängt der Planer ab.
    /// </summary>
    bool TastenkuerzelAnmelden(string tasten, string beschreibung, Action aktion, string? recht = null);

    // ---- ab Version 7 (1.488) -----------------------------------------

    /// <summary>
    /// Externe Bestellliste für den Pool (z. B. aus einem Web-Portal). Der Pool bekommt dafür eine
    /// Spalte (Kopf = anzeige) mit Phase/ungelesen; Zeilen mit gleicher Auftrags- oder Bestellnummer
    /// werden mit Ordner-Aufträgen zusammengeführt (Ordner führend, die Liste füllt nur Lücken).
    /// Übernehmen: Datenbank.PoolExternUebernehmen(liste). nummernMuster: Regex für Nummern in Texten.
    /// </summary>
    void PoolExtern(string schluessel, string anzeige, string? nummernMuster);

    /// <summary>Offene Pool-Fenster neu laden (z. B. nachdem ein Plugin im Hintergrund Aufträge übernommen hat).</summary>
    void PoolNeuZeigen();

    // ---- ab Version 8 (1.489) -----------------------------------------

    /// <summary>
    /// Beim Einplanen eines Pool-Auftrags (Plan und My-Planer). vorher: anderen Auftrag nehmen lassen
    /// oder abbrechen (null = nichts eintragen); läuft im Fenster-Thread, darf fragen.
    /// nachher: nach dem Eintragen (Auftrag, Id des neuen Eintrags), etwas später im Fenster-Thread.
    /// </summary>
    void PoolEinplanen(Func<Daten.PoolAuftrag, Plan.PlanZeile, Daten.PoolAuftrag?> vorher, Action<Daten.PoolAuftrag, int> nachher);

    /// <summary>Eigene Knöpfe im Fenster "Auftrag bearbeiten" (Doppelklick im Pool).</summary>
    void PoolBearbeitenKnoepfe(Func<Daten.PoolAuftrag, IEnumerable<PoolBearbeitenKnopf>> knoepfe);

    /// <summary>
    /// Doppelklick auf eine Plan-Spalte (Feldname, z. B. "Erledigt"). aktion liefert, was passieren soll,
    /// oder null (dann macht der Planer, was er sonst macht). Muss schnell sein (wird auch beim Klicken gefragt).
    /// </summary>
    void PlanDoppelklick(string spalte, Func<Plan.PlanZeile, Action?> aktion);

    /// <summary>Ordner und Plugin-Listen jetzt neu einlesen und offene Pool-Fenster auffrischen.</summary>
    Task PoolAbgleichen();

    /// <summary>
    /// Eine Spalte eines Eintrags im Plan ändern (wie getippt: mit Strg + Z, Mehrnutzer-Prüfung, Verlauf).
    /// Nur Spalten wie beim Nachschlagen. false = Eintrag nicht in der angezeigten Woche oder nicht gespeichert.
    /// </summary>
    bool EintragAendern(int einsatzId, string spalte, string? wert, string was);

    // ---- ab Version 9 (1.495) -----------------------------------------

    /// <summary>
    /// Wird ausgeführt, wenn jemand F5 drückt (Plan neu laden), im Fenster-Thread. Langes bitte im Hintergrund
    /// starten (Task.Run), sonst wartet der Plan darauf.
    /// </summary>
    void BeiF5(Action aktion);

    // ---- ab Version 10 (1.551) -----------------------------------------

    /// <summary>
    /// Eigener Punkt im Rechtsklickmenü eines Eintrags im Plan, unter „Serie entfernen …“ (mit Trennlinie davor).
    /// aktiv wird bei jedem Öffnen des Menüs gefragt (false = Punkt ausgeblendet, wie andere graue Punkte);
    /// muss schnell sein. aktion läuft beim Klick im Fenster-Thread und bekommt die Zeile (Org, Auftrag,
    /// Tätigkeit, Produkt, Datum, AuftragLink, EinsatzId …). Fehler darin fängt der Planer ab.
    /// </summary>
    void EintragMenuePunkt(string text, string? tipp, Func<Plan.PlanZeile, bool> aktiv, Action<Plan.PlanZeile> aktion);

    /// <summary>
    /// Eigener Knopf oben im Pool-Fenster, rechts neben „Ordner öffnen“. Anders als PoolKnopf lädt der
    /// Pool danach nicht neu (z. B. für ein eigenes Fenster). klick bekommt das Pool-Fenster (als Besitzer).
    /// </summary>
    void PoolKnopfRechts(string text, string? tipp, Action<object> klick);

    /// <summary>Wert einer Einstellung (Grunddaten › Einstellungen), {USERPROFILE} ersetzt. null = fehlt oder leer.</summary>
    string? Einstellung(string schluessel);

    /// <summary>Die Ablagen des Auftragspools (Einstellung auftragspool_bereiche): Name und Pfad, OneDrive-Ordner gesucht.</summary>
    IReadOnlyList<(string Name, string Pfad)> PoolBereiche();

    // ---- ab Version 11 -------------------------------------------------

    /// <summary>
    /// Eine Liste in einem eigenen Fenster so bedienen wie den Auftragspool: Strg + Mausrad zoomt (50–300 %,
    /// je Raste 10 %), Strg + Mausrad-Klick = 100 %, zwei Finger zoomen; Mausrad-Klick = Steuerkreuz
    /// (Rollen in alle Richtungen), Mausrad seitlich kippen rollt waagrecht. Das normale Mausrad rollt wie immer.
    /// zoom = Startwert in Prozent; gemerkt bekommt den neuen Wert, wenn er gemerkt werden soll (darf null sein).
    /// fenster = das eigene Fenster (Window), liste = die Liste darin (z. B. DataGrid); andere Arten werden übergangen.
    /// Im Fenster-Thread aufrufen, bevor das Fenster gezeigt wird.
    /// </summary>
    void ListeBedienen(object fenster, object liste, int zoom = 100, Action<int>? gemerkt = null);

    /// <summary>
    /// Im Plan zu einem Eintrag springen wie aus der Historie des Auftragspools: Woche wechseln, Eintrag in der
    /// Spalte Auftrag markieren, Planer nach vorn. Die Einträge zu einer Auftragsnummer liefert
    /// Datenbank.PoolHistorie(new PoolAuftrag { AuftragNr = … }). false = Eintrag gerade nicht sichtbar
    /// (Hinweis steht dann in der Statuszeile).
    /// </summary>
    bool EintragZeigen(int einsatzId, DateOnly datum);

    // ---- ab Version 12 -------------------------------------------------

    /// <summary>
    /// Wie ZahnradPunkt, aber der Punkt steht im Zahnrad-Menü direkt unter „Auftragspool …“ (statt unten
    /// bei den Erweiterungen). Ohne geöffnete Datenbank ist er ausgegraut wie der Auftragspool.
    /// </summary>
    void ZahnradPunktBeimPool(string text, Action aktion);

    // ---- ab Version 13 -------------------------------------------------

    /// <summary>
    /// Eigene Spalte im Auftragspool (hinten). wert wird beim Anzeigen je Zeile gefragt, muss also schnell sein
    /// (nichts aus der Datenbank je Zeile, keine Fenster). null = leer.
    /// </summary>
    void PoolSpalte(string kopf, Func<Daten.PoolAuftrag, string?> wert, double breite = 70);

    // ---- ab Version 14 -------------------------------------------------

    /// <summary>
    /// 1.628: wie PoolSpalte, dazu ein Tooltip je Zelle (z. B. Name zu einer Abkürzung). Beide Funktionen werden
    /// beim Anzeigen gefragt und müssen schnell sein. Tooltip null oder leer = keiner.
    /// </summary>
    void PoolSpalteMitTipp(string kopf, Func<Daten.PoolAuftrag, string?> wert, double breite, Func<Daten.PoolAuftrag, string?> tipp);

    // ---- ab Version 15 -------------------------------------------------

    /// <summary>
    /// 1.633: eigener Punkt im Rechtsklick-Menü des Auftragspools (unter „Ordner öffnen“). sichtbar wird beim Öffnen
    /// des Menüs je Auftrag gefragt (schnell halten), aktion beim Klick.
    /// VBA-Vergleich: ein zusätzlicher Eintrag im Kontextmenü (CommandBars("Cell").Controls.Add).
    /// </summary>
    void PoolMenuePunkt(string text, Func<Daten.PoolAuftrag, bool> sichtbar, Action<Daten.PoolAuftrag> aktion);

    // ---- ab Version 17 -------------------------------------------------

    /// <summary>
    /// 1.671: eigener Punkt im kurzen Rechtsklick-Menü einer Spalte (heute: "Erledigt"). fett = Hauptaktion.
    /// aktiv wird beim Öffnen des Menüs je Zeile gefragt (schnell halten).
    /// </summary>
    void SpaltenMenuePunkt(string spalte, string text, string? tipp, bool fett, Func<Plan.PlanZeile, bool> aktiv, Action<Plan.PlanZeile> aktion);

    /// <summary>1.671: Nach dem Setzen eines Status über das Menü der Spalte Erledigt: Zeile (vorher) und neues Zeichen.</summary>
    void BeiStatusGesetzt(Action<Plan.PlanZeile, string> aktion);

    /// <summary>1.671: Braucht ein Eintrag OHNE Auftragsnummer trotzdem eine Rückmeldung? (z. B. eine Nummer im Text)</summary>
    void RueckmeldungPflichtWenn(Func<Daten.Rueckmeldung.PlanZeileDaten, bool> pflicht);

    /// <summary>1.671: weitere Zeilen für die Liste „Offene Aufträge“ (zählen im roten Kreis mit). Läuft im Hintergrund.</summary>
    void OffeneAuftraegeDazu(Func<IReadOnlyList<Erweiterungen.OffenerPunkt>> liste);

    /// <summary>1.671: Plan in allen Fenstern neu laden (z. B. nach dem Speichern eines Aufmaßes).</summary>
    void PlanNeuLaden();

    /// <summary>
    /// 1.671: Status (Spalte Erledigt) eines Eintrags setzen, z. B. „✔“ nach „Speichern + erledigt“. Gleiche Regeln wie im
    /// Menü (planen, oder eigene Zeile mit Recht eigenen_status). Ruft BeiStatusGesetzt NICHT auf. false = nicht erlaubt/nicht gefunden.
    /// </summary>
    bool EintragStatus(Plan.PlanZeile zeile, string symbol);

    // ---- ab Version 18 -------------------------------------------------

    /// <summary>1.672: Darf der angemeldete Benutzer im aktiven Planer-Fenster planen (Plan nicht nur lesen)?</summary>
    bool DarfPlanen { get; }

    // ---- ab Version 19 -------------------------------------------------

    /// <summary>
    /// 1.680: Bei „Tag erledigt“ (✔, ✔!) fehlt noch ein Nachweis (z. B. das Aufmaß)? Dann wird der Haken ab dem nächsten
    /// Arbeitstag hellrot, die Zelle bekommt für alle einen roten Rand und blinkt beim Verantwortlichen.
    /// Wird beim Zeichnen des Plans gefragt: schnell halten (gemerkte Daten, keine Abfrage je Zeile).
    /// </summary>
    void RueckmeldungNachweisFehlt(Func<Plan.PlanZeile, bool> fehlt);

    /// <summary>
    /// 1.692: Knopf für Tests und Diagnose im Strg + X-Fenster (das sehen nur Administratoren), statt in den
    /// normalen Menüs. Das Fenster schließt sich vor dem Ausführen.
    /// </summary>
    void TestPunkt(string text, string? tipp, Action aktion);

    /// <summary>
    /// 1.720: Kurzer Zusatz hinter dem Text einer Spalte, nur in der Anzeige (z. B. " ✓" hinter der Org, wenn
    /// schon etwas erledigt ist). null = kein Zusatz. Wird beim Zeichnen gefragt: schnell halten.
    /// </summary>
    void ZellZusatz(string spalte, Func<Plan.PlanZeile, string?> zusatz);

    /// <summary>1.721: wie ZellZusatz, aber in der normalen Schrift der Zelle (z. B. „, ST27-005“ hinter der Auftragsnummer).</summary>
    void ZellZusatzText(string spalte, Func<Plan.PlanZeile, string?> zusatz);

    /// <summary>
    /// 1.721: Untermenü im Rechtsklick des Auftragspools („Text ▸“). punkte wird beim Öffnen je Auftrag gefragt;
    /// null oder leer = das Untermenü fehlt. Jeder Punkt: Text, Tooltip, Aktion beim Klick.
    /// VBA-Vergleich: ein CommandBarPopup mit eigenen Controls darunter.
    /// </summary>
    void PoolUntermenue(string text, Func<Daten.PoolAuftrag, IReadOnlyList<(string Text, string? Tipp, Action Aktion)>?> punkte);

    // ---- ab Version 23 -------------------------------------------------

    /// <summary>
    /// 1.723: Zeile im Hilfe-Fenster (F1). wo = Feldname einer Plan-Spalte (z. B. "Erledigt", dann steht die Zeile oben,
    /// wenn diese Spalte markiert ist) oder ein Bereich (z. B. "Auftragspool"). Beispiel: ("Erledigt", "Doppelklick", "Aufmaß öffnen").
    /// </summary>
    void HilfeZeile(string wo, string bedienung, string wirkung);

    /// <summary>1.723: Knopf unten im Hilfe-Fenster, z. B. „Handbuch öffnen“. Ohne Aufruf gibt es keinen solchen Knopf.</summary>
    void HilfeHandbuch(string text, Action oeffnen);

    // ---- ab Version 25 -------------------------------------------------

    /// <summary>
    /// 1.734: Hinweis je Pool-Auftrag. Liefert die Funktion einen Text, steht die Ablage rot und fett
    /// da, der Text ist der Tooltip. Wird beim Filtern je Zeile gefragt, muss also schnell sein. null = kein Hinweis.
    /// </summary>
    void PoolAblageHinweis(Func<Daten.PoolAuftrag, string?> hinweis);

    // ---- ab Version 26 -------------------------------------------------

    /// <summary>
    /// 1.735: zum Eintrag springen, die Zelle der Spalte (Feldname, z. B. "Erledigt") markieren und dort ausführen,
    /// was ein Doppelklick tun würde. false = Eintrag gerade nicht sichtbar oder kein Doppelklick dort.
    /// </summary>
    bool EintragOeffnen(int einsatzId, DateOnly datum, string spalte);

    // ---- ab Version 27 -------------------------------------------------

    /// <summary>
    /// 1.745: eigene Karte im Report (Knopf neben „Fahrzeuge“). bauen bekommt den Zeitraum (Org = Name der Karte,
    /// keine Einträge) und liefert Oberfläche + Kopiertext. breite = so breit soll das Fenster werden, wenn die Karte
    /// gewählt wird (0 = egal).
    /// </summary>
    void ReportKarte(string name, double breite, Func<ReportAnfrage, ReportAbschnitt?> bauen);

    // ---- ab Version 28 -------------------------------------------------

    /// <summary>
    /// 1.748: Eine eigene Liste mit Aufträgen bekommt das Rechtsklick-Menü des Auftragspools und lässt sich wie der
    /// Pool in den Plan ziehen. auftragAus = aus einer Zeile (Item der Liste) den Pool-Auftrag machen (null = keiner).
    /// statusZeile = TextBlock für Hinweise (darf null sein). Zoom/Rollen dazu weiter mit ListeBedienen.
    /// Im Fenster-Thread aufrufen.
    /// </summary>
    void PoolListeBedienen(object fenster, object liste, Func<object, Daten.PoolAuftrag?> auftragAus, object? statusZeile);

    // ---- ab Version 29 -------------------------------------------------

    /// <summary>
    /// 1.775: Ein Handbuch, das das Hilfe-Fenster (F1) zeigt: Inhaltsbaum, Suche, Querverweise. html liefert den Text als
    /// HTML (wird erst beim ersten F1 abgefragt): h1 = Teil, h2 (mit id) = Kapitel, h3 = Abschnitt; &lt;style&gt;-Blöcke
    /// gelten nur für den Text. Optional &lt;meta name="hilfe-titel" content="…"&gt; und
    /// &lt;script type="application/json" id="hilfe-orte"&gt;{"spalte:Zeit":"anker", "MyPlaner":"anker", "plan":"anker"}&lt;/script&gt;:
    /// wohin F1 je Spalte springt. Die Seiten „Bedienung im Programm“ (alle Tasten, auch die der Plugins) hängt der
    /// Planer selbst an. Ohne Aufruf zeigt das Hilfe-Fenster nur diese Seiten.
    /// VBA-Vergleich: eine .chm-Hilfedatei, die man mit Application.Help öffnet, nur im Plugin mitgeliefert.
    /// </summary>
    void HilfeBuch(string titel, Func<string> html);

    // ---- ab Version 30 -------------------------------------------------

    /// <summary>
    /// 1.780: wie HilfeZeile, dazu kapitel = Anker (id) eines Kapitels oder Abschnitts im Handbuch (HilfeBuch).
    /// Hinter der Wirkung steht dann ein Link „Ausführlich: …“ dorthin; gibt es den Anker im Buch nicht, fehlt der Link.
    /// </summary>
    void HilfeZeile(string wo, string bedienung, string wirkung, string kapitel);

    /// <summary>
    /// 1.780: Erklärsatz einer Spalte (Feldname, z. B. "Org") im Hilfe-Fenster ersetzen; steht unter der Überschrift
    /// der Spalte und im Kasten bei F1. Leerer Text = keinen Satz zeigen.
    /// </summary>
    void HilfeSpalte(string feld, string erklaerung);

    // ---- ab Version 31 -------------------------------------------------

    /// <summary>1.781: wie EintragMenuePunkt, der Punkt steht aber ganz oben im Rechtsklickmenü (Trennlinie darunter).</summary>
    void EintragMenuePunktOben(string text, string? tipp, Func<Plan.PlanZeile, bool> aktiv, Action<Plan.PlanZeile> aktion);

    // ---- ab Version 32 -------------------------------------------------

    /// <summary>
    /// 1.798: eigener Punkt im Rechtsklick auf einen Tag im My-Planer (Tageskopf in Tag/Woche/3 Wochen,
    /// Tageszahl im Monat, Tagesschild in der Planungsansicht). Die Aktion bekommt das Datum dieses Tages.
    /// Für das Tagesschild im Plan selbst: EintragMenuePunkt mit aktiv = Zeile ist Tageskopf.
    /// </summary>
    void MyPlanerTagMenuePunkt(string text, string? tipp, Action<DateOnly> aktion);

    // ---- ab Version 33 -------------------------------------------------

    /// <summary>
    /// 1.803: Punkt ganz oben im Rechtsklickmenü, aber nur, wenn mit der rechten Maustaste in diese Spalte geklickt wurde
    /// (Feldname wie in PlanZeile, z. B. "Ort"). In anderen Spalten ist er nicht zu sehen.
    /// </summary>
    void EintragMenuePunktSpalte(string spalte, string text, string? tipp, Func<Plan.PlanZeile, bool> aktiv, Action<Plan.PlanZeile> aktion);

    /// <summary>
    /// 1.803: Link für die Spalte Ort, wenn der Eintrag keinen eigenen hat (z. B. genauer Punkt aus einer eigenen Punktliste).
    /// Wird beim Laden des Plans je Zeile gefragt (schnell halten), null = kein Vorschlag, dann gilt der Karten-Link zur Adresse.
    /// </summary>
    void OrtLinkVorschlag(Func<Plan.PlanZeile, string?> link);

    // ---- ab Version 34 -------------------------------------------------

    /// <summary>
    /// 1.804: Knopf in Grunddaten › Einstellungen › Sonstiges, unter der Überschrift gruppe. Für Seltenes, das nicht
    /// ins Zahnrad gehört (z. B. eine Liste einlesen). Wer den Knopf sehen darf, entscheidet das Plugin beim Anmelden.
    /// </summary>
    void EinstellungKnopf(string gruppe, string text, string? tipp, Action aktion);

    // ---- ab Version 35 -------------------------------------------------

    /// <summary>
    /// 1.807: Nach dem Tippen in der Spalte Ort (Enter) darf das Plugin den Text ergänzen, z. B. den Ortsnamen vor eine
    /// Anlagennummer setzen. Rückgabe = neuer Text, null = so lassen. Gespeichert wird dann der neue Text (ein Strg + Z).
    /// </summary>
    void OrtErgaenzen(Func<Plan.PlanZeile, string, string?> ergaenzen);

    /// <summary>
    /// 1.808: Wird in Grunddaten › Mitarbeiter eine Rolle hinzugefügt, beendet oder tritt die Person aus, darf das Plugin
    /// einen Hinweis zeigen (z. B. „Bitte auch in Gruppe X eintragen“), auf Wunsch mit Knopf, der eine Adresse öffnet.
    /// Rückgabe null = nichts zu sagen.
    /// </summary>
    void RollenHinweis(Func<RollenAenderung, RollenHinweis?> hinweis);
}
