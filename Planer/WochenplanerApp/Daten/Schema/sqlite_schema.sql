-- =====================================================================
--  Wochenplaner – Datenbankmodell (Teil 1: Tabellen und Ansichten)
--  Version 11 (01.12.2026): auftrag.masten/stationen/planungsnotiz und
--  auftrag_verlauf (Verschiebungen), Planer 1.201.
--  Version 10 (01.12.2026): auftrag (Auftragspool, Planer 1.199).
--  Version 9 (26.11.2026): serientermin.taetigkeit_html / hinweis_html (Serien
--  mit formatiertem Text, wie im Planer).
--  Version 8 (26.11.2026): urlaubssperre.qualifikation_id (Sperre nur für das
--  Team, also alle mit einer bestimmten Qualifikation).
--  Version 7 (26.11.2026): serientermin.gruppe_id (Serien, die zusammen für
--  mehrere Personen angelegt wurden, lassen sich gemeinsam ändern).
--  Version 6 (25.11.2026): Urlaub beantragen und genehmigen (urlaubsantrag,
--  einsatz.urlaubsantrag_id), Urlaubssperren (urlaubssperre), Recht 'urlaub'.
--  Version 5 (24.11.2026): einsatz_format mit unterstrichen, Schriftgröße und
--  text_html (einzelne Wörter formatiert); einsatz.info_titel (eigener Name
--  einer Infozeile); Team-Fahrzeuge gehören zu Nordhafen.
--  Version 4 (24.11.2026): Ort-Link, Hervorhebungen einzelner Felder
--  (einsatz_format), Namensfarbe je Org, Farben der Wochentage.
--  Version 3 (21.11.2026): "Org" statt "Kürzel", Anhänger und Ausrüstung,
--  Löschregel nach Löschfrist, SQL-Server-Fassung.
--  Version 2 (05.10.2026): Abteilungen, Standorte, Rollen mit Zeitraum,
--  Rechte, Zähler aus der Historie, Pool "Wieder einplanen".
-- =====================================================================
-- <<SQLITE
--  Diese Datei ist die SQLITE-Fassung (Testbetrieb, eine Datei).
--  Die SQL-SERVER-Fassung im Ordner ../SQLServer wird aus dieser Datei
--  erzeugt (Werkzeug/sqlserver_erzeugen.py). Änderungen also HIER machen
--  und danach die SQL-Server-Fassung neu erzeugen lassen.
-- SQLITE>>
-- <<SQLSERVER
-- --  Diese Datei ist die SQL-SERVER-Fassung (SQL Server Express 2022 zum
-- --  Testen, später der Firmenserver). Ausführen in SSMS, siehe README.md.
-- --  ACHTUNG: Das Skript löscht zuerst alle Tabellen samt Inhalt und legt
-- --  sie neu an. Nur für den Aufbau und den Testbetrieb gedacht.
-- SQLSERVER>>
--
--  Reihenfolge: 01_schema.sql, 02_grunddaten.sql, dann ENTWEDER
--  03_testdaten.sql (erfundene Daten) ODER 03_echtdaten.sql (echte Daten
--  aus dem alten Planer). Siehe README.md.
--
--  Regeln, damit beide Fassungen gleich bleiben:
--    * Datentypen wie bei SQL Server (NVARCHAR, DATE, DATETIME, BIT, INT).
--      SQLite akzeptiert diese Namen, SQL Server braucht sie genau so.
--    * Primärschlüssel:
--        SQLite    : id INTEGER PRIMARY KEY          (zählt automatisch hoch)
--        SQL Server: id INT IDENTITY(1,1) PRIMARY KEY
--    * Datum: SQL Server speichert es als echten Datumstyp (DATE). SQLite
--      kennt keinen und speichert Text 'JJJJ-MM-TT' (z. B. '2026-10-05'),
--      so sortiert es richtig. Angezeigt wird immer TT.MM.JJJJ, das macht
--      das Programm bzw. die Power App.
--    * Ja/Nein-Felder sind BIT mit 0 (Nein) und 1 (Ja).
--    * Keine Umlaute in Tabellen- und Spaltennamen (ä -> ae usw.).
-- <<SQLITE
--    * Wo SQLite und SQL Server wirklich verschieden sind, stehen beide
--      Varianten untereinander, markiert mit "<<SQLITE" bzw. "<<SQLSERVER".
--      Die SQL-Server-Variante ist hier auskommentiert.
-- SQLITE>>
--
--  Ein Grundmuster kommt mehrfach vor: ZEITRÄUME mit gueltig_von und
--  gueltig_bis. gueltig_bis = NULL heißt "unbefristet". Damit lassen sich
--  temporäre Dinge abbilden, ohne alte Daten zu verlieren:
--    * ein Monteur ist drei Wochen an einem anderen Standort
--    * ein Monteur springt eine Woche als Steuerer ein
--    * ein Mitarbeiter kommt neu dazu oder scheidet aus
--  VBA-Vergleich: wie eine Liste mit Spalten "von" und "bis", die man mit
--  If datum >= von And (bis = "" Or datum <= bis) durchsucht.
-- =====================================================================

-- <<SQLITE
-- Fremdschlüssel-Prüfung einschalten (sonst prüft SQLite sie NICHT).
-- SQL Server prüft sie immer, dort entfällt die Zeile.
PRAGMA foreign_keys = ON;
-- SQLITE>>

-- Alte Ansichten und Tabellen entfernen, damit das Skript mehrfach laufen
-- kann. ACHTUNG: Löscht alle Daten! Nur für den Testbetrieb gedacht.
-- Die Reihenfolge ist wichtig: erst die Tabellen, die auf andere zeigen.
-- (Auch alte Namen stehen hier, z. B. "kuerzel" aus Version 2, damit eine
-- alte Testdatenbank sauber wird.)
DROP VIEW  IF EXISTS v_tagesplan;
DROP VIEW  IF EXISTS v_bereitschaft;
DROP VIEW  IF EXISTS v_fahrzeug_doppelbelegung;
DROP VIEW  IF EXISTS v_fehlende_berechtigung;
DROP VIEW  IF EXISTS v_zaehler;
DROP VIEW  IF EXISTS v_wieder_einplanen;
DROP VIEW  IF EXISTS v_ausruestung_doppelbelegung;
DROP VIEW  IF EXISTS v_ausruestung_warnung;
DROP VIEW  IF EXISTS v_loeschbar_mitarbeiter;
DROP VIEW  IF EXISTS v_loeschbar_fahrzeug;
DROP VIEW  IF EXISTS v_loeschbar_ausruestung;
DROP TABLE IF EXISTS auftrag_verlauf;
DROP TABLE IF EXISTS auftrag;
DROP TABLE IF EXISTS sitzung;
DROP TABLE IF EXISTS tag_stand;
DROP TABLE IF EXISTS grunddaten_stand;
DROP TABLE IF EXISTS zaehler_korrektur;
DROP TABLE IF EXISTS bereitschaft;
DROP TABLE IF EXISTS einsatz_ausruestung;
DROP TABLE IF EXISTS einsatz_format;
DROP TABLE IF EXISTS einsatz;
DROP TABLE IF EXISTS urlaubssperre;
DROP TABLE IF EXISTS urlaubsantrag;
DROP TABLE IF EXISTS serientermin;
DROP TABLE IF EXISTS aus_team_mitglied;
DROP TABLE IF EXISTS aus_team;
DROP TABLE IF EXISTS aus_rotation;
DROP TABLE IF EXISTS woche;
DROP TABLE IF EXISTS wochen_automatik;
DROP TABLE IF EXISTS feiertag;
DROP TABLE IF EXISTS mitarbeiter_qualifikation;
DROP TABLE IF EXISTS mitarbeiter_rolle;
DROP TABLE IF EXISTS mitarbeiter_standort;
DROP TABLE IF EXISTS ausruestung_fahrzeug;
DROP TABLE IF EXISTS ausruestung;
DROP TABLE IF EXISTS fahrzeug_merkmal;
DROP TABLE IF EXISTS fahrzeug;
DROP TABLE IF EXISTS mitarbeiter;
DROP TABLE IF EXISTS rolle_recht;
DROP TABLE IF EXISTS recht;
DROP TABLE IF EXISTS rolle;
DROP TABLE IF EXISTS fahrzeuggruppe;
DROP TABLE IF EXISTS qualifikation;
DROP TABLE IF EXISTS fuehrerschein_deckt;
DROP TABLE IF EXISTS fuehrerscheinklasse;
DROP TABLE IF EXISTS erledigt_status;
DROP TABLE IF EXISTS org;
DROP TABLE IF EXISTS kuerzel;
DROP TABLE IF EXISTS gruppe;
DROP TABLE IF EXISTS plangruppe;
DROP TABLE IF EXISTS standort;
DROP TABLE IF EXISTS betriebsstelle;
DROP TABLE IF EXISTS abteilung;
DROP TABLE IF EXISTS einstellung;


-- =====================================================================
--  A) EINSTELLUNGEN UND ORGANISATION
-- =====================================================================

-- ---------------------------------------------------------------------
-- einstellung: einzelne Werte, die das Programm braucht.
-- Excel: benannte Zellen in "Grunddaten" (G2, I2, mAB_...).
-- ---------------------------------------------------------------------
CREATE TABLE einstellung (
    schluessel   NVARCHAR(50)  NOT NULL PRIMARY KEY,  -- z. B. 'aufbewahrung_jahre'
    wert         NVARCHAR(400) NULL,                  -- immer als Text gespeichert
    beschreibung NVARCHAR(400) NULL
);

-- ---------------------------------------------------------------------
-- abteilung: Heute gibt es eine. Später kann eine zweite Abteilung ihren
-- eigenen Plan bekommen; Standorte, Plangruppen, Org-Werte und Fahrzeuge
-- hängen deshalb an einer Abteilung. Wer in welche Abteilung schauen
-- darf, regeln die Rollen (mitarbeiter_rolle.abteilung_id).
-- ---------------------------------------------------------------------
CREATE TABLE abteilung (
    id    INTEGER PRIMARY KEY,                       -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    name  NVARCHAR(100) NOT NULL UNIQUE,
    aktiv BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1))
);

-- ---------------------------------------------------------------------
-- aenderung: Änderungszähler je Abteilung (1.185). Jede Transaktion, die
-- Einträge ändert, erhöht ihn um 1 und schreibt den neuen Stand in
-- einsatz.version. So erkennt das Programm ohne Uhrzeit, ob jemand
-- anderes inzwischen gespeichert hat.
-- ---------------------------------------------------------------------
CREATE TABLE aenderung (
    abteilung_id INT NOT NULL PRIMARY KEY REFERENCES abteilung (id),
    zaehler      BIGINT NOT NULL DEFAULT 0
);

-- ---------------------------------------------------------------------
-- grunddaten_stand und tag_stand: Zähler für "Woche schneller laden"
-- (Planer 1.245). Der Planer merkt sich geladene Wochen und fragt zuerst
-- nur diese Zähler ab; neu geholt wird nur, was sich geändert hat.
-- Hochgezählt wird von TRIGGERN in der Datenbank, nicht vom Programm,
-- damit keine Änderung vergessen werden kann. Die Trigger legt der
-- Planer beim Start selbst an (PlanerDatenbank.Zwischenspeicher.cs):
--   * trg_gd_<tabelle>: jede Tabelle außer einsatz, einsatz_ausruestung,
--     einsatz_format, bereitschaft, sitzung, aenderung, auftrag,
--     auftrag_verlauf und den beiden Zählern -> grunddaten_stand + 1.
--     Neue Tabellen bekommen ihren Trigger beim nächsten Start.
--   * trg_tag_...: einsatz, einsatz_ausruestung, einsatz_format,
--     bereitschaft -> tag_stand des betroffenen Tags + 1.
-- SQL Server: der erste Start muss mit Rechten zum Anlegen von Triggern
-- laufen (db_owner).
-- ---------------------------------------------------------------------
CREATE TABLE grunddaten_stand (
    id      INT NOT NULL PRIMARY KEY,            -- immer 1 (genau eine Zeile)
    zaehler BIGINT NOT NULL DEFAULT 0            -- steigt bei jeder Änderung an Grunddaten
);

CREATE TABLE tag_stand (
    datum   DATE NOT NULL PRIMARY KEY,
    zaehler BIGINT NOT NULL DEFAULT 0,           -- Eintrag neu/gelöscht/umgeplant, Anhänger: Tag ganz neu laden
    text    BIGINT NOT NULL DEFAULT 0,           -- nur Text geändert (Tätigkeit, Ort ...): nur die Einträge
    format  BIGINT NOT NULL DEFAULT 0,           -- Hervorhebung geändert
    bereit  BIGINT NOT NULL DEFAULT 0            -- Bereitschaft geändert
);

-- ---------------------------------------------------------------------
-- standort: Westbrück, Nordhafen, Südtal.
-- Excel: standen wie Mitarbeiter in der Liste (Infozeile "x45" usw.).
-- Jetzt eine eigene Tabelle. Infos für den ganzen Standort (Sommerfest,
-- Bauarbeiten, Fahrzeug bleibt am Hof) sind Einsätze mit standort_id.
-- set_region: aus welchem Standort der Sonderdienst West bzw. Ost kommt.
-- ---------------------------------------------------------------------
CREATE TABLE standort (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id      INT NOT NULL REFERENCES abteilung (id),
    name              NVARCHAR(50) NOT NULL,         -- 'Nordhafen'
    kurzname          NVARCHAR(10) NULL,             -- 'NOR'
    set_region        NVARCHAR(10) NULL CHECK (set_region IN ('West', 'Ost')),
    lagernummer       NVARCHAR(20) NULL,             -- Lagernummer des Standorts, z. B. 'x45' (wie im alten Excel)
    aktiv             BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1)),
    UNIQUE (abteilung_id, name)
);

-- ---------------------------------------------------------------------
-- plangruppe: die Abschnitte im Tagesplan, in dieser Reihenfolge und
-- mit dieser Hintergrundfarbe. Es gibt zwei Sorten:
--   * Standort-Gruppen (standort_id gefüllt): Westbrück, Nordhafen,
--     Südtal. Hier steht, wer an dem Tag diesem Standort
--     zugeordnet ist und keine Rolle mit eigener Gruppe hat.
--   * Rollen-Gruppen (standort_id leer): Steuerung, SB, Ausbildung.
--     Welche Rolle in welche Gruppe gehört, steht bei der Rolle.
-- Ein Steuerer erscheint so automatisch unter "Steuerung", ohne dass
-- jemand eine Liste pflegt. Excel: Abschnitte in "Grunddaten".
-- ---------------------------------------------------------------------
CREATE TABLE plangruppe (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id      INT NOT NULL REFERENCES abteilung (id),
    name              NVARCHAR(50) NOT NULL,         -- 'Steuerung'
    standort_id       INT NULL REFERENCES standort (id),
    farbe_hintergrund NVARCHAR(7)  NULL,             -- '#EDEDED'
    nach_standort_unterteilen BIT NOT NULL DEFAULT 0 -- 1 = innerhalb der Gruppe nach Standort sortieren
                      CHECK (nach_standort_unterteilen IN (0, 1)),  --     (Ausbildung NOR / Ausbildung Bie)
    sortierung        INT NOT NULL DEFAULT 0,
    aktiv             BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1)),
    UNIQUE (abteilung_id, name)
);

-- ---------------------------------------------------------------------
-- betriebsstelle: D1 bis D12 und F. Heute nur zum Nachschlagen.
-- ---------------------------------------------------------------------
CREATE TABLE betriebsstelle (
    kuerzel     NVARCHAR(10)  NOT NULL PRIMARY KEY,  -- 'D9'
    bezeichnung NVARCHAR(200) NULL,                  -- 'Nordhafen, Lindenau'
    sortierung  INT NOT NULL DEFAULT 0
);


-- =====================================================================
--  B) ROLLEN UND RECHTE
-- =====================================================================

-- ---------------------------------------------------------------------
-- recht: was man im Programm tun darf. Die Liste ist fest im Programm
-- verankert (der C#-Code fragt z. B. "darf er 'planen'?"), die Zuordnung
-- zu Rollen ist frei einstellbar.
-- ---------------------------------------------------------------------
CREATE TABLE recht (
    code         NVARCHAR(40)  NOT NULL PRIMARY KEY, -- 'planen'
    beschreibung NVARCHAR(200) NULL
);

-- ---------------------------------------------------------------------
-- rolle: Steuerer, Monteur, SB-Monteur, Ausbilder, Auszubildender ...
-- Eine Person kann mehrere Rollen haben (Ausbilder UND Monteur).
--   plangruppe_id   : Rolle hat eigene Gruppe im Plan (Steuerung, SB,
--                     Ausbildung). Leer = Person steht bei ihrem Standort.
--   prioritaet      : Hat jemand mehrere Rollen mit eigener Gruppe,
--                     gewinnt die kleinste Zahl.
--   farbe_hintergrund: eigene Namensfarbe (z. B. Ausbilder), sonst die
--                     Farbe der Plangruppe.
-- ---------------------------------------------------------------------
CREATE TABLE rolle (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    name              NVARCHAR(50) NOT NULL UNIQUE,  -- 'Steuerer'
    plangruppe_id     INT NULL REFERENCES plangruppe (id),
    prioritaet        INT NOT NULL DEFAULT 100,
    farbe_hintergrund NVARCHAR(7) NULL,
    erscheint_im_plan BIT NOT NULL DEFAULT 1         -- 0 = z. B. reine Leser aus anderen Abteilungen
                      CHECK (erscheint_im_plan IN (0, 1)),
    sortierung        INT NOT NULL DEFAULT 0
);

-- rolle_recht: welche Rolle welches Recht hat.
CREATE TABLE rolle_recht (
    rolle_id   INT NOT NULL REFERENCES rolle (id) ON DELETE CASCADE,
    recht_code NVARCHAR(40) NOT NULL REFERENCES recht (code),
    PRIMARY KEY (rolle_id, recht_code)
);


-- =====================================================================
--  C) STAMMDATEN
-- =====================================================================

-- ---------------------------------------------------------------------
-- org: Werte der Spalte "Org" = Arten von Arbeit oder Abwesenheit
-- (AV, Mitarbeit, Abwesend, Team, Kurs, HomeOffice, Sonderdienst ...).
-- Tabelle und Spalte heißen wie im alten Planer "Org" (bis Version 2:
-- "kuerzel"). Die Spalte kuerzel ist der kurze Text, der in der Zelle
-- steht ('AV'), beschreibung der lange Text.
-- Frei änderbar durch Berechtigte (neue Org = neue Zeile).
--   ist_av     : erscheint in der Auswahlliste "Gruppe" (AV des Tages)
--   ist_team   : alle, die am Tag diese Org haben, bilden ein Team
--                (Gruppenmodus, Me-Modus, Horizontal; Planer 1.261, z. B. Team)
--   zaehler_art: Tage mit dieser Org zählen für diesen Zähler (freier Name,
--                z. B. Sonderdienst und Team, siehe Ansicht v_zaehler).
-- ---------------------------------------------------------------------
CREATE TABLE org (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id      INT NULL REFERENCES abteilung (id),  -- NULL = für alle Abteilungen
    kuerzel           NVARCHAR(20)  NOT NULL,        -- 'AV' (steht in der Spalte "Org")
    beschreibung      NVARCHAR(200) NULL,            -- 'Arbeitsverantwortlicher'
    farbe_hintergrund NVARCHAR(7)   NULL,
    farbe_schrift     NVARCHAR(7)   NULL,
    fett              BIT NOT NULL DEFAULT 0 CHECK (fett IN (0, 1)),
    -- So sieht der NAME der Person aus, wenn sie an dem Tag diese Org hat
    -- (Excel: bedingte Formatierung auf Spalte C:D, z. B. Abwesend grau,
    -- Sonderdienst blau und fett). NULL = Farbe der Plangruppe bleibt; bei
    -- ist_abwesend = 1 und leerem Hintergrund wird sie blasser.
    name_farbe_schrift     NVARCHAR(7) NULL,
    name_farbe_hintergrund NVARCHAR(7) NULL,
    name_fett         BIT NOT NULL DEFAULT 0 CHECK (name_fett IN (0, 1)),
    ist_abwesend      BIT NOT NULL DEFAULT 0 CHECK (ist_abwesend IN (0, 1)),
    ist_av            BIT NOT NULL DEFAULT 0 CHECK (ist_av IN (0, 1)),
    ist_team          BIT NOT NULL DEFAULT 0 CHECK (ist_team IN (0, 1)),
    zaehler_art       NVARCHAR(10) NULL,
    -- 1 = vertraulich (Urlaub, Krank, Wunsch 28.11.2026): den echten Wert sieht nur,
    -- wer das Recht 'urlaub' hat (Steuerer). Alle anderen, die Power App und
    -- v_tagesplan sehen "Abwesend". Sollte auch ist_abwesend = 1 haben.
    nur_steuerer      BIT NOT NULL DEFAULT 0 CHECK (nur_steuerer IN (0, 1)),
    sortierung        INT NOT NULL DEFAULT 0,
    aktiv             BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1)),
    UNIQUE (abteilung_id, kuerzel)
);

-- ---------------------------------------------------------------------
-- erledigt_status: Werte der Spalte "Erledigt?".
--   ist_neu_planen = 1: Einträge mit diesem Status landen automatisch im
--   Pool "Wieder einplanen" (Ansicht v_wieder_einplanen).
-- ---------------------------------------------------------------------
CREATE TABLE erledigt_status (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    symbol            NVARCHAR(20)  NOT NULL UNIQUE, -- '✓'
    beschreibung      NVARCHAR(200) NULL,
    farbe_hintergrund NVARCHAR(7)   NULL,
    farbe_schrift     NVARCHAR(7)   NULL,
    fett              BIT NOT NULL DEFAULT 0 CHECK (fett IN (0, 1)),
    ist_neu_planen    BIT NOT NULL DEFAULT 0 CHECK (ist_neu_planen IN (0, 1)),
    sortierung        INT NOT NULL DEFAULT 0,
    aktiv             BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1))
);

-- ---------------------------------------------------------------------
-- fuehrerscheinklasse + fuehrerschein_deckt (Regeln aus PrüfeFahrerlaubnis):
--   Zeile ('CE', 'C1') heißt: "Wer CE hat, darf C1-Fahrzeuge fahren."
-- ---------------------------------------------------------------------
CREATE TABLE fuehrerscheinklasse (
    klasse       NVARCHAR(5)   NOT NULL PRIMARY KEY,
    beschreibung NVARCHAR(200) NULL,
    sortierung   INT NOT NULL DEFAULT 0
);

CREATE TABLE fuehrerschein_deckt (
    vorhanden    NVARCHAR(5) NOT NULL REFERENCES fuehrerscheinklasse (klasse),
    erforderlich NVARCHAR(5) NOT NULL REFERENCES fuehrerscheinklasse (klasse),
    PRIMARY KEY (vorhanden, erforderlich)
);

-- ---------------------------------------------------------------------
-- qualifikation: Fähigkeiten (Skill Tree). Neue Fähigkeit = neue Zeile.
-- Auch "Sonderdienst" und "Team" sind Qualifikationen: wer sie hat, kommt in
-- die jeweilige Rotation.
-- ---------------------------------------------------------------------
CREATE TABLE qualifikation (
    id           INTEGER PRIMARY KEY,                -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    name         NVARCHAR(60)  NOT NULL UNIQUE,
    beschreibung NVARCHAR(200) NULL,
    sortierung   INT NOT NULL DEFAULT 0,
    aktiv        BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1))
);

-- ---------------------------------------------------------------------
-- mitarbeiter: die Person selbst. Wo sie arbeitet und welche Rollen sie
-- hat, steht NICHT hier, sondern mit Zeitraum in mitarbeiter_standort
-- und mitarbeiter_rolle. Neuer Mitarbeiter = eine Zeile hier plus je eine
-- Zeile Standort und Rolle. Kein Umbau von Blättern mehr.
--   gueltig_von/bis: Eintritt und Austritt. Ausgeschiedene bleiben
--   gespeichert, damit alte Einsätze ihren Namen behalten.
--   ist_temporaer:   z. B. Leiharbeiter oder Aushilfe, nur zur Anzeige.
-- ---------------------------------------------------------------------
CREATE TABLE mitarbeiter (
    id                  INTEGER PRIMARY KEY,         -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    anzeigename         NVARCHAR(50)  NOT NULL UNIQUE,  -- 'Muster E.'
    qs_nummer           NVARCHAR(20)  NULL,          -- Excel-Spalte "ID"
    vorname             NVARCHAR(50)  NULL,
    nachname            NVARCHAR(50)  NULL,
    windows_user        NVARCHAR(20)  NULL,          -- Anmeldung im Programm (eindeutig, siehe Index unten)
    email               NVARCHAR(200) NULL,          -- Mail nach Urlaubsentscheidung (seit Planer 1.63)
    fuehrerscheinklasse NVARCHAR(5) NULL REFERENCES fuehrerscheinklasse (klasse),
    ist_temporaer       BIT NOT NULL DEFAULT 0 CHECK (ist_temporaer IN (0, 1)),
    gueltig_von         DATE NULL,                   -- Eintritt (NULL = schon immer)
    gueltig_bis         DATE NULL,                   -- Austritt (NULL = unbefristet)
    sortierung          INT NOT NULL DEFAULT 0,      -- Reihenfolge innerhalb der Plangruppe
    bemerkung           NVARCHAR(400) NULL
);

-- Jede Windows-Kennung darf nur einmal vorkommen, leer darf sie oft sein
-- (Azubis ohne Kennung). Ein "UNIQUE" direkt an der Spalte würde in SQL
-- Server nur EINE leere Kennung erlauben; dieser Index mit WHERE prüft
-- nur die gefüllten. Funktioniert in SQLite und SQL Server gleich.
CREATE UNIQUE INDEX ux_mitarbeiter_windows_user ON mitarbeiter (windows_user)
    WHERE windows_user IS NOT NULL;

-- ---------------------------------------------------------------------
-- mitarbeiter_standort: an welchem Standort jemand in welchem Zeitraum
-- arbeitet. Eine Zeile pro Zeitraum. Temporär an einem anderen Standort
-- = zusätzliche Zeile mit gueltig_von/bis; für diesen Zeitraum gilt die
-- Zeile mit der kleineren Priorität (temporär = 1, Stammstandort = 9).
-- ---------------------------------------------------------------------
CREATE TABLE mitarbeiter_standort (
    id             INTEGER PRIMARY KEY,              -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    mitarbeiter_id INT NOT NULL REFERENCES mitarbeiter (id) ON DELETE CASCADE,
    standort_id    INT NOT NULL REFERENCES standort (id),
    gueltig_von    DATE NULL,
    gueltig_bis    DATE NULL,
    prioritaet     INT NOT NULL DEFAULT 9,           -- 1 = temporäre Abordnung, 9 = Stammstandort
    CHECK (gueltig_bis IS NULL OR gueltig_von IS NULL OR gueltig_bis >= gueltig_von)
);

-- ---------------------------------------------------------------------
-- mitarbeiter_rolle: wer welche Rolle in welchem Zeitraum hat.
-- Ein Monteur springt eine Woche als Steuerer ein = eine Zeile
-- "Steuerer" mit gueltig_von/bis. Danach erlöschen die Rechte von selbst.
-- abteilung_id: in welcher Abteilung die Rolle gilt (für später mehrere Planer).
-- ---------------------------------------------------------------------
CREATE TABLE mitarbeiter_rolle (
    id             INTEGER PRIMARY KEY,              -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    mitarbeiter_id INT NOT NULL REFERENCES mitarbeiter (id) ON DELETE CASCADE,
    rolle_id       INT NOT NULL REFERENCES rolle (id),
    abteilung_id   INT NOT NULL REFERENCES abteilung (id),
    gueltig_von    DATE NULL,
    gueltig_bis    DATE NULL,
    bemerkung      NVARCHAR(200) NULL,               -- z. B. 'Vertretung Urlaub'
    CHECK (gueltig_bis IS NULL OR gueltig_von IS NULL OR gueltig_bis >= gueltig_von)
);

-- ---------------------------------------------------------------------
-- mitarbeiter_qualifikation: wer hat welche Fähigkeit (eine Zeile = "Ja").
-- stufe für Werte wie "mittel" oder "Nur F1 und F2".
-- ---------------------------------------------------------------------
CREATE TABLE mitarbeiter_qualifikation (
    mitarbeiter_id   INT NOT NULL REFERENCES mitarbeiter (id) ON DELETE CASCADE,
    qualifikation_id INT NOT NULL REFERENCES qualifikation (id),
    stufe            NVARCHAR(100) NULL,
    PRIMARY KEY (mitarbeiter_id, qualifikation_id)
);

-- ---------------------------------------------------------------------
-- fahrzeuggruppe: Kennung vor dem "|" (NOR, SÜD, WES, Team) mit Farbe.
-- ---------------------------------------------------------------------
CREATE TABLE fahrzeuggruppe (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    kuerzel           NVARCHAR(10) NOT NULL UNIQUE,  -- 'NOR'
    name              NVARCHAR(50) NULL,
    farbe_hintergrund NVARCHAR(7)  NULL,
    sortierung        INT NOT NULL DEFAULT 0
);

-- ---------------------------------------------------------------------
-- fahrzeug: mit Standort, primärem Fahrer und technischen Daten.
-- Weitere Eigenschaften ohne Programmänderung: fahrzeug_merkmal.
--
-- Primärer Fahrer: Ein Mitarbeiter darf bei MEHREREN Fahrzeugen primärer
-- Fahrer sein (darum bewusst kein UNIQUE). Das primäre Fahrzeug steht nur
-- hier beim Fahrzeug, nicht zusätzlich beim Mitarbeiter.
--
-- Fahrzeug entfernen oder ersetzen: NICHT löschen, sondern aktiv = 0
-- setzen. Ein Ersatzfahrzeug ist eine NEUE Zeile, auch wenn es gleich
-- heißt. So behalten alte Einsätze ihr Fahrzeug. Gelöscht wird ein
-- Fahrzeug erst beim Aufräumen nach der Löschfrist, und nur, wenn es
-- inaktiv ist und kein Einsatz mehr darauf zeigt (Ansicht
-- v_loeschbar_fahrzeug). Aktive Fahrzeuge lassen sich nie löschen
-- (Trigger trg_fahrzeug_nicht_aktiv_loeschen).
-- ---------------------------------------------------------------------
CREATE TABLE fahrzeug (
    id                          INTEGER PRIMARY KEY, -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    bezeichnung                 NVARCHAR(100) NOT NULL,  -- 'WES | SB Bühne 746' (eindeutig unter den aktiven)
    kennzeichen                 NVARCHAR(20)  NULL,
    standort_id                 INT NULL REFERENCES standort (id),
    fahrzeuggruppe_id           INT NULL REFERENCES fahrzeuggruppe (id),
    primaerer_fahrer_id         INT NULL REFERENCES mitarbeiter (id),
    fuehrerschein_erforderlich  NVARCHAR(5) NULL REFERENCES fuehrerscheinklasse (klasse),
    benoetigte_qualifikation_id INT NULL REFERENCES qualifikation (id),  -- Bühne/Kran/Raupe
    zul_gesamtgewicht_kg        INT NULL,
    allrad                      BIT NULL CHECK (allrad IN (0, 1)),
    anhaengerkupplung           BIT NOT NULL DEFAULT 0 CHECK (anhaengerkupplung IN (0, 1)),  -- seit Planer 1.63
    bild                        NVARCHAR(260) NULL,   -- Dateiname im Bilderordner (Einstellung bilder_ordner), seit 1.63
    bild_ausschnitt             NVARCHAR(60)  NULL,   -- gezeigter Ausschnitt 'zoom;x;y' (Anteile), NULL = ganzes Bild, seit 1.75
    arbeitshoehe_m              DECIMAL(5,1) NULL,   -- Bühne
    kran_reichweite_m           DECIMAL(5,1) NULL,   -- Kran
    bemerkung                   NVARCHAR(400) NULL,
    verfuegbar                  BIT NOT NULL DEFAULT 1 CHECK (verfuegbar IN (0, 1)),  -- 0 = z. B. in der Werkstatt
    nicht_verfuegbar_grund      NVARCHAR(200) NULL,  -- warum nicht verfügbar (z. B. 'TÜV bis 05.12.'), seit Planer 1.74
    nicht_verfuegbar_von_id     INT NULL REFERENCES mitarbeiter (id),  -- wer 'nicht verfügbar' gesetzt hat
    nicht_verfuegbar_seit       DATETIME NULL,       -- wann
    nicht_verfuegbar_von        DATE NULL,           -- ab wann nicht verfügbar (leer = ab dem Setzen), seit 1.76
    nicht_verfuegbar_bis        DATE NULL,           -- bis wann (leer = unbegrenzt); danach setzt der Planer wieder 'verfügbar'
    sortierung                  INT NOT NULL DEFAULT 0,
    aktiv                       BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1))
);

-- fahrzeug_merkmal: beliebige weitere Eigenschaften als Name + Wert
-- (z. B. 'Anhängerkupplung' = 'ja'). Wie zusätzliche Spalten, nur ohne
-- dass jemand die Tabelle umbauen muss.
CREATE TABLE fahrzeug_merkmal (
    fahrzeug_id INT NOT NULL REFERENCES fahrzeug (id) ON DELETE CASCADE,
    name        NVARCHAR(60)  NOT NULL,
    wert        NVARCHAR(200) NULL,
    PRIMARY KEY (fahrzeug_id, name)
);

-- Die Bezeichnung muss nur unter den AKTIVEN Fahrzeugen eindeutig sein.
-- So kann ein Ersatzfahrzeug gleich heißen wie das alte (inaktive).
CREATE UNIQUE INDEX ux_fahrzeug_bezeichnung ON fahrzeug (bezeichnung) WHERE aktiv = 1;
-- Schnell finden, welche Fahrzeuge jemand primär fährt.
CREATE INDEX ix_fahrzeug_fahrer ON fahrzeug (primaerer_fahrer_id);

-- ---------------------------------------------------------------------
-- ausruestung: Anhänger und Spezialausrüstung (Überbrückungsgerät,
-- kleines Aggregat ...). Pflegt der Einteiler selbst im Programm, neue
-- Ausrüstung = neue Zeile, ohne Code.
--   art: 'Anhänger' oder 'Gerät'
--   fuehrerschein_erforderlich: Klasse, die der Fahrer für den Anhänger
--        braucht (z. B. 'BE'). Leer = keine Prüfung. Gibt nur eine Warnung
--        (Ansicht v_ausruestung_warnung); gerechnet wird nichts (keine
--        Zuglast o. Ä.).
--   benoetigte_qualifikation_id: z. B. 'Überbrückungsgerät (Team)'.
-- Entfernen wie beim Fahrzeug: aktiv = 0, gelöscht wird erst beim
-- Aufräumen (Ansicht v_loeschbar_ausruestung).
-- ---------------------------------------------------------------------
CREATE TABLE ausruestung (
    id                          INTEGER PRIMARY KEY, -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    bezeichnung                 NVARCHAR(100) NOT NULL,  -- 'NOR | Anhänger Kabeltrommel'
    art                         NVARCHAR(20)  NOT NULL CHECK (art IN ('Anhänger', 'Gerät')),
    kennzeichen                 NVARCHAR(20)  NULL,      -- nur bei Anhängern
    standort_id                 INT NULL REFERENCES standort (id),
    fuehrerschein_erforderlich  NVARCHAR(5) NULL REFERENCES fuehrerscheinklasse (klasse),
    klein_ohne_e                BIT NOT NULL DEFAULT 0 CHECK (klein_ohne_e IN (0, 1)),  -- Anhänger bis 750 kg: keine E-Klasse nötig
    bild                        NVARCHAR(260) NULL,   -- Dateiname im Bilderordner, seit Planer 1.63
    bild_ausschnitt             NVARCHAR(60)  NULL,   -- gezeigter Ausschnitt 'zoom;x;y' (Anteile), NULL = ganzes Bild, seit 1.75
    benoetigte_qualifikation_id INT NULL REFERENCES qualifikation (id),
    bemerkung                   NVARCHAR(400) NULL,
    verfuegbar                  BIT NOT NULL DEFAULT 1 CHECK (verfuegbar IN (0, 1)),  -- 0 = z. B. in Reparatur
    nicht_verfuegbar_grund      NVARCHAR(200) NULL,  -- warum nicht verfügbar (z. B. 'TÜV bis 05.12.'), seit Planer 1.74
    nicht_verfuegbar_von_id     INT NULL REFERENCES mitarbeiter (id),  -- wer 'nicht verfügbar' gesetzt hat
    nicht_verfuegbar_seit       DATETIME NULL,       -- wann
    nicht_verfuegbar_von        DATE NULL,           -- ab wann nicht verfügbar (leer = ab dem Setzen), seit 1.76
    nicht_verfuegbar_bis        DATE NULL,           -- bis wann (leer = unbegrenzt); danach setzt der Planer wieder 'verfügbar'
    sortierung                  INT NOT NULL DEFAULT 0,
    aktiv                       BIT NOT NULL DEFAULT 1 CHECK (aktiv IN (0, 1))
);

CREATE UNIQUE INDEX ux_ausruestung_bezeichnung ON ausruestung (bezeichnung) WHERE aktiv = 1;

-- ---------------------------------------------------------------------
-- ausruestung_fahrzeug: an welche Fahrzeuge eine Ausrüstung passt
-- (z. B. Anhänger nur an Fahrzeuge mit passender Kupplung).
--   KEINE Zeile für eine Ausrüstung = passt an jedes Fahrzeug.
--   Sonst: nur die eingetragenen Fahrzeuge. Ein anderes Fahrzeug gibt
--   eine Warnung, keine Sperre (Ansicht v_ausruestung_warnung).
-- Das Programm hilft beim Pflegen:
--   * neues Fahrzeug: es zeigt alle eingeschränkten Ausrüstungen und
--     fragt, ob das neue Fahrzeug dazu passt
--   * Fahrzeug ersetzen: es bietet an, die Zuordnungen des alten
--     Fahrzeugs zu übernehmen (Beispielabfrage 12)
-- ---------------------------------------------------------------------
CREATE TABLE ausruestung_fahrzeug (
    ausruestung_id INT NOT NULL REFERENCES ausruestung (id) ON DELETE CASCADE,
    fahrzeug_id    INT NOT NULL REFERENCES fahrzeug (id)    ON DELETE CASCADE,
    PRIMARY KEY (ausruestung_id, fahrzeug_id)
);


-- =====================================================================
--  D) KALENDER UND ROTATION
-- =====================================================================

-- ---------------------------------------------------------------------
-- feiertag: vom Programm einmal pro Jahr berechnet und gespeichert.
--   ist_frei = 1 : gesetzlicher Feiertag   ist_frei = 0 : nur Hinweis
-- ---------------------------------------------------------------------
CREATE TABLE feiertag (
    datum    DATE          NOT NULL PRIMARY KEY,
    name     NVARCHAR(60)  NOT NULL,
    ist_frei BIT NOT NULL DEFAULT 1 CHECK (ist_frei IN (0, 1))
);

-- ---------------------------------------------------------------------
-- wochen_automatik: Wochen müssen NICHT angelegt werden – das Programm
-- zeigt jedes Datum einfach an. Diese Tabelle merkt sich nur, für welche
-- Woche Sonderdienst und Team schon automatisch vergeben wurden, damit das kein
-- zweites Mal passiert (auch wenn man sie danach wieder herausnimmt).
-- ---------------------------------------------------------------------
CREATE TABLE wochen_automatik (
    abteilung_id  INT  NOT NULL REFERENCES abteilung (id),
    montag        DATE NOT NULL,                     -- Montag der Woche
    set_am        DATETIME NULL,                     -- wann Sonderdienst vergeben wurde
    aus_ms_am     DATETIME NULL,                     -- wann das Team eingetragen wurde
    aus_team_id   INT NULL,                          -- welches Team (Verweis auf aus_team.id)
    dienst_am     DATETIME NULL,        -- wann der Dienst (Bereitschaft) verteilt wurde (1.525)
    PRIMARY KEY (abteilung_id, montag)
);

-- ---------------------------------------------------------------------
-- verteilung_mitglied / verteilung_regel / verteilung_konto (1.525):
-- faire Verteilung AuS MS, SET, Bereitschaft (Regeln/ROTATION_REGELN.md).
-- art = 'team' (AuS MS), 'sonderdienst' (SET), 'dienst' (Bereitschaft).
-- Die Einstellungen stehen in "einstellung" (Schlüssel verteilung_<Abteilung>_<art>_...).
-- Das Programm legt die Tabellen auch selbst an (SchemaErgaenzen).
-- ---------------------------------------------------------------------
CREATE TABLE verteilung_mitglied (
    abteilung_id   INT NOT NULL,
    art            NVARCHAR(20) NOT NULL,
    mitarbeiter_id INT NOT NULL,
    springer       BIT NOT NULL DEFAULT 0,       -- 1 = nur wenn sonst niemand kann
    faktor_prozent INT NOT NULL DEFAULT 100,     -- Wunschfaktor: 100 = 1,0
    dabei_ab       DATE NULL,                    -- ab hier sammelt die Person Soll
    PRIMARY KEY (abteilung_id, art, mitarbeiter_id)
);

CREATE TABLE verteilung_regel (                  -- Teamregeln (nur AuS MS)
    id INTEGER PRIMARY KEY,
    abteilung_id  INT NOT NULL,
    art           NVARCHAR(20) NOT NULL,
    mitarbeiter_a INT NOT NULL,
    mitarbeiter_b INT NOT NULL,
    mitarbeiter_c INT NULL,                      -- leer = Paar
    typ           NVARCHAR(20) NOT NULL          -- verboten / bevorzugt / vermeiden
);

CREATE TABLE verteilung_konto (                  -- Nachjustieren
    id INTEGER PRIMARY KEY,
    abteilung_id       INT NOT NULL,
    art                NVARCHAR(20) NOT NULL,
    mitarbeiter_id     INT NOT NULL,
    typ                NVARCHAR(20) NOT NULL,    -- pause / korrektur / null (Konto auf 0)
    von                DATE NOT NULL,
    bis                DATE NULL,
    hundertstel        INT NOT NULL DEFAULT 0,   -- Korrektur in Hundertstel Wochen (+150 = +1,5)
    grund              NVARCHAR(200) NULL,
    eingetragen_von_id INT NULL,
    eingetragen_am     DATETIME NULL
);

-- ---------------------------------------------------------------------
-- aus_rotation / aus_team / aus_team_mitglied: der von Hand abgestimmte
-- Rotationsplan (Dreierteams, jeder gleich oft und mit jedem). Excel:
-- "ReiheAUSMS" mit dem wandernden "X" = naechste_position.
-- ---------------------------------------------------------------------
CREATE TABLE aus_rotation (
    id                INTEGER PRIMARY KEY,           -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id      INT NOT NULL REFERENCES abteilung (id),
    name              NVARCHAR(100) NOT NULL,        -- '10 Wochen Standard'
    naechste_position INT NOT NULL DEFAULT 1,
    aktiv             BIT NOT NULL DEFAULT 0 CHECK (aktiv IN (0, 1)),
    UNIQUE (abteilung_id, name)
);

CREATE TABLE aus_team (
    id          INTEGER PRIMARY KEY,                 -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    rotation_id INT NOT NULL REFERENCES aus_rotation (id) ON DELETE CASCADE,
    position    INT NOT NULL,
    UNIQUE (rotation_id, position)
);

CREATE TABLE aus_team_mitglied (
    team_id        INT NOT NULL REFERENCES aus_team (id) ON DELETE CASCADE,
    mitarbeiter_id INT NOT NULL REFERENCES mitarbeiter (id),
    PRIMARY KEY (team_id, mitarbeiter_id)
);


-- =====================================================================
--  E) PLANUNG
-- =====================================================================

-- ---------------------------------------------------------------------
-- serientermin: Vorlage einer Serie. Jeder erzeugte Einsatz verweist auf
-- seine Serie, darum kann man eine Serie komplett (oder ab einem Datum)
-- wieder entfernen.
-- art: 'jeden_tag', 'arbeitstag', 'alle_x_tage', 'woechentlich',
--      'monat_tag_x', 'monat_nter_wochentag'
--      (nter 1–4, 5 = "letzter"; wochentag 1 = Mo … 7 = So)
-- ---------------------------------------------------------------------
CREATE TABLE serientermin (
    id                 INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    mitarbeiter_id     INT NULL REFERENCES mitarbeiter (id),   -- NULL = Serie für einen Standort
    standort_id        INT NULL REFERENCES standort (id),
    art                NVARCHAR(30) NOT NULL CHECK (art IN
                         ('jeden_tag', 'arbeitstag', 'alle_x_tage', 'woechentlich',
                          'monat_tag_x', 'monat_nter_wochentag')),
    start_datum        DATE NOT NULL,
    end_datum          DATE NOT NULL,
    intervall          INT  NOT NULL DEFAULT 1 CHECK (intervall >= 1),
    montag     BIT NOT NULL DEFAULT 0 CHECK (montag     IN (0, 1)),  -- nur bei 'woechentlich'
    dienstag   BIT NOT NULL DEFAULT 0 CHECK (dienstag   IN (0, 1)),
    mittwoch   BIT NOT NULL DEFAULT 0 CHECK (mittwoch   IN (0, 1)),
    donnerstag BIT NOT NULL DEFAULT 0 CHECK (donnerstag IN (0, 1)),
    freitag    BIT NOT NULL DEFAULT 0 CHECK (freitag    IN (0, 1)),
    samstag    BIT NOT NULL DEFAULT 0 CHECK (samstag    IN (0, 1)),
    sonntag    BIT NOT NULL DEFAULT 0 CHECK (sonntag    IN (0, 1)),
    monatstag          INT NULL CHECK (monatstag BETWEEN 1 AND 31),
    nter               INT NULL CHECK (nter BETWEEN 1 AND 5),
    wochentag          INT NULL CHECK (wochentag BETWEEN 1 AND 7),
    feiertage_auslassen BIT NOT NULL DEFAULT 1 CHECK (feiertage_auslassen IN (0, 1)),
    -- Inhalt, der in jeden erzeugten Einsatz kopiert wird:
    org_id             INT NULL REFERENCES org (id),
    av_mitarbeiter_id  INT NULL REFERENCES mitarbeiter (id),
    fahrzeug_id        INT NULL REFERENCES fahrzeug (id),
    taetigkeit         NVARCHAR(1000) NULL,
    ort                NVARCHAR(200)  NULL,
    ort_link           NVARCHAR(1000) NULL,          -- z. B. Google-Maps-Link (Excel: Link auf der Ort-Zelle)
    hinweis            NVARCHAR(1000) NULL,
    zeit               NVARCHAR(50)   NULL,
    auftrag_nr         NVARCHAR(50)   NULL,
    produkt            NVARCHAR(50)   NULL,
    erstellt_von_id    INT NULL REFERENCES mitarbeiter (id),
    erstellt_am        DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    gruppe_id          INT NULL,                     -- zusammen angelegt (Serie für mehrere): ID der ersten Serie (Version 7)
    taetigkeit_html    NVARCHAR(4000) NULL,          -- Formatierung (fett, Farbe ...) wie einsatz_format.text_html (Version 9)
    hinweis_html       NVARCHAR(4000) NULL,          -- dasselbe für den Hinweis (Version 9)
    CHECK (end_datum >= start_datum),
    CHECK ((mitarbeiter_id IS NOT NULL AND standort_id IS NULL)
        OR (mitarbeiter_id IS NULL     AND standort_id IS NOT NULL))
);

-- ---------------------------------------------------------------------
-- urlaubsantrag (Version 6): jeder beantragt seinen Urlaub selbst (Knopf
-- "Urlaub" im Planer, später auch in der Power App). Für jeden Arbeitstag
-- entsteht sofort ein einsatz mit Org "Abwesend", der auf den Antrag zeigt.
--   status 'beantragt': nur Steuerer (Recht 'urlaub') und der Antragsteller
--                       sehen die Tage, in Org steht "beantragt" (hellblau).
--   status 'genehmigt': ganz normaler Abwesend-Eintrag, für alle sichtbar.
--   status 'abgelehnt': die Einsätze sind gelöscht, der Antrag bleibt als
--                       Nachweis (später E-Mail an den Antragsteller).
-- Datenschutz: Es steht nirgends "Urlaub", nur Org "Abwesend".
-- ---------------------------------------------------------------------
CREATE TABLE urlaubsantrag (
    id                 INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id       INT NOT NULL REFERENCES abteilung (id),
    mitarbeiter_id     INT NOT NULL REFERENCES mitarbeiter (id),
    von                DATE NOT NULL,
    bis                DATE NOT NULL,
    status             NVARCHAR(20) NOT NULL DEFAULT 'beantragt'
                       CHECK (status IN ('beantragt', 'genehmigt', 'abgelehnt')),
    beantragt_am       DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    entschieden_von_id INT NULL REFERENCES mitarbeiter (id),
    entschieden_am     DATETIME NULL,
    CHECK (bis >= von)
);

CREATE INDEX ix_urlaubsantrag_status ON urlaubsantrag (abteilung_id, status);

-- ---------------------------------------------------------------------
-- urlaubssperre (Version 6): Tage, an denen niemand Urlaub beantragen kann
-- (nur Steuerer tragen sie ein). plangruppe_id leer = gilt für alle.
-- qualifikation_id (Version 8) gefüllt = nur für wer diese Qualifikation hat
-- (z. B. alle mit einer Team-Qualifikation); plangruppe_id bleibt dann leer.
-- Es gibt absichtlich keinen Weg in der Software darum herum: im Notfall
-- persönlich mit dem Chef reden, der Steuerer trägt es dann von Hand ein.
-- ---------------------------------------------------------------------
-- ---------------------------------------------------------------------
-- sitzung: wer steht gerade in welcher Zelle (Planer 1.174, Mehrnutzer).
-- Je offenem Planer-Fenster eine Zeile, alle paar Sekunden aktualisiert.
-- ---------------------------------------------------------------------
CREATE TABLE sitzung (
    schluessel          NVARCHAR(200) NOT NULL PRIMARY KEY,   -- Rechner|Windows-Benutzer|Fenster
    mitarbeiter_id      INT NULL,
    name                NVARCHAR(100) NOT NULL,
    datum               DATE NULL,
    einsatz_id          INT NULL,
    zeile_mitarbeiter_id INT NULL,
    zeile_standort_id   INT NULL,
    feld                NVARCHAR(40) NULL,
    bearbeitet          INT NOT NULL DEFAULT 0,
    zuletzt             DATETIME NOT NULL,
    entwurf             NVARCHAR(500) NULL     -- Planer 1.241: was gerade getippt wird (Live mitlesen)
);

-- ---------------------------------------------------------------------
-- auftrag: Auftragspool (Planer 1.199). Alle Aufträge aus den Ordnern
-- Ablagen, der Team-Auftragsliste und neuen Bestell-Zips, mit allem, was
-- im Arbeitsauftrag steht (auch was der Wochenplan noch nicht nutzt).
-- quelle: 'ordner' | 'zip' | 'aus_liste'; status: 'offen' | 'fertig' | 'weg'.
-- ---------------------------------------------------------------------
CREATE TABLE auftrag (
    id                  INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id        INT NOT NULL DEFAULT 1,
    quelle              NVARCHAR(20) NULL,
    bereich             NVARCHAR(50) NULL,
    ablage              NVARCHAR(400) NULL,
    status              NVARCHAR(20) NULL,
    ordner_name         NVARCHAR(400) NULL,
    ordner_pfad         NVARCHAR(1000) NULL,
    auftrag_nr          NVARCHAR(50) NULL,
    bestell_nr          NVARCHAR(50) NULL,
    aus_nr              NVARCHAR(50) NULL,
    ort                 NVARCHAR(200) NULL,
    ort_zusatz          NVARCHAR(200) NULL,
    plz                 NVARCHAR(10) NULL,
    plan_ort            NVARCHAR(200) NULL,
    taetigkeit          NVARCHAR(1000) NULL,
    beschreibung        NVARCHAR(1000) NULL,
    leistungsart        NVARCHAR(200) NULL,
    kunde               NVARCHAR(200) NULL,
    betreiber           NVARCHAR(100) NULL,
    betreiber_tel       NVARCHAR(50) NULL,
    ansprechpartner     NVARCHAR(200) NULL,
    ansprechpartner_tel NVARCHAR(50) NULL,
    auftrag_datum       NVARCHAR(30) NULL,
    ausfuehrung_von     DATE NULL,
    ausfuehrung_bis     DATE NULL,
    prioritaet          NVARCHAR(50) NULL,
    firmen              NVARCHAR(1000) NULL,
    bemerkung           NVARCHAR(4000) NULL,
    weitere_hinweise    NVARCHAR(4000) NULL,
    verbundener_auftrag NVARCHAR(1000) NULL,
    unterlagen          NVARCHAR(1000) NULL,
    arbeitsmethode      NVARCHAR(1000) NULL,
    notizen             NVARCHAR(4000) NULL,
    leitung             NVARCHAR(200) NULL,
    ort_link            NVARCHAR(1000) NULL,
    sap_link            NVARCHAR(1000) NULL,
    steuerer_kuerzel    NVARCHAR(20) NULL,
    ordner_datum        DATE NULL,
    ist_aus             BIT NULL,
-- <<SQLITE
    volltext            TEXT NULL,                     -- ganzer Text der PDFs / alle Spalten der Auftragsliste
-- SQLITE>>
-- <<SQLSERVER
--     volltext            NVARCHAR(MAX) NULL,
-- SQLSERVER>>
    masten              NVARCHAR(400) NULL,            -- erkannt, z. B. 'HM 10, LP 2' (V11)
    stationen           NVARCHAR(400) NULL,            -- erkannt, z. B. '665J, A632E5' (V11)
    eingelesen_am       DATETIME NULL,
    planungsnotiz       NVARCHAR(4000) NULL            -- Notiz zur Planung/Steuerung, von Hand (V11)
);
CREATE INDEX ix_auftrag_auftrag_nr ON auftrag (auftrag_nr);
CREATE INDEX ix_auftrag_bestell_nr ON auftrag (bestell_nr);
CREATE INDEX ix_auftrag_aus_nr ON auftrag (aus_nr);

-- auftrag_verlauf: Verschiebungen eines Auftrags im Plan (Eintrag mit der
-- Maus an einen anderen Tag / zu jemand anderem gezogen). Für die Historie
-- im Pool-Fenster (V11, Planer 1.201).
CREATE TABLE auftrag_verlauf (
    id          INTEGER PRIMARY KEY,                   -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    auftrag_nr  NVARCHAR(50) NOT NULL,
    einsatz_id  INT NULL,
    von_datum   DATE NULL,
    nach_datum  DATE NULL,
    von_wem     NVARCHAR(200) NULL,
    nach_wem    NVARCHAR(200) NULL,
    am          DATETIME NULL,
    durch_id    INT NULL
);
CREATE INDEX ix_auftrag_verlauf_nr ON auftrag_verlauf (auftrag_nr);

-- ---------------------------------------------------------------------
-- Erweiterungen (Planer 1.257, Umbau-Konzept Etappe 2): Plugin-Dateien
-- (und später Designs) liegen in der Datenbank. Freigegebene (aktiv = 1)
-- lädt jeder Planer beim Start. Recht 'erweiterungen'.
-- art: 'plugin'. pruefsumme: SHA-256 des Inhalts (Hex).
-- ---------------------------------------------------------------------
CREATE TABLE erweiterung (
    id                 INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    art                NVARCHAR(20)   NOT NULL,
    name               NVARCHAR(200)  NOT NULL,
    version            NVARCHAR(50)   NULL,
    herausgeber        NVARCHAR(200)  NULL,
    beschreibung       NVARCHAR(1000) NULL,
    datei_name         NVARCHAR(260)  NOT NULL,
    -- <<SQLITE
    inhalt             BLOB           NOT NULL,
    -- SQLITE>>
    -- <<SQLSERVER
    -- inhalt          VARBINARY(MAX) NOT NULL,
    -- SQLSERVER>>
    pruefsumme         NVARCHAR(64)   NOT NULL,
    aktiv              BIT            NOT NULL DEFAULT 1,
    eingespielt_von_id INT            NULL REFERENCES mitarbeiter (id),
    eingespielt_am     DATETIME       NULL
);
CREATE UNIQUE INDEX ux_erweiterung_datei ON erweiterung (art, datei_name);

CREATE TABLE urlaubssperre (
    id                 INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id       INT NOT NULL REFERENCES abteilung (id),
    von                DATE NOT NULL,
    bis                DATE NOT NULL,
    plangruppe_id      INT NULL REFERENCES plangruppe (id),
    qualifikation_id   INT NULL REFERENCES qualifikation (id),  -- Version 8: z. B. nur das Team
    grund              NVARCHAR(200) NULL,
    eingetragen_von_id INT NULL REFERENCES mitarbeiter (id),
    eingetragen_am     DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CHECK (bis >= von)
);

-- ---------------------------------------------------------------------
-- einsatz: DIE zentrale Tabelle. Eine Zeile = eine Zeile im KW-Blatt.
--
-- Excel-Spalte  ->  Spalte hier
--   Tagesdatum  ->  datum           C Name   -> mitarbeiter_id
--   E Org       ->  org_id          F Gruppe -> av_mitarbeiter_id
--   G Fahrzeug  ->  fahrzeug_id     H/I/J/K  -> taetigkeit/ort/hinweis/zeit
--   L Auftrag   ->  auftrag_nr + auftrag_link    M Produkt -> produkt
--   N Eingetragen von -> eingetragen_von_id + eingetragen_am
--   O Erledigt? ->  status_id       P Gründe -> gruende
--
-- Drei Arten von Zeilen:
--   1. Mitarbeiterzeile: mitarbeiter_id gefüllt.
--   2. Standort-Info:    standort_id gefüllt (Sommerfest, Fahrzeug bleibt am Hof ...).
--   3. Pool "Wieder einplanen": datum leer. Eine Aufgabe ohne Tag (und
--      gern auch ohne Person), die noch eingeplant werden muss.
--
-- Neu planen: Steht der Status auf "neu planen", erscheint die Zeile im
-- Pool (Ansicht v_wieder_einplanen). Plant der Steuerer sie neu, legt das
-- Programm eine neue Zeile an, die in vorgaenger_id auf die alte zeigt.
-- Damit verschwindet die alte aus dem Pool, bleibt aber als Geschichte.
--
-- Leere Zeilen werden NICHT gespeichert; das Programm zeigt trotzdem jede
-- Person an. Mehrere Zeilen pro Person und Tag sind erlaubt (reihenfolge).
-- ---------------------------------------------------------------------
CREATE TABLE einsatz (
    id                 INTEGER PRIMARY KEY,          -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    abteilung_id       INT NOT NULL REFERENCES abteilung (id),
    datum              DATE NULL,                    -- NULL = im Pool "Wieder einplanen"
    mitarbeiter_id     INT NULL REFERENCES mitarbeiter (id),
    standort_id        INT NULL REFERENCES standort (id),  -- nur für Standort-Infos
    reihenfolge        INT NOT NULL DEFAULT 0,
    info_titel         NVARCHAR(100)  NULL,          -- nur Infozeilen: eigener Name statt "Info Nordhafen" (Version 5)
    org_id             INT NULL REFERENCES org (id),
    av_mitarbeiter_id  INT NULL REFERENCES mitarbeiter (id),
    fahrzeug_id        INT NULL REFERENCES fahrzeug (id),
    taetigkeit         NVARCHAR(1000) NULL,
    ort                NVARCHAR(200)  NULL,
    ort_link           NVARCHAR(1000) NULL,          -- z. B. Google-Maps-Link (Excel: Link auf der Ort-Zelle)
    hinweis            NVARCHAR(1000) NULL,
    zeit               NVARCHAR(50)   NULL,
    auftrag_nr         NVARCHAR(50)   NULL,
    auftrag_link       NVARCHAR(1000) NULL,
    produkt            NVARCHAR(50)   NULL,
    betriebsstelle     NVARCHAR(10)   NULL REFERENCES betriebsstelle (kuerzel),  -- für später
    eingetragen_von_id INT NULL REFERENCES mitarbeiter (id),
    eingetragen_am     DATETIME NULL,
    status_id          INT NULL REFERENCES erledigt_status (id),
    neu_planen_grund   NVARCHAR(20)   NULL,          -- bei "neu planen": 'ausgefallen' / 'nicht fertig'; bleibt bei späterem "Termin✓" (Planer 1.128)
    gruende            NVARCHAR(1000) NULL,
    vorgaenger_id      INT NULL REFERENCES einsatz (id),     -- "neu geplant aus"
    serientermin_id    INT NULL REFERENCES serientermin (id) ON DELETE SET NULL,
    urlaubsantrag_id   INT NULL REFERENCES urlaubsantrag (id),  -- gehört zu diesem Urlaubsantrag (Version 6)
    outlook_id         NVARCHAR(400)  NULL,          -- aus einem Gerätekalender in Outlook übernommen (Schlüssel Kalender+Termin+Tag, Planer 1.165)
    serie_geaendert    BIT NOT NULL DEFAULT 0              -- 1 = von Hand geändert, Serie überschreibt ihn nicht
                       CHECK (serie_geaendert IN (0, 1)),
    automatisch        BIT NOT NULL DEFAULT 0              -- 1 = von der Automatik angelegt (Sonderdienst, Team, Feiertag)
                       CHECK (automatisch IN (0, 1)),
    erstellt_am        DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    geaendert_am       DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,  -- Zeitpunkt der letzten Änderung (nur Anzeige)
    geaendert_von_id   INT NULL REFERENCES mitarbeiter (id),
    version            BIGINT NOT NULL DEFAULT 0,  -- 1.185: erkennt gleichzeitige Änderungen (Zählerstand aus Tabelle aenderung)
    -- nie Person UND Standort; ohne Datum (Pool) darf beides fehlen:
    CHECK (NOT (mitarbeiter_id IS NOT NULL AND standort_id IS NOT NULL)),
    CHECK (datum IS NULL OR mitarbeiter_id IS NOT NULL OR standort_id IS NOT NULL)
);

CREATE INDEX ix_einsatz_datum       ON einsatz (abteilung_id, datum);
CREATE INDEX ix_einsatz_nur_datum   ON einsatz (datum);           -- 1.183: "hat sich die Woche geändert?"
CREATE INDEX ix_einsatz_outlook     ON einsatz (outlook_id) WHERE outlook_id IS NOT NULL;   -- 1.186: Gerätekalender
CREATE INDEX ix_einsatz_mitarbeiter ON einsatz (mitarbeiter_id, datum);
CREATE INDEX ix_einsatz_fahrzeug    ON einsatz (fahrzeug_id, datum);
CREATE INDEX ix_einsatz_serie       ON einsatz (serientermin_id);
CREATE INDEX ix_einsatz_vorgaenger  ON einsatz (vorgaenger_id);
CREATE INDEX ix_einsatz_urlaub      ON einsatz (urlaubsantrag_id);

-- ---------------------------------------------------------------------
-- einsatz_ausruestung: welche Anhänger und Geräte bei einem Einsatz
-- dabei sind. Mehrere pro Einsatz möglich. Im Planer stehen sie unter
-- dem Fahrzeug des Einsatzes (reihenfolge = Reihenfolge darunter).
-- Wird der Einsatz gelöscht, verschwinden seine Zeilen hier mit.
-- Warnungen: v_ausruestung_doppelbelegung, v_ausruestung_warnung.
-- ---------------------------------------------------------------------
CREATE TABLE einsatz_ausruestung (
    einsatz_id     INT NOT NULL REFERENCES einsatz (id) ON DELETE CASCADE,
    ausruestung_id INT NOT NULL REFERENCES ausruestung (id),
    reihenfolge    INT NOT NULL DEFAULT 0,
    PRIMARY KEY (einsatz_id, ausruestung_id)
);

CREATE INDEX ix_einsatz_ausruestung_ausruestung ON einsatz_ausruestung (ausruestung_id);

-- ---------------------------------------------------------------------
-- einsatz_format: Hervorhebungen von Hand, z. B. ein Hinweis in Rot oder
-- eine fette Tätigkeit (Excel: Schriftfarbe/Fett auf einer Zelle).
-- Eine Zeile pro hervorgehobenem Feld; die meisten Einsätze haben keine.
--   feld: welche Spalte im Planer, z. B. 'hinweis', 'taetigkeit', 'zeit'
--   NULL in einer Farbe = Standardfarbe bleibt.
-- Wird der Einsatz gelöscht, verschwinden seine Zeilen hier mit.
-- VBA-Vergleich: wie .Font.Bold und .Font.Color einer einzelnen Zelle.
-- ---------------------------------------------------------------------
CREATE TABLE einsatz_format (
    einsatz_id        INT NOT NULL REFERENCES einsatz (id) ON DELETE CASCADE,
    feld              NVARCHAR(30) NOT NULL
                      CHECK (feld IN ('org', 'gruppe', 'fahrzeug', 'taetigkeit', 'ort', 'hinweis',
                                      'zeit', 'auftrag', 'produkt', 'eingetragen', 'gruende')),
    fett              BIT NOT NULL DEFAULT 0 CHECK (fett IN (0, 1)),
    kursiv            BIT NOT NULL DEFAULT 0 CHECK (kursiv IN (0, 1)),
    farbe_schrift     NVARCHAR(7) NULL,
    farbe_hintergrund NVARCHAR(7) NULL,
    unterstrichen     BIT NOT NULL DEFAULT 0 CHECK (unterstrichen IN (0, 1)),   -- seit Version 5
    schriftgroesse    INT NULL CHECK (schriftgroesse BETWEEN 6 AND 40),          -- Pixel; NULL = normal (12)
    -- Einzelne Wörter formatiert (wie in Excel): der Text als einfaches HTML mit
    -- <b> <i> <u> <br> und <span style="color:#RRGGBB;font-size:14px">. Der reine Text
    -- bleibt in der Spalte von einsatz; passt er nicht mehr dazu, wird das HTML nicht angezeigt.
    text_html         NVARCHAR(4000) NULL,
    PRIMARY KEY (einsatz_id, feld)
);

-- ---------------------------------------------------------------------
-- bereitschaft: wer an welchem Tag Rufbereitschaft hat.
-- automatisch = 1: von einer späteren automatischen, fairen Verteilung
-- vorgeschlagen (die Ansicht v_zaehler zählt die Tage schon jetzt).
-- ---------------------------------------------------------------------
CREATE TABLE bereitschaft (
    datum              DATE NOT NULL,
    mitarbeiter_id     INT  NOT NULL REFERENCES mitarbeiter (id),
    automatisch        BIT  NOT NULL DEFAULT 0 CHECK (automatisch IN (0, 1)),
    eingetragen_von_id INT  NULL REFERENCES mitarbeiter (id),
    eingetragen_am     DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (datum, mitarbeiter_id)
);

-- ---------------------------------------------------------------------
-- zaehler_korrektur: Die Zähler werden aus den echten Einträgen gezählt
-- (Ansicht v_zaehler). Diese Tabelle nimmt nur zusätzliche Tage auf:
--   * den Startwert aus Excel beim Import (Grund 'Übernahme Excel')
--   * bewusste Korrekturen von Hand (z. B. Wunsch "öfter dran")
-- Fällt ein Team-Tag weg, wird einfach der Einsatz gelöscht – der Zähler
-- stimmt dann von selbst.
-- ---------------------------------------------------------------------
CREATE TABLE zaehler_korrektur (
    id             INTEGER PRIMARY KEY,              -- SQL Server: INT IDENTITY(1,1) PRIMARY KEY
    mitarbeiter_id INT NOT NULL REFERENCES mitarbeiter (id) ON DELETE CASCADE,
    zaehler_art    NVARCHAR(15) NOT NULL,                  -- org.zaehler_art oder 'Bereitschaft'
    tage           INT NOT NULL,                     -- auch negativ möglich
    grund          NVARCHAR(200) NULL,
    datum          DATE NOT NULL,                    -- Stichtag der Korrektur
    eingetragen_von_id INT NULL REFERENCES mitarbeiter (id)
);


-- =====================================================================
--  F) SCHUTZ: aktive Fahrzeuge und Ausrüstung nie löschen
-- =====================================================================
--  Ein Trigger ist ein kleines Programm in der Datenbank, das bei einem
--  Ereignis von selbst läuft. VBA-Vergleich: wie Worksheet_Change, nur
--  für eine Tabelle. Diese beiden brechen jedes DELETE ab, das ein
--  aktives Fahrzeug bzw. eine aktive Ausrüstung treffen würde, egal ob
--  aus dem Programm, der Power App oder von Hand.
--  Die Schreibweise ist in SQLite und SQL Server verschieden, darum
--  stehen beide Varianten da.

-- <<SQLITE
CREATE TRIGGER trg_fahrzeug_nicht_aktiv_loeschen
BEFORE DELETE ON fahrzeug
WHEN OLD.aktiv = 1
BEGIN
    SELECT RAISE(ABORT, 'Aktive Fahrzeuge werden nicht gelöscht. Erst aktiv = 0 setzen.');
END;

CREATE TRIGGER trg_ausruestung_nicht_aktiv_loeschen
BEFORE DELETE ON ausruestung
WHEN OLD.aktiv = 1
BEGIN
    SELECT RAISE(ABORT, 'Aktive Ausrüstung wird nicht gelöscht. Erst aktiv = 0 setzen.');
END;
-- SQLITE>>

-- <<SQLSERVER
-- GO
-- -- "deleted" enthält die Zeilen, die gerade gelöscht werden. THROW
-- -- bricht ab und macht das ganze DELETE rückgängig.
-- CREATE TRIGGER trg_fahrzeug_nicht_aktiv_loeschen ON fahrzeug
-- AFTER DELETE AS
-- BEGIN
--     IF EXISTS (SELECT 1 FROM deleted WHERE aktiv = 1)
--         THROW 50001, N'Aktive Fahrzeuge werden nicht gelöscht. Erst aktiv = 0 setzen.', 1;
-- END;
-- GO
-- CREATE TRIGGER trg_ausruestung_nicht_aktiv_loeschen ON ausruestung
-- AFTER DELETE AS
-- BEGIN
--     IF EXISTS (SELECT 1 FROM deleted WHERE aktiv = 1)
--         THROW 50002, N'Aktive Ausrüstung wird nicht gelöscht. Erst aktiv = 0 setzen.', 1;
-- END;
-- GO
-- SQLSERVER>>


-- =====================================================================
--  G) ANSICHTEN (VIEWs) – gespeicherte Abfragen
-- =====================================================================
--  (In der SQL-Server-Fassung steht vor jedem CREATE VIEW eine Zeile
--  "GO": SQL Server verlangt, dass jede Ansicht für sich allein läuft.)

-- ---------------------------------------------------------------------
-- v_tagesplan: alle Einträge mit Klartext, für die Power App und Exporte.
-- Die Plangruppe (Standort oder Rollen-Gruppe) berechnet das C#-Programm
-- pro Tag; hier steht der Standort des Eintrags bzw. der Person.
-- ---------------------------------------------------------------------
CREATE VIEW v_tagesplan AS
SELECT
    e.id                        AS einsatz_id,
    e.abteilung_id,
    e.datum,
    e.mitarbeiter_id,
    e.reihenfolge,
    m.anzeigename               AS name,
    m.qs_nummer                 AS id_nummer,
    so.name                     AS standort_info,
    CASE WHEN b.mitarbeiter_id IS NULL THEN 0 ELSE 1 END AS bereitschaft,
    -- Urlaub/Krank (org.nur_steuerer) sieht die Power App nur als "Abwesend" (Datenschutz)
    CASE WHEN o.nur_steuerer = 1 THEN 'Abwesend' ELSE o.kuerzel END AS org,
    av.anzeigename              AS gruppe_av,
    f.bezeichnung               AS fahrzeug,
    -- Anhänger und Geräte als ein Text, z. B. 'Anhänger 1, Aggregat'.
    -- Die Power App zeigt ihn unter dem Fahrzeug an.
    -- <<SQLITE
    (SELECT GROUP_CONCAT(a.bezeichnung, ', ')
       FROM (SELECT a2.bezeichnung FROM einsatz_ausruestung ea
             JOIN ausruestung a2 ON a2.id = ea.ausruestung_id
             WHERE ea.einsatz_id = e.id
             ORDER BY ea.reihenfolge, a2.bezeichnung) a)  AS ausruestung,
    -- SQLITE>>
    -- <<SQLSERVER
    -- (SELECT STRING_AGG(a.bezeichnung, ', ') WITHIN GROUP (ORDER BY ea.reihenfolge, a.bezeichnung)
    --    FROM einsatz_ausruestung ea
    --    JOIN ausruestung a ON a.id = ea.ausruestung_id
    --    WHERE ea.einsatz_id = e.id)                        AS ausruestung,
    -- SQLSERVER>>
    e.taetigkeit, e.ort, e.ort_link, e.hinweis, e.zeit,
    e.auftrag_nr, e.auftrag_link, e.produkt,
    ev.anzeigename              AS eingetragen_von,
    e.eingetragen_am,
    s.symbol                    AS erledigt,
    e.gruende,
    ft.name                     AS feiertag
FROM einsatz e
LEFT JOIN mitarbeiter     m  ON m.id  = e.mitarbeiter_id
LEFT JOIN standort        so ON so.id = e.standort_id
LEFT JOIN org             o  ON o.id  = e.org_id
LEFT JOIN mitarbeiter     av ON av.id = e.av_mitarbeiter_id
LEFT JOIN fahrzeug        f  ON f.id  = e.fahrzeug_id
LEFT JOIN mitarbeiter     ev ON ev.id = e.eingetragen_von_id
LEFT JOIN erledigt_status s  ON s.id  = e.status_id
LEFT JOIN bereitschaft    b  ON b.datum = e.datum AND b.mitarbeiter_id = e.mitarbeiter_id
LEFT JOIN feiertag        ft ON ft.datum = e.datum
WHERE e.datum IS NOT NULL;

-- ---------------------------------------------------------------------
-- v_bereitschaft: Bereitschaft mit Namen (auch an Tagen ohne Einsatz).
-- ---------------------------------------------------------------------
CREATE VIEW v_bereitschaft AS
SELECT b.datum, m.anzeigename AS name, m.qs_nummer AS id_nummer,
       b.automatisch, ft.name AS feiertag
FROM bereitschaft b
JOIN mitarbeiter   m  ON m.id = b.mitarbeiter_id
LEFT JOIN feiertag ft ON ft.datum = b.datum;

-- ---------------------------------------------------------------------
-- v_zaehler: Sonderdienst-, Team- und Bereitschaftstage pro Person, gezählt aus
-- den echten Einträgen plus Korrekturen. Ersetzt die Excel-Spalten
-- "Sonderdienst-Zähler" und "Team-Zähler". Gezählt wird jeder Kalendertag einmal,
-- auch wenn die Person an dem Tag zwei Zeilen mit dieser Org hat.
-- Geplante Tage in der Zukunft zählen mit (sonst wäre die Verteilung für
-- die kommenden Wochen schief). Wird ein Tag herausgenommen, sinkt der
-- Zähler sofort.
-- ---------------------------------------------------------------------
CREATE VIEW v_zaehler AS
SELECT mitarbeiter_id, zaehler_art, SUM(tage) AS tage
FROM (
    -- Tage mit Org Sonderdienst bzw. Team
    SELECT t.mitarbeiter_id, t.zaehler_art, COUNT(*) AS tage
    FROM (SELECT DISTINCT e.mitarbeiter_id, o.zaehler_art, e.datum
          FROM einsatz e
          JOIN org o ON o.id = e.org_id
          WHERE o.zaehler_art IS NOT NULL
            AND e.datum IS NOT NULL
            AND e.mitarbeiter_id IS NOT NULL) t
    GROUP BY t.mitarbeiter_id, t.zaehler_art
    UNION ALL
    -- Bereitschaftstage
    SELECT mitarbeiter_id, 'Bereitschaft', COUNT(*)
    FROM bereitschaft
    GROUP BY mitarbeiter_id
    UNION ALL
    -- Startwerte und Korrekturen
    SELECT mitarbeiter_id, zaehler_art, SUM(tage)
    FROM zaehler_korrektur
    GROUP BY mitarbeiter_id, zaehler_art
) alle
GROUP BY mitarbeiter_id, zaehler_art;

-- ---------------------------------------------------------------------
-- v_wieder_einplanen: der Pool. Alles ohne Datum, plus alles mit Status
-- "neu planen", das noch keinen Nachfolger hat.
-- ---------------------------------------------------------------------
CREATE VIEW v_wieder_einplanen AS
SELECT
    e.id            AS einsatz_id,
    e.abteilung_id,
    e.datum         AS urspruengliches_datum,
    m.anzeigename   AS name,
    CASE WHEN o.nur_steuerer = 1 THEN 'Abwesend' ELSE o.kuerzel END AS org,
    e.taetigkeit, e.ort, e.auftrag_nr, e.produkt,
    s.symbol        AS erledigt,
    e.gruende
FROM einsatz e
LEFT JOIN mitarbeiter     m ON m.id = e.mitarbeiter_id
LEFT JOIN org             o ON o.id = e.org_id
LEFT JOIN erledigt_status s ON s.id = e.status_id
WHERE (e.datum IS NULL OR s.ist_neu_planen = 1)
  AND NOT EXISTS (SELECT 1 FROM einsatz n WHERE n.vorgaenger_id = e.id);

-- ---------------------------------------------------------------------
-- v_fahrzeug_doppelbelegung: Fahrzeug am selben Tag bei zwei verschiedenen
-- Namen (oder bei Person und Standort). Nur Warnung, keine Sperre.
-- ---------------------------------------------------------------------
CREATE VIEW v_fahrzeug_doppelbelegung AS
SELECT
    e1.datum,
    f.bezeichnung                         AS fahrzeug,
    e1.id                                 AS einsatz_id_1,
    COALESCE(m1.anzeigename, s1.name)     AS name_1,
    e2.id                                 AS einsatz_id_2,
    COALESCE(m2.anzeigename, s2.name)     AS name_2
FROM einsatz e1
JOIN einsatz e2
     ON  e2.fahrzeug_id = e1.fahrzeug_id
     AND e2.datum       = e1.datum
     AND e2.id          > e1.id
JOIN fahrzeug f          ON f.id  = e1.fahrzeug_id
LEFT JOIN mitarbeiter m1 ON m1.id = e1.mitarbeiter_id
LEFT JOIN mitarbeiter m2 ON m2.id = e2.mitarbeiter_id
LEFT JOIN standort    s1 ON s1.id = e1.standort_id
LEFT JOIN standort    s2 ON s2.id = e2.standort_id
WHERE e1.mitarbeiter_id IS NULL
   OR e2.mitarbeiter_id IS NULL
   OR e1.mitarbeiter_id <> e2.mitarbeiter_id;

-- ---------------------------------------------------------------------
-- v_fehlende_berechtigung: Führerschein oder Schein fehlt. Beide Hinweise
-- können gleichzeitig kommen (ohne Kranschein fahren geht, ohne
-- Führerschein nicht). Nur Warnung, die Zuteilung bleibt erlaubt.
-- ---------------------------------------------------------------------
CREATE VIEW v_fehlende_berechtigung AS
SELECT
    e.id            AS einsatz_id,
    e.datum,
    m.anzeigename   AS name,
    f.bezeichnung   AS fahrzeug,
    m.fuehrerscheinklasse        AS vorhandene_klasse,
    f.fuehrerschein_erforderlich AS erforderliche_klasse,
    CASE
        WHEN f.fuehrerschein_erforderlich IS NOT NULL
         AND NOT EXISTS (SELECT 1 FROM fuehrerschein_deckt d
                         WHERE d.vorhanden    = m.fuehrerscheinklasse
                           AND d.erforderlich = f.fuehrerschein_erforderlich)
        THEN 1 ELSE 0
    END             AS fehlt_fahrerlaubnis,
    CASE
        WHEN f.benoetigte_qualifikation_id IS NOT NULL
         AND NOT EXISTS (SELECT 1 FROM mitarbeiter_qualifikation mq
                         WHERE mq.mitarbeiter_id   = m.id
                           AND mq.qualifikation_id = f.benoetigte_qualifikation_id)
        THEN q.name ELSE NULL
    END             AS fehlende_qualifikation
FROM einsatz e
JOIN mitarbeiter        m ON m.id = e.mitarbeiter_id
JOIN fahrzeug           f ON f.id = e.fahrzeug_id
LEFT JOIN qualifikation q ON q.id = f.benoetigte_qualifikation_id
WHERE (f.fuehrerschein_erforderlich IS NOT NULL
       AND NOT EXISTS (SELECT 1 FROM fuehrerschein_deckt d
                       WHERE d.vorhanden    = m.fuehrerscheinklasse
                         AND d.erforderlich = f.fuehrerschein_erforderlich))
   OR (f.benoetigte_qualifikation_id IS NOT NULL
       AND NOT EXISTS (SELECT 1 FROM mitarbeiter_qualifikation mq
                       WHERE mq.mitarbeiter_id   = m.id
                         AND mq.qualifikation_id = f.benoetigte_qualifikation_id));


-- ---------------------------------------------------------------------
-- v_ausruestung_doppelbelegung: ein Anhänger oder Gerät am selben Tag bei
-- zwei verschiedenen Namen (oder bei Person und Standort). Wie bei den
-- Fahrzeugen nur Warnung, keine Sperre.
-- ---------------------------------------------------------------------
CREATE VIEW v_ausruestung_doppelbelegung AS
SELECT
    e1.datum,
    a.bezeichnung                         AS ausruestung,
    e1.id                                 AS einsatz_id_1,
    COALESCE(m1.anzeigename, s1.name)     AS name_1,
    e2.id                                 AS einsatz_id_2,
    COALESCE(m2.anzeigename, s2.name)     AS name_2
FROM einsatz_ausruestung ea1
JOIN einsatz_ausruestung ea2
     ON  ea2.ausruestung_id = ea1.ausruestung_id
     AND ea2.einsatz_id     > ea1.einsatz_id
JOIN einsatz e1          ON e1.id = ea1.einsatz_id
JOIN einsatz e2          ON e2.id = ea2.einsatz_id AND e2.datum = e1.datum
JOIN ausruestung a       ON a.id  = ea1.ausruestung_id
LEFT JOIN mitarbeiter m1 ON m1.id = e1.mitarbeiter_id
LEFT JOIN mitarbeiter m2 ON m2.id = e2.mitarbeiter_id
LEFT JOIN standort    s1 ON s1.id = e1.standort_id
LEFT JOIN standort    s2 ON s2.id = e2.standort_id
WHERE e1.mitarbeiter_id IS NULL
   OR e2.mitarbeiter_id IS NULL
   OR e1.mitarbeiter_id <> e2.mitarbeiter_id;

-- ---------------------------------------------------------------------
-- v_ausruestung_warnung: Hinweise zu Anhängern und Geräten im Einsatz.
-- Eine Zeile pro Einsatz und Ausrüstung, sobald mindestens ein Hinweis
-- zutrifft (1 = trifft zu):
--   falsches_fahrzeug  : Für die Ausrüstung sind Fahrzeuge eingetragen
--                        (ausruestung_fahrzeug), das Fahrzeug des
--                        Einsatzes ist nicht dabei.
--   fehlt_fahrerlaubnis: Anhänger braucht eine Klasse, die die Person
--                        nicht hat.
--   fehlende_qualifikation: Name der fehlenden Qualifikation.
--   nicht_verfuegbar   : Ausrüstung ist als nicht verfügbar markiert.
-- Alles nur Warnungen, die Zuteilung bleibt erlaubt.
-- ---------------------------------------------------------------------
CREATE VIEW v_ausruestung_warnung AS
SELECT *
FROM (
    SELECT
        e.id            AS einsatz_id,
        e.datum,
        m.anzeigename   AS name,
        f.bezeichnung   AS fahrzeug,
        a.bezeichnung   AS ausruestung,
        a.art,
        CASE WHEN e.fahrzeug_id IS NOT NULL
              AND EXISTS     (SELECT 1 FROM ausruestung_fahrzeug af
                              WHERE af.ausruestung_id = a.id)
              AND NOT EXISTS (SELECT 1 FROM ausruestung_fahrzeug af
                              WHERE af.ausruestung_id = a.id
                                AND af.fahrzeug_id    = e.fahrzeug_id)
             THEN 1 ELSE 0 END                         AS falsches_fahrzeug,
        CASE WHEN a.fuehrerschein_erforderlich IS NOT NULL
              AND m.id IS NOT NULL
              AND NOT EXISTS (SELECT 1 FROM fuehrerschein_deckt d
                              WHERE d.vorhanden    = m.fuehrerscheinklasse
                                AND d.erforderlich = a.fuehrerschein_erforderlich)
             THEN 1 ELSE 0 END                         AS fehlt_fahrerlaubnis,
        CASE WHEN a.benoetigte_qualifikation_id IS NOT NULL
              AND m.id IS NOT NULL
              AND NOT EXISTS (SELECT 1 FROM mitarbeiter_qualifikation mq
                              WHERE mq.mitarbeiter_id   = m.id
                                AND mq.qualifikation_id = a.benoetigte_qualifikation_id)
             THEN q.name ELSE NULL END                 AS fehlende_qualifikation,
        CASE WHEN a.verfuegbar = 0 THEN 1 ELSE 0 END  AS nicht_verfuegbar
    FROM einsatz_ausruestung ea
    JOIN einsatz e            ON e.id = ea.einsatz_id
    JOIN ausruestung a        ON a.id = ea.ausruestung_id
    LEFT JOIN mitarbeiter m   ON m.id = e.mitarbeiter_id
    LEFT JOIN fahrzeug f      ON f.id = e.fahrzeug_id
    LEFT JOIN qualifikation q ON q.id = a.benoetigte_qualifikation_id
) w
WHERE w.falsches_fahrzeug = 1
   OR w.fehlt_fahrerlaubnis = 1
   OR w.fehlende_qualifikation IS NOT NULL
   OR w.nicht_verfuegbar = 1;


-- =====================================================================
--  H) AUFRÄUMEN NACH DER LÖSCHFRIST
-- =====================================================================
--  Einmal im Monat löscht das Programm Einsätze, die älter sind als die
--  Löschfrist (Einstellung aufbewahrung_jahre). Danach darf es auch
--  Stammdaten löschen, die niemand mehr braucht. Diese Ansichten sagen,
--  welche das sind. Die Regeln:
--    * Fahrzeug  : aktiv = 0 UND kein Einsatz / keine Serie zeigt darauf.
--                  Aktive Fahrzeuge nie (dafür sorgt zusätzlich der Trigger).
--    * Ausrüstung: genauso (aktiv = 0 und in keinem Einsatz mehr).
--    * Mitarbeiter: gueltig_bis liegt in der Vergangenheit UND nichts
--                  zeigt mehr auf die Person (kein Einsatz, auch nicht als
--                  AV oder "eingetragen von", keine Bereitschaft, keine
--                  Serie, kein Team, kein Fahrzeug als primärer Fahrer).
--  Die genaue Reihenfolge beim Aufräumen steht in 04_beispielabfragen.sql
--  (Abfrage 10).
-- =====================================================================

CREATE VIEW v_loeschbar_fahrzeug AS
SELECT f.id, f.bezeichnung, f.kennzeichen
FROM fahrzeug f
WHERE f.aktiv = 0
  AND NOT EXISTS (SELECT 1 FROM einsatz e      WHERE e.fahrzeug_id = f.id)
  AND NOT EXISTS (SELECT 1 FROM serientermin s WHERE s.fahrzeug_id = f.id);

CREATE VIEW v_loeschbar_ausruestung AS
SELECT a.id, a.bezeichnung, a.art
FROM ausruestung a
WHERE a.aktiv = 0
  AND NOT EXISTS (SELECT 1 FROM einsatz_ausruestung ea WHERE ea.ausruestung_id = a.id);

CREATE VIEW v_loeschbar_mitarbeiter AS
SELECT m.id, m.anzeigename, m.gueltig_bis
FROM mitarbeiter m
WHERE m.gueltig_bis IS NOT NULL
  -- <<SQLITE
  AND m.gueltig_bis < DATE('now')
  -- SQLITE>>
  -- <<SQLSERVER
  -- AND m.gueltig_bis < CAST(GETDATE() AS DATE)
  -- SQLSERVER>>
  AND NOT EXISTS (SELECT 1 FROM einsatz e
                  WHERE m.id IN (e.mitarbeiter_id, e.av_mitarbeiter_id,
                                 e.eingetragen_von_id, e.geaendert_von_id))
  AND NOT EXISTS (SELECT 1 FROM serientermin s
                  WHERE m.id IN (s.mitarbeiter_id, s.av_mitarbeiter_id, s.erstellt_von_id))
  AND NOT EXISTS (SELECT 1 FROM bereitschaft b
                  WHERE m.id IN (b.mitarbeiter_id, b.eingetragen_von_id))
  AND NOT EXISTS (SELECT 1 FROM aus_team_mitglied t WHERE t.mitarbeiter_id = m.id)
  AND NOT EXISTS (SELECT 1 FROM fahrzeug f          WHERE f.primaerer_fahrer_id = m.id)
  AND NOT EXISTS (SELECT 1 FROM zaehler_korrektur z WHERE z.eingetragen_von_id = m.id);
