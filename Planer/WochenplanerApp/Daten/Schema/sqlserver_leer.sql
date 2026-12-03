SET NOCOUNT ON;
GO
-- =====================================================================
--  sqlite_leer.sql – Grunddaten für eine NEUE, leere Datenbank (1.265)
-- =====================================================================
--  Läuft nach sqlite_schema.sql, wenn man im Startfenster "Neue
--  Datenbank" wählt. Abteilung, Standort und der erste Steuerer kommen
--  aus dem Startfenster (Daten/NeueDatenbank.cs). Hier steht nur, was
--  jeder Planer braucht: Rechte, Rollen, ein paar Org-Werte, Status für
--  "Erledigt?" und Führerscheinklassen. Alles lässt sich danach in den
--  Grunddaten ändern.
-- =====================================================================

INSERT INTO grunddaten_stand (id, zaehler) VALUES (1, 0);

INSERT INTO einstellung (schluessel, wert, beschreibung) VALUES
    (N'aufbewahrung_jahre',   N'5',  N'Ältere Einsätze werden aus Datenschutzgründen gelöscht. Leer = nie löschen.'),
    (N'bilder_ordner',        N'Bilder', N'Ordner für Bilder von Fahrzeugen, Anhängern und Geräten (Grunddaten). Ohne Laufwerk = neben der Datenbank.'),
    (N'urlaub_stufen',        N'20;30;45;70', N'Urlaub: bis 20 % grün, bis 30 % hellgrün, bis 45 % gelb, bis 70 % orange, darüber dunkelrot.'),
    (N'urlaub_mindestens_da', N'2',  N'Urlaub: bleiben weniger Leute am Standort da, wird der Tag dunkelrot (Steuerer: mindestens 1).'),
    (N'rollen_wie_steuerer',  N'',   N'Diese Rollen bekommen beim Programmstart alle Rechte der Rolle Steuerer (mit ; getrennt, leer = keine).'),
    (N'team_qualifikation',   N'',   N'Wer diese Qualifikation hat, gehört zum Team (Urlaubssperre nur für das Team, Schnellknopf bei Serien). Leer = kein Team.'),
    (N'team_name',            N'',   N'So heißt das Team in Urlaubssperre und Serien (leer = Name der Qualifikation).'),
    (N'haken_mitnehmen',      N'',   N'Haken unten rechts, die einen anderen mitnehmen, z. B. NOR=Team (Haken=Haken, mit ; getrennt). Leer = keiner.'),
    (N'live_mitlesen',        N'ja', N'Mehrnutzer: Text, den andere gerade tippen, live grau in ihrer Zelle zeigen (ja/nein).'),
    (N'gleichzeitig_fragen',  N'ja', N'Mehrnutzer: Hat ein Kollege gleichzeitig in dieselbe leere Zeile eingetragen, vor dem Anlegen eines zweiten Eintrags fragen (ja/nein).'),
    (N'farbe_montag',         N'#7030A0', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_dienstag',       N'#C55A11', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_mittwoch',       N'#4BBD89', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_donnerstag',     N'#0CD0D5', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_freitag',        N'#F42CBB', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_samstag',        N'#8B7F4D', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_sonntag',        N'#404040', N'Farbe des Wochentags im Tageskopf.'),
    (N'farbe_doppelbelegung', N'#FF8A8A', N'Hintergrund des Fahrzeugs, wenn es am selben Tag doppelt belegt ist.'),
    -- Feste Grunddaten älterer Fassungen NICHT nachtragen (PlanerDatenbank.Grunddaten.cs)
    (N'grunddaten_stand',     N'5',  N'Feste Grunddaten aus dem Programm sind bis zu dieser Stufe eingetragen (nicht ändern).');

INSERT INTO plangruppe (abteilung_id, name, standort_id, farbe_hintergrund, nach_standort_unterteilen, sortierung) VALUES
    ((SELECT MIN(id) FROM abteilung), N'Steuerung', NULL, N'#EDEDED', 0, 90);

INSERT INTO recht (code, beschreibung) VALUES
    (N'lesen',            N'Plan ansehen, Auftragsordner öffnen, Skill Tree ansehen'),
    (N'planen',           N'Einträge anlegen, ändern, löschen, Tagesmarkierung setzen'),
    (N'serien',           N'Serientermine anlegen und entfernen'),
    (N'stammdaten',       N'Mitarbeiter, Fahrzeuge, Ausrüstung, Qualifikationen, Org-Werte, Farben ändern'),
    (N'rollen_vergeben',  N'Rollen und damit Rechte vergeben, auch befristet'),
    (N'alle_abteilungen', N'Pläne aller Abteilungen ansehen'),
    (N'urlaub',           N'Urlaubsanträge sehen, genehmigen und ablehnen, Urlaubssperren eintragen'),
    (N'erweiterungen',    N'Plugins und Designs für alle einspielen, freigeben und entfernen'),
    (N'benutzer_wechseln',N'Zum Testen als andere Person angemeldet sein (Strg + X)'),
    (N'stresstest',       N'Stresstest und Messprotokoll (Strg + X)');

INSERT INTO rolle (name, plangruppe_id, prioritaet, farbe_hintergrund, erscheint_im_plan, sortierung) VALUES
    (N'Steuerer',      (SELECT id FROM plangruppe WHERE name = N'Steuerung'), 10, NULL, 1, 10),
    (N'Hilfssteuerer', NULL, 100, NULL, 1, 15),
    (N'Monteur',       NULL, 100, NULL, 1, 50),
    (N'Leser',         NULL, 100, NULL, 0, 60),
    (N'Administrator', NULL, 100, NULL, 0, 70);

INSERT INTO rolle_recht (rolle_id, recht_code)
SELECT r.id, x.code
FROM rolle r
JOIN (SELECT N'Steuerer' AS rolle, N'lesen' AS code UNION ALL
      SELECT N'Steuerer',      N'planen'          UNION ALL
      SELECT N'Steuerer',      N'serien'          UNION ALL
      SELECT N'Steuerer',      N'stammdaten'      UNION ALL
      SELECT N'Steuerer',      N'rollen_vergeben' UNION ALL
      SELECT N'Steuerer',      N'urlaub'          UNION ALL
      SELECT N'Hilfssteuerer', N'lesen'           UNION ALL
      SELECT N'Hilfssteuerer', N'planen'          UNION ALL
      SELECT N'Steuerer',      N'stresstest'      UNION ALL
      SELECT N'Hilfssteuerer', N'serien'          UNION ALL
      SELECT N'Hilfssteuerer', N'stresstest'      UNION ALL
      SELECT N'Monteur',       N'lesen'           UNION ALL
      SELECT N'Leser',         N'lesen'           UNION ALL
      SELECT N'Administrator', N'lesen'           UNION ALL
      SELECT N'Administrator', N'planen'          UNION ALL
      SELECT N'Administrator', N'serien'          UNION ALL
      SELECT N'Administrator', N'stammdaten'      UNION ALL
      SELECT N'Administrator', N'rollen_vergeben' UNION ALL
      SELECT N'Administrator', N'urlaub'          UNION ALL
      SELECT N'Administrator', N'erweiterungen'   UNION ALL
      SELECT N'Administrator', N'benutzer_wechseln' UNION ALL
      SELECT N'Administrator', N'stresstest'      UNION ALL
      SELECT N'Administrator', N'alle_abteilungen') x ON x.rolle = r.name;

INSERT INTO org (kuerzel, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_abwesend, ist_av, sortierung,
                 name_farbe_schrift, name_farbe_hintergrund, name_fett, nur_steuerer) VALUES
    (N'AV',          N'Arbeitsverantwortlicher',                            N'#00B050', NULL,      0, 0, 1, 10, NULL,      NULL, 1, 0),
    (N'Mitarbeit',   N'Mitarbeit',                                          N'#92D050', NULL,      0, 0, 0, 20, NULL,      NULL, 0, 0),
    (N'Abwesend',    N'Abwesend (Urlaub, krank, frei …)',                   N'#305496', N'#FFFFFF', 0, 1, 0, 30, N'#8497B0', NULL, 0, 0),
    (N'Urlaub',      N'Urlaub (sehen nur Steuerer, alle anderen: Abwesend)', N'#305496', N'#FFFFFF', 0, 1, 0, 31, N'#8497B0', NULL, 0, 1),
    (N'Krank',       N'Krank (sehen nur Steuerer, alle anderen: Abwesend)',  N'#305496', N'#FFFFFF', 0, 1, 0, 32, N'#8497B0', NULL, 0, 1),
    (N'Schulung',    N'Schulung, Kurs',                                     N'#FFFF00', N'#000000', 0, 0, 0, 50, NULL,      NULL, 0, 0),
    (N'Besprechung', N'Besprechung',                                        N'#D5FF01', N'#000000', 0, 0, 0, 60, NULL,      NULL, 0, 0),
    (N'HomeOffice',  N'Arbeit im HomeOffice',                               N'#FF9900', N'#000000', 0, 0, 0, 70, NULL,      NULL, 0, 0);

INSERT INTO erledigt_status (symbol, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_neu_planen, sortierung) VALUES
    (N'✓',          N'erledigt',          N'#00B050', N'#FFFFFF', 1, 0, 10),
    (N'o',          N'offen',             N'#FFFF00', N'#000000', 0, 0, 20),
    (N'x',          N'nicht erledigt',    N'#FF0000', N'#FFFFFF', 0, 0, 30),
    (N'neu planen', N'neu planen',        N'#990000', N'#FFFFFF', 0, 1, 40);

INSERT INTO fuehrerscheinklasse (klasse, beschreibung, sortierung) VALUES
    (N'B',   N'Pkw bis 3,5 t',              10),
    (N'BE',  N'Pkw mit Anhänger',           20),
    (N'C1',  N'Lkw bis 7,5 t',              30),
    (N'C1E', N'Lkw bis 7,5 t mit Anhänger', 40),
    (N'C',   N'Lkw über 3,5 t',             50),
    (N'CE',  N'Lkw mit Anhänger',           60);

INSERT INTO fuehrerschein_deckt (vorhanden, erforderlich) VALUES
    (N'B',N'B'), (N'BE',N'B'), (N'C1',N'B'), (N'C1E',N'B'), (N'C',N'B'), (N'CE',N'B'),
    (N'BE',N'BE'), (N'CE',N'BE'), (N'C1E',N'BE'),
    (N'C1',N'C1'), (N'C1E',N'C1'), (N'C',N'C1'), (N'CE',N'C1'),
    (N'C1E',N'C1E'), (N'CE',N'C1E'),
    (N'C',N'C'), (N'CE',N'C'),
    (N'CE',N'CE');

