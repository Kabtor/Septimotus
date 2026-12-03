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
    ('aufbewahrung_jahre',   '5',  'Ältere Einsätze werden aus Datenschutzgründen gelöscht. Leer = nie löschen.'),
    ('bilder_ordner',        'Bilder', 'Ordner für Bilder von Fahrzeugen, Anhängern und Geräten (Grunddaten). Ohne Laufwerk = neben der Datenbank.'),
    ('urlaub_stufen',        '20;30;45;70', 'Urlaub: bis 20 % grün, bis 30 % hellgrün, bis 45 % gelb, bis 70 % orange, darüber dunkelrot.'),
    ('urlaub_mindestens_da', '2',  'Urlaub: bleiben weniger Leute am Standort da, wird der Tag dunkelrot (Steuerer: mindestens 1).'),
    ('rollen_wie_steuerer',  '',   'Diese Rollen bekommen beim Programmstart alle Rechte der Rolle Steuerer (mit ; getrennt, leer = keine).'),
    ('team_qualifikation',   '',   'Wer diese Qualifikation hat, gehört zum Team (Urlaubssperre nur für das Team, Schnellknopf bei Serien). Leer = kein Team.'),
    ('team_name',            '',   'So heißt das Team in Urlaubssperre und Serien (leer = Name der Qualifikation).'),
    ('haken_mitnehmen',      '',   'Haken unten rechts, die einen anderen mitnehmen, z. B. NOR=Team (Haken=Haken, mit ; getrennt). Leer = keiner.'),
    ('live_mitlesen',        'ja', 'Mehrnutzer: Text, den andere gerade tippen, live grau in ihrer Zelle zeigen (ja/nein).'),
    ('gleichzeitig_fragen',  'ja', 'Mehrnutzer: Hat ein Kollege gleichzeitig in dieselbe leere Zeile eingetragen, vor dem Anlegen eines zweiten Eintrags fragen (ja/nein).'),
    ('farbe_montag',         '#7030A0', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_dienstag',       '#C55A11', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_mittwoch',       '#4BBD89', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_donnerstag',     '#0CD0D5', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_freitag',        '#F42CBB', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_samstag',        '#8B7F4D', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_sonntag',        '#404040', 'Farbe des Wochentags im Tageskopf.'),
    ('farbe_doppelbelegung', '#FF8A8A', 'Hintergrund des Fahrzeugs, wenn es am selben Tag doppelt belegt ist.'),
    -- Feste Grunddaten älterer Fassungen NICHT nachtragen (PlanerDatenbank.Grunddaten.cs)
    ('grunddaten_stand',     '5',  'Feste Grunddaten aus dem Programm sind bis zu dieser Stufe eingetragen (nicht ändern).');

INSERT INTO plangruppe (abteilung_id, name, standort_id, farbe_hintergrund, nach_standort_unterteilen, sortierung) VALUES
    ((SELECT MIN(id) FROM abteilung), 'Steuerung', NULL, '#EDEDED', 0, 90);

INSERT INTO recht (code, beschreibung) VALUES
    ('lesen',            'Plan ansehen, Auftragsordner öffnen, Skill Tree ansehen'),
    ('planen',           'Einträge anlegen, ändern, löschen, Tagesmarkierung setzen'),
    ('serien',           'Serientermine anlegen und entfernen'),
    ('stammdaten',       'Mitarbeiter, Fahrzeuge, Ausrüstung, Qualifikationen, Org-Werte, Farben ändern'),
    ('rollen_vergeben',  'Rollen und damit Rechte vergeben, auch befristet'),
    ('alle_abteilungen', 'Pläne aller Abteilungen ansehen'),
    ('urlaub',           'Urlaubsanträge sehen, genehmigen und ablehnen, Urlaubssperren eintragen'),
    ('erweiterungen',    'Plugins und Designs für alle einspielen, freigeben und entfernen'),
    ('benutzer_wechseln','Zum Testen als andere Person angemeldet sein (Strg + X)'),
    ('stresstest',       'Stresstest und Messprotokoll (Strg + X)');

INSERT INTO rolle (name, plangruppe_id, prioritaet, farbe_hintergrund, erscheint_im_plan, sortierung) VALUES
    ('Steuerer',      (SELECT id FROM plangruppe WHERE name = 'Steuerung'), 10, NULL, 1, 10),
    ('Hilfssteuerer', NULL, 100, NULL, 1, 15),
    ('Monteur',       NULL, 100, NULL, 1, 50),
    ('Leser',         NULL, 100, NULL, 0, 60),
    ('Administrator', NULL, 100, NULL, 0, 70);

INSERT INTO rolle_recht (rolle_id, recht_code)
SELECT r.id, x.code
FROM rolle r
JOIN (SELECT 'Steuerer' AS rolle, 'lesen' AS code UNION ALL
      SELECT 'Steuerer',      'planen'          UNION ALL
      SELECT 'Steuerer',      'serien'          UNION ALL
      SELECT 'Steuerer',      'stammdaten'      UNION ALL
      SELECT 'Steuerer',      'rollen_vergeben' UNION ALL
      SELECT 'Steuerer',      'urlaub'          UNION ALL
      SELECT 'Hilfssteuerer', 'lesen'           UNION ALL
      SELECT 'Hilfssteuerer', 'planen'          UNION ALL
      SELECT 'Steuerer',      'stresstest'      UNION ALL
      SELECT 'Hilfssteuerer', 'serien'          UNION ALL
      SELECT 'Hilfssteuerer', 'stresstest'      UNION ALL
      SELECT 'Monteur',       'lesen'           UNION ALL
      SELECT 'Leser',         'lesen'           UNION ALL
      SELECT 'Administrator', 'lesen'           UNION ALL
      SELECT 'Administrator', 'planen'          UNION ALL
      SELECT 'Administrator', 'serien'          UNION ALL
      SELECT 'Administrator', 'stammdaten'      UNION ALL
      SELECT 'Administrator', 'rollen_vergeben' UNION ALL
      SELECT 'Administrator', 'urlaub'          UNION ALL
      SELECT 'Administrator', 'erweiterungen'   UNION ALL
      SELECT 'Administrator', 'benutzer_wechseln' UNION ALL
      SELECT 'Administrator', 'stresstest'      UNION ALL
      SELECT 'Administrator', 'alle_abteilungen') x ON x.rolle = r.name;

INSERT INTO org (kuerzel, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_abwesend, ist_av, sortierung,
                 name_farbe_schrift, name_farbe_hintergrund, name_fett, nur_steuerer) VALUES
    ('AV',          'Arbeitsverantwortlicher',                            '#00B050', NULL,      0, 0, 1, 10, NULL,      NULL, 1, 0),
    ('Mitarbeit',   'Mitarbeit',                                          '#92D050', NULL,      0, 0, 0, 20, NULL,      NULL, 0, 0),
    ('Abwesend',    'Abwesend (Urlaub, krank, frei …)',                   '#305496', '#FFFFFF', 0, 1, 0, 30, '#8497B0', NULL, 0, 0),
    ('Urlaub',      'Urlaub (sehen nur Steuerer, alle anderen: Abwesend)', '#305496', '#FFFFFF', 0, 1, 0, 31, '#8497B0', NULL, 0, 1),
    ('Krank',       'Krank (sehen nur Steuerer, alle anderen: Abwesend)',  '#305496', '#FFFFFF', 0, 1, 0, 32, '#8497B0', NULL, 0, 1),
    ('Schulung',    'Schulung, Kurs',                                     '#FFFF00', '#000000', 0, 0, 0, 50, NULL,      NULL, 0, 0),
    ('Besprechung', 'Besprechung',                                        '#D5FF01', '#000000', 0, 0, 0, 60, NULL,      NULL, 0, 0),
    ('HomeOffice',  'Arbeit im HomeOffice',                               '#FF9900', '#000000', 0, 0, 0, 70, NULL,      NULL, 0, 0);

INSERT INTO erledigt_status (symbol, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_neu_planen, sortierung) VALUES
    ('✓',          'erledigt',          '#00B050', '#FFFFFF', 1, 0, 10),
    ('o',          'offen',             '#FFFF00', '#000000', 0, 0, 20),
    ('x',          'nicht erledigt',    '#FF0000', '#FFFFFF', 0, 0, 30),
    ('neu planen', 'neu planen',        '#990000', '#FFFFFF', 0, 1, 40);

INSERT INTO fuehrerscheinklasse (klasse, beschreibung, sortierung) VALUES
    ('B',   'Pkw bis 3,5 t',              10),
    ('BE',  'Pkw mit Anhänger',           20),
    ('C1',  'Lkw bis 7,5 t',              30),
    ('C1E', 'Lkw bis 7,5 t mit Anhänger', 40),
    ('C',   'Lkw über 3,5 t',             50),
    ('CE',  'Lkw mit Anhänger',           60);

INSERT INTO fuehrerschein_deckt (vorhanden, erforderlich) VALUES
    ('B','B'), ('BE','B'), ('C1','B'), ('C1E','B'), ('C','B'), ('CE','B'),
    ('BE','BE'), ('CE','BE'), ('C1E','BE'),
    ('C1','C1'), ('C1E','C1'), ('C','C1'), ('CE','C1'),
    ('C1E','C1E'), ('CE','C1E'),
    ('C','C'), ('CE','C'),
    ('CE','CE');
