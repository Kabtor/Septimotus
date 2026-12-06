/* =====================================================================
   planer_benutzer.sql – eigener, eingeschränkter SQL-Benutzer für die
   Kollegen (Sicherheit P4)
   =====================================================================
   Warum: Bisher melden sich alle Planer mit demselben SQL-Benutzer an,
   der alles darf (auch Tabellen ändern und Plugins einspielen). Wer diese
   Anmeldedaten kennt, könnte am Planer vorbei direkt in der Datenbank
   Plugins austauschen oder den Tabellenaufbau ändern.

   Danach gibt es zwei Zugänge:
     * Administrator-Zugang (dein bisheriger, db_owner): nur für dich.
       Damit nach jedem Update EINMAL zuerst starten, dann ergänzt der
       Planer neue Spalten und Tabellen.
     * Kollegen-Zugang "wp_kollegen" (Rolle wp_planer): darf Einträge lesen,
       anlegen, ändern und löschen, aber
         - keine Tabellen anlegen oder ändern,
         - keine Plugins/Designs für alle einspielen (Tabelle erweiterung),
         - die Liste der Rechte (Tabelle recht) nicht ändern.
       Wer im Planer welche Rolle hat, prüft weiter der Planer selbst.

   So ausführen: Am einfachsten im Planer selbst, mit deinem Zugang
   gestartet: Grunddaten › Einstellungen › "Kollegen-Zugang einrichten …".
   Der Planer fragt das Kennwort für wp_kollegen ab, führt dieses Skript
   aus und prüft das Ergebnis. Danach "Diese Datenbank allen vorgeben …"
   mit dem Benutzer "wp_kollegen". Das Kennwort sagst du den Kollegen
   persönlich; der Planer fragt es einmal ab und merkt es verschlüsselt.
   Von Hand (SSMS, VS Code mit mssql-Erweiterung): bei CREATE/ALTER USER
   das Kennwort statt HIER_KENNWORT eintragen, nicht speichern, ausführen.
   Mehrmals ausführen schadet nicht (zweites Mal = neues Kennwort).

   Firmen-SQL-Server mit Windows-Anmeldung (später): statt CREATE USER ...
   WITH PASSWORD die AD-Gruppe der Steuerer anlegen, z. B.
     CREATE USER [DOMÄNE\Gruppe] FOR LOGIN [DOMÄNE\Gruppe];
     ALTER ROLE wp_planer ADD MEMBER [DOMÄNE\Gruppe];
   (Den Login legt dort die IT an.)

   VBA-Vergleich: wie Blattschutz mit Kennwort – die Kollegen dürfen Zellen
   ausfüllen, aber keine Spalten einfügen und keine Makros austauschen.
   ===================================================================== */

-- 1. Rolle mit den Rechten für die tägliche Arbeit
IF DATABASE_PRINCIPAL_ID('wp_planer') IS NULL
    CREATE ROLE wp_planer;
GO

GRANT SELECT, INSERT, UPDATE, DELETE ON SCHEMA::dbo TO wp_planer;
-- Tabellenaufbau lesen (welche Spalten es gibt); ändert nichts
GRANT VIEW DEFINITION ON SCHEMA::dbo TO wp_planer;
-- Strg+Z bei gelöschten Einträgen und Urlaubsanträgen setzt die alte Nummer wieder
-- (SET IDENTITY_INSERT). Das verlangt bei SQL Server das Recht ALTER auf genau diese Tabellen.
GRANT ALTER ON dbo.einsatz TO wp_planer;
IF OBJECT_ID('dbo.urlaubsantrag') IS NOT NULL
    GRANT ALTER ON dbo.urlaubsantrag TO wp_planer;
GO

-- 2. Was die Kollegen nicht dürfen (DENY gilt auch, wenn oben etwas erlaubt ist)
IF OBJECT_ID('dbo.erweiterung') IS NOT NULL
    DENY INSERT, UPDATE, DELETE ON dbo.erweiterung TO wp_planer;
DENY INSERT, UPDATE, DELETE ON dbo.recht TO wp_planer;
GO

-- 3. Benutzer für die Kollegen (nur in dieser Datenbank, kein Server-Login nötig)
IF DATABASE_PRINCIPAL_ID('wp_kollegen') IS NULL
    CREATE USER wp_kollegen WITH PASSWORD = 'HIER_KENNWORT';
ELSE
    ALTER USER wp_kollegen WITH PASSWORD = 'HIER_KENNWORT';
GO
ALTER ROLE wp_planer ADD MEMBER wp_kollegen;
GO

-- 4. Kontrolle: Was darf wp_kollegen? (1 = ja, 0 = nein)
EXECUTE AS USER = 'wp_kollegen';
SELECT
    HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER')          AS tabellen_aendern,      -- soll 0 sein
    HAS_PERMS_BY_NAME('dbo.erweiterung', 'OBJECT', 'INSERT')   AS plugins_einspielen,    -- soll 0 sein
    HAS_PERMS_BY_NAME('dbo.einsatz', 'OBJECT', 'UPDATE')       AS eintraege_aendern;     -- soll 1 sein
REVERT;
GO
