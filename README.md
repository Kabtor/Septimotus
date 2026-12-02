# Septimotus

Ein Wochenplaner für Arbeitsteams: wer arbeitet wann, wo, mit welchem Fahrzeug
und welchem Gerät. Gedacht als Ersatz für große Planungs-Tabellen, mit einer
richtigen Datenbank im Hintergrund, mehreren gleichzeitigen Nutzern und
Warnungen, bevor etwas schiefgeht (Fahrzeug doppelt belegt, Führerschein oder
Qualifikation fehlt, Person abwesend).

Desktop-Programm für Windows (WPF, .NET 9), Oberfläche auf Deutsch.

## Was es kann

- **Wochenansicht** wie eine Tabelle: Tage untereinander, je Person eine Zeile,
  Spalten für Tätigkeit, Ort, Fahrzeug, Anhänger/Geräte und mehr. Eintragen,
  Ziehen, Kopieren, Rückgängig.
- **Mehrere Nutzer gleichzeitig** auf einer gemeinsamen Datenbank, mit
  Konfliktprüfung und Anzeige, wer gerade wo arbeitet.
- **Prüfungen**: Doppelbelegung von Fahrzeugen und Geräten, fehlende
  Fahrerlaubnis oder Qualifikation, Abwesenheiten.
- **Urlaub** beantragen und genehmigen, Urlaubssperren, Abwesenheitsplaner.
- **Serientermine**, Auftragspool, Report.
- **Grunddaten** ohne Programmierung pflegen: Mitarbeiter, Rollen und Rechte,
  Standorte, Fahrzeuge, Anhänger/Geräte, Org-Werte, Farben.
- **Designs**: viele eingebaute Designs, eigene Einstellungen je Fenster,
  Designpakete (`.plandesign`, `.planpaket`) zum Weitergeben.
- **Plugins** (DLL) für Regeln und Funktionen, die nur ein Team braucht.
- **Datenbank**: SQLite (eine Datei, auch auf einem Netzlaufwerk) oder
  Microsoft SQL Server.

## Starten

Voraussetzung: Windows und das [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0).

```
cd Planer/WochenplanerApp
dotnet run
```

Beim ersten Start fragt ein Startfenster, welche Datenbank benutzt werden soll.
Zum Ausprobieren **„Beispieldatenbank zum Ausprobieren …“** wählen: Sie enthält
erfundene Personen, Standorte, Fahrzeuge und Einträge für drei Wochen. Wer sie
anlegt, ist darin Steuerer und Administrator (angemeldet über die eigene
Windows-Kennung). Alle Namen sind ausgedacht.

Alternativ legt das Startfenster eine leere Datenbank an, öffnet eine
vorhandene oder verbindet sich mit einem SQL Server.

## Tests

```
cd Planer/WochenplanerTests
dotnet test
```

Die Tests laufen ohne Fenster auf einer frisch angelegten Beispieldatenbank im
Temp-Ordner. Mit der Umgebungsvariable `WOCHENPLANER_SQLSERVER` (Verbindungstext
ohne `Database=`) laufen sie zusätzlich gegen einen SQL Server.

## Plugins

Ein Plugin ist eine DLL mit einer Klasse, die `IPlanerPlugin` umsetzt
(`Planer/WochenplanerApp/Erweiterungen/PluginSchnittstelle.cs`). Das kleinste
Beispiel steht in `Planer/Plugins/TestPlugin`.

- Für alle einspielen: Grunddaten › Erweiterungen (nur Rolle Administrator).
- Nur für sich selbst: Zahnrad › Designs …, ganz unten „Nur für mich“.

Ein Plugin ist Programmcode und läuft mit den Rechten des Nutzers. Nur Plugins
aus bekannter Quelle einspielen.

## Aufbau

| Ordner | Inhalt |
|---|---|
| `Planer/WochenplanerApp/Daten` | Datenbankzugriff, Regeln, Schema (`Daten/Schema/*.sql`) |
| `Planer/WochenplanerApp/Plan` | Wochenplan ohne Oberfläche |
| `Planer/WochenplanerApp/Oberflaeche` | Fenster und Designs (WPF) |
| `Planer/WochenplanerApp/Erweiterungen` | Plugin-Schnittstelle und Lader |
| `Planer/WochenplanerTests` | automatische Tests (MSTest) |
| `Planer/Plugins/TestPlugin` | Beispiel-Plugin |

Der Code ist ausführlich auf Deutsch kommentiert, oft mit einem Vergleich zu
Excel-VBA, weil das Projekt aus einer Excel-Planung entstanden ist.

## Pakete

Nur zwei Pakete, beide von Microsoft unter MIT-Lizenz:
`Microsoft.Data.Sqlite` und `Microsoft.Data.SqlClient`. Für die Tests kommt
`MSTest` dazu.

## Lizenz

MIT, siehe [LICENSE](LICENSE).
