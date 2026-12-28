# Septimotus

Ein kostenloser Wochenplaner für die Einsatz- und Personalplanung von Arbeitsteams: wer arbeitet wann, wo, mit welchem Fahrzeug
und welchem Gerät. Gedacht als Alternative zu großen Excel-Planungstabellen, mit einer
richtigen Datenbank im Hintergrund, mehreren gleichzeitigen Nutzern und
Warnungen, bevor etwas schiefgeht (Fahrzeug doppelt belegt, Führerschein oder
Qualifikation fehlt, Person abwesend).

**Website:** https://septimotus.de/ · Projektseite auf GitHub: https://kabtor.github.io/Septimotus/ ·
**Eigene Plugins schreiben:** [Plugin-Dokumentation](docs/plugins/README.md)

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
- **Serientermine**, Auftragspool, Report, Rückmeldung je Tag in der Spalte Erledigt.
- **Barrierefrei bedienbar**: Hilfe mit F1, Vorlesen, vollständige Tastaturbedienung
  mit deutlichem Fokusrahmen, Farben mit ausreichendem Kontrast.
- **Grunddaten** ohne Programmierung pflegen: Mitarbeiter, Rollen und Rechte,
  Standorte, Fahrzeuge, Anhänger/Geräte, Org-Werte, Farben.
- **Designs**: viele eingebaute Designs, eigene Einstellungen je Fenster,
  Designpakete (`.plandesign`, `.planpaket`) zum Weitergeben.
- **Plugins** (DLL) für Regeln und Funktionen, die nur ein Team braucht, z. B.
  eigene Spalten im Auftragspool oder eigene Report-Karten.
- **Datenbank**: SQLite (eine Datei, auch auf einem Netzlaufwerk) oder
  Microsoft SQL Server.

## Installieren

Fertige Pakete für Windows 10/11 (64 Bit) gibt es unter
[Releases](https://github.com/Kabtor/Septimotus/releases):

| Datei | Für wen |
|---|---|
| `Septimotus-<Version>-Setup.exe` | Installationsprogramm, .NET ist eingebaut – der einfachste Weg |
| `Septimotus-<Version>-win-x64.zip` | .NET ist eingebaut, auf dem Rechner muss nichts installiert sein (größer) |
| `Septimotus-<Version>-win-x64-klein.zip` | braucht die [.NET Desktop Runtime 9](https://dotnet.microsoft.com/download/dotnet/9.0) (kleiner) |

**Mit Setup.exe:** herunterladen, doppelklicken, den Schritten folgen. Das
Programm kommt nach `%LOCALAPPDATA%\Programs\Septimotus`, Administratorrechte
sind nicht nötig. Aktualisieren: neue Setup.exe ausführen. Entfernen: Windows-
Einstellungen › Apps › Installierte Apps › Septimotus.

**Mit Zip:**

1. Zip entpacken.
2. Im Ordner `Septimotus` die Datei `Septimotus_installieren.bat` doppelklicken.
   Das Programm kommt nach `%LOCALAPPDATA%\Programs\Septimotus`, dazu
   Verknüpfungen auf dem Desktop und im Startmenü. Administratorrechte sind
   nicht nötig.
3. Aktualisieren: neue Zip entpacken, die `.bat` noch einmal starten.
   Datenbank und Einstellungen bleiben erhalten.
   Entfernen: `Septimotus_entfernen.bat` im Programmordner.

**Warnung „Der Computer wurde durch Windows geschützt“:** Die Programmdateien
und die Setup.exe sind noch nicht digital signiert (beantragt, siehe
[Code signing policy](https://kabtor.github.io/Septimotus/code-signing.html)). Windows
SmartScreen warnt deshalb bei Programmen aus dem Internet, die es noch nicht
kennt. Wer dem Download vertraut, klickt auf „Weitere Informationen“ und
„Trotzdem ausführen“, oder vor dem Entpacken: Zip rechts anklicken ›
Eigenschaften › Haken bei „Zulassen“. Die Pakete baut GitHub Actions direkt
aus diesem Quellcode (`.github/workflows/release.yml`); wer sichergehen will,
baut selbst (siehe unten).

## Aus dem Quellcode starten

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

**Dokumentation:** [Plugins für Septimotus](docs/plugins/README.md) mit
[Plugin selbst erstellen](docs/plugins/plugin-erstellen.md) (Schritt für Schritt)
und [Funktionen nach Thema](docs/plugins/funktionen.md) (alles, was ein Plugin
kann, mit Beispielen).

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

## Neue Version veröffentlichen

Ein Tag wie `v1.273` hochladen (oder unter Actions › „Release bauen“ von Hand
starten). GitHub Actions führt die Tests aus, baut beide Pakete und legt das
Release „Septimotus 1.273“ an. Die Versionsnummer im Programm kommt dabei aus
dem Tag.

## Datenschutz

Septimotus sendet keine Planungsdaten an Dritte. Einzige Verbindung ins Internet
ist die Suche nach neuen Versionen bei GitHub (api.github.com) beim Start und,
falls es eine gibt, der Download der Release-Zip von github.com; GitHub sieht dabei
die IP-Adresse. Eine neue Version wird automatisch im Hintergrund geladen und beim
Schließen eingespielt. Beim ersten Start fragt das Programm, ob es nachsehen darf.
Abschalten geht jederzeit: Zahnrad › „Neue Versionen automatisch installieren“
(dann wird vorher gefragt) bzw. „Beim Start nach neuen Versionen suchen“ (dann
keine Verbindung).
Ausführlich: [Datenschutz](https://kabtor.github.io/Septimotus/datenschutz.html).

## Code signing policy

Free code signing provided by [SignPath.io](https://signpath.io), certificate by
[SignPath Foundation](https://signpath.org) (beantragt). Signiert wird nur, was der
öffentliche Ablauf „Release bauen“ aus diesem Repository baut. Rollen (Autor,
Prüfer, Freigeber): [Kabtor](https://github.com/Kabtor). Details:
[Code signing policy](https://kabtor.github.io/Septimotus/code-signing.html).
