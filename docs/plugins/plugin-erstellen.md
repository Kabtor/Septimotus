# Plugin selbst erstellen

Diese Anleitung führt vom leeren Ordner bis zum laufenden Plugin. Am Ende hat
der Planer einen neuen Punkt im Zahnrad-Menü und ein eigenes Tastenkürzel, und
das Plugin liest etwas aus der Datenbank.

Zurück zur [Übersicht](README.md) · Weiter mit [Funktionen nach Thema](funktionen.md)

---

## Schritt 1: Quellcode holen

Das Plugin wird gegen den Planer gebaut. Dafür braucht man den Quellcode:

```text
git clone https://github.com/Kabtor/Septimotus.git
```

Ohne Git geht es auch: auf GitHub „Code › Download ZIP“ und entpacken.

Wichtig: Den Quellcode in **derselben Version** nehmen wie den Planer, in dem
das Plugin laufen soll, oder eine ältere. Die Versionsnummer des Planers steht
unten rechts in der Statusleiste. Ältere Stände gibt es unter
[Releases](https://github.com/Kabtor/Septimotus/releases).

## Schritt 2: Projekt anlegen

Neben dem Beispiel-Plugin einen eigenen Ordner anlegen, zum Beispiel
`Planer/Plugins/MeinPlugin`. Darin zwei Dateien.

**`MeinPlugin.csproj`**, die Projektdatei:

```xml
<Project Sdk="Microsoft.NET.Sdk">

  <PropertyGroup>
    <OutputType>Library</OutputType>
    <TargetFramework>net9.0-windows</TargetFramework>
    <!-- Nur nötig, wenn das Plugin eigene Fenster oder Report-Karten zeigt -->
    <UseWPF>true</UseWPF>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <Version>1.0</Version>
  </PropertyGroup>

  <ItemGroup>
    <!-- Der Planer selbst, nur zum Bauen. Private=false: Wochenplaner.dll wird nicht mitkopiert. -->
    <ProjectReference Include="..\..\WochenplanerApp\WochenplanerApp.csproj" Private="false" />
  </ItemGroup>

</Project>
```

`Private="false"` ist wichtig: Das Plugin benutzt die `Wochenplaner.dll`, die
schon im Planer steckt, und bringt keine eigene Kopie mit.

**`MeinPlugin.cs`**, der Code:

```csharp
using Wochenplaner.Erweiterungen;

namespace MeinPlugin;

/// <summary>
/// Ein Plugin ist eine Klasse, die IPlanerPlugin umsetzt.
/// Der Planer braucht einen öffentlichen Konstruktor ohne Parameter (den gibt es hier von selbst).
/// </summary>
public class MeinPlugin : IPlanerPlugin
{
    // So steht das Plugin in Grunddaten › Erweiterungen
    public string Name => "Mein Plugin";
    public string Version => "1.0";
    public string Herausgeber => "Max Muster";
    public string Beschreibung => "Zählt die Mitarbeiter und zeigt das Ergebnis.";

    // Wird einmal beim Programmstart aufgerufen, wenn das Hauptfenster da ist.
    public void Starten(IPlanerKontext kontext)
    {
        // 1. Text unten in der Statusleiste
        kontext.Hinweis($"Mein Plugin geladen (Planer {kontext.Programmversion}).");

        // 2. Neuer Punkt im Zahnrad-Menü
        kontext.ZahnradPunkt("Mitarbeiter zählen", () => Zaehlen(kontext));

        // 3. Eigenes Tastenkürzel. false = schon vergeben (Grund steht in fehler.log).
        kontext.TastenkuerzelAnmelden("Strg+Umschalt+F9", "Mitarbeiter zählen", () => Zaehlen(kontext));
    }

    private static void Zaehlen(IPlanerKontext kontext)
    {
        // Ohne geöffnete Datenbank ist Datenbank null
        if (kontext.Datenbank is not { } db)
        {
            kontext.Meldung("Es ist keine Datenbank geöffnet.");
            return;
        }

        // Eigene Abfrage, Ergebnis: Liste von Zeilen (Spaltenname -> Wert)
        var zeilen = db.PluginLesen("SELECT COUNT(*) AS anzahl FROM mitarbeiter");
        object? anzahl = zeilen[0]["anzahl"];

        kontext.Meldung($"In der Datenbank stehen {anzahl} Mitarbeiter.");
    }
}
```

Zum Vergleich mit Excel-VBA: `Starten` ist wie `Sub Auto_Open()` in einem
Add-In, `ZahnradPunkt` wie ein neuer Menüeintrag und `TastenkuerzelAnmelden`
wie `Application.OnKey`.

## Schritt 3: Bauen

Im Ordner des Plugins:

```text
dotnet build -c Release
```

Das Ergebnis liegt in `bin\Release\net9.0-windows\MeinPlugin.dll`. Beim ersten
Mal wird auch der Planer mitgebaut, das dauert etwas.

## Schritt 4: Ausprobieren

Am einfachsten über den eigenen Ordner, der nur für einen selbst gilt:

1. Planer starten, zum Üben mit der Beispieldatenbank.
2. Zahnrad › Designs …, ganz unten die Karte „Nur für mich“.
3. „Plugin hinzufügen …“ und die `MeinPlugin.dll` wählen.
4. Planer schließen und neu starten. Eigene Plugins gelten ab dem nächsten Start.

Danach steht im Zahnrad-Menü unten „Mitarbeiter zählen“, und
Strg + Umschalt + F9 tut dasselbe.

Beim Entwickeln geht es schneller über den Ordner `Plugins`: Die DLL dorthin
kopieren, neben das Programm oder neben die Datei `planer.einstellungen.json`.
Erlaubt sind `Plugins\MeinPlugin.dll` und `Plugins\MeinPlugin\MeinPlugin.dll`.
Dann nur noch bauen, kopieren, Planer neu starten.

## Schritt 5: Für alle einspielen

Wenn das Plugin für alle gelten soll, die mit derselben Datenbank arbeiten:
Grunddaten › Erweiterungen › „Plugin einspielen …“. Das geht nur mit dem Recht
„Erweiterungen verwalten“ (ab Werk die Rolle Administrator). Der Planer legt die
DLL dann in der Datenbank ab, und alle Kollegen bekommen sie beim nächsten Start.

Eine neue Version spielt man genauso ein. Der Dateiname muss gleich bleiben.

Gut zu wissen:

- Aus der Datenbank wird **nur die eine DLL** geladen. Ein Plugin, das für alle
  gelten soll, darf also keine weiteren eigenen DLLs brauchen. Am besten kommt es
  ohne zusätzliche NuGet-Pakete aus.
- Hat ein Plugin aus der Datenbank denselben Dateinamen wie ein eigenes Plugin
  oder eines im Ordner, gilt das aus der Datenbank.
- Gibt es eine Datei `planer.pluginschluessel.json`, lädt der Planer Plugins aus
  der Datenbank nur mit gültiger Unterschrift. Eigene Plugins und solche aus dem
  Ordner brauchen keine.

## Wenn es nicht läuft

| Was man sieht | Woran es liegt |
|---|---|
| Plugin fehlt in Grunddaten › Erweiterungen | Datei liegt nicht an einer der erlaubten Stellen, oder eigenes Plugin, aber Planer nicht neu gestartet |
| „kein Plugin gefunden“ | In der DLL steht keine öffentliche Klasse, die `IPlanerPlugin` umsetzt |
| „braucht einen neueren Planer“ | Plugin wurde gegen einen neueren Quellcode gebaut als der laufende Planer (siehe unten) |
| „Fehler: …“ oder „beim Starten: …“ | Ausnahme im Plugin. Die ganze Meldung steht in `%LOCALAPPDATA%\Wochenplaner\fehler.log` |
| Tastenkürzel tut nichts | Kürzel gehört schon dem Planer oder einem anderen Plugin (steht in `fehler.log`) |

Ein Plugin lässt sich auf dem eigenen Rechner in Grunddaten › Erweiterungen
ausschalten, ohne es zu löschen.

## Tipps

**Für ältere Planer bauen.** Ein Plugin merkt sich beim Bauen die Version der
Schnittstelle. Wer nur Funktionen bis Version 6 nutzt, aber gegen Version 30
baut, sperrt ältere Planer unnötig aus. Abhilfe: die Version im Plugin selbst
angeben.

```csharp
// Nutzt nur ZahnradPunkt (Version 1) und TastenkuerzelAnmelden (Version 6)
public int Schnittstelle => 6;
```

Ab welcher Version es eine Funktion gibt, steht in
[Funktionen nach Thema](funktionen.md).

**Schnell bleiben.** Viele Funktionen fragt der Planer beim Zeichnen ab, für jede
Zeile, zum Beispiel `PoolSpalte`, `ZellZusatz` oder `RueckmeldungNachweisFehlt`.
Darin nichts aus der Datenbank lesen und keine Fenster öffnen. Besser die Daten
einmal laden, sich merken und nur nachsehen.

**Hintergrund und Fenster.** `PoolQuelle` und `OffeneAuftraegeDazu` laufen im
Hintergrund: dort keine Fenster öffnen. Klicks auf Menüpunkte und Knöpfe laufen im
Fenster-Thread: dort darf man fragen und Fenster zeigen. Dauert etwas lange, dann
mit `Task.Run` in den Hintergrund und am Ende `kontext.Hinweis(...)`.

**Fehler.** Fehler in den Aktionen eines Plugins fängt der Planer ab und schreibt
sie in `fehler.log`. Ein Plugin bringt den Planer also nicht zum Absturz, aber man
sollte trotzdem selbst prüfen, ob etwa `kontext.Datenbank` null ist.

**Eigene Daten.** Für größere Datenmengen kann ein Plugin eigene Tabellen anlegen
(`PluginSchemaAnlegen`, `PluginLesen`, `PluginSchreiben`). Die Tabellennamen sollten
mit einem eigenen Anfang beginnen, zum Beispiel `meinplugin_`. Mehr dazu unter
[Funktionen nach Thema › Datenbank](funktionen.md#datenbank).

**Keine Firmendaten im Quellcode.** Wer sein Plugin veröffentlicht, sollte Pfade,
Namen und Zugangsdaten nicht in den Code schreiben, sondern über
`kontext.Einstellung("…")` aus Grunddaten › Einstellungen lesen.
