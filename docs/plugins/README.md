# Plugins für Septimotus

Septimotus lässt sich mit Plugins erweitern: eigene Menüpunkte, eigene Spalten
im Auftragspool, eigene Report-Karten, eigene Regeln beim Eintragen und vieles
mehr. Ein Plugin ist eine DLL, die man in C# schreibt und in den Planer
einspielt. Der Kern bleibt dabei unverändert.

> Nur die Optik ändern (Farben, Banner, Rahmen)? Dafür braucht man kein Plugin,
> sondern ein Designpaket:
> [Designs selbst erstellen](../../Planer/WochenplanerApp/DESIGNS_SELBST_ERSTELLEN.md).

## Die Seiten

| Seite | Wofür |
|---|---|
| [Plugin selbst erstellen](plugin-erstellen.md) | Schritt für Schritt vom leeren Ordner bis zum laufenden Plugin |
| [Funktionen nach Thema](funktionen.md) | Alles, was ein Plugin kann, nach Thema sortiert, je mit kurzem Beispiel |

Die genaue Beschreibung jeder Funktion steht im Code, in
[`PluginSchnittstelle.cs`](../../Planer/WochenplanerApp/Erweiterungen/PluginSchnittstelle.cs).
Diese Datei ist der „Vertrag“ zwischen Planer und Plugin. Das kleinste
lauffähige Beispiel liegt in [`Planer/Plugins/TestPlugin`](../../Planer/Plugins/TestPlugin).

## Was man braucht

- Windows 10 oder 11
- das [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0) (kostenlos)
- einen Editor, zum Beispiel Visual Studio Code mit der Erweiterung „C# Dev Kit“
- den Quellcode von Septimotus (dieses Repository), weil das Plugin gegen den Planer gebaut wird
- Grundkenntnisse in C#. Wer VBA kennt, kommt gut zurecht: Die Kommentare im Code
  vergleichen vieles mit Excel-VBA.

Zum Ausprobieren reicht die Beispieldatenbank. Sie startet mit einem Klick im
Startfenster („Beispieldatenbank ausprobieren“).

## Wie ein Plugin in den Planer kommt

| Weg | Für wen | Wer darf das |
|---|---|---|
| Zahnrad › Designs …, ganz unten „Nur für mich“ › „Plugin hinzufügen …“ | nur für mich, auf diesem Rechner | jeder |
| Grunddaten › Erweiterungen › „Plugin einspielen …“ | alle, die mit derselben Datenbank arbeiten | nur mit dem Recht „Erweiterungen verwalten“ (Rolle Administrator) |
| Ordner `Plugins` neben dem Programm oder neben `planer.einstellungen.json` | nur auf diesem Rechner, zum Entwickeln | jeder |

Ein Plugin ist Programmcode und läuft mit den Rechten der angemeldeten Person.
Nur Plugins aus bekannter Quelle einspielen.

## Versionen der Schnittstelle

Die Schnittstelle hat eine Versionsnummer (`PlanerSchnittstelle.Version`, zurzeit **33**).
Sie steigt, sobald ein Plugin etwas Neues tun kann. Bestehendes bleibt dabei
gleich, es kommt nur etwas dazu. Ein Plugin, das für eine ältere Version gebaut
wurde, läuft deshalb auch in neueren Planern weiter.

Umgekehrt geht es nicht: Braucht ein Plugin eine höhere Version, als der Planer
hat, lädt der Planer es nicht und zeigt in Grunddaten › Erweiterungen
„braucht einen neueren Planer“. Welche Funktion mit welcher Version dazukam,
steht in [Funktionen nach Thema](funktionen.md) und als Liste in der
Zeile `Version = 33` von `PluginSchnittstelle.cs`.

## Fragen und Fehler

Fragen, Fehler und Wünsche zur Schnittstelle bitte als
[Issue auf GitHub](https://github.com/Kabtor/Septimotus/issues) melden.
