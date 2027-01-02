# Funktionen nach Thema

Alles, was ein Plugin im Planer tun kann, nach Thema sortiert. Jede Funktion
gehört zum Kontext (`IPlanerKontext`), den das Plugin in `Starten` bekommt. Die
Spalte **ab** nennt die Version der Schnittstelle, mit der die Funktion
dazukam. Die vollständige Beschreibung jeder Funktion steht in
[`PluginSchnittstelle.cs`](../../Planer/WochenplanerApp/Erweiterungen/PluginSchnittstelle.cs).

Zurück zur [Übersicht](README.md) · Einstieg: [Plugin selbst erstellen](plugin-erstellen.md)

**Inhalt:**
[Grundlagen](#grundlagen) ·
[Menüs, Tasten und Hilfe](#menüs-tasten-und-hilfe) ·
[Wochenplan](#wochenplan) ·
[Tagesmarkierung „Dienst“](#tagesmarkierung-dienst) ·
[Auftragspool](#auftragspool) ·
[Mitarbeiter und Rollen](#mitarbeiter-und-rollen) ·
[Rückmeldung und offene Aufträge](#rückmeldung-und-offene-aufträge) ·
[Report](#report) ·
[Logo und Branding](#logo-und-branding) ·
[Datenbank](#datenbank) ·
[Spaltennamen](#spaltennamen)

Die Beispiele stehen alle in `Starten(IPlanerKontext kontext)`. Wer den Kontext
später noch braucht, merkt ihn sich in einem Feld:

```csharp
private IPlanerKontext _kontext = null!;

public void Starten(IPlanerKontext kontext)
{
    _kontext = kontext;
    // ...
}
```

---

## Grundlagen

| Funktion | ab | Was sie tut |
|---|---|---|
| `Programmversion` | 1 | Version des Planers, z. B. `"1.768"` |
| `Hinweis(text)` | 1 | Text unten in der Statusleiste |
| `Meldung(text)` | 1 | Meldungsfenster mit OK |
| `Frage(text, titel)` | 2 | Ja/Nein-Frage, `true` = Ja |
| `Auswahl(titel, text, eintraege, anzeige)` | 3 | Auswahl aus einer Liste, `null` = abgebrochen |
| `WortWahl(titel, text, woerter)` | 5 | Wenige Wörter als Knöpfe, Klick oder Ziffer wählt, Esc = `null` |
| `BenutzerId` | 4 | Id der angemeldeten Person (`null` = niemand) |
| `DarfPlanen` | 18 | Darf die angemeldete Person im aktiven Fenster planen? |
| `Einstellung(schluessel)` | 10 | Wert aus Grunddaten › Einstellungen, `{USERPROFILE}` ersetzt, `null` = leer |

```csharp
string? art = kontext.WortWahl("Art wählen", "Welche Art von Arbeit?",
                               new[] { "Wartung", "Neubau", "Störung" });
if (art == null) return;   // Esc gedrückt

if (kontext.Frage($"„{art}“ wirklich übernehmen?", "Mein Plugin"))
    kontext.Hinweis("Übernommen: " + art);
```

---

## Menüs, Tasten und Hilfe

| Funktion | ab | Was sie tut |
|---|---|---|
| `ZahnradPunkt(text, aktion)` | 1 | Punkt im Zahnrad-Menü, unten bei den Erweiterungen |
| `ZahnradPunktBeimPool(text, aktion)` | 12 | Punkt im Zahnrad-Menü direkt unter „Auftragspool …“ |
| `TastenkuerzelAnmelden(tasten, beschreibung, aktion, recht)` | 6 | Eigenes Tastenkürzel, z. B. `"Strg+Umschalt+F7"`. `false` = schon vergeben |
| `TestPunkt(text, tipp, aktion)` | 20 | Knopf für Tests und Diagnose im Administrator-Fenster, statt in den normalen Menüs |
| `EinstellungKnopf(gruppe, text, tipp, aktion)` | 34 | Knopf unter Grunddaten › Einstellungen › Sonstiges, Überschrift `gruppe`. Für Seltenes, das nicht ins Zahnrad gehört (z. B. einmal eine Liste einlesen). Wer ihn sieht, entscheidet das Plugin beim Anmelden; gleicher Text ersetzt den alten Knopf |
| `BeiF5(aktion)` | 9 | Läuft, wenn jemand F5 drückt (Plan neu laden) |
| `HilfeZeile(wo, bedienung, wirkung)` | 23 | Zeile im Hilfe-Fenster (F1), z. B. für eine Spalte |
| `HilfeHandbuch(text, oeffnen)` | 23 | Knopf unten im Hilfe-Fenster, z. B. „Handbuch öffnen“ |
| `HilfeBuch(titel, html)` | 29 | Eigenes Handbuch im Hilfe-Fenster (F1), mit Inhalt, Suche und Sprung zur Spalte |
| `HilfeZeile(wo, bedienung, wirkung, kapitel)` | 30 | Wie `HilfeZeile`, dazu ein Link „Ausführlich: …“ zum Kapitel mit dieser `id` im Handbuch (fehlt der Anker, fehlt der Link) |
| `HilfeSpalte(feld, erklaerung)` | 30 | Erklärsatz einer Spalte (z. B. `"Org"`) im Hilfe-Fenster und im F1-Kasten ersetzen; leerer Text blendet ihn aus |

Bei Tastenkürzeln gehen die des Planers immer vor. Eine Taste allein ist nur bei
F1 bis F24 erlaubt. Mit `recht` (z. B. `"erweiterungen"`) löst nur aus, wer
dieses Recht hat.

```csharp
kontext.TastenkuerzelAnmelden("Strg+Umschalt+F7", "Meine Liste öffnen", ListeOeffnen);

// Im Hilfe-Fenster erklären, was das Plugin an der Spalte Erledigt tut
kontext.HilfeZeile("Erledigt", "Doppelklick", "Meine Liste zu diesem Eintrag öffnen");

// Ab Version 30: mit Link ins eigene Handbuch (Kapitel mit id="liste", siehe HilfeBuch unten)
kontext.HilfeZeile("Erledigt", "Doppelklick", "Meine Liste zu diesem Eintrag öffnen", "liste");

// Ab Version 30: eigener Erklärsatz für eine Spalte
kontext.HilfeSpalte("Produkt", "Art der Arbeit laut Auftragsliste, z. B. Wartung oder Neubau.");
```

**Eigenes Handbuch.** `HilfeBuch` bringt ein ganzes Handbuch ins Hilfe-Fenster.
Der Text kommt als HTML und wird erst beim ersten F1 geholt. Aufbau: `h1` ist ein
Teil, `h2` mit `id` ein Kapitel, `h3` ein Abschnitt. `<style>`-Blöcke gelten nur
für diesen Text. Freiwillig dazu: `<meta name="hilfe-titel" content="…">` und ein
Block `hilfe-orte`, der festlegt, wohin F1 je Spalte springt. Die Seiten
„Bedienung im Programm“ mit allen Tasten hängt der Planer selbst an.

Mögliche Orte in `hilfe-orte`: `spalte:` plus Feldname (z. B. `spalte:Zeit`, siehe
[Spaltennamen](#spaltennamen)), `plan` für den Plan allgemein und `MyPlaner`. Ab
Planer 1.786 gibt es im My-Planer zusätzlich Orte je Ansicht: `MyPlaner:Tag`,
`MyPlaner:Woche`, `MyPlaner:DreiWochen`, `MyPlaner:Monat` und `MyPlaner:Planung`.
Fehlt einer davon im Handbuch, gilt `MyPlaner`.

**F1 im eigenen Fenster** (ab Planer 1.778). Drückt jemand F1 in einem Fenster
des Plugins, sucht der Planer den Ort `fenster:` plus Fenstertitel in
`hilfe-orte`. Ein Eintrag passt auch, wenn der Titel nur damit beginnt. Einen
festen Ort legt `Wochenplaner.Oberflaeche.HilfeFenster.OrtSetzen(fenster, "meineliste")`
fest. Das ist keine Funktion des Kontexts, die Schnittstellen-Version blieb dabei 29.
Ein Plugin, das den Aufruf nutzt, braucht also mindestens Planer 1.778.

```csharp
kontext.HilfeBuch("Mein Plugin", () => """
    <meta name="hilfe-titel" content="Handbuch Mein Plugin">
    <script type="application/json" id="hilfe-orte">{"spalte:Erledigt":"liste", "meineliste":"liste"}</script>
    <h1>Mein Plugin</h1>
    <h2 id="liste">Meine Liste</h2>
    <p>Doppelklick auf Erledigt öffnet die Liste zu diesem Eintrag.</p>
    <h3>Filtern</h3>
    <p>Oben ins Suchfeld tippen.</p>
    """);
```

---

## Wochenplan

| Funktion | ab | Was sie tut |
|---|---|---|
| `ZumTag(tag)` | 3 | Zu diesem Tag springen |
| `Nachschlagen(erkennt, suchen)` | 3 | Eigene Nummern erkennen und die Zeile ausfüllen (siehe unten) |
| `PlanDoppelklick(spalte, aktion)` | 8 | Eigener Doppelklick auf eine Spalte des Plans |
| `EintragAendern(einsatzId, spalte, wert, was)` | 8 | Eine Spalte eines Eintrags ändern, wie getippt (mit Strg + Z und Verlauf) |
| `EintragMenuePunkt(text, tipp, aktiv, aktion)` | 10 | Eigener Punkt im Rechtsklick-Menü eines Eintrags |
| `EintragMenuePunktOben(text, tipp, aktiv, aktion)` | 31 | Wie oben, aber ganz oben im Rechtsklick-Menü, mit Trennlinie darunter |
| `MyPlanerTagMenuePunkt(text, tipp, aktion)` | 32 | Eigener Punkt im Rechtsklick auf einen Tag im My-Planer (Tageskopf in Tag, Woche und 3 Wochen, Tageszahl im Monat, Tagesschild in der Planungsansicht). Die Aktion bekommt das Datum |
| `EintragMenuePunktSpalte(spalte, text, tipp, aktiv, aktion)` | 33 | Punkt ganz oben im Rechtsklick-Menü, aber nur, wenn in diese Spalte geklickt wurde (Feldname, z. B. `"Ort"`) |
| `OrtLinkVorschlag(vorschlag)` | 33 | Link für die Spalte Ort vorschlagen, wenn der Eintrag keinen eigenen hat. Gilt vor dem Karten-Link zur Adresse. Wird beim Laden je Zeile gefragt (schnell halten), `null` = kein Vorschlag |
| `OrtErgaenzen(ergaenzen)` | 35 | Nach dem Tippen in der Spalte Ort (Enter) den Text ergänzen, z. B. „Stat 1“ zu „Musterdorf, Stat 1“. Rückgabe = neuer Text, `null` oder gleicher Text = so lassen. Strg + Z macht es in einem Schritt rückgängig |
| `EintragZeigen(einsatzId, datum)` | 11 | Zum Eintrag springen und ihn markieren |
| `SpaltenMenuePunkt(spalte, text, tipp, fett, aktiv, aktion)` | 17 | Eigener Punkt im kurzen Menü einer Spalte (heute: Erledigt) |
| `BeiStatusGesetzt(aktion)` | 17 | Läuft, nachdem jemand den Status in der Spalte Erledigt gesetzt hat |
| `EintragStatus(zeile, symbol)` | 17 | Status (Spalte Erledigt) eines Eintrags setzen |
| `PlanNeuLaden()` | 17 | Plan in allen Fenstern neu laden |
| `ZellZusatz(spalte, zusatz)` | 21 | Kurzer Zusatz hinter dem Text einer Zelle, nur in der Anzeige (klein) |
| `ZellZusatzText(spalte, zusatz)` | 22 | Wie `ZellZusatz`, in normaler Schrift |
| `EintragOeffnen(einsatzId, datum, spalte)` | 26 | Zum Eintrag springen und ausführen, was ein Doppelklick dort täte |

Jede Zeile des Plans kommt als `PlanZeile` an (Namensraum `Wochenplaner.Plan`).
Die wichtigsten Felder: `Datum`, `EinsatzId` (`null` = Person ohne Eintrag),
`MitarbeiterId`, `Name`, `Org`, `Taetigkeit`, `Ort`, `Hinweis`, `Zeit`,
`Auftrag`, `AuftragLink`, `Produkt`, `Erledigt`.

**Eigener Doppelklick.** Die Funktion liefert, was passieren soll, oder `null`.
Bei `null` macht der Planer, was er sonst macht. Sie wird auch beim einfachen
Klicken gefragt und muss deshalb schnell sein.

```csharp
kontext.PlanDoppelklick("Auftrag", zeile =>
{
    if (string.IsNullOrEmpty(zeile.Auftrag)) return null;          // Planer macht weiter wie immer
    return () => kontext.Meldung("Auftrag " + zeile.Auftrag);    // das passiert beim Doppelklick
});
```

**Eigener Rechtsklick.** `aktiv` wird bei jedem Öffnen des Menüs gefragt;
`false` blendet den Punkt aus.

```csharp
kontext.EintragMenuePunkt("Nummer in Zwischenablage", "Kopiert die Auftragsnummer",
    zeile => !string.IsNullOrEmpty(zeile.Auftrag),
    zeile => System.Windows.Clipboard.SetText(zeile.Auftrag!));
```

**Rechtsklick auf einen Tag.** Im My-Planer gibt es dafür `MyPlanerTagMenuePunkt`.
Für das Tagesschild im Plan selbst nimmt man `EintragMenuePunkt` und prüft in
`aktiv`, ob die Zeile ein Tageskopf ist:

```csharp
kontext.MyPlanerTagMenuePunkt("Tag merken", null, tag => kontext.Hinweis($"Gemerkt: {tag:dd.MM.yyyy}"));

kontext.EintragMenuePunkt("Tag merken", null,
    zeile => zeile.Art == Wochenplaner.Plan.Zeilenart.Tageskopf,
    zeile => kontext.Hinweis($"Gemerkt: {zeile.Datum:dd.MM.yyyy}"));
```

**Nachschlagen.** Tippt jemand eine Nummer in Auftrag oder Tätigkeit, fragt der
Planer zuerst die Plugins. `erkennt` sagt „das ist meine Nummer“, `suchen` liefert
die Werte für die Zeile. Der Planer schreibt alles in einem Schritt (ein Strg + Z).

```csharp
kontext.Nachschlagen(
    erkennt: nummer => nummer.StartsWith("M-"),
    suchen: anfrage => new NachschlagErgebnis("aus meiner Liste", new (string, string?)[]
    {
        ("taetigkeit", "Wartung"),
        ("ort", "Musterstadt"),
        ("auftrag_nr", anfrage.Nummer),
    }));
```

Erlaubte Spalten für `Nachschlagen`, `EintragAendern` und `EintragsWerte`: siehe
[Spaltennamen](#spaltennamen).

---

## Tagesmarkierung „Dienst“

Der Planer hat je Person und Tag eine einfache Markierung „Dienst“, zum Beispiel
für Rufbereitschaft. Ein Plugin kann sie umbenennen und Regeln dazu festlegen.

| Funktion | ab | Was sie tut |
|---|---|---|
| `DienstBenennen(name, kurz, mehrzahl)` | 2 | Umbenennen, wirkt auf Spalte, Menüs und Meldungen |
| `DienstRegel(regel)` | 2 | Regel beim Ein- und Ausschalten: welche Tage mit geändert werden |

```csharp
kontext.DienstBenennen("Bereitschaft", "B", "Bereitschaften");

// Wer am Freitag Bereitschaft hat, hat sie auch Samstag und Sonntag
kontext.DienstRegel(aenderung =>
    aenderung.Datum.DayOfWeek == DayOfWeek.Friday
        ? new[] { aenderung.Datum.AddDays(1), aenderung.Datum.AddDays(2) }
        : null);   // null = nichts weiter ändern
```

---

## Auftragspool

Der Auftragspool sammelt Aufträge aus Ordnern (und auf Wunsch aus Listen), die
noch eingeplant werden müssen. Ein Auftrag kommt als `PoolAuftrag` an
(Namensraum `Wochenplaner.Daten`) mit Feldern wie `AuftragNr`, `Ort`,
`Taetigkeit`, `OrdnerPfad`, `Bereich`, `Status`.

**Aufträge finden und einlesen**

| Funktion | ab | Was sie tut |
|---|---|---|
| `Ordnermuster(zerlegen)` | 4 | Aus einem Ordnernamen einen Auftrag machen (Ort, Tätigkeit, Nummer …) |
| `Bereichsname(name)` | 4 | Anzeigename eines Ablage-Ordners |
| `PoolBereiche()` | 10 | Die Ablagen des Pools (Name, Pfad) |
| `PoolQuelle(schluessel, anzeige, einlesen)` | 4 | Weitere Aufträge einlesen, im Hintergrund (keine Fenster!) |
| `PoolExtern(schluessel, anzeige, nummernMuster)` | 7 | Externe Bestellliste, wird mit Ordner-Aufträgen zusammengeführt |
| `PoolAbgleichen()` | 8 | Ordner und Listen jetzt neu einlesen |
| `PoolNeuZeigen()` | 7 | Offene Pool-Fenster neu laden |

**Anzeige**

| Funktion | ab | Was sie tut |
|---|---|---|
| `PoolSpalte(kopf, wert, breite)` | 13 | Eigene Spalte hinten im Pool |
| `PoolSpalteMitTipp(kopf, wert, breite, tipp)` | 14 | Wie oben, mit Tooltip je Zelle |
| `PoolAblageHinweis(hinweis)` | 25 | Ablage rot und fett, Text als Tooltip |

**Knöpfe und Menüs**

| Funktion | ab | Was sie tut |
|---|---|---|
| `PoolKnopf(beschriftung, klick)` | 4 | Knopf oben im Pool, Pool lädt danach neu |
| `PoolKnopfRechts(text, tipp, klick)` | 10 | Knopf rechts neben „Ordner öffnen“, ohne Neuladen |
| `PoolMenuePunkt(text, sichtbar, aktion)` | 15 | Punkt im Rechtsklick-Menü des Pools |
| `PoolUntermenue(text, punkte)` | 22 | Untermenü im Rechtsklick des Pools |
| `PoolBearbeitenKnoepfe(knoepfe)` | 8 | Knöpfe im Fenster „Auftrag bearbeiten“ |

**Einplanen**

| Funktion | ab | Was sie tut |
|---|---|---|
| `PoolWerte(werte)` | 4 | Was beim Eintragen zusätzlich in die Zeile kommt (`EintragsWerte`) |
| `PoolEinplanen(vorher, nachher)` | 8 | Vor dem Einplanen eingreifen oder abbrechen, danach etwas tun |

**Eigene Listen wie den Pool bedienen**

| Funktion | ab | Was sie tut |
|---|---|---|
| `ListeBedienen(fenster, liste, zoom, gemerkt)` | 11 | Zoom mit Strg + Mausrad, Rollen mit Rad-Klick, wie im Pool |
| `PoolListeBedienen(fenster, liste, auftragAus, statusZeile)` | 28 | Rechtsklick-Menü des Pools und Ziehen in den Plan für eine eigene Liste |

Funktionen, die beim Anzeigen je Zeile gefragt werden (`PoolSpalte`,
`PoolAblageHinweis`, `sichtbar` bei `PoolMenuePunkt`), müssen schnell sein: keine
Datenbankabfrage je Zeile, keine Fenster.

```csharp
// Eigene Spalte „Tage“: wie lange liegt der Auftrag schon im Pool?
kontext.PoolSpalte("Tage", auftrag =>
    auftrag.EingelesenAm is { } am ? ((DateTime.Now - am).Days).ToString() : null, 50);

// Beim Einplanen die Org „Team A“ setzen, aber nur, wenn noch keine in der Zeile steht
kontext.PoolWerte(auftrag => new EintragsWerte(new (string, string?)[] { ("produkt", "Wartung") }, Org: "Team A")
{
    OrgNurWennLeer = true,
});
```

---

## Mitarbeiter und Rollen

| Funktion | ab | Was sie tut |
|---|---|---|
| `RollenHinweis(hinweis)` | 36 | Hinweis nach einer Rollenänderung in Grunddaten › Mitarbeiter, auf Wunsch mit Knopf, der eine Adresse im Browser öffnet |

Aufgerufen wird die Funktion nach „Rolle hinzufügen“ (`Art` = `"neu"`), „Rolle
beenden“ (`"beendet"`, `Bis` = `null`, wenn die Rolle wieder unbefristet ist) und
„Austritt“ (`"austritt"`, einmal je aktuelle Rolle). Sie bekommt eine
`RollenAenderung` (`MitarbeiterId`, `Name`, `RolleId`, `Rolle`, `Art`, `Von`, `Bis`)
und liefert einen `RollenHinweis(Text, KnopfText, Adresse)` oder `null` (nichts zu
sagen). Ein Fehler im Plugin lässt nur dessen Hinweis weg.

```csharp
kontext.RollenHinweis(aenderung => aenderung.Art == "austritt"
    ? new RollenHinweis($"{aenderung.Name} tritt aus: Zugänge und Schlüssel zurückgeben lassen.",
                        "Formular öffnen", "https://example.org/austritt")
    : null);
```

---

## Rückmeldung und offene Aufträge

| Funktion | ab | Was sie tut |
|---|---|---|
| `RueckmeldungPflichtWenn(pflicht)` | 17 | Braucht ein Eintrag ohne Auftragsnummer trotzdem eine Rückmeldung? |
| `RueckmeldungNachweisFehlt(fehlt)` | 19 | Erledigt, aber Nachweis fehlt: Haken hellrot, roter Rand |
| `OffeneAuftraegeDazu(liste)` | 17 | Weitere Zeilen für die Liste „Offene Aufträge“, im Hintergrund |

```csharp
kontext.OffeneAuftraegeDazu(() => new[]
{
    new OffenerPunkt("Prüfbericht fehlt (Musterstadt)", "seit 3 Tagen",
                     () => kontext.Meldung("Hier das eigene Fenster öffnen"), Warnung: true),
});
```

---

## Report

| Funktion | ab | Was sie tut |
|---|---|---|
| `ReportAbschnitt(bauen)` | 3 | Eigener Abschnitt unter jeder Team-Org im Report |
| `ReportKarte(name, breite, bauen)` | 27 | Eigene Karte im Report (Knopf neben „Fahrzeuge“) |

`bauen` bekommt eine `ReportAnfrage` mit dem Zeitraum (`Von`, `Bis`) und, beim
Abschnitt, den gezählten Einträgen. Es liefert einen `ReportAbschnitt`: ein
WPF-Element zum Anzeigen und den Text für „Kopieren (für Excel)“. Dafür braucht
die Projektdatei `<UseWPF>true</UseWPF>`.

```csharp
kontext.ReportKarte("Meine Karte", 0, anfrage =>
{
    string text = $"Zeitraum {anfrage.Von:dd.MM.yyyy} bis {anfrage.Bis:dd.MM.yyyy}";
    var anzeige = new System.Windows.Controls.TextBlock { Text = text, Margin = new System.Windows.Thickness(8) };
    return new ReportAbschnitt(anzeige, text);
});
```

---

## Logo und Branding

Ein Plugin kann das Logo oben in der Leiste festlegen, zum Beispiel für das
Branding einer Firma. Das sind keine Funktionen des Kontexts, sondern zwei
Eigenschaften im Namensraum `Wochenplaner.Oberflaeche`, die das Plugin in
`Starten` setzt.

| Eigenschaft | Planer | Was sie tut |
|---|---|---|
| `DesignPakete.LogoVonPlugin` | 1.275 | Logo als WPF-Pfadangabe (Geometrie wie bei `Path.Data`). Hat Vorrang vor Designpaket und eigenem Bild, niemand kann es in den Einstellungen ändern |
| `Taskleiste.SymbolAusLogo` | 1.770 | ~~`true` = aus dem Logo wird auch das Fenster- und Taskleistensymbol~~. **Ohne Wirkung seit 1.796:** Fenster und Taskleiste zeigen immer das Programmsymbol. Die Eigenschaft bleibt (als `[Obsolete]` markiert), damit fertige Plugins nicht abbrechen |

```csharp
// Ein einfaches Logo: Quadrat mit Diagonale
Wochenplaner.Oberflaeche.DesignPakete.LogoVonPlugin = "M0,0 L20,0 L20,20 L0,20 Z M0,0 L20,20";
```

`SymbolAusLogo` bitte in neuen Plugins nicht mehr setzen. Seit 1.796 tut die
Eigenschaft nichts mehr, und vor 1.770 gab es sie noch nicht (ein Plugin, das sie
setzt, läuft dort nicht).

---

## Datenbank

`kontext.Datenbank` (ab Version 2) ist die geöffnete Datenbank, oder `null`. Ab
Version 16 kann ein Plugin damit eigene Tabellen anlegen, lesen und beschreiben.
Das funktioniert mit SQLite und mit SQL Server; `IstSqlServer` sagt, welche es
ist, falls sich ein Befehl unterscheidet.

| Funktion | Was sie tut |
|---|---|
| `PluginTabelleDa(tabelle)` | Gibt es die Tabelle schon? |
| `PluginSchemaAnlegen(befehle)` | `CREATE TABLE …` usw. ausführen. Rückgabe `null` = gut, sonst Fehlertext |
| `PluginLesen(sql, parameter)` | `SELECT` mit Parametern, Ergebnis: Liste von Zeilen (Spaltenname → Wert) |
| `PluginSchreiben(arbeit)` | Mehrere Befehle in einer Transaktion (alles oder nichts) |

```csharp
var db = kontext.Datenbank;
if (db == null) return;

// Einmal anlegen. Tabellennamen mit eigenem Anfang, damit nichts mit dem Planer kollidiert.
if (!db.PluginTabelleDa("meinplugin_notiz"))
{
    string? fehler = db.PluginSchemaAnlegen(new[]
    {
        "CREATE TABLE meinplugin_notiz (id INT PRIMARY KEY, text NVARCHAR(200) NULL)"
    });
    if (fehler != null) { kontext.Hinweis("Mein Plugin: " + fehler); return; }
}

// Schreiben (eine Transaktion)
db.PluginSchreiben(s =>
{
    s.Ausfuehren("DELETE FROM meinplugin_notiz WHERE id = @id", ("@id", 1));
    return s.Ausfuehren("INSERT INTO meinplugin_notiz (id, text) VALUES (@id, @t)", ("@id", 1), ("@t", "Hallo"));
});

// Lesen
foreach (var zeile in db.PluginLesen("SELECT text FROM meinplugin_notiz WHERE id = @id", ("@id", 1)))
    kontext.Hinweis(zeile["text"] as string ?? "");
```

**Tempo bei mehreren Nutzern.** Schreibt ein Plugin in eigene Tabellen, laden
die Planer der Kollegen ihre gemerkten Daten neu, weil sie nicht wissen, ob sich
der Plan geändert hat. Das lässt sich abstellen: In Grunddaten › Einstellungen bei
`plugin_tabellen` den Anfang der eigenen Tabellennamen eintragen (z. B.
`meinplugin_`, mindestens 4 Zeichen, am Ende `_`, mehrere mit `;` getrennt). Das
wirkt ab dem nächsten Programmstart.

**Eigene Einstellungen.** Jede Zeile der Tabelle `einstellung` erscheint von
selbst in Grunddaten › Einstellungen. Ein Plugin kann dort beim ersten Start einen
eigenen Schlüssel anlegen, den der Administrator dann ausfüllt:

```csharp
if (kontext.Datenbank is not { } db) return;

const string Schluessel = "meinplugin_ordner";
if (!db.LadeEinstellungen().Any(e => e.Schluessel == Schluessel))
    db.EinstellungenSpeichern(new (string, string?)[] { (Schluessel, "") });

string? ordner = kontext.Einstellung(Schluessel);   // null, solange leer
```

Die Tabellen des Planers selbst (z. B. `einsatz`, `mitarbeiter`, `auftrag`) darf
ein Plugin lesen. Ändern sollte es sie nicht direkt, sondern über die Funktionen
des Kontexts (`EintragAendern`, `EintragStatus` …), damit Strg + Z, Verlauf und
Mehrnutzer-Prüfung greifen. Das Schema steht in
[`Daten/Schema/sqlite_schema.sql`](../../Planer/WochenplanerApp/Daten/Schema/sqlite_schema.sql).

---

## Spaltennamen

Es gibt zwei Arten von Spaltennamen, je nach Funktion.

**Spalten im Plan** (Feldnamen von `PlanZeile`), für `PlanDoppelklick`,
`SpaltenMenuePunkt`, `EintragMenuePunktSpalte`, `ZellZusatz`, `ZellZusatzText`, `EintragOeffnen`,
`HilfeZeile` und `HilfeSpalte`:

| Spalte im Plan | Feldname |
|---|---|
| Dienst | `Bereitschaft` |
| Name | `Name` |
| ID | `IdNummer` |
| Org | `Org` |
| Gruppe | `Gruppe` |
| Fahrzeug | `Fahrzeug` |
| Tätigkeit | `Taetigkeit` |
| Ort | `Ort` |
| Hinweis | `Hinweis` |
| Zeit | `Zeit` |
| Auftrag | `Auftrag` |
| Produkt | `Produkt` |
| Eingetragen von | `EingetragenVon` |
| Erledigt | `Erledigt` |
| Gründe | `Gruende` |

**Spalten in der Datenbank**, für `Nachschlagen`, `EintragAendern` und
`EintragsWerte` (`PoolWerte`). Nur diese sind erlaubt:
`taetigkeit`, `ort`, `ort_link`, `auftrag_nr`, `auftrag_link`, `produkt`,
`hinweis`, `zeit`.

---

## Was sich je Version geändert hat

| Version | Planer | Neu |
|---|---|---|
| 1 | 1.256 | `Programmversion`, `Hinweis`, `Meldung`, `ZahnradPunkt` |
| 2 | 1.260 | `Datenbank`, `Frage`, `DienstBenennen`, `DienstRegel` |
| 3 | 1.262 | `Auswahl`, `ZumTag`, `Nachschlagen`, `ReportAbschnitt` |
| 4 | 1.263 | `BenutzerId`, `Ordnermuster`, `Bereichsname`, `PoolWerte`, `PoolQuelle`, `PoolKnopf` |
| 5 | 1.439 | `WortWahl` |
| 6 | 1.475 | `TastenkuerzelAnmelden` |
| 7 | 1.488 | `PoolExtern`, `PoolNeuZeigen` |
| 8 | 1.489 | `PoolEinplanen`, `PoolBearbeitenKnoepfe`, `PlanDoppelklick`, `PoolAbgleichen`, `EintragAendern` |
| 9 | 1.495 | `BeiF5` |
| 10 | 1.551 | `EintragMenuePunkt`, `PoolKnopfRechts`, `Einstellung`, `PoolBereiche` |
| 11 | 1.564 | `ListeBedienen`, `EintragZeigen` |
| 12 | 1.567 | `ZahnradPunktBeimPool` |
| 13 | 1.589 | `PoolSpalte` |
| 14 | 1.628 | `PoolSpalteMitTipp` |
| 15 | 1.633 | `PoolMenuePunkt` |
| 16 | 1.637 | Eigene Tabellen: `PluginTabelleDa`, `PluginSchemaAnlegen`, `PluginLesen`, `PluginSchreiben` |
| 17 | 1.671 | `SpaltenMenuePunkt`, `BeiStatusGesetzt`, `RueckmeldungPflichtWenn`, `OffeneAuftraegeDazu`, `PlanNeuLaden`, `EintragStatus` |
| 18 | 1.672 | `DarfPlanen` |
| 19 | 1.680 | `RueckmeldungNachweisFehlt` |
| 20 | 1.692 | `TestPunkt` |
| 21 | 1.720 | `ZellZusatz` |
| 22 | 1.721 | `ZellZusatzText`, `PoolUntermenue` |
| 23 | 1.723 | `HilfeZeile`, `HilfeHandbuch` |
| 24 | 1.733 | `EintragsWerte.OrgNurWennLeer`, `NachschlagErgebnis.OrgWennLeer` |
| 25 | 1.734 | `PoolAblageHinweis` |
| 26 | 1.735 | `EintragOeffnen` |
| 27 | 1.745 | `ReportKarte` |
| 28 | 1.748 | `PoolListeBedienen` |
| 29 | 1.775 | `HilfeBuch` |
| 30 | 1.780 | `HilfeZeile` mit Kapitel, `HilfeSpalte` |
| 31 | 1.781 | `EintragMenuePunktOben` |
| 32 | 1.798 | `MyPlanerTagMenuePunkt` |
| 33 | 1.803 | `EintragMenuePunktSpalte`, `OrtLinkVorschlag` |
| 34 | 1.804 | `EinstellungKnopf` |
| 35 | 1.807 | `OrtErgaenzen` |
| 36 | 1.808 | `RollenHinweis` |

Bisher kam bei jeder Version nur etwas dazu, nichts wurde geändert oder entfernt.
So bleibt es auch: Ein fertig gebautes Plugin muss in jedem neueren Planer
weiterlaufen.
