# Eigene Designs für den Wochenplaner erstellen

Diese Anleitung erklärt, wie ein eigenes Design aufgebaut ist. Sie ist so geschrieben, dass man sie
**komplett an eine KI (z. B. Copilot) geben** kann. Die KI erstellt daraus eine fertige Design-Datei,
die man im Planer selbst einspielt.

---

## Teil 1: Für Anwender – so kommt ein Design in den Planer

1. **Design-Datei erstellen lassen.** Rechts den Wunsch eintragen und „Auftrag für KI kopieren“
   drücken, dann bei der KI mit Strg+V einfügen. Die KI antwortet mit einem Textblock (JSON).
2. **Als Datei speichern.** Den Text in den Editor kopieren und speichern als
   `MeinDesign.plandesign`. Beim Speichern **Codierung UTF-8** wählen (wegen ä, ö, ü).
3. **Einspielen (nur für mich).** Im Planer: Zahnrad ⚙ › **Designs …** › ganz unten Karte
   **„Nur für mich: eigene Plugins und Designs“** › **„Design oder Paket hinzufügen …“** › Datei wählen.
   Dafür braucht man kein besonderes Recht. Das Design gilt nur für einen selbst, auf diesem Rechner.
4. **Auswählen.** Das neue Design steht danach in der Liste der Komplett-Designs. Anklicken, fertig.
5. **Feinschliff.** Im Designs-Fenster lässt sich alles weiter anpassen (Farben, Eckbild,
   Hintergrundbild …). Mit **„Als Design exportieren …“** wird der aktuelle Stand wieder zur
   `.plandesign`-Datei, die man Kollegen geben oder der KI zum Weiterbearbeiten zeigen kann.
6. **Für alle.** Ein Administrator kann Designs unter Grunddaten › Erweiterungen für alle einspielen.

Kommt beim Einspielen eine Fehlermeldung, den Text der Meldung an die KI zurückgeben und um eine
korrigierte Datei bitten.

**Bilder** (Banner oben, Bild unten rechts, Hintergrundbild) kann eine Text-KI meist nicht selbst
erzeugen. Einfacher Weg: Design ohne Bild erstellen lassen, einspielen, im Designs-Fenster ein Bild
ins Feld „Eckbild“ ziehen und dann „Als Design exportieren …“. Nur Bilder verwenden, die man
verwenden darf (eigene Fotos, eigene Grafiken, rechtefreie Bilder). Keine fremden Logos, Marken
oder Figuren.

---

## Teil 2: Auftrag an die KI (Vorlage zum Kopieren)

> Du bekommst unten die Beschreibung des Dateiformats für Designs des Wochenplaners.
> Erstelle mir eine Datei im Format `.plandesign` (JSON, UTF-8) mit **einem Rahmen-Eintrag und
> einem Komplett-Eintrag mit demselben Namen**. Halte dich genau an die Feldnamen und an die
> Regeln in Teil 5. Gib nur den JSON-Text aus, ohne Erklärungen davor oder danach.
>
> Mein Wunsch: *(Beispiel)* Ein ruhiges, dunkles Design in Petrol und Kupfer, gut lesbar auch auf
> dem Beamer. Name: „Kupferdraht“. Die Tage sollen sich deutlich unterscheiden, Samstag und Sonntag
> etwas gedämpft. Runde Tagesrahmen, kein Leuchten.

---

## Teil 3: Aufbau einer Design-Datei

Eine Datei `.plandesign` (ein Design) und eine Datei `.planpaket` (viele Designs) haben **denselben
Aufbau**: ein JSON-Objekt. Groß-/Kleinschreibung der Feldnamen ist egal, Farben immer als
`"#RRGGBB"` (oder `"#AARRGGBB"` mit Deckkraft).

```json
{
  "Format": 1,
  "Name": "Kupferdraht",
  "Version": "1",
  "Herausgeber": "Vorname",
  "Beschreibung": "Kurzer Satz, was das Design ausmacht",
  "Designs": [
    { "Art": "rahmen",   "Name": "Kupferdraht", "Rahmen": { ... } },
    { "Art": "komplett", "Name": "Kupferdraht", "Beschreibung": "...", "Werte": { ... }, "Regel": { ... } }
  ],
  "Bilder": { }
}
```

- **Art „rahmen“**: Farben und Formen von Leiste oben, Knöpfen, Menüs, Bildlaufleisten, Statusleiste.
- **Art „komplett“**: Aussehen des Plans selbst (Tabelle, Tage, Markierungen) und welcher Rahmen dazugehört.
- **Bilder** (optional): `"Dateiname.png": "<Base64-Text>"`. Angesprochen werden sie in den Werten
  mit `"eingebaut:Dateiname.png"`.
- Weitere optionale Abschnitte: `"Formen"` (eigene Symbole als WPF-Pfad, z. B. `"Logo": "M0 0 L10 10 Z"`),
  `"Paletten"` (Name → Liste von Farben für die Farbauswahl), `"Farbnamen"` (`"#2B5DFF": "Hausblau"`).

### 3.1 Rahmen (`"Rahmen": { … }`)

**Pflicht – diese 18 Felder müssen alle vorhanden sein:**

| Feld | Bedeutung |
|---|---|
| `Name` | gleicher Name wie der Eintrag |
| `Dunkel` | `true`, wenn die Leiste dunkel ist (helle Schrift), sonst `false` |
| `Leiste` | Hintergrund der oberen Leiste |
| `Rand` | Rand um den Plan und Statusleiste unten |
| `Schrift` | Schrift auf der Leiste |
| `SchriftLeise` | zweite, leisere Schrift (Hinweise, Datum) |
| `Knopf` | Hintergrund der Knöpfe |
| `KnopfRand` | Rand der Knöpfe |
| `KnopfRandHover` | Rand des Knopfs unter der Maus |
| `Akzent` | Akzentfarbe (aktiver Reiter, Hauptknopf, Haken) |
| `MenueRand` | Rand der aufklappenden Menüs |
| `MenueHover` | Hintergrund des Menüpunkts unter der Maus |
| `Gesperrt` | Schrift von gesperrten Knöpfen/Menüpunkten |
| `Griff` | Bildlaufleiste: Schieber |
| `GriffHover` | Schieber unter der Maus |
| `GriffZiehen` | Schieber beim Ziehen |
| `Feld` | Hintergrund von Eingabefeldern |
| `Aktiv` | ausgewählter Eintrag in Listen |

**Optional** (weglassen = Standard):

| Feld | Bedeutung |
|---|---|
| `Menue`, `MenueSchrift`, `MenueSchriftLeise` | Hintergrund und Schrift der Menüs (Standard: wie Leiste) |
| `MenueAkzent` | Haken im Menü (Standard: Akzent) |
| `KnopfSchrift` | Schrift auf Knöpfen (Standard: Schrift) |
| `Flaeche` | zweite Fläche, z. B. Karten in Fenstern |
| `Titel`, `TitelSchrift`, `TitelDunkel` | Titelleiste des Fensters |
| `Status`, `StatusSchrift` | Statusleiste unten |
| `Rundung` | Rundung der Knöpfe in Pixel (3 = leicht, 14 = Pille) |
| `Ecken` | Ecken einzeln als Text `"oben-links,oben-rechts,unten-rechts,unten-links"`, z. B. `"12,0,12,0"` |
| `KnopfRandDicke` | Randdicke als Text `"links,oben,rechts,unten"`, z. B. `"1,1,1,3"` (Blockschatten) |
| `KnopfPolster`, `FensterKnopfPolster` | Innenabstand der Knöpfe als Text, z. B. `"10,4,10,4"` |
| `HauptKnopf`, `GefahrKnopf` | Farbe von „Speichern/OK“ und von „Endgültig löschen“ |
| `KnopfTextH`, `KnopfTextV` | Textlage im Knopf: `"Left"`, `"Center"`, `"Right"` bzw. `"Top"`, `"Center"`, `"Bottom"` |
| `Gross` | Knopftexte in GROSSBUCHSTABEN |
| `KnopfSchriftart` | Schriftart der Knöpfe, z. B. `"Bahnschrift"` |
| `MenueSchriftart` | Schriftart der Menüs, z. B. `"Consolas"` (leer = Segoe UI) |
| `MenueSchriftGroesse` | Schriftgröße der Menüs (leer = 12) |
| `MenueHoverSchrift` | Schriftfarbe des Menüpunkts unter der Maus (leer = wie `MenueSchrift`) |
| `MenueRundung` | Rundung des Menüpunkts unter der Maus in Pixel (leer = 3, 0 = eckig) |
| `MenueSymbole` | Pixel-Symbole im Zahnrad-Menü: `"farbig"`, `"einfarbig"` (in der Schriftfarbe) oder `"teletext"` (grobe Blöcke). Leer = Linien-Symbole |
| `MenueSymbolGroesse` | Größe der Symbole im Menü in Pixel (leer = 16) |
| `SymbolStrich` | Strichstärke der Linien-Symbole als Faktor, z. B. `1.4` für kräftiger (leer = 1) |
| `Icons` | Symbole auf Knöpfen und in Menüs (`true`/`false`) |
| `KwAktiv`, `KwHeute` | Kalenderwochen-Leiste: angezeigte Woche / aktuelle Woche |
| `KnopfSchraeg` | abgeschrägte Knopfecken in Pixel (0 = keine) |
| `KnopfLeuchten` | Leuchten um die Knöpfe (Farbe) |
| `Bunt` | Liste von Farben: jeder Knopf eine andere |
| `Banner` | Bild in der oberen Leiste, `"eingebaut:Name.png"` |
| `BannerHoehe` | Höhe des Banners in Pixel (Standard 44, höchstens Leistenhöhe) |
| `BannerStelle` | welcher Streifen des Bildes zu sehen ist: 0 = oben, 0.5 = Mitte, 1 = unten |
| `BannerLeiste` | `true` = Banner als Hintergrund der ganzen Leiste |
| `BannerStreckung` | Banner höchstens so viel breiter als das Bild (z. B. 1.4), mittig mit weichen Rändern |
| `Maskottchen` | Bild unten rechts, wenn das Komplett-Design keins festlegt |
| `ZweitLogo` | zweites Logo mittig in der Leiste |

### 3.2 Komplett-Design (`"Werte": { … }`)

Alle Felder sind optional. Was fehlt, bleibt wie im Standard.

**Grundlage und Schrift**

| Feld | Bedeutung |
|---|---|
| `Rahmen` | Name des zugehörigen Rahmens (gleicher Name wie der Rahmen-Eintrag) |
| `Grunddesign` | `"Standard"`, `"Tabelle klassisch"`, `"Kontrast"`, `"Ruhig"` oder `"Kompakt"` |
| `Schrift` | Schriftart im Plan, mit Ersatz: `"Segoe UI Variable Display, Segoe UI"` |
| `Groesse` | Schriftgröße im Plan in Pixel (12 = normal) |
| `PlanSchrift` | Schriftfarbe im Plan, wo der Inhalt keine eigene Farbe hat |

**Spaltenköpfe und Linien**

| Feld | Bedeutung |
|---|---|
| `Kopf`, `KopfSchrift` | Hintergrund und Schrift der Spaltenköpfe |
| `KopfVerlauf` | Liste von 2 Farben: Verlauf von oben nach unten im Spaltenkopf |
| `KopfStreifen` | Liste von Farben: waagrechte Streifen im Spaltenkopf (wie eine Flagge) |
| `Linie` | Farbe der Gitterlinien |
| `GitterAus` | `true` = keine Gitterlinien |
| `OhneLinieRechts` | Liste von Spalten ohne Linie rechts (Spaltennamen siehe 3.4) |
| `DickeLinieRechts` | Liste von Spalten mit dicker Linie rechts |
| `Flach` | `true` = keine 3D-Kanten |
| `DreiDStark`, `DreiDSehrStark` | kräftigere 3D-Kanten |

**Hintergrund und Zeilen**

| Feld | Bedeutung |
|---|---|
| `PlanHintergrund` | Liste: eine Farbe oder 2–3 Farben für einen schrägen Verlauf hinter dem Plan |
| `PlanRaster`, `PlanRasterGroesse` | Kästchenpapier hinter dem Plan: Linienfarbe und Kästchengröße |
| `PlanBild`, `PlanBildFuellen` | großes Bild hinter dem Plan (`"eingebaut:Name.png"`); `true` = füllt alles |
| `ZeilenDeckkraft` | Deckkraft der Zeilenfarben, 1 = deckend, 0.4 = Hintergrund scheint durch |
| `SpaltenHintergrund` | leichte Farbe hinter allen Zellen einer Spalte, Feld → Farbe, z. B. `{ "Zeit": "#1239FF7A" }` (die ersten zwei Stellen = Deckkraft, 12 ≈ 7 %) |
| `InfoDeckkraft` | eigene Deckkraft für Infozeilen |
| `ZeilenNeutral` | alle Zeilen in dieser einen Farbe (Gruppenfarbe bleibt nur im Namensfeld) |
| `DunkleZeilen` | dunkle Zeilen in dieser Farbe; Gruppen-, Org- und Fahrzeugfarben werden zur Schriftfarbe. Dazu `PlanSchrift` hell setzen |
| `NeonSchrift` | `true` = mit `DunkleZeilen` werden diese Schriftfarben leuchtend (gleicher Farbton, volle Sättigung) statt pastell. Gut zusammen mit `"Regel": { "Faktor": 1 }`, damit die echten Farbtöne bleiben |
| `SichtTabelle` | `true` = die Sicht „Horizontal“ sieht aus wie eine Excel-Tabelle: je Tag feste Spalten (Name, Tätigkeit, Ort, Auftrag, Fahrzeug), eine Zeile je Person, jedes Team mit mindestens vier Zeilen, dicke Linie zwischen den Tagen. Linien in der Farbe `Linie` |
| `GruppenAbstand` | Abstand zwischen Plangruppen in Pixel |
| `ZeilenMindesthoehe` | Mindesthöhe jeder Zeile in Pixel |

**Tage**

| Feld | Bedeutung |
|---|---|
| `TagAbstand` | Abstand über jedem Tag in Pixel (Tage stehen wie Karten einzeln) |
| `TagBlockRahmen` | Rahmen um jeden Tag, Dicke in Pixel (0 = keiner) |
| `TagBlockFarbe` | Farbe dieses Rahmens (weglassen = Tagesfarbe) |
| `TagBlockRundung` | runde Ecken am Tagesrahmen in Pixel |
| `TagBlockSchraeg` | abgeschrägte Ecken am Tagesrahmen in Pixel (statt rund) |
| `TagKopfGroesse` | Schriftgröße des Datums in der Tageszeile |
| `TagKopfLeuchten` | Farbe, in der das Datum leuchtet |
| `TagKopfStriche` | `true` = „///“ hinter dem Datum |
| `TagKopfMuster` | Muster rechts in der Tageszeile, siehe 3.5 |
| `TagSenkrecht` | Wochentag senkrecht im Farbstreifen links (Tabellen-Look) |

**Markierungen**

| Feld | Bedeutung |
|---|---|
| `Markierung` | Hintergrund der markierten Zelle |
| `AktiveZeile`, `AktiveBreite` | Rahmen um die Zeile mit dem Cursor und seine Dicke (1–3) |
| `AktiveZeileFlaeche` | ganze aktive Zeile einfärben, mit Deckkraft `"#40RRGGBB"` |
| `MeStrich`, `MeBreite` | Strich unter den eigenen Einträgen und seine Breite (0–3) |
| `OhneAv` | Rahmenfarbe für „zugeteilt, aber heute nicht verfügbar“ (meist Orange) |
| `Leuchten` | Neon-Leuchten an Tagesrahmen, aktiver Zeile und Markierungen (Stärke, 0 = aus, 6–10 = deutlich) |

**Zell-Knöpfe** (Werte einer Spalte als kleine farbige Kästchen)

| Feld | Bedeutung |
|---|---|
| `ZellKnoepfe` | Liste von Spalten, z. B. `["Org", "Fahrzeug"]` |
| `ZellKnopfRundung`, `ZellKnopfDicke`, `ZellKnopfRand` | Rundung, Randdicke, Randfarbe |
| `ZellKnopf3D`, `ZellKnopfAbstand` | 3D-Wirkung (0–1) und Abstand zum Zellrand |
| `OrgPassend` | Spalte Org so breit wie der längste Wert |

**Bilder**

| Feld | Bedeutung |
|---|---|
| `Eckbild` | Bild unten rechts: `"eingebaut:Name.png"`, `""` = keins, weglassen = wie Rahmen |
| `EckbildGroesse` | Größe als Faktor (1 = etwa 15 % der Fensterhöhe) |

**Farben** (`"Farben": { … }`)

| Schlüssel | Bedeutung |
|---|---|
| `farbe_montag` … `farbe_sonntag` | Farbe der Tageszeile je Wochentag |
| `farbe_tag_schrift` | Schrift auf allen Tageszeilen (muss auf allen 7 Tagesfarben lesbar sein) |
| `orgfest:AV` | Feste Farbe für eine Org (hier „AV“), wird von der `Regel` nicht umgefärbt. Bei `DunkleZeilen` ist das die Schriftfarbe |
| `orgfett:AV` | `"ja"` = diese Org fett, `"nein"` = normal (sonst wie in den Grunddaten) |
| `farbe_bereitschaft_name` | Farbe des Namens bei Bereitschaft/Dienst |
| `farbe_doppelbelegung` | Hintergrund bei doppelt belegten Fahrzeugen |

Farben einzelner Plangruppen oder Org-Werte gehören **nicht** in ein Design: sie kommen aus der
Datenbank der Abteilung und werden über die Regel (3.3) passend umgefärbt.

### 3.3 Regel (`"Regel": { … }`, optional)

Die Regel färbt die Gruppen- und Org-Farben aus der Datenbank passend zum Design um. Die Helligkeit
bleibt, nur Farbton (0–360°) und Sättigung (0–1) ändern sich.

| Feld | Bedeutung |
|---|---|
| `Toene` | Liste von Farbtönen: jede Farbe nimmt den nächstgelegenen (z. B. `[205, 30]` = nur Blau und Orange) |
| `FesterTon` | alle Farben bekommen diesen einen Farbton |
| `Raster` | Farbton auf ein Vielfaches runden (60 = nur 6 reine Farben) |
| `Faktor` | Sättigung malnehmen (0.4 = gedämpft, 1 = unverändert) |
| `GrauH`, `GrauS` | was mit fast grauen Farben passiert |

Ohne Regel bleiben die Farben aus der Datenbank, wie sie sind. Für ruhige Designs ist
`{ "Toene": [Hauptton, Nebenton], "Faktor": 0.45 }` ein guter Anfang.

### 3.4 Spaltennamen (für Listen wie `OhneLinieRechts`, `ZellKnoepfe`)

`Bereitschaft`, `Name`, `IdNummer`, `Org`, `Gruppe`, `Fahrzeug`, `Taetigkeit`, `Ort`, `Hinweis`,
`Zeit`, `Auftrag`, `Produkt`, `EingetragenVon`, `Erledigt`, `Gruende`

### 3.5 Muster in der Tageszeile (`TagKopfMuster`)

Text in der Form `"Art:Farbe"`:

| Wert | Wirkung |
|---|---|
| `"Streifen:#1A1A1A"` | schräge Warnstreifen rechts |
| `"Baken:#E30613"` | rot-weiße Absperrbaken, mittig |
| `"Rauten:#FFFFFF"` | Rautenband rechts, nach links ausgeblendet |
| `"Balken:#2EC4B6,#F4B942"` | sieben Balken in zwei Farben |
| `"Flagge:#000000,#DD0000,#FFCE00"` | Fahnenband aus drei Streifen |
| `"Lichterkette:#FFD36E,#FF6B5E,#7FD1FF,#9BE37A"` | Lichterkette mit bunten Birnen rechts, nach links ausgeblendet (Farben frei wählbar) |
| `"Ortsnetz:#1F3A5F,#C0392B"` | kleiner Ortsnetzplan (zwei Farben) |
| `"Schiene:#Farbe"`, `"Freileitung:#Farbe"` | Sammelschiene bzw. Freileitung |

---

## Teil 4: Vollständiges Beispiel

```json
{
  "Format": 1,
  "Name": "Kupferdraht",
  "Version": "1",
  "Beschreibung": "Petrol und Kupfer, ruhig und gut lesbar",
  "Designs": [
    {
      "Art": "rahmen",
      "Name": "Kupferdraht",
      "Rahmen": {
        "Name": "Kupferdraht", "Dunkel": true,
        "Leiste": "#0F2A2E", "Rand": "#163A3F", "Schrift": "#EAF2F2", "SchriftLeise": "#9DB8BA",
        "Knopf": "#163A3F", "KnopfRand": "#2C5A60", "KnopfRandHover": "#C87533",
        "Akzent": "#C87533", "MenueRand": "#C9D6D6", "MenueHover": "#EAF2F2", "Gesperrt": "#7F9799",
        "Griff": "#9DB8BA", "GriffHover": "#5E8286", "GriffZiehen": "#C87533",
        "Feld": "#1C4146", "Aktiv": "#C87533",
        "Menue": "#FFFFFF", "MenueSchrift": "#0F2A2E", "MenueSchriftLeise": "#4A6366",
        "KnopfSchrift": "#EAF2F2", "Flaeche": "#1C4146",
        "Titel": "#0F2A2E", "TitelSchrift": "#EAF2F2", "Status": "#0F2A2E", "StatusSchrift": "#EAF2F2",
        "Rundung": 6, "KwAktiv": "#2C5A60", "KwHeute": "#C87533"
      }
    },
    {
      "Art": "komplett",
      "Name": "Kupferdraht",
      "Beschreibung": "Heller Plan, Tage in Petrol, Kupfer als Akzent, runde Tagesrahmen",
      "Werte": {
        "Rahmen": "Kupferdraht", "Grunddesign": "Standard",
        "Schrift": "Segoe UI Variable Display, Segoe UI",
        "PlanHintergrund": ["#F3F6F6"],
        "Kopf": "#163A3F", "KopfSchrift": "#F0B27A", "Linie": "#DCE4E4",
        "ZellKnoepfe": ["Org", "Fahrzeug"], "OrgPassend": true,
        "Markierung": "#DCEBEA", "MeStrich": "#C87533", "MeBreite": 3,
        "AktiveZeile": "#163A3F", "AktiveBreite": 2, "OhneAv": "#F2A33A",
        "TagBlockRahmen": 2, "TagBlockFarbe": "#C87533", "TagBlockRundung": 6, "TagAbstand": 8,
        "Farben": {
          "farbe_montag": "#1F4E55", "farbe_dienstag": "#245E66", "farbe_mittwoch": "#2A6E77",
          "farbe_donnerstag": "#245E66", "farbe_freitag": "#1F4E55",
          "farbe_samstag": "#4A6366", "farbe_sonntag": "#4A6366",
          "farbe_tag_schrift": "#FFFFFF",
          "farbe_bereitschaft_name": "#C87533", "farbe_doppelbelegung": "#F6DCC0"
        }
      },
      "Regel": { "Toene": [185, 25], "Faktor": 0.45 }
    }
  ]
}
```

---

## Teil 5: Regeln für ein gutes Design (bitte einhalten)

1. **Lesbarkeit zuerst.** Jede Schrift braucht deutlichen Kontrast zu ihrem Hintergrund
   (mindestens 4,5 : 1 nach WCAG). Besonders prüfen: `farbe_tag_schrift` auf **allen sieben**
   Tagesfarben, `KopfSchrift` auf `Kopf`, `Schrift` auf `Leiste`, `MenueSchrift` auf `Menue`,
   `PlanSchrift` auf `DunkleZeilen` bzw. `PlanHintergrund`,
   und ganz wichtig **`Schrift` auf `Feld` und auf `Flaeche`**: Karten in den Fenstern
   (z. B. im Designs-Fenster) und Eingabefelder zeigen die Leistenschrift auf diesen Farben.
   Bei einer dunklen Leiste mit heller Schrift müssen `Feld` und `Flaeche` also ebenfalls dunkel
   sein. (Der Planer weicht sonst selbst auf eine dunkle Fläche aus.)
2. **Eigener, eindeutiger Name.** Nicht den Namen eines eingebauten Designs verwenden (z. B.
   „Standard“, „Hell“, „Dunkel“, „Glas“), sonst wird das eingebaute ersetzt. Rahmen- und
   Komplett-Eintrag tragen denselben Namen, und `Werte.Rahmen` verweist auf ihn.
3. **Alle 18 Pflichtfelder im Rahmen** angeben (Teil 3.1). Im Komplett-Design nur das angeben,
   was vom Standard abweichen soll.
4. **Formate genau einhalten.** Farben `"#RRGGBB"`, Zahlen mit Punkt (`0.45`), Wahrheitswerte
   `true`/`false`, Abstände und Ecken als Text mit Kommas (`"10,4,10,4"`). Keine Kommentare im JSON.
5. **Dunkle Designs:** `DunkleZeilen` und eine helle `PlanSchrift` zusammen setzen; `Markierung`
   und `AktiveZeile` so wählen, dass man sie auf den dunklen Zeilen noch sieht.
6. **Ruhig wirken lassen.** Höchstens eine Akzentfarbe, `Leuchten` nur bei Neon-Designs.
   Wochenende darf gedämpfter sein als Montag bis Freitag.
7. **Orange bleibt Warnung.** `OhneAv` soll als Warnung erkennbar bleiben (Orange oder ein
   kräftiger Ton, der sonst im Design nicht vorkommt).
8. **Keine fremden Rechte.** Keine Firmenlogos, Markenfarben anderer Firmen nachbauen, geschützte
   Figuren oder Bilder ohne Erlaubnis.
9. **Nur gültiges JSON ausgeben**, ohne Text davor oder danach, damit man es direkt speichern kann.

