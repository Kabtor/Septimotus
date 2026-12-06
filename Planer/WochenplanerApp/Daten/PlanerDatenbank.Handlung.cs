// =====================================================================
//  PlanerDatenbank.Handlung.cs – eine Bedienhandlung = EINE Transaktion
// =====================================================================
//  1.185 (Prüfbericht K1, H1, M4): Früher bestand z. B. "Zellen leeren" aus
//  vielen einzelnen Datenbankaufrufen, ohne Versionsprüfung. Brach die
//  Verbindung in der Mitte ab, war die Handlung halb ausgeführt; hatte ein
//  anderer Steuerer inzwischen etwas geändert, wurde es still überschrieben.
//
//  Jetzt läuft jede Bedienhandlung (Eintragen, Leeren, Löschen, Ausfüllen,
//  Formatieren, Geräte, Verschieben) so:
//    1. Transaktion beginnen, Änderungszähler erhöhen (ab da wartet jeder
//       andere Schreiber, bis wir fertig sind).
//    2. Für jeden Eintrag prüfen, ob er noch die Version hat, die auf dem
//       Bildschirm steht. Wenn nicht: alles abbrechen, nichts ist passiert.
//    3. Vor der ersten Änderung eines Eintrags seinen ganzen Inhalt merken
//       ("vorher"), nach der Handlung noch einmal ("nachher").
//    4. Alles auf einmal bestätigen (Commit).
//
//  Rückgängig (Strg + Z) setzt jeden Eintrag wieder auf "vorher", aber nur,
//  wenn er noch genau "nachher" ist (gleiche Version). Hat inzwischen jemand
//  anderes daran geändert, lehnt Rückgängig ab, statt dessen Änderung zu
//  überschreiben. Auch das in EINER Transaktion.
//
//  VBA-Vergleich: wie Application.Undo, nur dass vorher geprüft wird, ob
//  ein Kollege die Zeile inzwischen angefasst hat.
// =====================================================================

namespace Wochenplaner.Daten;

/// <summary>
/// Ein Schritt "Eintrag Id auf Stand Ziel setzen, wenn er gerade Stand Erwartet hat".
/// null bei Erwartet = der Eintrag darf gerade nicht da sein; null bei Ziel = Eintrag löschen.
/// </summary>
public record Zustandsschritt(int Id, EinsatzSicherung? Erwartet, EinsatzSicherung? Ziel);

/// <summary>
/// Ergebnis einer Handlung. Rueckgaengig = die Schritte, die alles wieder zurücksetzen
/// (für Strg + Z). NeueId = Id des zuletzt neu angelegten Eintrags.
/// </summary>
public record Handlungsergebnis(Speicherergebnis Ergebnis, IReadOnlyList<Zustandsschritt> Rueckgaengig, int? NeueId)
{
    public bool Gespeichert => Ergebnis == Speicherergebnis.Gespeichert;
    /// <summary>Hat die Handlung überhaupt etwas geändert?</summary>
    public bool HatAenderung => Rueckgaengig.Count > 0;
}

/// <summary>Jemand anderes hat den Eintrag inzwischen geändert oder gelöscht: alles abbrechen.</summary>
public class VeraltetException(Speicherergebnis grund, int einsatzId)
    : Exception(grund == Speicherergebnis.Fehlt
        ? "Diesen Eintrag gibt es nicht mehr (jemand anderes hat ihn gelöscht)."
        : "Dieser Eintrag wurde inzwischen von jemand anderem geändert.")
{
    public Speicherergebnis Grund { get; } = grund;
    public int EinsatzId { get; } = einsatzId;
}

public partial class PlanerDatenbank
{
    /// <summary>
    /// Führt eine Bedienhandlung in EINER Transaktion aus (siehe oben).
    /// Beispiel: db.Handeln(ich, h => { h.Aendern(id, version, ("ort", "Nordhafen")); h.LeerEntfernen(id); });
    /// Meldet eine Methode von h "veraltet", wird alles zurückgenommen und das Ergebnis sagt es.
    /// Andere Fehler (Netz weg ...) kommen als Ausnahme heraus; auch dann ist nichts gespeichert.
    /// </summary>
    public Handlungsergebnis Handeln(int? benutzerId, Action<Handlung> arbeit)
    {
        // 1.243 Stresstest: Zeit bis zur Schreibsperre (Verbindung öffnen + Zähler erhöhen) und danach
        var uhr = System.Diagnostics.Stopwatch.StartNew();
        double warten = 0;
        _ = VerlaufDa;   // 1.289: vor der Transaktion nachsehen, ob es die Tabelle gibt (nicht mitten im Schreiben lesen)
        try
        {
            return Schreiben(s =>
            {
                _ = s.Stand;   // Zähler gleich am Anfang erhöhen: ab hier schreibt niemand dazwischen
                warten = uhr.Elapsed.TotalMilliseconds;
                var h = new Handlung(this, s, benutzerId);
                arbeit(h);
                var schritte = h.RueckgaengigSchritte();
                // 1.289: Änderungsverlauf (PlanerDatenbank.Verlauf.cs). Ein Rückgängig-Schritt geht von
                // "nachher" (Erwartet) nach "vorher" (Ziel), für den Verlauf also umgekehrt lesen.
                foreach (var x in schritte) VerlaufSchreibenIn(s, x.Id, x.Ziel, x.Erwartet, benutzerId);
                return new Handlungsergebnis(Speicherergebnis.Gespeichert, schritte, h.NeueId);
            });
        }
        catch (VeraltetException veraltet)
        {
            return new Handlungsergebnis(veraltet.Grund, Array.Empty<Zustandsschritt>(), null);
        }
        finally
        {
            LetzteHandlung = (warten, Math.Max(0, uhr.Elapsed.TotalMilliseconds - warten));
        }
    }

    /// <summary>
    /// 1.243 (Stresstest): Dauer der letzten Handlung dieser Verbindung in Millisekunden:
    /// Warten = Verbindung öffnen bis Schreibsperre (bei SQLite wartet hier, wer nicht dran ist),
    /// Schreiben = der Rest bis zum Commit.
    /// </summary>
    public (double Warten, double Schreiben) LetzteHandlung { get; private set; }

    /// <summary>
    /// Strg + Z / Strg + Y: setzt Einträge auf einen gemerkten Stand, in EINER Transaktion.
    /// Jeder Eintrag muss noch genau den erwarteten Stand haben (gleiche Versionsnummer),
    /// sonst wird nichts geändert (Ergebnis Veraltet). Das Ergebnis enthält die Schritte
    /// für die Gegenrichtung (nach Strg + Z also die für Strg + Y).
    /// </summary>
    /// <param name="gleichwertig">
    /// 1.209 (Fehlermeldung): Strg + Z mehrmals hintereinander am SELBEN Eintrag ging nicht.
    /// Jedes Zurücksetzen gibt dem Eintrag eine neue Versionsnummer, der ältere Rückgängig-Schritt
    /// erwartet aber noch die alte ("Jemand anderes hat geändert", obwohl man allein war).
    /// Darum merkt sich das Fenster hier: "Eintrag id hat mit Version X wieder genau den Inhalt,
    /// der früher Version Y hatte" (Y -> X). Beim Prüfen gilt Y dann auch, wenn jetzt X da ist.
    /// Nur was DIESES Fenster selbst gesetzt hat; ändert ein anderer, passt keine Nummer mehr.
    /// </param>
    public Handlungsergebnis ZustaendeSetzen(IReadOnlyList<Zustandsschritt> schritte, int? benutzerId,
                                             Dictionary<(int Id, long Version), long>? gleichwertig = null)
    {
        bool Passt(int id, long? jetzt, long? erwartet)
        {
            if (jetzt == erwartet) return true;
            if (gleichwertig == null || erwartet is not long v || jetzt == null) return false;
            for (int i = 0; i < 1000 && gleichwertig.TryGetValue((id, v), out long neuer); i++)
            {
                if (neuer == jetzt) return true;
                v = neuer;
            }
            return false;
        }
        _ = VerlaufDa;   // 1.289: siehe Handeln
        try
        {
            return Schreiben(s =>
            {
                _ = s.Stand;
                // Erst ALLE prüfen, dann ändern: so bleibt bei "veraltet" alles, wie es war
                var jetzt = new Dictionary<int, EinsatzSicherung?>();
                foreach (var schritt in schritte)
                {
                    var stand = SichernIn(s, schritt.Id);
                    if (!Passt(schritt.Id, VersionVon(stand), VersionVon(schritt.Erwartet)))
                        throw new VeraltetException(stand == null ? Speicherergebnis.Fehlt : Speicherergebnis.Veraltet, schritt.Id);
                    jetzt[schritt.Id] = stand;
                }
                var gegen = new List<Zustandsschritt>();
                foreach (var schritt in schritte)
                {
                    StandSetzenIn(s, schritt.Id, jetzt[schritt.Id], schritt.Ziel, benutzerId);
                    var nachher = SichernIn(s, schritt.Id);
                    gegen.Add(new Zustandsschritt(schritt.Id, nachher, jetzt[schritt.Id]));
                    VerlaufSchreibenIn(s, schritt.Id, jetzt[schritt.Id], nachher, benutzerId);   // 1.289: auch Strg + Z / Strg + Y
                    // Inhalt jetzt = Inhalt von schritt.Ziel: dessen Versionsnummer gilt ab jetzt als die neue
                    if (gleichwertig != null && VersionVon(schritt.Ziel) is long alt && VersionVon(nachher) is long neu && alt != neu)
                        gleichwertig[(schritt.Id, alt)] = neu;
                }
                gegen.Reverse();   // Gegenrichtung in umgekehrter Reihenfolge (zuletzt Geändertes zuerst)
                return new Handlungsergebnis(Speicherergebnis.Gespeichert, gegen, null);
            });
        }
        catch (VeraltetException veraltet)
        {
            return new Handlungsergebnis(veraltet.Grund, Array.Empty<Zustandsschritt>(), null);
        }
    }

    /// <summary>Versionsnummer einer Sicherung; null = Eintrag gibt es nicht.</summary>
    public static long? VersionVon(EinsatzSicherung? sicherung) =>
        sicherung == null ? null
        : sicherung.Einsatz.TryGetValue("version", out var v) && v != null ? Convert.ToInt64(v) : 0;

    /// <summary>Einen Eintrag auf einen Stand bringen: löschen, neu anlegen oder ganz überschreiben.</summary>
    private void StandSetzenIn(Schreiber s, int id, EinsatzSicherung? jetzt, EinsatzSicherung? ziel, int? benutzerId)
    {
        if (ziel == null)
        {
            if (jetzt != null) LoeschenIn(s, id);
            return;
        }
        if (jetzt == null)
        {
            WiederherstellenIn(s, ziel);
            return;
        }
        // Vorhanden: alle Spalten auf den Zielstand, Hervorhebungen und Geräte austauschen
        var spalten = ziel.Einsatz.Keys.Where(k => k is not ("id" or "version" or "geaendert_am" or "geaendert_von_id")).ToList();
        var parameter = spalten.Select((k, i) => ("@p" + i, ziel.Einsatz[k]))
                               .Append(("@jetzt", (object?)Jetzt())).Append(("@ich", benutzerId)).Append(("@id", id)).ToArray();
        s.Ausfuehren($"UPDATE einsatz SET {string.Join(", ", spalten.Select((k, i) => $"{k} = @p{i}"))}, " +
                     "geaendert_am = @jetzt, geaendert_von_id = @ich WHERE id = @id", parameter);
        s.Ausfuehren("DELETE FROM einsatz_format WHERE einsatz_id = @id", ("@id", id));
        s.Ausfuehren("DELETE FROM einsatz_ausruestung WHERE einsatz_id = @id", ("@id", id));
        foreach (var f in ziel.Formate) ZeileEinfuegen(s, "einsatz_format", f);
        foreach (var a in ziel.Ausruestung) ZeileEinfuegen(s, "einsatz_ausruestung", a);
    }

    /// <summary>INSERT einer gesicherten Zeile (alle Spalten so, wie sie gesichert wurden).</summary>
    private static void ZeileEinfuegen(Schreiber s, string tabelle, Dictionary<string, object?> zeile)
    {
        var namen = zeile.Keys.ToList();
        s.Ausfuehren($"INSERT INTO {tabelle} ({string.Join(", ", namen)}) VALUES ({string.Join(", ", namen.Select((_, i) => "@p" + i))})",
                     namen.Select((n, i) => ("@p" + i, zeile[n])).ToArray());
    }

    /// <summary>Hat der Eintrag gar keinen Inhalt mehr? (in einer laufenden Transaktion; leere Einträge speichern wir nicht)</summary>
    private static bool IstInhaltLeerIn(Schreiber s, int einsatzId)
    {
        string bedingung = string.Join(" AND ", InhaltSpalten.Select(sp =>
            sp.EndsWith("_id") ? $"{sp} IS NULL" : $"({sp} IS NULL OR {sp} = '')"));
        return Convert.ToInt32(s.Wert($"""
            SELECT COUNT(*) FROM einsatz e
            WHERE id = @id AND {bedingung}
              AND NOT EXISTS (SELECT 1 FROM einsatz_ausruestung ea WHERE ea.einsatz_id = e.id)
            """, ("@id", einsatzId))) > 0;
    }

    // =================================================================
    //  Was man innerhalb einer Handlung tun kann
    // =================================================================

    /// <summary>
    /// Werkzeugkasten für eine Handlung (siehe Handeln). Jede Methode bekommt die Version,
    /// die auf dem Bildschirm stand. Beim ERSTEN Anfassen eines Eintrags wird sie geprüft;
    /// danach nicht mehr (dann hat ja diese Handlung selbst geändert).
    /// version = null heißt "nicht prüfen": nur für Einträge, die gerade erst angelegt wurden.
    /// </summary>
    public sealed class Handlung
    {
        private readonly PlanerDatenbank _db;
        private readonly Schreiber _s;
        private readonly int? _ich;
        private readonly Dictionary<int, EinsatzSicherung?> _vorher = new();
        private readonly List<int> _reihenfolge = new();

        internal Handlung(PlanerDatenbank db, Schreiber s, int? ich) { _db = db; _s = s; _ich = ich; }

        /// <summary>Id des zuletzt mit Neu angelegten Eintrags.</summary>
        public int? NeueId { get; private set; }

        /// <summary>Prüft die Version (beim ersten Anfassen) und merkt den Stand vorher.</summary>
        private void Anfassen(int id, long? version)
        {
            if (_vorher.ContainsKey(id)) return;
            var stand = SichernIn(_s, id);
            if (stand == null) throw new VeraltetException(Speicherergebnis.Fehlt, id);
            if (version != null && VersionVon(stand) != version) throw new VeraltetException(Speicherergebnis.Veraltet, id);
            _vorher[id] = stand;
            _reihenfolge.Add(id);
        }

        /// <summary>Gibt es den Eintrag (noch)?</summary>
        public bool Gibt(int id) => Convert.ToInt32(_s.Wert("SELECT COUNT(*) FROM einsatz WHERE id = @id", ("@id", id))) > 0;

        /// <summary>Wert einer Spalte (wie er gerade in der Datenbank steht).</summary>
        public object? Feld(int id, string spalte) =>
            _s.Wert($"SELECT {PruefeSpalte(spalte)} FROM einsatz WHERE id = @id", ("@id", id));

        /// <summary>Spalten eines Eintrags ändern.</summary>
        public void Aendern(int id, long? version, params (string Spalte, object? Wert)[] werte)
        {
            Anfassen(id, version);
            if (werte.Length == 0) return;
            LaengenPruefen(werte);
            var teile = werte.Select((w, i) => $"{PruefeSpalte(w.Spalte)} = @w{i}");
            var parameter = werte.Select((w, i) => ($"@w{i}", Leer(w.Wert)))
                                 .Append(("@jetzt", (object?)Jetzt())).Append(("@ich", _ich)).Append(("@id", id)).ToArray();
            _s.Ausfuehren($"""
                UPDATE einsatz
                SET {string.Join(", ", teile)}, geaendert_am = @jetzt, geaendert_von_id = @ich,
                    serie_geaendert = CASE WHEN serientermin_id IS NULL THEN 0 ELSE 1 END
                WHERE id = @id
                """, parameter);
        }

        /// <summary>Neuen Eintrag anlegen (Person ODER Standort-Infozeile). Ergebnis: die neue Id.</summary>
        public int Neu(DateOnly datum, int? mitarbeiterId, int? standortId, params (string Spalte, object? Wert)[] werte)
        {
            if ((mitarbeiterId == null) == (standortId == null))
                throw new ArgumentException("Ein Eintrag gehört entweder zu einer Person oder zu einem Standort.");
            int id = _db.EinsatzEinfuegen(_s, datum, mitarbeiterId, standortId, _ich, null, werte);
            _vorher[id] = null;   // vorher gab es ihn nicht: Rückgängig löscht ihn
            _reihenfolge.Add(id);
            NeueId = id;
            return id;
        }

        /// <summary>Eintrag löschen (samt Hervorhebungen und Geräten).</summary>
        public void Loeschen(int id, long? version)
        {
            Anfassen(id, version);
            LoeschenIn(_s, id);
        }

        /// <summary>Ist der Eintrag jetzt ganz leer? Dann löschen (leere Einträge speichern wir nicht). Ergebnis: true = gelöscht.</summary>
        public bool LeerEntfernen(int id)
        {
            if (!IstInhaltLeerIn(_s, id)) return false;
            Anfassen(id, null);
            LoeschenIn(_s, id);
            return true;
        }

        /// <summary>Hervorhebung eines Felds setzen (null = keine).</summary>
        public void Format(int id, long? version, string feld, Hervorhebung? h)
        {
            Anfassen(id, version);
            SchreibeFormatIn(_s, id, feld, h);
        }

        /// <summary>Anhänger/Gerät an den Eintrag hängen oder abnehmen.</summary>
        public void Ausruestung(int id, long? version, int ausruestungId, bool dran)
        {
            Anfassen(id, version);
            EinsatzAusruestungIn(_s, id, ausruestungId, dran, _ich);
        }

        /// <summary>Eintrag zu einer Person oder in eine Infozeile verschieben.</summary>
        public void Verschieben(int id, long? version, DateOnly datum, int? mitarbeiterId, int? standortId)
        {
            Anfassen(id, version);
            if (_db.VerschiebenIn(_s, id, null, datum, mitarbeiterId, standortId, _ich) == null)
                throw new VeraltetException(Speicherergebnis.Fehlt, id);
        }

        /// <summary>Hervorhebung eines Felds, wie sie gerade in der Datenbank steht.</summary>
        public Hervorhebung? LeseFormat(int id, string feld) => _db.LeseFormatIn(_s, id, feld);

        /// <summary>Für Rückgängig: von "nachher" zurück auf "vorher", zuletzt Angefasstes zuerst.</summary>
        internal List<Zustandsschritt> RueckgaengigSchritte()
        {
            var schritte = _reihenfolge.Select(id => new Zustandsschritt(id, SichernIn(_s, id), _vorher[id])).ToList();
            // Erst angelegt und gleich wieder gelöscht: vorher nichts, nachher nichts -> kein Schritt nötig
            schritte.RemoveAll(x => x.Erwartet == null && x.Ziel == null);
            schritte.Reverse();
            return schritte;
        }
    }
}
