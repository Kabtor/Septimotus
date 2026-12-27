// =====================================================================
//  PlanerDatenbank.Grunddaten.cs – feste Grunddaten einmalig nachtragen
// =====================================================================
//  Wunsch (28.11.2026): "ein paar Einträge in der Datenbank, die der
//  nächste, der installiert, auch gleich hat". Dafür stehen sie hier im
//  Programm und werden beim Start EINMAL in die Datenbank geschrieben
//  (auch in eine ältere Arbeitskopie). Danach steht in der Tabelle
//  einstellung der Schlüssel "grunddaten_stand" = 1, und das Programm
//  fasst sie nie wieder an. Ändert oder entfernt jemand einen Eintrag
//  später in den Grunddaten, kommt er also nicht zurück.
//
//  Gibt es einen Eintrag mit derselben Bezeichnung schon, bleibt er,
//  wie er ist (kein Doppel, nichts überschrieben).
//
//  VBA-Vergleich: wie ein Makro "Grunddaten_einmalig_anlegen", das sich
//  in einer Zelle merkt, dass es schon gelaufen ist.
//
//  Seit 1.267 stehen hier nur noch allgemeine Nachträge (Rollen, Org,
//  Farben). Daten einer bestimmten Abteilung kommen nicht aus dem Programm.
// =====================================================================
namespace Wochenplaner.Daten;

public partial class PlanerDatenbank
{
    /// <summary>Höher zählen, wenn neue feste Grunddaten dazukommen (dann eine neue Stufe unten anfügen).</summary>
    private const int GrunddatenStand = 8;

    /// <summary>Läuft in SchemaErgaenzen (beim Start), in derselben Transaktion.</summary>
    private static void GrunddatenNachtragen(Schreiber s)
    {
        int stand = Convert.ToInt32(s.Wert("SELECT wert FROM einstellung WHERE schluessel = 'grunddaten_stand'") ?? 0);
        if (stand >= GrunddatenStand) return;
        // 1.266: Datenbank ganz ohne Abteilung (gerade angelegt, Daten kommen erst noch): nichts nachtragen
        if (Convert.ToInt32(s.Wert("SELECT COUNT(*) FROM abteilung") ?? 0) == 0) return;

        // Stufe 1 (Standort und Anhänger/Geräte einer bestimmten Abteilung) gibt es seit 1.267 (Etappe 7)
        // nicht mehr im Programm: sie stehen in den Datenbanken, die sie brauchen, schon drin.
        if (stand < 2)
        {
            // Rolle "Hilfssteuerer" (Wunsch 28.11.2026): ein Monteur darf befristet oder
            // unbefristet im Plan arbeiten (Einträge, Bereitschaft, Serien), aber keine Grunddaten
            // (Fahrzeuge, Mitarbeiter ...), keine Rollen vergeben und keinen Urlaub genehmigen.
            // Ohne eigene Plangruppe: die Person bleibt in ihrer Gruppe im Plan stehen.
            s.Ausfuehren("""
                INSERT INTO rolle (name, plangruppe_id, prioritaet, farbe_hintergrund, erscheint_im_plan, sortierung)
                SELECT 'Hilfssteuerer', NULL, 100, NULL, 1, 15
                WHERE NOT EXISTS (SELECT 1 FROM rolle WHERE name = 'Hilfssteuerer')
                """);
            foreach (string recht in new[] { "lesen", "planen", "serien" })
                s.Ausfuehren("""
                    INSERT INTO rolle_recht (rolle_id, recht_code)
                    SELECT r.id, @recht FROM rolle r
                    WHERE r.name = 'Hilfssteuerer'
                      AND EXISTS (SELECT 1 FROM recht WHERE code = @recht)
                      AND NOT EXISTS (SELECT 1 FROM rolle_recht x WHERE x.rolle_id = r.id AND x.recht_code = @recht)
                    """, ("@recht", recht));
        }

        if (stand < 3)
        {
            // Org "Urlaub" und "Krank" (Wunsch 28.11.2026): wählen und sehen nur Steuerer
            // (Recht 'urlaub'), alle anderen sehen "Abwesend". Aussehen wie "Abwesend".
            foreach (var (kuerzel, text, sort) in new[] { ("Urlaub", "Urlaub (sehen nur Steuerer, alle anderen: Abwesend)", 31),
                                                         ("Krank", "Krank (sehen nur Steuerer, alle anderen: Abwesend)", 32) })
                s.Ausfuehren("""
                    INSERT INTO org (kuerzel, beschreibung, farbe_hintergrund, farbe_schrift, fett, name_farbe_schrift,
                                     name_farbe_hintergrund, name_fett, ist_abwesend, ist_av, sortierung, aktiv, nur_steuerer)
                    SELECT @k, @t, a.farbe_hintergrund, a.farbe_schrift, a.fett, a.name_farbe_schrift,
                           a.name_farbe_hintergrund, a.name_fett, 1, 0, @sort, 1, 1
                    FROM org a
                    WHERE a.id = (SELECT MIN(id) FROM org WHERE ist_abwesend = 1 AND nur_steuerer = 0)
                      AND NOT EXISTS (SELECT 1 FROM org WHERE kuerzel = @k)
                    """, ("@k", kuerzel), ("@t", text), ("@sort", sort));
            // Bisherige Urlaubstage aus Anträgen (bisher "Abwesend") werden "Urlaub"
            if (s.Wert("SELECT MIN(id) FROM org WHERE kuerzel = 'Urlaub'") is { } urlaub && urlaub is not DBNull)
                s.Ausfuehren("""
                    UPDATE einsatz SET org_id = @u
                    WHERE urlaubsantrag_id IS NOT NULL
                      AND org_id IN (SELECT id FROM org WHERE ist_abwesend = 1 AND nur_steuerer = 0)
                    """, ("@u", urlaub));
        }

        // Merken, dass es gelaufen ist (Zeile anlegen oder hochzählen)
        if (stand < 4)
        {
            // Donnerstag etwas dunkler (Wunsch 29.11.2026): das alte Türkis #2DEEF3 ist so hell,
            // dass das Programm schwarze Schrift wählt. #0CD0D5 ist derselbe Farbton, gerade so
            // dunkel, dass die Schrift weiß bleibt. Nur wenn noch die alte Farbe drinsteht,
            // eine selbst gewählte Farbe bleibt.
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#0CD0D5'
                WHERE schluessel = 'farbe_donnerstag' AND UPPER(TRIM(wert)) = '#2DEEF3'
                """);
        }

        if (stand < 6)
        {
            // 1.707 (Anwender 26.12.2026): Rolle "Datenerfasser" mit Recht 'datenpflege': darf Fahrzeuge,
            // Anhänger/Geräte und im Skill Tree Führerschein, primäre Fahrzeuge und Qualifikationen ändern,
            // sonst nichts (kein Planen, keine Rollen, keine Einstellungen). Wird einer Person ZUSÄTZLICH gegeben.
            // VBA-Vergleich: ein Blattschutz, der nur die Blätter Fahrzeuge/Geräte freigibt.
            s.Ausfuehren("""
                INSERT INTO recht (code, beschreibung)
                SELECT 'datenpflege', 'Fahrzeuge, Anhänger/Geräte, Führerscheine und Qualifikationen pflegen'
                WHERE NOT EXISTS (SELECT 1 FROM recht WHERE code = 'datenpflege')
                """);
            s.Ausfuehren("""
                INSERT INTO rolle (name, plangruppe_id, prioritaet, farbe_hintergrund, erscheint_im_plan, sortierung)
                SELECT 'Datenerfasser', NULL, 100, NULL, 1, 16
                WHERE NOT EXISTS (SELECT 1 FROM rolle WHERE name = 'Datenerfasser')
                """);
            foreach (string recht in new[] { "lesen", "datenpflege" })
                s.Ausfuehren("""
                    INSERT INTO rolle_recht (rolle_id, recht_code)
                    SELECT r.id, @recht FROM rolle r
                    WHERE r.name = 'Datenerfasser'
                      AND EXISTS (SELECT 1 FROM recht WHERE code = @recht)
                      AND NOT EXISTS (SELECT 1 FROM rolle_recht x WHERE x.rolle_id = r.id AND x.recht_code = @recht)
                    """, ("@recht", recht));
        }

        if (stand < 7)
        {
            // Tagesfarben Mittwoch und Donnerstag dunkler (Anwender 27.12.2026, Barrierefreiheit):
            // weiße Schrift auf dem alten Grün/Türkis war schwer zu lesen (Kontrast unter 4,5).
            // Wie Stufe 4: nur ersetzen, wenn noch die alte Werksfarbe drinsteht, eigene Farben bleiben.
            // VBA-Vergleich: If Range("Mittwoch").Interior.Color = alteFarbe Then ... = neueFarbe
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#348460'
                WHERE schluessel = 'farbe_mittwoch' AND UPPER(TRIM(wert)) = '#4BBD89'
                """);
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#088386'
                WHERE schluessel = 'farbe_donnerstag' AND UPPER(TRIM(wert)) IN ('#0CD0D5', '#2DEEF3')
                """);
            // Nachtrag (Anwender 27.12.2026): Freitag-Pink dunkler (weiß bleibt, Kontrast 4,5), Grün hinter dem
            // weißen Erledigt-Haken eine Spur dunkler (Kontrast 3), Namen von Abwesenden dunkleres Blaugrau (4,5,
            // bleibt blasser als Schwarz). Wieder nur, wo noch die alte Werksfarbe steht. Die Org-Farbe AV
            // (Grün mit schwarzer Schrift) steht in einer anderen Tabelle und bleibt.
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#D426A3'
                WHERE schluessel = 'farbe_freitag' AND UPPER(TRIM(wert)) = '#F42CBB'
                """);
            s.Ausfuehren("""
                UPDATE erledigt_status SET farbe_hintergrund = '#00AB4E'
                WHERE UPPER(TRIM(farbe_hintergrund)) = '#00B050' AND UPPER(TRIM(farbe_schrift)) = '#FFFFFF'
                """);
            s.Ausfuehren("""
                UPDATE org SET name_farbe_schrift = '#576474'
                WHERE UPPER(TRIM(name_farbe_schrift)) = '#8497B0'
                """);
        }

        if (stand < 8)
        {
            // Dienstag und Samstag eine Spur dunkler (27.12.2026, gleiche Regel wie Stufe 7: weiße Schrift
            // braucht Kontrast 4,5; Samstag hatte 4,0, Dienstag 4,33). Nur bei alter Werksfarbe.
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#BF5710'
                WHERE schluessel = 'farbe_dienstag' AND UPPER(TRIM(wert)) = '#C55A11'
                """);
            s.Ausfuehren("""
                UPDATE einstellung SET wert = '#817648'
                WHERE schluessel = 'farbe_samstag' AND UPPER(TRIM(wert)) = '#8B7F4D'
                """);
        }

 // Stufe 5 (Lagernummern bestimmter Standorte) gibt es seit 1.269 nicht mehr: Lagernummern
        // trägt man in Grunddaten › Standorte ein.

        if (s.Ausfuehren("UPDATE einstellung SET wert = @w WHERE schluessel = 'grunddaten_stand'", ("@w", GrunddatenStand.ToString())) == 0)
            s.Ausfuehren("""
                INSERT INTO einstellung (schluessel, wert, beschreibung)
                VALUES ('grunddaten_stand', @w, 'Feste Grunddaten aus dem Programm sind bis zu dieser Stufe eingetragen (nicht ändern).')
                """, ("@w", GrunddatenStand.ToString()));
    }
}
