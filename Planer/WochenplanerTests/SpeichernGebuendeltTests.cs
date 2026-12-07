// 1.476 (Stresstest 07.12.2026, Anwender: Speichern mit weniger Wegen zum Server): Handeln bündelt jetzt
// Sperre + Stand vorher, Ändern + Stand nachher + "ist leer?", Verlauf + Grunddaten-Zähler je in einen Befehl
// (Daten/PlanerDatenbank.Handlung.cs). Dieser Test spielt dieselben Handlungen auf dem alten und dem neuen Weg
// durch und vergleicht nach jedem Schritt Datenbank, Verlauf, Rückgängig-Schritte und Konflikterkennung.
// Außerdem zählt er die Befehle (= Wege zum Server). Läuft mit WOCHENPLANER_SQLSERVER auch gegen SQL Server.

using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class SpeichernGebuendeltTests
{
    private const string Stand = """
        SELECT datum, mitarbeiter_id, standort_id, reihenfolge, taetigkeit, ort, hinweis, fahrzeug_id, org_id, version
        FROM einsatz WHERE datum >= '2030-01-01' ORDER BY datum, mitarbeiter_id, reihenfolge
        """;
    private const string Verlauf = """
        SELECT e.datum, v.mitarbeiter_id, v.feld, v.alt, v.neu FROM einsatz_verlauf v
        LEFT JOIN einsatz e ON e.id = v.einsatz_id
        WHERE v.zeitpunkt >= '2000-01-01' AND v.einsatz_id >= @erste ORDER BY v.id
        """;
    private const string Formate = """
        SELECT e.datum, f.feld, f.fett FROM einsatz_format f JOIN einsatz e ON e.id = f.einsatz_id
        WHERE e.datum >= '2030-01-01' ORDER BY e.datum, f.feld
        """;

    [TestMethod]
    public void Gebuendelt_ergibt_dasselbe_wie_einzeln()
    {
        var alt = Ablauf(gebuendelt: false, out var befehleAlt);
        var neu = Ablauf(gebuendelt: true, out var befehleNeu);
        Assert.AreEqual(alt.Count, neu.Count);
        for (int i = 0; i < alt.Count; i++)
            CollectionAssert.AreEqual(alt[i].Zeilen, neu[i].Zeilen, $"Schritt „{alt[i].Name}“ weicht ab");
        // Weniger Wege: ein Feld ändern
        Console.WriteLine($"Befehle je Schritt alt: {string.Join(", ", befehleAlt)}");
        Console.WriteLine($"Befehle je Schritt neu: {string.Join(", ", befehleNeu)}");
        Assert.IsTrue(befehleNeu["ändern"] <= 3, $"ändern braucht {befehleNeu["ändern"]} Befehle");
        Assert.IsTrue(befehleNeu["ändern"] < befehleAlt["ändern"]);
        Assert.IsTrue(befehleNeu["neu"] < befehleAlt["neu"]);
    }

    private static List<(string Name, List<string> Zeilen)> Ablauf(bool gebuendelt, out Dictionary<string, long> befehle)
    {
        bool vorher = PlanerDatenbank.SpeichernGebuendelt;
        PlanerDatenbank.SpeichernGebuendelt = gebuendelt;
        var zaehlung = new Dictionary<string, long>();
        befehle = zaehlung;
        try
        {
            using var t = new Testdatenbank();
            var db = t.Db;
            db.SchemaErgaenzen();
            var schritte = new List<(string, List<string>)>();
            int erste = Convert.ToInt32(t.Wert("SELECT COALESCE(MAX(id), 0) + 1 FROM einsatz"));
            void Merken(string name, Handlungsergebnis? e = null)
            {
                var zeilen = t.Zeilen(Stand).Concat(t.Zeilen(Formate))
                              .Concat(t.Zeilen(Verlauf.Replace("@erste", erste.ToString()))).ToList();
                if (e != null)
                {
                    zeilen.Add($"Ergebnis {e.Ergebnis}, Neu {(e.NeueId == null ? "-" : "ja")}");
                    foreach (var x in e.Rueckgaengig)
                        zeilen.Add($"Schritt {x.Id - erste}: vorher {Kurz(x.Erwartet)} | nachher {Kurz(x.Ziel)}");
                }
                schritte.Add((name, zeilen));
            }
            Handlungsergebnis Messen(string name, Func<Handlungsergebnis> aktion)
            {
                long b = PlanerDatenbank.SchreibBefehle;
                var e = aktion();
                zaehlung[name] = PlanerDatenbank.SchreibBefehle - b;
                Merken(name, e);
                return e;
            }
            var leute = db.LadeAktiveMitarbeiterWahl().Take(2).Select(m => m.Id).ToList();
            int fahrzeug = db.LadeFahrzeugAuswahl().First().Id;
            var tag = new DateOnly(2030, 3, 4);

            var neu = Messen("neu", () => db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, leute[0], null, ("taetigkeit", "Zähler"), ("ort", "Halle"))));
            int id = neu.NeueId!.Value;
            long v = Version(t, id);
            var aend = Messen("ändern", () => db.Handeln(Testdatenbank.Steuerer, h => { h.Aendern(id, v, ("ort", "Werk")); h.LeerEntfernen(id); }));
            v = Version(t, id);
            Messen("Fahrzeug", () => db.Handeln(Testdatenbank.Steuerer, h => { h.Aendern(id, v, ("fahrzeug_id", fahrzeug)); h.LeerEntfernen(id); }));
            // alte Version: Konflikt, nichts geändert
            Messen("veraltet", () => db.Handeln(Testdatenbank.Steuerer, h => h.Aendern(id, v, ("hinweis", "zu spät"))));
            v = Version(t, id);
            Messen("Format+Ändern", () => db.Handeln(Testdatenbank.Steuerer, h =>
            {
                h.Format(id, v, "ort", new Hervorhebung(true, false, null, null));
                h.Aendern(id, null, ("hinweis", "fett"));
            }));
            v = Version(t, id);
            Messen("Ändern+Verschieben", () => db.Handeln(Testdatenbank.Steuerer, h =>
            {
                h.Aendern(id, v, ("taetigkeit", "Umzug"));
                h.Verschieben(id, null, tag.AddDays(1), leute[1], null);
            }));
            // Strg + Z des Verschiebens
            var z = db.ZustaendeSetzen(schritte.Count > 0 ? LetzteSchritte(db, t, id) : Array.Empty<Zustandsschritt>(), Testdatenbank.Steuerer);
            Merken("Strg + Z", z);
            v = Version(t, id);
            // alles leeren -> Eintrag verschwindet
            Messen("leeren", () => db.Handeln(Testdatenbank.Steuerer, h =>
            {
                h.Aendern(id, v, ("taetigkeit", null), ("ort", null), ("hinweis", null), ("fahrzeug_id", null));
                h.Format(id, null, "ort", null);
                h.LeerEntfernen(id);
            }));
            var zweit = Messen("neu 2", () => db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, leute[1], null, ("taetigkeit", "Zwei"))));
            int id2 = zweit.NeueId!.Value;
            Messen("löschen", () => db.Handeln(Testdatenbank.Steuerer, h => h.Loeschen(id2, Version(t, id2))));
            Messen("leer ändern", () => db.Handeln(Testdatenbank.Steuerer, h => h.Aendern(id2, null)));
            return schritte;
        }
        finally { PlanerDatenbank.SpeichernGebuendelt = vorher; }
    }

    // Rückgängig-Schritte für den Eintrag: zurück auf den Stand vor dem letzten Schritt (aus der Datenbank nachgebaut)
    private static IReadOnlyList<Zustandsschritt> LetzteSchritte(PlanerDatenbank db, Testdatenbank t, int id)
    {
        var jetzt = db.Sichern(id)!;
        var ziel = new EinsatzSicherung(new Dictionary<string, object?>(jetzt.Einsatz) { ["taetigkeit"] = "zurück" }, jetzt.Formate, jetzt.Ausruestung);
        return new[] { new Zustandsschritt(id, jetzt, ziel) };
    }

    private static long Version(Testdatenbank t, int id) => Convert.ToInt64(t.Wert("SELECT version FROM einsatz WHERE id = @id", ("@id", id)));

    private static string Kurz(EinsatzSicherung? s) => s == null ? "-" :
        string.Join(";", new[] { "taetigkeit", "ort", "hinweis", "fahrzeug_id", "datum", "mitarbeiter_id" }
            .Select(k => k + "=" + Convert.ToString(s.Einsatz.GetValueOrDefault(k)))) + $";f{s.Formate.Count};a{s.Ausruestung.Count}";
}
