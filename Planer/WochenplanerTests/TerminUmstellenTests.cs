// 1.758 (E4): „Termin✓ automatisch“ braucht nur noch eine Abfrage statt vier (Daten/PlanerDatenbank.Handlung.cs).
// Damit sich dabei nichts an der Regel ändert, steht die Regel hier noch einmal in einfachem C# (Methode Soll),
// und der Test vergleicht nach vielen zufälligen, aber immer gleichen Schritten jeden einzelnen Status.
// Derselbe Test lief auch auf dem alten Stand 1.757 grün. Mit WOCHENPLANER_SQLSERVER auch gegen SQL Server.
// VBA-Vergleich: dieselbe Rechnung einmal per Formel und einmal per Makro, danach beide Spalten vergleichen.

using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
[DoNotParallelize]
public class TerminUmstellenTests
{
    private static readonly DateOnly Stichtag = new(2031, 3, 3);

    private sealed record Eintrag(int Id, DateOnly Datum, string? Nr, int? Status);

    /// <summary>Testdatenbank mit Stichtag, den nötigen Status-Werten und ein paar Einträgen rund um den Stichtag.</summary>
    private static (List<int?> Status, int Termin) Vorbereiten(Testdatenbank t, string? stichtag)
    {
        t.Db.EinstellungenSpeichern(new (string, string?)[] { (Rueckmeldung.StichtagSchluessel, stichtag) });
        t.Sql("INSERT INTO erledigt_status (symbol, beschreibung, farbe_hintergrund, farbe_schrift, fett, ist_neu_planen, sortierung, aktiv) " +
              "SELECT @t, 'Termin vereinbart', '#FFFFFF', '#000000', 0, 0, 50, 1 " +
              "WHERE NOT EXISTS (SELECT 1 FROM erledigt_status WHERE symbol = @t)", ("@t", "Termin✓"));   // als Parameter: SQL Server macht aus '✓' im Text sonst „?“
        t.Sql("UPDATE erledigt_status SET aktiv = 1 WHERE symbol = @t", ("@t", "Termin✓"));
        var status = new List<int?> { null };
        status.AddRange(t.Zeilen("SELECT id FROM erledigt_status ORDER BY id").Select(z => (int?)int.Parse(z.Trim('|', ' '))));
        return (status, Convert.ToInt32(t.Wert("SELECT MIN(id) FROM erledigt_status WHERE symbol = @t", ("@t", "Termin✓"))));
    }

    private static Dictionary<int, Eintrag> Lesen(Testdatenbank t)
    {
        var d = new Dictionary<int, Eintrag>();
        foreach (var z in t.Zeilen("SELECT id, datum, COALESCE(auftrag_nr, '-'), COALESCE(status_id, 0) FROM einsatz WHERE datum >= '2031-01-01'"))
        {
            var s = z.Split('|');
            int id = int.Parse(s[0]);
            d[id] = new Eintrag(id, Datumshilfe.AusDatenbank(s[1]), s[2] == "-" ? null : s[2], s[3] == "0" ? null : int.Parse(s[3]));
        }
        return d;
    }

    /// <summary>
    /// Die Regel: Der Eintrag neu hat eine Nummer. Alle anderen Einträge mit dieser Nummer, die früher liegen,
    /// aber nicht vor dem Stichtag, und „neu planen“ oder ✕ sind, bekommen Termin✓.
    /// </summary>
    private static int Soll(Dictionary<int, Eintrag> alle, int neu, DateOnly? ab, HashSet<int> umstellbar, int termin)
    {
        var n = alle[neu];
        string? nr = n.Nr?.Trim();
        if (ab == null || string.IsNullOrEmpty(nr)) return 0;
        var alte = alle.Values.Where(a => a.Id != neu && a.Nr == nr && a.Datum < n.Datum && a.Datum >= ab
                                          && a.Status is int s && umstellbar.Contains(s)).ToList();
        foreach (var a in alte) alle[a.Id] = a with { Status = termin };
        return alte.Count;
    }

    [TestMethod]
    [DataRow("03.03.2031")]
    [DataRow("2031-03-03")]
    [DataRow(null)]
    [DataRow("irgendwann")]
    public void Regel_bleibt_dieselbe(string? stichtag)
    {
        using var t = new Testdatenbank();
        var (status, termin) = Vorbereiten(t, stichtag);
        var umstellbar = t.Zeilen("SELECT id FROM erledigt_status WHERE ist_neu_planen = 1").Select(z => int.Parse(z.Trim('|', ' '))).ToHashSet();
        if (t.Wert("SELECT id FROM erledigt_status WHERE symbol = @x", ("@x", "✕")) is { } kreuz) umstellbar.Add(Convert.ToInt32(kreuz));
        Assert.IsTrue(umstellbar.Count > 0);
        DateOnly? ab = stichtag is "03.03.2031" or "2031-03-03" ? Stichtag : null;
        var zufall = new Random(1758);
        string?[] nummern = { "900000000001", "900000000002", "900000000003", " 900000000001 ", "90000000000", null };
        DateOnly Tag() => Stichtag.AddDays(zufall.Next(-4, 12));
        T Aus<T>(IReadOnlyList<T> liste) => liste[zufall.Next(liste.Count)];
        // Status meist „neu planen“, damit auch oft etwas umzustellen ist
        int? St() => zufall.Next(3) > 0 ? Aus(umstellbar.ToList()) : Aus(status);

        int umgestellt = 0;
        for (int i = 0; i < 250; i++)
        {
            var vorher = Lesen(t);
            var soll = new Dictionary<int, Eintrag>(vorher);
            int art = i < 30 ? 0 : zufall.Next(4);
            int? id = vorher.Count > 0 ? Aus(vorher.Keys.OrderBy(k => k).ToList()) : null;
            string? nr = Aus(nummern);
            int? st = St();
            var tag = Tag();
            int gemeldet = 0;
            var e = t.Db.Handeln(Testdatenbank.Steuerer, h =>
            {
                if (art == 0) h.Neu(tag, Testdatenbank.Monteur, null, ("taetigkeit", "Test"), ("auftrag_nr", nr), ("status_id", st));
                else if (art == 1) { h.Aendern(id!.Value, null, ("auftrag_nr", nr)); h.LeerEntfernen(id.Value); }
                else if (art == 2) h.Verschieben(id!.Value, null, tag, Testdatenbank.Monteur, null);
                else h.Aendern(id!.Value, null, ("status_id", st));   // nur der Status: stellt nie etwas um
                gemeldet = h.UmgestellteTermine;
            });
            Assert.IsTrue(e.Gespeichert, $"Schritt {i}");
            int neu = e.NeueId ?? id!.Value;
            soll[neu] = art switch
            {
                0 => new Eintrag(neu, tag, nr?.Trim(), st),   // gespeichert wird die Nummer ohne Leerzeichen am Rand
                1 => soll[neu] with { Nr = nr?.Trim() },
                2 => soll[neu] with { Datum = tag },
                _ => soll[neu] with { Status = st },
            };
            int erwartet = art == 3 ? 0 : Soll(soll, neu, ab, umstellbar, termin);
            var ist = Lesen(t);
            CollectionAssert.AreEquivalent(soll.Values.ToList(), ist.Values.ToList(), $"Schritt {i}, Art {art}, Nummer {nr}, Tag {tag}");
            Assert.AreEqual(erwartet, gemeldet, $"Schritt {i}: Anzahl für die Statuszeile");
            umgestellt += erwartet;

            // Strg + Z holt alles zurück, auch die alten Status. Jeden dritten Schritt prüfen und stehen lassen.
            if (i % 3 != 0) continue;
            var z = t.Db.ZustaendeSetzen(e.Rueckgaengig, Testdatenbank.Steuerer);
            Assert.IsTrue(z.Gespeichert, $"Schritt {i}: Rückgängig");
            CollectionAssert.AreEquivalent(vorher.Values.ToList(), Lesen(t).Values.ToList(), $"Schritt {i}: nach Rückgängig");
        }
        if (ab == null) Assert.AreEqual(0, umgestellt);
        else Assert.IsTrue(umgestellt > 25, $"nur {umgestellt} umgestellt, der Test prüft zu wenig");
    }

    [TestMethod]
    public void Ohne_Termin_Status_passiert_nichts()
    {
        using var t = new Testdatenbank();
        Vorbereiten(t, "03.03.2031");
        t.Sql("UPDATE erledigt_status SET aktiv = 0 WHERE symbol = @t", ("@t", "Termin✓"));
        int x = Convert.ToInt32(t.Wert("SELECT MIN(id) FROM erledigt_status WHERE ist_neu_planen = 1"));
        t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(Stichtag, Testdatenbank.Monteur, null, ("auftrag_nr", "900000000001"), ("status_id", x)));
        int gemeldet = -1;
        t.Db.Handeln(Testdatenbank.Steuerer, h =>
        {
            h.Neu(Stichtag.AddDays(3), Testdatenbank.Monteur, null, ("auftrag_nr", "900000000001"));
            gemeldet = h.UmgestellteTermine;
        });
        Assert.AreEqual(0, gemeldet);
    }

    [TestMethod]
    public void Auftragsnummer_kostet_keinen_eigenen_Weg_zum_Server()
    {
        using var t = new Testdatenbank();
        Vorbereiten(t, "03.03.2031");
        int neu = t.Db.Handeln(Testdatenbank.Steuerer, h => h.Neu(Stichtag.AddDays(5), Testdatenbank.Monteur, null, ("taetigkeit", "Test"))).NeueId!.Value;
        long Befehle(Action<PlanerDatenbank.Handlung> was)
        {
            long b = PlanerDatenbank.SchreibBefehle;
            Assert.IsTrue(t.Db.Handeln(Testdatenbank.Steuerer, was).Gespeichert);
            return PlanerDatenbank.SchreibBefehle - b;
        }
        long text = Befehle(h => { h.Aendern(neu, null, ("ort", "Halle")); h.LeerEntfernen(neu); });
        long nummer = Befehle(h => { h.Aendern(neu, null, ("auftrag_nr", "900000000009")); h.LeerEntfernen(neu); });
        Assert.AreEqual(text, nummer, "Nummer speichern soll so viele Befehle brauchen wie Text speichern");
    }
}
