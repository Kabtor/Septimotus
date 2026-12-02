// =====================================================================
//  Beispieldatenbank.cs – eine Datenbank zum Ausprobieren (1.267)
// =====================================================================
//  Legt eine neue Datenbank an (wie "Neue Datenbank") und füllt sie mit
//  ERFUNDENEN Leuten, Standorten, Fahrzeugen und Einträgen für diese und
//  die nächsten zwei Wochen. Wer sie anlegt, ist Steuerer "Muster E."
//  (angemeldet über die eigene Windows-Kennung) und kann gleich planen.
//  Alle Namen sind ausgedacht; Ähnlichkeiten mit echten Personen wären
//  Zufall. Für GitHub und zum Zeigen, ohne echte Daten herauszugeben.
//
//  VBA-Vergleich: eine Beispielmappe, die ein Makro mit Testwerten füllt.
// =====================================================================

using System.IO;
using Microsoft.Data.Sqlite;

namespace Wochenplaner.Daten;

public static class Beispieldatenbank
{
    private static readonly string[] Standorte = { "Nordhafen", "Südtal", "Westbrück" };

    // (Vorname, Nachname, Standort-Nummer 0..2)
    private static readonly (string Vorname, string Nachname, int Standort)[] Leute =
    {
        ("Anna", "Berger", 0), ("Ben", "Fischer", 0), ("Clara", "Hofmann", 0), ("David", "Kranich", 0),
        ("Eva", "Lang", 1), ("Felix", "Meier", 1), ("Greta", "Neumann", 1), ("Hannes", "Otto", 1),
        ("Ida", "Peters", 2), ("Theo", "Richter", 2), ("Lea", "Schulz", 2), ("Max", "Vogel", 2),
    };

    private static readonly (string Bezeichnung, string Kennzeichen, int Standort)[] Fahrzeuge =
    {
        ("Kranwagen 1", "BSP-K 101", 0), ("Transporter 2", "BSP-T 202", 0),
        ("Kranwagen 3", "BSP-K 303", 1), ("Transporter 4", "BSP-T 404", 1),
        ("Transporter 5", "BSP-T 505", 2), ("Pritsche 6", "BSP-P 606", 2),
    };

    private static readonly string[] Taetigkeiten =
    {
        "Hausanschluss legen", "Leitung kontrollieren", "Station reinigen", "Zählerwechsel",
        "Kabelmuffe setzen", "Mast tauschen", "Störung beheben", "Material holen",
    };

    private static readonly string[] Orte = { "Lindenau", "Ahornfeld", "Erlenbach", "Kieselberg", "Moosdorf", "Tannheide" };

    /// <summary>Beispieldatenbank anlegen. Gibt es die Datei schon, kommt ein Fehler (nie überschreiben).</summary>
    public static void Anlegen(string datei, string windowsBenutzer, DateOnly? heute = null)
    {
        NeueDatenbank.Anlegen(datei, new NeueDatenbankAngaben("Beispielabteilung", Standorte[0], "Erika", "Muster", windowsBenutzer));

        using var v = new SqliteConnection(new SqliteConnectionStringBuilder
            { DataSource = datei, Mode = SqliteOpenMode.ReadWrite, Pooling = false }.ToString());
        v.Open();
        using var t = v.BeginTransaction();
        long Wert(string sql, params (string, object?)[] p)
        {
            using var b = v.CreateCommand();
            b.Transaction = t;
            b.CommandText = sql;
            foreach (var (n, w) in p) b.Parameters.AddWithValue(n, w ?? DBNull.Value);
            return Convert.ToInt64(b.ExecuteScalar() ?? 0L);
        }
        long Einfuegen(string sql, params (string, object?)[] p) => Wert(sql + "; SELECT last_insert_rowid()", p);

        long abteilung = Wert("SELECT MIN(id) FROM abteilung");
        long Org(string kuerzel) => Wert("SELECT id FROM org WHERE kuerzel = @k", ("@k", kuerzel));
        long monteur = Wert("SELECT id FROM rolle WHERE name = 'Monteur'");

        // Standorte (der erste kommt schon aus NeueDatenbank), je mit eigener Plangruppe
        var standortIds = new List<long> { Wert("SELECT MIN(id) FROM standort") };
        string[] farben = { "#DDEBF7", "#FCE4D6", "#E2EFDA" };
        for (int i = 1; i < Standorte.Length; i++)
        {
            long s = Einfuegen("INSERT INTO standort (abteilung_id, name, kurzname) VALUES (@a, @n, @k)",
                               ("@a", abteilung), ("@n", Standorte[i]), ("@k", Standorte[i][..3].ToUpperInvariant()));
            Einfuegen("""
                INSERT INTO plangruppe (abteilung_id, name, standort_id, farbe_hintergrund, nach_standort_unterteilen, sortierung)
                VALUES (@a, @n, @s, @f, 0, @o)
                """, ("@a", abteilung), ("@n", Standorte[i]), ("@s", s), ("@f", farben[i]), ("@o", 10 + i * 10));
            standortIds.Add(s);
        }

        // Qualifikationen
        long kran = Einfuegen("INSERT INTO qualifikation (name, sortierung) VALUES ('Kranschein', 10)");
        long saege = Einfuegen("INSERT INTO qualifikation (name, sortierung) VALUES ('Motorsäge', 20)");

        // Leute (alle Monteure), mit Führerschein und ein paar Qualifikationen
        var leute = new List<(long Id, int Standort)>();
        for (int i = 0; i < Leute.Length; i++)
        {
            var (vor, nach, ort) = Leute[i];
            long m = Einfuegen("""
                INSERT INTO mitarbeiter (anzeigename, vorname, nachname, sortierung)
                VALUES (@anz, @v, @n, @s)
                """, ("@anz", NeueDatenbank.Anzeigename(vor, nach)), ("@v", vor), ("@n", nach), ("@s", 20 + i));
            Wert("INSERT INTO mitarbeiter_standort (mitarbeiter_id, standort_id) VALUES (@m, @s)", ("@m", m), ("@s", standortIds[ort]));
            Wert("INSERT INTO mitarbeiter_rolle (mitarbeiter_id, rolle_id, abteilung_id) VALUES (@m, @r, @a)",
                 ("@m", m), ("@r", monteur), ("@a", abteilung));
            if (i % 2 == 0) Wert("INSERT INTO mitarbeiter_qualifikation (mitarbeiter_id, qualifikation_id) VALUES (@m, @q)", ("@m", m), ("@q", kran));
            if (i % 3 == 0) Wert("INSERT INTO mitarbeiter_qualifikation (mitarbeiter_id, qualifikation_id) VALUES (@m, @q)", ("@m", m), ("@q", saege));
            leute.Add((m, ort));
        }

        // Fahrzeuge
        var fahrzeuge = new List<(long Id, int Standort)>();
        for (int i = 0; i < Fahrzeuge.Length; i++)
        {
            var (bez, kz, ort) = Fahrzeuge[i];
            fahrzeuge.Add((Einfuegen("""
                INSERT INTO fahrzeug (bezeichnung, kennzeichen, standort_id, sortierung) VALUES (@b, @k, @s, @o)
                """, ("@b", bez), ("@k", kz), ("@s", standortIds[ort]), ("@o", 10 + i)), ort));
        }

        // Anhänger und Geräte (je Standort eins)
        Einfuegen("""
            INSERT INTO ausruestung (bezeichnung, art, kennzeichen, standort_id, klein_ohne_e) VALUES
            ('NOR | Anhänger Kabeltrommel', 'Anhänger', 'BSP-A 11', @s0, 1),
            ('SÜD | Stromaggregat', 'Gerät', NULL, @s1, 0),
            ('WES | Hebebühne', 'Gerät', NULL, @s2, 0)
            """, ("@s0", standortIds[0]), ("@s1", standortIds[1]), ("@s2", standortIds[2]));

        // Einträge: diese und die nächsten zwei Wochen, Montag bis Freitag.
        // Je Standort und Tag ein Trupp (AV + Mitarbeit mit Fahrzeug), ab und zu Schulung oder Abwesend.
        long av = Org("AV"), mit = Org("Mitarbeit"), weg = Org("Abwesend"), kurs = Org("Schulung");
        var tag0 = heute ?? DateOnly.FromDateTime(DateTime.Today);
        var montag = tag0.AddDays(-(((int)tag0.DayOfWeek + 6) % 7));
        int n = 0;
        void Eintrag(DateOnly d, long m, long org, long? fz, string? taetigkeit, string? ort, int reihe) =>
            Wert("""
                INSERT INTO einsatz (datum, abteilung_id, mitarbeiter_id, org_id, fahrzeug_id, taetigkeit, ort, reihenfolge)
                VALUES (@d, @a, @m, @o, @f, @t, @ort, @r)
                """, ("@d", d.ToString("yyyy-MM-dd")), ("@a", abteilung), ("@m", m), ("@o", org), ("@f", fz),
                     ("@t", taetigkeit), ("@ort", ort), ("@r", reihe));
        for (int woche = 0; woche < 3; woche++)
            for (int wt = 0; wt < 5; wt++)
            {
                var d = montag.AddDays(woche * 7 + wt);
                for (int s = 0; s < Standorte.Length; s++)
                {
                    var hier = leute.Where(l => l.Standort == s).Select(l => l.Id).ToList();
                    var fz = fahrzeuge.Where(f => f.Standort == s).Select(f => f.Id).ToList();
                    int k = woche * 5 + wt + s;
                    // Person 0 und 1: Trupp mit AV; Person 2: eigene Arbeit; Person 3: mal Schulung, mal abwesend, sonst Mitarbeit
                    string taet = Taetigkeiten[(k + n) % Taetigkeiten.Length], ort = Orte[(k * 3 + s) % Orte.Length];
                    Eintrag(d, hier[k % 2], av, fz[0], taet, ort, 0);
                    Eintrag(d, hier[(k + 1) % 2], mit, null, null, null, 0);
                    Eintrag(d, hier[2], av, fz[1], Taetigkeiten[(k + 3) % Taetigkeiten.Length], Orte[(k + 2) % Orte.Length], 0);
                    long org3 = (k % 7) switch { 2 => kurs, 5 => weg, _ => mit };
                    Eintrag(d, hier[3], org3, null, org3 == kurs ? "Erste-Hilfe-Kurs" : null, null, 0);
                    n++;
                }
            }

        // Zeigen, dass es eine Beispieldatenbank ist
        Wert("UPDATE einstellung SET wert = 'Beispiel' WHERE schluessel = 'abteilung_bezeichnung'");
        t.Commit();
    }
}
