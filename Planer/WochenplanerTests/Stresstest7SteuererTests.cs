// 1.464 (Wunsch 06.12.2026): Was der Stresstest "7 Steuerer, Woche in einem Jahr" macht, hier ohne Fenster:
// 7 Verbindungen schreiben gleichzeitig in dieselbe leere Woche (neu, ändern, verschieben, löschen,
// Serie anlegen/verschieben/entfernen). Danach muss jeder Eintrag genau den zuletzt gespeicherten
// Stand haben, Gelöschtes bleibt weg, und am Ende ist die Woche samt Serien-Vorlagen wieder leer.
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace Wochenplaner.Tests;

[TestClass]
public class Stresstest7SteuererTests
{
    private static readonly string[] Felder = { "datum", "mitarbeiter_id", "taetigkeit", "ort", "hinweis", "zeit" };

    [TestMethod]
    public void SiebenSteuererInEinerLeerenWoche()
    {
        using var t = new Testdatenbank();
        var von = new DateOnly(2032, 3, 1);   // Montag, weit weg von allen Testdaten
        var bis = von.AddDays(6);
        Assert.AreEqual(0, t.Db.StresstestEintraege(von, bis).Count, "Woche muss leer sein");
        var leute = t.Db.LadeAktiveMitarbeiterWahl().Select(m => m.Id).Take(12).ToList();

        var sperre = new object();
        var erwartet = new Dictionary<int, (long V, Dictionary<string, object?> S)>();
        var geloescht = new HashSet<int>();
        var serien = new List<int>();
        var fehler = new List<string>();
        int konflikte = 0;

        void Merken(Handlungsergebnis e, bool neu)
        {
            lock (sperre)
                foreach (var s in e.Rueckgaengig)
                {
                    if (s.Erwartet == null) { geloescht.Add(s.Id); erwartet.Remove(s.Id); continue; }
                    if (neu) geloescht.Remove(s.Id); else if (geloescht.Contains(s.Id)) continue;
                    long v = PlanerDatenbank.VersionVon(s.Erwartet) ?? 0;
                    if (!erwartet.TryGetValue(s.Id, out var alt) || alt.V < v) erwartet[s.Id] = (v, s.Erwartet.Einsatz);
                }
        }
        void Nachlesen(PlanerDatenbank db, IEnumerable<int> ids)
        {
            foreach (int id in ids)
            {
                var s = db.Sichern(id);
                lock (sperre)
                {
                    geloescht.Remove(id);
                    if (s == null) continue;
                    long v = PlanerDatenbank.VersionVon(s) ?? 0;
                    if (!erwartet.TryGetValue(id, out var alt) || alt.V < v) erwartet[id] = (v, s.Einsatz);
                }
            }
        }
        void Weg(IEnumerable<EinsatzSicherung> liste)
        {
            lock (sperre) foreach (var s in liste) { int id = Convert.ToInt32(s.Einsatz["id"]); geloescht.Add(id); erwartet.Remove(id); }
        }
        bool Handeln(PlanerDatenbank db, int id, Action<PlanerDatenbank.Handlung, long?> arbeit)
        {
            for (int versuch = 0; versuch < 3; versuch++)
            {
                var vorher = db.Sichern(id);
                if (vorher == null) return false;
                var e = db.Handeln(Testdatenbank.Steuerer, h => arbeit(h, PlanerDatenbank.VersionVon(vorher)));
                if (e.Gespeichert) { Merken(e, false); return true; }
                if (e.Ergebnis == Speicherergebnis.Veraltet) { Interlocked.Increment(ref konflikte); continue; }
                return false;
            }
            return false;
        }

        void Steuerer(int n)
        {
            var db = t.Oeffnen();
            var zufall = new Random(n * 7919);
            for (int schritt = 0; schritt < 40; schritt++)
            {
                try
                {
                    double wurf = zufall.NextDouble();
                    var tag = von.AddDays(zufall.Next(7));
                    int person = leute[zufall.Next(leute.Count)];
                    var ids = db.StresstestEintraege(von, bis).Where(e => e.MitarbeiterId != null).Select(e => e.Id).ToList();
                    int? id = ids.Count == 0 ? null : ids[zufall.Next(ids.Count)];
                    if (wurf < 0.30 || id == null)
                    {
                        var e = db.Handeln(Testdatenbank.Steuerer, h => h.Neu(tag, person, null, ("taetigkeit", $"Stresstest S{n} #{schritt}")));
                        Assert.IsTrue(e.Gespeichert);
                        Merken(e, true);
                    }
                    else if (wurf < 0.55) Handeln(db, id.Value, (h, v) => h.Aendern(id.Value, v, ("hinweis", $"S{n} {schritt}")));
                    else if (wurf < 0.70) Handeln(db, id.Value, (h, v) => h.Verschieben(id.Value, v, tag, person, null));
                    else if (wurf < 0.78) Handeln(db, id.Value, (h, v) => h.Loeschen(id.Value, v));
                    else if (wurf < 0.88)
                    {
                        var regel = new SerienRegel("woechentlich", von, bis, 1, new[] { true, false, true, false, true, false, false });
                        var r = db.SerieAnlegen(regel, Serienmuster.Tage(regel, null, out _), person, null, Testdatenbank.Steuerer,
                                                ("taetigkeit", $"Stresstest S{n} Serie"));
                        lock (sperre) serien.Add(r.SerienId);
                        Nachlesen(db, r.EinsatzIds);
                    }
                    else if (wurf < 0.95)
                    {
                        int serie;
                        lock (sperre) { if (serien.Count == 0) continue; serie = serien[zufall.Next(serien.Count)]; }
                        var vorlage = db.LadeSerienVorlage(serie)!;
                        var regel = vorlage.Regel with { Von = von, Bis = bis, Wochentage = new[] { false, true, false, true, false, false, false } };
                        try
                        {
                            var a = db.SerieAendern(serie, von, regel, Serienmuster.Tage(regel, null, out _), person, null, Testdatenbank.Steuerer,
                                                    vorlage.Inhalt.Where(w => w.Value != null).Select(w => (w.Key, w.Value)).ToArray());
                            lock (sperre) serien.Add(a.NeuId);
                            Weg(a.Entfernt);
                            Nachlesen(db, a.Neu.Select(s => Convert.ToInt32(s.Einsatz["id"])));
                        }
                        catch (ArgumentException) { /* alle Tage schon von Hand geändert */ }
                    }
                    else
                    {
                        int serie;
                        lock (sperre) { if (serien.Count == 0) continue; serie = serien[zufall.Next(serien.Count)]; }
                        Weg(db.SerieEntfernen(serie, null, zufall.Next(2) == 0));
                    }
                }
                catch (Exception f) { lock (sperre) fehler.Add($"S{n}: {f.GetType().Name}: {f.Message}"); }
            }
        }

        Parallel.For(1, 8, new ParallelOptions { MaxDegreeOfParallelism = 7 }, Steuerer);
        Assert.AreEqual(0, fehler.Count, string.Join("\n", fehler));
        Assert.IsTrue(erwartet.Count > 0, "es wurde etwas gespeichert");

        // Jeder Eintrag hat den zuletzt gespeicherten Stand
        string Text(string f, object? w) => w is null or DBNull ? "" :
            f == "datum" ? Datumshilfe.FuerDatenbank(Datumshilfe.AusDatenbank(w)) : f.EndsWith("_id") ? Convert.ToInt64(w).ToString() : w.ToString()!;
        foreach (var (id, (_, stand)) in erwartet)
        {
            var jetzt = t.Db.Sichern(id);
            Assert.IsNotNull(jetzt, $"#{id} verschwunden");
            foreach (var f in Felder)
                Assert.AreEqual(Text(f, stand.GetValueOrDefault(f)), Text(f, jetzt!.Einsatz.GetValueOrDefault(f)), $"#{id} {f}");
        }
        foreach (int id in geloescht.Where(i => !erwartet.ContainsKey(i)))
            Assert.IsNull(t.Db.Sichern(id), $"#{id} war gelöscht");

        // 1.474: gebündelt lesen liefert dasselbe wie einzeln (und lässt Gelöschtes weg)
        var alleIds = erwartet.Keys.Concat(geloescht).Distinct().ToList();
        var viele = t.Db.StresstestSichernViele(alleIds).ToDictionary(x => Convert.ToInt32(x.Einsatz["id"]));
        Assert.AreEqual(erwartet.Count, viele.Count, "gebündelt gelesen");
        foreach (var (id, (_, stand)) in erwartet)
            foreach (var f in Felder)
                Assert.AreEqual(Text(f, stand.GetValueOrDefault(f)), Text(f, viele[id].Einsatz.GetValueOrDefault(f)), $"#{id} {f} gebündelt");

        // Woche leeren wie der Stresstest (1.474: alle auf einmal)
        t.Db.StresstestLoeschenViele(t.Db.StresstestEintraege(von, bis).Select(e => e.Id).ToList());
        Assert.AreEqual(serien.Distinct().Count(), t.Db.StresstestSerienLoeschen(serien.Distinct().ToList()), "Serien-Vorlagen gelöscht");
        Assert.AreEqual(0, t.Db.StresstestEintraege(von, bis).Count, "Woche wieder leer");
        foreach (int s in serien) Assert.IsNull(t.Db.LadeSerienVorlage(s), $"Serien-Vorlage {s} gelöscht");
        Console.WriteLine($"{erwartet.Count} Einträge geprüft, {geloescht.Count} gelöscht, {serien.Count} Serien, {konflikte} Konflikte");
    }
}
