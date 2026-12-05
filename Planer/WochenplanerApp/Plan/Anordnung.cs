// =====================================================================
//  Anordnung.cs – Reihenfolge und Auswahl der Zeilen (Knopf "Modus")
// =====================================================================
//  Wochenplan.cs baut die Zeilen immer in der festen Reihenfolge
//  (Plangruppen, darin die Personen). Hier wird daraus die Anzeige:
//
//    * Listenmodus   so wie gebaut (der normale Plan)
//    * Gruppenmodus  wer einem AV zugeteilt ist, steht direkt unter
//                    seinem AV, so sieht man die Gruppen zusammen
//    * ABC           alle Personen eines Tages nach Namen A–Z
//                    (noch einmal drücken: Z–A)
//    * Me-Modus      (zusätzlich) nur ich, mein AV und die anderen,
//                    die demselben AV zugeteilt sind
//
//  Außerdem bekommen die eigene Zeile und die des eigenen AV einen
//  roten Strich unten (RandIch / RandMeinAv), damit man sich findet.
//
//  Gerechnet wird Tag für Tag, denn die Gruppen ändern sich täglich.
//  Kein WPF, darum testbar (Pruefung "anordnung").
//  VBA-Vergleich: wie Range.Sort und AutoFilter auf das Wochenblatt,
//  nur dass die Daten in der Datenbank unverändert bleiben.
// =====================================================================

namespace Wochenplaner.Plan;

/// <summary>Wie die Personen eines Tages sortiert werden.</summary>
public enum Sortierung { Liste, Gruppen, Abc }

public static class Anordnung
{
    /// <summary>
    /// Ordnet die (schon gefilterten) Zeilen der Woche neu.
    /// ich = Mitarbeiter-ID des Benutzers (null = unbekannt: kein Me-Modus, kein roter Strich).
    /// </summary>
    public static List<PlanZeile> Anwenden(List<PlanZeile> zeilen, Sortierung sortierung, bool abwaerts,
                                           bool nurMeineGruppe, int? ich, bool markieren = true)
    {
        // 1.285: Leute anderer Abteilungen, die nur DORT Einträge haben (z. B. fremder AV eines unserer
        // Leute), gehören nur in den Gruppen- und den Me-Modus (Wunsch 04.12.2026)
        if (sortierung != Sortierung.Gruppen && !nurMeineGruppe && zeilen.Any(z => z.NurInGruppen))
            zeilen = zeilen.Where(z => !z.NurInGruppen).ToList();
        var ergebnis = new List<PlanZeile>(zeilen.Count);
        // Die Woche in Tage zerlegen (jeder Tag beginnt mit seiner Kopfzeile)
        foreach (var tag in zeilen.GroupBy(z => z.Datum))
            ergebnis.AddRange(Tag(tag.ToList(), sortierung, abwaerts, nurMeineGruppe, ich, markieren));
        return ergebnis;
    }

    /// <summary>Ein "Block" = alle Zeilen einer Person (oder eine einzelne Info-/Kopfzeile).</summary>
    private sealed record Block(PlanZeile Erste, List<PlanZeile> Zeilen)
    {
        public int? Person => Erste.Art is Zeilenart.Person or Zeilenart.NichtImPlan ? Erste.MitarbeiterId : null;
    }

    private static List<PlanZeile> Tag(List<PlanZeile> tag, Sortierung sortierung, bool abwaerts, bool nurMeineGruppe, int? ich, bool markieren)
    {
        // ---- Wer ist heute AV, und wer ist wem zugeteilt? -------------------
        var avs = tag.Where(z => z.IstAv && z.MitarbeiterId != null).Select(z => z.MitarbeiterId!.Value).ToHashSet();
        // Meine AVs heute (Wunsch 28.11.2026: alle, nicht nur der erste): bin ich selbst AV,
        // gehöre ich dazu; dazu jeder AV, dem einer meiner Einträge zugeteilt ist.
        var meineAvs = new HashSet<int>();
        if (ich is int i)
        {
            if (avs.Contains(i)) meineAvs.Add(i);
            foreach (var z in tag)
                if (z.MitarbeiterId == i && z.AvMitarbeiterId is int a && a != i && avs.Contains(a)) meineAvs.Add(a);
        }

        // ---- Me-Modus: nur meine Gruppen -----------------------------------
        // Ich, meine AVs und alle Einträge, die einem meiner AVs zugeteilt sind
        if (nurMeineGruppe && ich is int ichId)
            tag = tag.Where(z => z.Art == Zeilenart.Tageskopf
                                 || z.MitarbeiterId == ichId
                                 || (z.MitarbeiterId is int m && meineAvs.Contains(m))
                                 || (z.AvMitarbeiterId is int av && av != z.MitarbeiterId && meineAvs.Contains(av)))
                     .ToList();

        // ---- Blöcke bilden (Zeilen einer Person bleiben zusammen) ----------
        var bloecke = new List<Block>();
        foreach (var z in tag)
        {
            var letzter = bloecke.Count > 0 ? bloecke[^1] : null;
            bool gleichePerson = letzter?.Person != null && z.Art == letzter.Erste.Art && z.MitarbeiterId == letzter.Person;
            if (gleichePerson) letzter!.Zeilen.Add(z);
            else bloecke.Add(new Block(z, new List<PlanZeile> { z }));
        }

        // ---- Sortieren -----------------------------------------------------
        List<Block> geordnet = sortierung switch
        {
            Sortierung.Gruppen => NachGruppen(bloecke, avs),
            Sortierung.Abc => NachAbc(bloecke, abwaerts),
            _ => bloecke
        };

        // ---- Roter Strich für mich und meinen AV ---------------------------
        // (abschaltbar: Rechtsklick › "Me-Markierung", dann markieren = false)
        // Bin ich heute selbst AV, bekommen auch meine Mitarbeiter den Strich (Wunsch 28.11.2026):
        // jeder Eintrag, der mir zugeteilt ist (Spalte Gruppe = ich).
        bool binAv = ich is int ichSelbst && avs.Contains(ichSelbst);
        if (!markieren) { ich = null; meineAvs.Clear(); binAv = false; }
        var liste = new List<PlanZeile>(tag.Count);
        foreach (var z in geordnet.SelectMany(b => b.Zeilen))
        {
            bool istIch = ich != null && z.MitarbeiterId == ich && z.Art != Zeilenart.Tageskopf;
            bool istMeinAv = !istIch && z.Art != Zeilenart.Tageskopf
                             && ((z.MitarbeiterId is int mid && meineAvs.Contains(mid))
                                 || (binAv && z.AvMitarbeiterId == ich && z.MitarbeiterId != null));
            liste.Add(istIch || istMeinAv || z.RandIch || z.RandMeinAv
                          ? z with { RandIch = istIch, RandMeinAv = istMeinAv }
                          : z);
        }
        return liste;
    }

    /// <summary>
    /// Gruppenmodus: jeder EINTRAG steht unter dem AV, dem er zugeteilt ist (Wunsch 28.11.2026:
    /// hat Schulz vormittags bei Berger und nachmittags bei Vogel Arbeit, steht der eine Eintrag
    /// unter Berger, der andere unter Vogel). Einträge ohne gültigen AV bleiben an ihrem Platz.
    /// Ist ein Zugeteilter selbst AV (vormittags bei Fischer, nachmittags eigene Gruppe), kommen
    /// seine Leute unter seinen AV-Eintrag (Gruppe in der Gruppe).
    /// Leute mit derselben Team-Org (Haken "Team", z. B. "Team") stehen zusammen, Name mittig
    /// (dort, wo die erste Person dieses Teams stand).
    /// </summary>
    private static List<Block> NachGruppen(List<Block> bloecke, HashSet<int> avs)
    {
        var sichtbar = bloecke.Where(b => b.Person != null).Select(b => b.Person!.Value).ToHashSet();
        // Team-Org des Blocks (null = kein Team)
        string? TeamVon(Block b) => b.Person == null ? null
            : b.Zeilen.FirstOrDefault(z => z.IstTeamOrg && !string.IsNullOrWhiteSpace(z.Org))?.Org!.Trim().ToUpperInvariant();
        bool ImTeam(Block b) => TeamVon(b) != null;

        // AV, unter den eine Zeile gehört (null = bleibt beim Platz der Person)
        int? AvVon(PlanZeile z, Block b) =>
            !ImTeam(b) && z.MitarbeiterId is int m && z.AvMitarbeiterId is int a && a != m && avs.Contains(a) && sichtbar.Contains(a)
                ? a : null;

        // Jeden Personen-Block in "Stücke" teilen: Zeilen ohne AV (Heimat) und je AV die zugeteilten Zeilen
        var heimat = new Dictionary<Block, Block?>(ReferenceEqualityComparer.Instance);
        var zugeteilt = new List<(int Av, Block Stueck)>();        // in der Reihenfolge des Plans
        foreach (var b in bloecke)
        {
            if (b.Person == null) { heimat[b] = b; continue; }
            var ohne = b.Zeilen.Where(z => AvVon(z, b) == null).ToList();
            heimat[b] = ohne.Count > 0 ? b with { Zeilen = ohne } : null;
            foreach (var g in b.Zeilen.Where(z => AvVon(z, b) != null).GroupBy(z => AvVon(z, b)!.Value))
                zugeteilt.Add((g.Key, new Block(g.First(), g.Select(z => z with { NameRechts = true }).ToList())));
        }

        var ergebnis = new List<Block>(bloecke.Count);
        var drin = new HashSet<Block>(ReferenceEqualityComparer.Instance);
        var personMitGruppe = new HashSet<int>();   // unter wessen AV-Eintrag die Leute schon stehen

        // Stück hinschreiben; enthält es den AV-Eintrag einer Person, folgen deren Zugeteilte (rekursiv)
        void Schreiben(Block stueck)
        {
            if (!drin.Add(stueck)) return;
            ergebnis.Add(stueck);
            if (stueck.Person is int p && stueck.Zeilen.Any(z => z.IstAv) && personMitGruppe.Add(p))
                foreach (var (av, teil) in zugeteilt.Where(x => x.Av == p).ToList())
                    Schreiben(teil);
        }

        foreach (var b in bloecke)
        {
            if (TeamVon(b) is { } team)
            {
                var mitglieder = bloecke.Where(x => TeamVon(x) == team).ToList();
                if (b == mitglieder[0])
                    foreach (var m in mitglieder)
                        Schreiben(m with { Zeilen = m.Zeilen.Select(z => z with { NameMitte = true }).ToList() });
                continue;
            }
            if (heimat[b] is { } h) Schreiben(h);
        }

        // Sicherheitsnetz: niemand darf verloren gehen (z. B. A ist AV von B und B von A,
        // oder der AV-Eintrag steht nur in einer Zeile, die selbst zugeteilt ist)
        foreach (var (av, teil) in zugeteilt)
            if (!drin.Contains(teil))
            {
                // möglichst direkt hinter den AV
                int nach = ergebnis.FindLastIndex(x => x.Person == av);
                if (nach >= 0) { ergebnis.Insert(nach + 1, teil); drin.Add(teil); }
                else Schreiben(teil);
            }
        return ergebnis;
    }

    /// <summary>ABC: Kopf und Infozeilen bleiben oben, dann alle Personen nach Namen, "nicht im Plan" am Ende.</summary>
    private static List<Block> NachAbc(List<Block> bloecke, bool abwaerts)
    {
        var vergleich = StringComparer.Create(new System.Globalization.CultureInfo("de-DE"), ignoreCase: true);
        var oben = bloecke.Where(b => b.Erste.Art is Zeilenart.Tageskopf or Zeilenart.Info);
        var personen = bloecke.Where(b => b.Erste.Art == Zeilenart.Person);
        personen = abwaerts ? personen.OrderByDescending(b => b.Erste.Name, vergleich)
                            : personen.OrderBy(b => b.Erste.Name, vergleich);
        var unten = bloecke.Where(b => b.Erste.Art == Zeilenart.NichtImPlan);
        return oben.Concat(personen).Concat(unten).ToList();
    }
}
