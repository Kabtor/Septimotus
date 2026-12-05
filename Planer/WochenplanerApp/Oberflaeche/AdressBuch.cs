// =====================================================================
//  AdressBuch.cs – E-Mail-Adresse zur Windows-Kennung (KID) suchen
// =====================================================================
//  Wunsch (28.11.2026): die echten Adressen nicht von Hand
//  eintragen, sondern über die KID holen. Zwei Wege, beide ohne Paket,
//  nur mit dem, was auf jedem Firmenrechner schon da ist:
//
//   1. Outlook-Adressbuch (wie in VBA):
//        Set r = Outlook.Session.CreateRecipient("MUSTERE")
//        If r.Resolve Then adr = r.AddressEntry.GetExchangeUser.PrimarySmtpAddress
//   2. Active Directory (falls Outlook nichts findet):
//        NameTranslate macht aus "DOMÄNE\MUSTERE" den vollen AD-Namen,
//        dann liest eine kleine Abfrage das Feld "mail".
//        (VBA: CreateObject("NameTranslate") und ADODB mit "ADsDSOObject")
//
//  1.324 (Wunsch 04.12.2026): beim Anlegen auch Vor- und Nachname holen.
//  Outlook: ExchangeUser.FirstName/LastName, AD: Felder givenName und sn.
//
//  Findet keiner der beiden etwas, kommt null zurück; dann bleibt das Feld
//  leer und die Mail wird wie bisher nur angezeigt.
// =====================================================================

namespace Wochenplaner.Oberflaeche;

public static class AdressBuch
{
    // Outlook nur einmal starten bzw. holen, nicht für jede Person neu
    private static dynamic? _outlook;

    /// <summary>Was über eine Person gefunden wurde (einzelne Teile können fehlen).</summary>
    public sealed record Person(string? Vorname, string? Nachname, string? Mail, string Quelle);

    /// <summary>
    /// Vorname, Nachname und Adresse zur KID suchen: erst Outlook, sonst AD.
    /// Liefert Outlook keinen Namen, wird zusätzlich im AD nachgesehen. null = nichts gefunden.
    /// </summary>
    public static Person? PersonSuchen(string kid)
    {
        if (string.IsNullOrWhiteSpace(kid)) return null;
        kid = kid.Trim();
        var o = PersonAusOutlook(kid);
        if (o != null && o.Vorname != null && o.Nachname != null && o.Mail != null) return o;
        var a = PersonAusAd(kid);
        if (o == null) return a;
        if (a == null) return o;
        // Teile zusammenführen: was Outlook hat, gilt; Lücken aus dem AD
        return new Person(o.Vorname ?? a.Vorname, o.Nachname ?? a.Nachname, o.Mail ?? a.Mail, o.Quelle + "/" + a.Quelle);
    }

    private static Person? PersonAusOutlook(string kid)
    {
        try
        {
            if (_outlook == null)
            {
                var typ = Type.GetTypeFromProgID("Outlook.Application");
                if (typ == null) return null;
                _outlook = Activator.CreateInstance(typ);
            }
            dynamic empfaenger = _outlook!.Session.CreateRecipient(kid);
            if (!(bool)empfaenger.Resolve()) return null;
            dynamic eintrag = empfaenger.AddressEntry;
            dynamic? exchange = null;
            try { exchange = eintrag.GetExchangeUser(); } catch { /* kein Exchange-Eintrag */ }
            if (exchange == null) return new Person(null, null, Gueltig((string?)eintrag.Address), "Outlook");
            return new Person(Leer((string?)exchange.FirstName), Leer((string?)exchange.LastName),
                              Gueltig((string?)exchange.PrimarySmtpAddress), "Outlook");
        }
        catch { _outlook = null; return null; }
    }

    private static Person? PersonAusAd(string kid)
    {
        try
        {
            var ntTyp = Type.GetTypeFromProgID("NameTranslate");
            if (ntTyp == null) return null;
            dynamic nt = Activator.CreateInstance(ntTyp)!;
            nt.Init(3, "");
            nt.Set(3, Environment.UserDomainName + "\\" + kid);
            string dn = (string)nt.Get(1);
            var conTyp = Type.GetTypeFromProgID("ADODB.Connection");
            if (conTyp == null) return null;
            dynamic con = Activator.CreateInstance(conTyp)!;
            con.Provider = "ADsDSOObject";
            con.Open("Active Directory Provider");
            try
            {
                // givenName = Vorname, sn = Nachname, mail = Adresse (wie im VBA-Beispiel oben)
                dynamic rs = con.Execute($"<LDAP://{dn.Replace("/", "\\/")}>;(objectClass=user);givenName,sn,mail;base");
                Person? p = null;
                if (!(bool)rs.EOF)
                    p = new Person(Leer(rs.Fields.Item("givenName").Value as string), Leer(rs.Fields.Item("sn").Value as string),
                                   Gueltig(rs.Fields.Item("mail").Value as string), "AD");
                rs.Close();
                return p;
            }
            finally { con.Close(); }
        }
        catch { return null; }
    }

    private static string? Leer(string? text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();

    /// <summary>Adresse zur KID suchen. quelle = "Outlook" oder "AD" (für die Ergebnisliste).</summary>
    public static string? Suchen(string kid, out string? quelle)
    {
        quelle = null;
        if (string.IsNullOrWhiteSpace(kid)) return null;
        kid = kid.Trim();
        if (AusOutlook(kid) is { } a) { quelle = "Outlook"; return a; }
        if (AusAd(kid) is { } b) { quelle = "AD"; return b; }
        return null;
    }

    private static string? AusOutlook(string kid)
    {
        try
        {
            if (_outlook == null)
            {
                var typ = Type.GetTypeFromProgID("Outlook.Application");
                if (typ == null) return null;          // kein Outlook auf dem Rechner
                _outlook = Activator.CreateInstance(typ);
            }
            dynamic empfaenger = _outlook!.Session.CreateRecipient(kid);
            if (!(bool)empfaenger.Resolve()) return null;   // nicht oder nicht eindeutig gefunden
            dynamic eintrag = empfaenger.AddressEntry;
            string? adresse = null;
            try
            {
                dynamic? exchange = eintrag.GetExchangeUser();   // Firmen-Adressbuch (Exchange)
                if (exchange != null) adresse = (string?)exchange.PrimarySmtpAddress;
            }
            catch { /* kein Exchange-Eintrag */ }
            if (string.IsNullOrWhiteSpace(adresse)) adresse = (string?)eintrag.Address;
            return Gueltig(adresse);
        }
        catch
        {
            _outlook = null;   // beim nächsten Mal neu versuchen
            return null;
        }
    }

    private static string? AusAd(string kid)
    {
        try
        {
            // 1. KID -> voller AD-Name ("CN=Muster Erika,OU=...,DC=...")
            var ntTyp = Type.GetTypeFromProgID("NameTranslate");
            if (ntTyp == null) return null;
            dynamic nt = Activator.CreateInstance(ntTyp)!;
            nt.Init(3, "");                                          // 3 = globaler Katalog der eigenen Firma
            nt.Set(3, Environment.UserDomainName + "\\" + kid);      // 3 = "DOMÄNE\Kennung"
            string dn = (string)nt.Get(1);                           // 1 = voller AD-Name

            // 2. Feld "mail" dieses Eintrags lesen (ADODB, wie in VBA)
            var conTyp = Type.GetTypeFromProgID("ADODB.Connection");
            if (conTyp == null) return null;
            dynamic con = Activator.CreateInstance(conTyp)!;
            con.Provider = "ADsDSOObject";
            con.Open("Active Directory Provider");
            try
            {
                dynamic rs = con.Execute($"<LDAP://{dn.Replace("/", "\\/")}>;(objectClass=user);mail;base");
                string? mail = null;
                if (!(bool)rs.EOF) mail = rs.Fields.Item("mail").Value as string;
                rs.Close();
                return Gueltig(mail);
            }
            finally { con.Close(); }
        }
        catch { return null; }   // nicht im AD, kein Netz zum Firmen-Server ...
    }

    private static string? Gueltig(string? adresse) =>
        !string.IsNullOrWhiteSpace(adresse) && adresse.Contains('@') ? adresse.Trim() : null;
}
