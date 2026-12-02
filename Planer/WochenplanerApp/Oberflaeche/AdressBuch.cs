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
//  Findet keiner der beiden etwas, kommt null zurück; dann bleibt das Feld
//  leer und die Mail wird wie bisher nur angezeigt.
// =====================================================================

namespace Wochenplaner.Oberflaeche;

public static class AdressBuch
{
    // Outlook nur einmal starten bzw. holen, nicht für jede Person neu
    private static dynamic? _outlook;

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
