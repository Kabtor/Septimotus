// =====================================================================
//  PluginSchnittstelleTests.cs – Kern-Methoden, die fertig gebaute Plugins aufrufen
// =====================================================================
//  1.619: In 1.618 bekam Fehlerprotokoll.Schreiben(stelle, fehler) einen dritten
//  Wert "vonHand = false". Beim Übersetzen merkt man davon nichts, aber ein schon
//  gebautes Plugin (aus der Datenbank) sucht genau die Fassung mit zwei Werten
//  und bricht beim Start mit MissingMethodException ab.
//  Hier steht fest, welche Fassungen es geben MUSS.
//  VBA-Vergleich: prüfen, ob eine Sub im Add-In noch mit derselben Argumentliste da ist.
// =====================================================================

using System.Reflection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Wochenplaner.Daten;

namespace WochenplanerTests;

[TestClass]
public class PluginSchnittstelleTests
{
    private static bool Gibt(Type typ, string name, params Type[] werte) =>
        typ.GetMethod(name, BindingFlags.Public | BindingFlags.Static, null, werte, null) != null;

    [TestMethod]
    public void Fehlerprotokoll_Schreiben_mit_zwei_Werten_bleibt()
    {
        Assert.IsTrue(Gibt(typeof(Fehlerprotokoll), "Schreiben", typeof(string), typeof(Exception)),
            "Fehlerprotokoll.Schreiben(string, Exception) fehlt: gebaute Plugins starten dann nicht mehr.");
        Assert.IsTrue(Gibt(typeof(Fehlerprotokoll), "Schreiben", typeof(string), typeof(Exception), typeof(bool)));
    }

    /// <summary>
    /// Oberflächen-Klassen sind hier nicht dabei (dieses Testprojekt läuft ohne WPF), deshalb ein Blick in den Quelltext:
    /// Die in der Plugin-Anleitung beschriebenen Eigenschaften müssen bleiben, auch wenn sie nichts mehr bewirken.
    /// </summary>
    [TestMethod]
    public void Taskleiste_behaelt_die_oeffentlichen_Eigenschaften()
    {
        string quelle = System.IO.File.ReadAllText(System.IO.Path.Combine(Ordner(), "..", "WochenplanerApp", "Oberflaeche", "Taskleiste.cs"));
        StringAssert.Contains(quelle, "public static bool SymbolAusLogo { get; set; }");
        StringAssert.Contains(quelle, "public static ImageSource? MarkenSymbol");
    }

    private static string Ordner([System.Runtime.CompilerServices.CallerFilePath] string datei = "") =>
        System.IO.Path.GetDirectoryName(datei)!;
}
