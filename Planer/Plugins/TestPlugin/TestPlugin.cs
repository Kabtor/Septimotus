// =====================================================================
//  TestPlugin.cs – das kleinste mögliche Plugin
// =====================================================================
//  Zeigt nur, dass der Planer ein Plugin laden kann:
//    * beim Start ein Hinweis unten in der Statusleiste
//    * im Zahnrad-Menü ein Punkt "Test-Plugin: Hallo"
//  VBA-Vergleich: ein Add-In mit Sub Auto_Open() und einem Makro.
// =====================================================================

using Wochenplaner.Erweiterungen;

namespace TestPlugin;

public class TestPlugin : IPlanerPlugin
{
    public string Name => "Test-Plugin";
    public string Version => "1.0";
    public string Herausgeber => "Beispiel";
    public string Beschreibung => "Prüft, ob der Planer Plugins laden kann. Macht sonst nichts.";

    public void Starten(IPlanerKontext kontext)
    {
        kontext.Hinweis($"Test-Plugin geladen (Planer {kontext.Programmversion}).");
        kontext.ZahnradPunkt("Test-Plugin: Hallo", () =>
            kontext.Meldung("Hallo aus dem Test-Plugin!\n\nDer Planer kann Plugins laden."));
    }
}
