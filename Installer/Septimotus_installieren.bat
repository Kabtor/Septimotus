@echo off
rem =====================================================================
rem  Septimotus_installieren.bat - Septimotus fuer diesen Benutzer einrichten
rem =====================================================================
rem  Was passiert:
rem    1. Der Ordner "Programm" neben dieser Datei wird nach
rem       %LOCALAPPDATA%\Programs\Septimotus kopiert (nur fuer diesen
rem       Benutzer, keine Administratorrechte noetig).
rem    2. Verknuepfungen "Septimotus" auf dem Desktop und im Startmenue.
rem    3. Septimotus_entfernen.bat wird mitkopiert (zum Deinstallieren).
rem
rem  Nochmal ausfuehren = auf eine neue Version aktualisieren.
rem  Datenbank und Einstellungen liegen NICHT im Programmordner
rem  (Einstellungen: %LOCALAPPDATA%\Wochenplaner, Datenbank: dort, wo man
rem  sie beim ersten Start anlegt). Sie bleiben beim Aktualisieren erhalten.
rem =====================================================================
setlocal
set "QUELLE=%~dp0Programm"
set "ZIEL=%LOCALAPPDATA%\Programs\Septimotus"
set "EXE=%ZIEL%\Programm\Wochenplaner.exe"

if not exist "%QUELLE%\Wochenplaner.exe" (
  echo Neben dieser Datei fehlt der Ordner "Programm" mit Wochenplaner.exe.
  echo Bitte die Zip zuerst ganz entpacken und die Datei aus dem entpackten Ordner starten.
  pause
  exit /b 1
)

rem ---- Paket ohne eingebautes .NET? Dann muss die Desktop Runtime da sein ----
rem  coreclr.dll liegt nur im Paket MIT eingebautem .NET.
if exist "%QUELLE%\coreclr.dll" goto kopieren
set "RUNTIME="
dotnet --list-runtimes 2>nul | findstr /b /r /c:"Microsoft.WindowsDesktop.App [1-9][0-9]*\." >nul && set "RUNTIME=1"
if defined RUNTIME goto kopieren
echo.
echo Dieses Paket braucht die .NET Desktop Runtime 9 (oder neuer), sie fehlt hier.
echo Entweder die Runtime installieren:
echo   https://dotnet.microsoft.com/download/dotnet/9.0   (".NET Desktop Runtime", x64)
echo oder das groessere Paket Septimotus-...-win-x64.zip nehmen, dort ist .NET eingebaut.
echo.
choice /c JN /n /m "Download-Seite jetzt im Browser oeffnen? (J/N) "
if errorlevel 2 exit /b 1
start "" "https://dotnet.microsoft.com/download/dotnet/9.0"
exit /b 1

:kopieren
echo [1/2] Kopiere nach %ZIEL% ...
rem  robocopy /E = mit Unterordnern. /XF *.db: falls jemand eine Datenbank in den
rem  Programmordner gelegt hat, wird sie nie ueberschrieben.
robocopy "%QUELLE%" "%ZIEL%\Programm" /E /R:2 /W:2 /NFL /NDL /NJH /NJS /NP /XF *.db *.db-wal *.db-shm >nul
if errorlevel 8 (
  echo Kopieren hat nicht geklappt. Laeuft Septimotus noch? Bitte schliessen und nochmal.
  pause
  exit /b 1
)
copy /y "%~dp0Septimotus_entfernen.bat" "%ZIEL%\" >nul 2>nul
if exist "%~dp0LICENSE" copy /y "%~dp0LICENSE" "%ZIEL%\" >nul 2>nul
if exist "%~dp0Lizenzen" robocopy "%~dp0Lizenzen" "%ZIEL%\Lizenzen" /E /NFL /NDL /NJH /NJS /NP >nul
rem  Herkunftsmarke "aus dem Internet" (Zone.Identifier) entfernen: Wurde die Zip vor dem
rem  Entpacken nicht freigegeben, tragen alle Dateien die Marke, und SmartScreen haelt den
rem  Start ueber die Verknuepfung an. Nur fuer den eigenen Programmordner.
powershell -NoProfile -Command "Get-ChildItem -LiteralPath $env:ZIEL -Recurse -File | Unblock-File" >nul 2>nul

echo [2/2] Verknuepfungen auf dem Desktop und im Startmenue ...
rem  Eine .bat kann keine Verknuepfung (.lnk) anlegen, darum eine Zeile PowerShell.
powershell -NoProfile -Command "$sh=New-Object -ComObject WScript.Shell; foreach($o in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs'))){ $l=$sh.CreateShortcut((Join-Path $o 'Septimotus.lnk')); $l.TargetPath=$env:EXE; $l.WorkingDirectory=(Split-Path $env:EXE); $l.IconLocation=$env:EXE+',0'; $l.Description='Septimotus Wochenplaner'; $l.Save() }"
if errorlevel 1 (
  echo Die Verknuepfungen liessen sich nicht anlegen. Starten geht trotzdem:
  echo   "%EXE%"
  pause
  exit /b 1
)

echo.
echo Fertig. Septimotus liegt jetzt auf dem Desktop und im Startmenue.
echo Programmordner: %ZIEL%
echo.
choice /c JN /n /m "Septimotus jetzt starten? (J/N) "
if errorlevel 2 exit /b 0
start "" "%EXE%"
