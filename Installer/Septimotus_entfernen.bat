@echo off
rem =====================================================================
rem  Septimotus_entfernen.bat - Septimotus fuer diesen Benutzer entfernen
rem =====================================================================
rem  Loescht den Programmordner %LOCALAPPDATA%\Programs\Septimotus und die
rem  Verknuepfungen. Datenbanken und Einstellungen bleiben erhalten
rem  (Einstellungen: %LOCALAPPDATA%\Wochenplaner).
rem =====================================================================
setlocal
set "ZIEL=%LOCALAPPDATA%\Programs\Septimotus"
echo Septimotus wird entfernt: %ZIEL%
echo Datenbanken und Einstellungen bleiben erhalten.
choice /c JN /n /m "Wirklich entfernen? (J/N) "
if errorlevel 2 exit /b 0

powershell -NoProfile -Command "foreach($o in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs'))){ Remove-Item (Join-Path $o 'Septimotus.lnk') -ErrorAction SilentlyContinue }"

rem  Diese Datei liegt selbst im Ordner, der geloescht wird. Darum loescht ein
rem  zweites Fenster den Ordner, nachdem diese Datei beendet ist.
cd /d "%TEMP%"
start "" /min cmd /c "timeout /t 2 /nobreak >nul & rmdir /s /q "%ZIEL%""
echo Fertig.
