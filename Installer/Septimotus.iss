; Inno-Setup-Skript für Septimotus (wird vom Workflow "Release bauen" übersetzt).
; Installiert ohne Adminrechte in den eigenen Benutzerordner, wie Septimotus_installieren.bat.
; Aufruf: ISCC.exe /DVersion=1.274 /DQuelle=<Ordner mit Programm, Lizenzen, LICENSE> /DAusgabe=<Zielordner> Septimotus.iss

#ifndef Version
  #define Version "0.0"
#endif
#ifndef Quelle
  #define Quelle "..\ausgabe\gross\Septimotus"
#endif
#ifndef Ausgabe
  #define Ausgabe ".."
#endif

[Setup]
AppId={{047667E1-E39E-42ED-8BD4-C75903DEFA8B}
AppName=Septimotus
AppVersion={#Version}
AppVerName=Septimotus {#Version}
AppPublisher=Septimotus
AppPublisherURL=https://github.com/Kabtor/Septimotus
DefaultDirName={localappdata}\Programs\Septimotus
DisableDirPage=auto
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
LicenseFile={#Quelle}\LICENSE
InfoBeforeFile=DATENSCHUTZ.txt
SetupIconFile=..\Planer\WochenplanerApp\Bilder\wochenplaner.ico
UninstallDisplayIcon={app}\Programm\Wochenplaner.exe
UninstallDisplayName=Septimotus
OutputDir={#Ausgabe}
OutputBaseFilename=Septimotus-{#Version}-Setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "de"; MessagesFile: "compiler:Languages\German.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "{#Quelle}\Programm\*"; DestDir: "{app}\Programm"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#Quelle}\Lizenzen\*"; DestDir: "{app}\Lizenzen"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#Quelle}\LICENSE"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Septimotus"; Filename: "{app}\Programm\Wochenplaner.exe"; WorkingDir: "{app}\Programm"; IconFilename: "{app}\Programm\Wochenplaner.exe"; AppUserModelID: "Septimotus.Planer"
Name: "{autodesktop}\Septimotus"; Filename: "{app}\Programm\Wochenplaner.exe"; WorkingDir: "{app}\Programm"; IconFilename: "{app}\Programm\Wochenplaner.exe"; AppUserModelID: "Septimotus.Planer"; Tasks: desktopicon

[Run]
Filename: "{app}\Programm\Wochenplaner.exe"; Description: "{cm:LaunchProgram,Septimotus}"; Flags: nowait postinstall skipifsilent
