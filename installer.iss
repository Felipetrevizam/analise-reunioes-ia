[Setup]
AppName=Board Meeting App
AppVersion=1.0
DefaultDirName={autopf}\Board Meeting App
DefaultGroupName=Board Meeting App
OutputDir=.\installer_output
OutputBaseFilename=Instalar_Board_Meeting_App
Compression=lzma2/ultra64
SolidCompression=yes
SetupIconFile=compiler:SetupClassicIcon.ico
UninstallDisplayIcon={app}\Board Meeting App.exe
PrivilegesRequired=lowest
ExtraDiskSpaceRequired=2684354560
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "dist2\Board Meeting App\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Board Meeting App"; Filename: "{app}\Board Meeting App.exe"
Name: "{autodesktop}\Board Meeting App"; Filename: "{app}\Board Meeting App.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Board Meeting App.exe"; Description: "Iniciar Board Meeting App"; Flags: nowait postinstall skipifsilent
