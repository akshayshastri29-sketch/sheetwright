; Per-user installer for Sheetwright. Built locally or in CI with Inno Setup 6.
#ifndef MyAppVersion
#define MyAppVersion "0.1.0"
#endif

[Setup]
AppId={{7C2B4E9A-5D3F-4A61-9B8E-2F6C1A7D4E30}
AppName=Sheetwright
AppVersion={#MyAppVersion}
AppVerName=Sheetwright {#MyAppVersion}
AppPublisher=Sheetwright
DefaultDirName={localappdata}\Programs\Sheetwright
DefaultGroupName=Sheetwright
DisableProgramGroupPage=yes
DisableWelcomePage=no
AllowNoIcons=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\..\dist
OutputBaseFilename=Sheetwright (Setup)
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName=Sheetwright
UninstallDisplayIcon={app}\Sheetwright.exe
SetupLogging=no
ChangesAssociations=no

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
Source: "..\..\dist\Sheetwright\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Sheetwright"; Filename: "{app}\Sheetwright.exe"; WorkingDir: "{app}"; Comment: "Sheetwright — anything written. One tidy sheet."
Name: "{group}\Uninstall Sheetwright"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Sheetwright"; Filename: "{app}\Sheetwright.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\Sheetwright.exe"; Description: "Launch Sheetwright"; Flags: nowait postinstall skipifsilent
