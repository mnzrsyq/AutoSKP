#define MyAppName "Auto"
#define MyAppVersion "2.0.1"
#define MyAppExe "Auto.exe"
#ifndef MyAppSource
#define MyAppSource "dist\Auto.exe"
#endif
#ifndef MyAppOutputDir
#define MyAppOutputDir "dist\installer"
#endif

[Setup]
AppId={{6F3B8E52-2A41-4C7D-9B1E-5D0C7A94E3F1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
DefaultDirName={autopf}\Auto
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=admin
PrivilegesRequiredOverridesAllowed=dialog
OutputDir="dist-fallback\installer"
OutputBaseFilename=Auto-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
SetupIconFile=webui\assets\auto.ico
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#MyAppExe}
UninstallDisplayName={#MyAppName}
CloseApplications=yes

[Tasks]
Name: "desktopicon"; Description: "Buat shortcut di Desktop"; GroupDescription: "Shortcut:"

[Files]
Source: "dist-fallback\Auto.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExe}"; Description: "Jalankan {#MyAppName}"; Flags: nowait postinstall skipifsilent

[Code]
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  DataDir: String;
begin
  if CurUninstallStep = usPostUninstall then
  begin
    DataDir := ExpandConstant('{userappdata}\SKP Otomatis');
    if DirExists(DataDir) then
    begin
      if MsgBox('Hapus juga pengaturan, progres, dan profil browser?' + #13#10 + #13#10 + DataDir,
                mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDYES then
        DelTree(DataDir, True, True, True);
    end;
  end;
end;
