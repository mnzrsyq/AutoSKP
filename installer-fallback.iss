#define MyAppName "SKP Otomatis"
#define MyAppVersion "3.0"
#define MyAppExe "SKP-Otomatis.exe"
#ifndef MyAppSource
#define MyAppSource "dist\SKP-Otomatis.exe"
#endif
#ifndef MyAppOutputDir
#define MyAppOutputDir "dist\installer"
#endif

[Setup]
AppId={{6F3B8E52-2A41-4C7D-9B1E-5D0C7A94E3F1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
DefaultDirName={autopf}\SKP-Otomatis
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=admin
PrivilegesRequiredOverridesAllowed=dialog
OutputDir="C:\DISNAKKAN\NIZAR\GPT AutoSKP\dist-fallback\installer"
OutputBaseFilename=SKP-Otomatis-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#MyAppExe}
UninstallDisplayName={#MyAppName}
CloseApplications=yes

[Tasks]
Name: "desktopicon"; Description: "Buat shortcut di Desktop"; GroupDescription: "Shortcut:"

[Files]
Source: "C:\DISNAKKAN\NIZAR\GPT AutoSKP\dist-fallback\SKP-Otomatis.exe"; DestDir: "{app}"; Flags: ignoreversion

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
