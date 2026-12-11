#ifndef AppVersion
  #error AppVersion must be specified by build.ps1
#endif

[Setup]
AppId={{8131EAA9-5021-41EB-BF9A-64B9E6E61DE1}
AppName=Ajustador Excel
AppVersion={#AppVersion}
DefaultDirName={localappdata}\Programs\AjustadorExcel
DefaultGroupName=Ajustador Excel
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=output
OutputBaseFilename=AjustadorExcel-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes
CloseApplicationsFilter=AjustadorExcel.exe
RestartApplications=no
UninstallDisplayIcon={app}\AjustadorExcel.exe
AppUpdatesURL=https://github.com/JoseLuiz095/Converso-de-conciliacao-do-mercado-pago/releases/latest

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Files]
Source: "..\dist\AjustadorExcel.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\Ajustador Excel"; Filename: "{app}\AjustadorExcel.exe"

[Run]
Filename: "{app}\AjustadorExcel.exe"; Description: "Abrir Ajustador Excel"; Flags: nowait postinstall skipifsilent
