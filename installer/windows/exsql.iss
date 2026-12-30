; Gerado por scripts\package.ps1, que informa Arch (x64 ou x86) e SourceExe.

#ifndef Arch
  #define Arch "x64"
#endif
#ifndef SourceExe
  #error Use scripts\package.ps1
#endif

#define Root "..\.."
#define FullVersion GetVersionNumbersString(SourceExe)
; Sem o número de build.
#define Version RemoveFileExt(FullVersion)

#if Arch == "x64"
  #define Title "ExSQL"
#else
  #define Title "ExSQL (32 bits)"
#endif

[Setup]
; As duas arquiteturas podem ser instaladas juntas: cada cliente de banco exige a sua.
#if Arch == "x64"
AppId={{6E5B0C0B-1B5E-4C43-9C0E-6B7F5A0D9E64}
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
#else
AppId={{6E5B0C0B-1B5E-4C43-9C0E-6B7F5A0D9E32}
#endif
AppName={#Title}
AppVersion={#Version}
AppVerName={#Title} {#Version}
AppPublisher=Assis Dantas
AppPublisherURL=https://github.com/assisdantas/ExSQL
AppCopyright=Copyright (C) 2025-2026 Assis Dantas
VersionInfoVersion={#FullVersion}
DefaultDirName={autopf}\{#Title}
DefaultGroupName={#Title}
DisableProgramGroupPage=yes
; Sem administrador instala só para o usuário; a tela inicial oferece as duas formas.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog commandline
MinVersion=10.0
WizardStyle=modern dynamic
SetupIconFile={#Root}\exsql.ico
UninstallDisplayIcon={app}\ExSQL.exe
UninstallDisplayName={#Title}
OutputDir={#Root}\dist
OutputBaseFilename=ExSQL-{#Version}-{#Arch}-setup
Compression=lzma2/max
SolidCompression=yes
; Fecha o ExSQL aberto pelo aviso dele, sem descartar documentos.
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "ptbr"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; Flags: unchecked

[Files]
Source: "{#SourceExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#Root}\sqlite\{#Arch}\sqlite3.dll"; DestDir: "{app}\sqlite\{#Arch}"; Flags: ignoreversion
Source: "{#Root}\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "{#Root}\THIRD_PARTY.md"; DestDir: "{app}"; DestName: "THIRD_PARTY.txt"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#Title}"; Filename: "{app}\ExSQL.exe"
Name: "{autodesktop}\{#Title}"; Filename: "{app}\ExSQL.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ExSQL.exe"; Description: "{cm:LaunchProgram,{#Title}}"; Flags: nowait postinstall skipifsilent
