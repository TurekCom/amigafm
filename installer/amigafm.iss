#define MyAppName "Amiga FM"
#ifndef MyAppDisplayName
#define MyAppDisplayName MyAppName
#endif
#ifndef MyAppVersion
#define MyAppVersion "0.2.0"
#endif
#define MyAppPublisher "TurekCom"
#define MyAppExeName "amiga_fm.exe"

[Setup]
AppId={{2B841B92-8F79-4D12-93FA-9D08F334D4D6}
AppName={#MyAppName}
AppVerName={#MyAppDisplayName}
AppVersion={#MyAppVersion}
VersionInfoVersion={#MyAppVersion}.0
VersionInfoDescription={#MyAppDisplayName}
AppPublisher={#MyAppPublisher}
DefaultDirName={commonpf64}\Amiga FM
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=output
OutputBaseFilename=AmigaFM-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
PrivilegesRequired=admin
SetupLogging=yes

[Languages]
Name: "polish"; MessagesFile: "compiler:Languages\Polish.isl"

[Files]
Source: "..\target\release\amiga_fm.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\target\release\nvdaControllerClient.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\target\release\bass*.dll"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "..\readme.md"; DestDir: "{app}"; DestName: "README.md"; Flags: ignoreversion
Source: "..\CHANGELOG.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\NOTICE.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\THIRD_PARTY_BASS.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\license.txt"; DestDir: "{app}"; DestName: "LICENSE-NVDA-CONTROLLER.txt"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Uruchom Amiga FM"; Flags: nowait postinstall skipifsilent
