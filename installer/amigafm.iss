#define MyAppName "Amiga FM"
#ifndef MyAppDisplayName
#define MyAppDisplayName MyAppName
#endif
#ifndef MyAppVersion
#define MyAppVersion "0.6.2"
#endif
#define MyAppPublisher "TurekCom"
#define MyAppExeName "amiga_fm.exe"
#ifdef TestExt4
#define ShortcutName MyAppDisplayName
#else
#define ShortcutName MyAppName
#endif
#ifndef MyBinaryDir
#define MyBinaryDir "..\target\release"
#endif
#define Ext4Installer "Ext4Windows-1.3.0-setup.exe"
#define Ext4Release "https://github.com/Mateuscruz19/Ext4Windows/releases/download/v1.3.0/"
#define Ext4Sha256 "05dccf4da49b8aef40f62f7d108ea9a04ed2077c17ef93c55b2ed853c27310ae"

[Setup]
#ifdef TestExt4
AppId={{39CBE10A-5355-41AB-AF3B-44E63A6EE7E6}
DefaultDirName={commonpf64}\Amiga FM - test ext4
#else
AppId={{2B841B92-8F79-4D12-93FA-9D08F334D4D6}
DefaultDirName={commonpf64}\Amiga FM
#endif
AppName={#MyAppName}
AppVerName={#MyAppDisplayName}
AppVersion={#MyAppVersion}
VersionInfoVersion={#MyAppVersion}.0
VersionInfoDescription={#MyAppDisplayName}
AppPublisher={#MyAppPublisher}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=output
OutputBaseFilename=AmigaFM-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#ShortcutName}
PrivilegesRequired=admin
SetupLogging=yes
UsePreviousTasks=no
#ifndef TestExt4
SetupMutex=Local\AmigaFM.Setup.2B841B92-8F79-4D12-93FA-9D08F334D4D6
#endif

[Languages]
Name: "polish"; MessagesFile: "compiler:Languages\Polish.isl"

[Tasks]
Name: "ext4driver"; Description: "Zainstaluj bezpłatny Ext4Windows z WinFsp. Partycję i tryb zapisu wybierzesz osobno."; GroupDescription: "Opcjonalna obsługa partycji:"; Flags: unchecked; Check: OfferExt4Driver

[Files]
Source: "{#MyBinaryDir}\amiga_fm.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#MyBinaryDir}\nvdaControllerClient.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#MyBinaryDir}\bass*.dll"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "{#MyBinaryDir}\tools\ffmpeg\ffmpeg.exe"; DestDir: "{app}\tools\ffmpeg"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\ffmpeg\ffprobe.exe"; DestDir: "{app}\tools\ffmpeg"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\ffmpeg\LICENSE"; DestDir: "{app}\tools\ffmpeg"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\ffmpeg\README.txt"; DestDir: "{app}\tools\ffmpeg"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\pandoc\pandoc.exe"; DestDir: "{app}\tools\pandoc"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\pandoc\COPYING.rtf"; DestDir: "{app}\tools\pandoc"; Flags: ignoreversion
Source: "{#MyBinaryDir}\tools\pandoc\COPYRIGHT.txt"; DestDir: "{app}\tools\pandoc"; Flags: ignoreversion
Source: "{src}\{#Ext4Installer}"; DestDir: "{tmp}"; ExternalSize: 3937891; Hash: "{#Ext4Sha256}"; Flags: external ignoreversion deleteafterinstall; Tasks: ext4driver; Check: LocalExt4Package
Source: "{#Ext4Release}{#Ext4Installer}"; DestDir: "{tmp}"; DestName: "{#Ext4Installer}"; ExternalSize: 3937891; Hash: "{#Ext4Sha256}"; Flags: external download ignoreversion deleteafterinstall; Tasks: ext4driver; Check: DownloadExt4Package
Source: "..\readme.md"; DestDir: "{app}"; DestName: "README.md"; Flags: ignoreversion
Source: "..\CHANGELOG.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\NOTICE.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\THIRD_PARTY_BASS.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE-inodex.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\license.txt"; DestDir: "{app}"; DestName: "LICENSE-NVDA-CONTROLLER.txt"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#ShortcutName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{autodesktop}\{#ShortcutName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"

[Run]
Filename: "{tmp}\{#Ext4Installer}"; Parameters: "/NORESTART"; Tasks: ext4driver; Check: OfferExt4Driver; Flags: waituntilterminated skipifsilent
Filename: "{app}\{#MyAppExeName}"; Description: "Uruchom Amiga FM"; Flags: nowait postinstall skipifsilent

[Code]
function OpenUpdateProcess(Access: Cardinal; Inherit: Boolean; Pid: Cardinal): THandle;
  external 'OpenProcess@kernel32.dll stdcall';
function WaitForUpdateProcess(Handle: THandle; Milliseconds: Cardinal): Cardinal;
  external 'WaitForSingleObject@kernel32.dll stdcall';
function CloseUpdateHandle(Handle: THandle): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  Pid: Integer;
  Handle: THandle;
begin
  Result := '';
  Pid := StrToIntDef(ExpandConstant('{param:AMIGAPID|0}'), 0);
  if (not WizardSilent) or (Pid <= 0) then Exit;
  { Only wait for the caller. Never terminate it or other instances. }
  Handle := OpenUpdateProcess($00100000, False, Pid);
  if Handle = 0 then begin
    if DLLGetLastError <> 87 then
      Result := 'Nie można potwierdzić zamknięcia Amiga FM. Zamknij program i ponów aktualizację.';
    Exit;
  end;
  try
    if WaitForUpdateProcess(Handle, 15000) <> 0 then
      Result := 'Amiga FM nadal działa. Zamknij program i ponów aktualizację.';
  finally
    CloseUpdateHandle(Handle);
  end;
end;

function OfferExt4Driver: Boolean;
begin
  Result := not WizardSilent and not IsArm64 and
    not RegKeyExists(HKLM64, 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{E4W-2026-EXT4-WINDOWS-DRIVER}_is1') and
    not RegKeyExists(HKLM, 'SYSTEM\CurrentControlSet\Services\ExtFsWatcher') and
    not RegKeyExists(HKLM, 'SYSTEM\CurrentControlSet\Services\Ext2Fsd');
end;

function LocalExt4Package: Boolean;
begin
  Result := OfferExt4Driver and FileExists(ExpandConstant('{src}\{#Ext4Installer}'));
end;

function DownloadExt4Package: Boolean;
begin
  Result := OfferExt4Driver and not LocalExt4Package;
end;
