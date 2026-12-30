#define MyAppName "Amiga FM"
#ifndef MyAppDisplayName
#define MyAppDisplayName MyAppName
#endif
#ifndef MyAppVersion
#define MyAppVersion "0.6.4"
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
; The program is closed in PrepareToInstall. Restart Manager asks first and blocks
; the setup window, and screen readers with it, while it waits.
CloseApplications=no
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

type
  TSetupMessage = record
    Window: HWND;
    Message: UINT;
    WParam: Longint;
    LParam: Longint;
    Time: DWORD;
    X: Longint;
    Y: Longint;
  end;

function FindProgramWindow(Parent, After: HWND; ClassName: String; Title: Longint): HWND;
  external 'FindWindowExW@user32.dll stdcall';
function GetWindowProcess(Window: HWND; var Pid: DWORD): DWORD;
  external 'GetWindowThreadProcessId@user32.dll stdcall';
function GetProcessPath(Process: THandle; Flags: DWORD; Path: String; var Size: DWORD): Boolean;
  external 'QueryFullProcessImageNameW@kernel32.dll stdcall';
function AskWindow(Window: HWND; Message: UINT; WParam, LParam: Longint; Flags, Milliseconds: UINT; var Answer: DWORD): Longint;
  external 'SendMessageTimeoutW@user32.dll stdcall';
function WindowEnabled(Window: HWND): Boolean;
  external 'IsWindowEnabled@user32.dll stdcall';
function WindowExists(Window: HWND): Boolean;
  external 'IsWindow@user32.dll stdcall';
function WindowText(Window: HWND; Text: String; Size: Integer): Integer;
  external 'GetWindowTextW@user32.dll stdcall';
function DialogItem(Window: HWND; Id: Integer): HWND;
  external 'GetDlgItem@user32.dll stdcall';
function WindowStyle(Window: HWND; Index: Integer): Longint;
  external 'GetWindowLongW@user32.dll stdcall';
function TakeMessage(var Message: TSetupMessage; Window: HWND; First, Last, Remove: UINT): Boolean;
  external 'PeekMessageW@user32.dll stdcall';
function TranslateSetupMessage(var Message: TSetupMessage): Boolean;
  external 'TranslateMessage@user32.dll stdcall';
function DispatchSetupMessage(var Message: TSetupMessage): Longint;
  external 'DispatchMessageW@user32.dll stdcall';

{ Waits without freezing the window, because a screen reader freezes with it. }
procedure Pause;
var
  Message: TSetupMessage;
begin
  while TakeMessage(Message, 0, 0, 0, 1) do begin
    TranslateSetupMessage(Message);
    DispatchSetupMessage(Message);
  end;
  Sleep(20);
end;

function WindowProcessPath(Window: HWND): String;
var
  Pid, Size: DWORD;
  Process: THandle;
begin
  Result := '';
  GetWindowProcess(Window, Pid);
  Process := OpenUpdateProcess($1000, False, Pid);
  if Process = 0 then Exit;
  Size := 1024;
  SetLength(Result, Size);
  if GetProcessPath(Process, 0, Result, Size) then SetLength(Result, Size) else Result := '';
  CloseUpdateHandle(Process);
end;

{ The next window of the installed program. Copies kept elsewhere are left alone. }
function InstalledWindow(ClassName: String; After: HWND): HWND;
begin
  Result := FindProgramWindow(0, After, ClassName, 0);
  while Result <> 0 do begin
    if CompareText(WindowProcessPath(Result), ExpandConstant('{app}\{#MyAppExeName}')) = 0 then Exit;
    Result := FindProgramWindow(0, Result, ClassName, 0);
  end;
end;

{ Versions up to 0.6.4 ask whether to close. The answer is known, unless "No" is the default there. }
procedure AnswerCloseQuestion;
var
  Prompt, Yes: HWND;
  Title: String;
begin
  Prompt := InstalledWindow('AmigaFmNativeOperationPrompt', 0);
  if Prompt = 0 then Exit;
  SetLength(Title, 100);
  SetLength(Title, WindowText(Prompt, Title, 100));
  if Title <> 'Zamknij program' then Exit;
  Yes := DialogItem(Prompt, 3005);
  if (Yes <> 0) and ((WindowStyle(Yes, -16) and 15) = 1) then PostMessage(Prompt, $0111, 3005, Yes);
end;

function ProgramFileFree: Boolean;
var
  Stream: TFileStream;
begin
  Result := True;
  if not FileExists(ExpandConstant('{app}\{#MyAppExeName}')) then Exit;
  try
    Stream := TFileStream.Create(ExpandConstant('{app}\{#MyAppExeName}'), fmOpenReadWrite or fmShareDenyNone);
    Stream.Free;
  except
    Result := False;
  end;
end;

function CloseProgram: Boolean;
var
  Window: HWND;
  Answer: DWORD;
  Step, Turn: Integer;
begin
  Result := False;
  { Ask everyone before closing anyone. The player may be recording. }
  if InstalledWindow('AmigaFmStreamPlayer', 0) <> 0 then Exit;
  Window := InstalledWindow('AmigaFmNativeMain', 0);
  while Window <> 0 do begin
    { A disabled window has a dialog or an operation in progress. }
    if not WindowEnabled(Window) then Exit;
    Answer := 0;
    if (AskWindow(Window, $0011, 0, 1, 2, 2000, Answer) = 0) or (Answer = 0) then Exit;
    Window := InstalledWindow('AmigaFmNativeMain', Window);
  end;
  for Turn := 1 to 20 do begin
    Window := InstalledWindow('AmigaFmNativeMain', 0);
    if Window = 0 then Break;
    PostMessage(Window, $0016, 1, 1);
    for Step := 1 to 50 do if WindowExists(Window) then Pause;
    if WindowExists(Window) then begin
      PostMessage(Window, $0010, 0, 0);
      for Step := 1 to 250 do
        if WindowExists(Window) then begin
          Pause;
          AnswerCloseQuestion;
        end;
      if WindowExists(Window) then Exit;
    end;
  end;
  Result := True;
  { The process and its helpers end a moment after the window.
    If the file stays locked, copying it reports the reason. }
  for Step := 1 to 250 do begin
    if ProgramFileFree then Exit;
    Pause;
  end;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  Pid: Integer;
  Handle: THandle;
begin
  Result := '';
  Pid := StrToIntDef(ExpandConstant('{param:AMIGAPID|0}'), 0);
  if (not WizardSilent) or (Pid <= 0) then begin
    if not CloseProgram then
      Result := 'Amiga FM ma otwarte okno, trwającą operację, odtwarzanie albo niewysłane zmiany. Dokończ je i zamknij program, potem wybierz Wstecz i zainstaluj ponownie.';
    Exit;
  end;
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
