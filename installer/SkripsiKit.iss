#define AppVersion "1.0.1"
; tools/package.py passes /DDotmPath=<locked, scrubbed copy>; the default is the plain build
#ifndef DotmPath
#define DotmPath "..\dist\SkripsiKit.dotm"
#endif

[Setup]
AppId={{6C1F7D2A-5B7E-4E1C-9C4B-5B1E2A9D0F11}
AppName=SkripsiKit
AppVersion={#AppVersion}
AppPublisher=SkripsiKit
DefaultDirName={userappdata}\SkripsiKit
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\dist
OutputBaseFilename=SkripsiKit-Setup
Compression=lzma2
SolidCompression=yes
UninstallDisplayName=SkripsiKit
LicenseFile=..\LICENSE-APP.txt
; Brand assets: built by assets/brand/build_brand.py (logo B2). Wizard images follow the image-area
; sizes in the Inno Setup 6.7 help (100..250 % DPI); Setup picks the closest one.
WizardStyle=modern
DisableWelcomePage=no
SetupIconFile=SkripsiKit.ico
UninstallDisplayIcon={app}\SkripsiKit.ico
WizardImageFile=wizard\wizard-164x314.bmp,wizard\wizard-202x386.bmp,wizard\wizard-269x515.bmp,wizard\wizard-336x643.bmp,wizard\wizard-403x772.bmp,wizard\wizard-430x824.bmp,wizard\wizard-498x953.bmp,wizard\wizard-534x1022.bmp
WizardSmallImageFile=wizard\wizard-small-58.bmp,wizard\wizard-small-77.bmp,wizard\wizard-small-97.bmp,wizard\wizard-small-116.bmp,wizard\wizard-small-124.bmp,wizard\wizard-small-143.bmp,wizard\wizard-small-159.bmp

[Languages]
; Indonesian.isl is only an unofficial Inno translation; the wizard uses default messages,
; SkripsiKit's own prompts in [Code] are Indonesian.
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "{#DotmPath}"; DestDir: "{code:WordStartupDir}"; Flags: ignoreversion
Source: "..\docs\panduan\*.html"; DestDir: "{app}\docs"; Flags: ignoreversion
Source: "..\docs\panduan\*.pdf"; DestDir: "{app}\docs"; Flags: ignoreversion skipifsourcedoesntexist
Source: "SkripsiKit.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE-APP.txt"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "..\NOTICE.md"; DestDir: "{app}"; Flags: ignoreversion
; EYD data: rules, word lists and their licences. The user's own lists in {app}\eyd are never shipped,
; so they are never overwritten and the uninstaller leaves them.
Source: "..\data\eyd\*"; DestDir: "{app}\eyd"; Excludes: "kamus-saya.tsv,kandidat.tsv"; Flags: ignoreversion
Source: "eyd-lex-clean.ps1"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\SkripsiKit\Cara Pakai SkripsiKit"; Filename: "{app}\docs\cara-pakai.html"
Name: "{userprograms}\SkripsiKit\Hapus SkripsiKit"; Filename: "{uninstallexe}"

[Code]
{ M17: Word's own Startup folder (File > Options > Advanced > File Locations) when it is set;
  values holding %VARIABLES% fall back to the default folder. }
function WordStartupDir(Param: String): String;
var
  I: Integer;
  V: String;
begin
  Result := ExpandConstant('{userappdata}\Microsoft\Word\STARTUP');
  for I := 0 to 3 do
  begin
    V := '';
    case I of
      0: RegQueryStringValue(HKCU, 'Software\Microsoft\Office\16.0\Word\Options', 'STARTUP-PATH', V);
      1: RegQueryStringValue(HKCU, 'Software\Microsoft\Office\15.0\Word\Options', 'STARTUP-PATH', V);
      2: RegQueryStringValue(HKCU, 'Software\Microsoft\Office\14.0\Word\Options', 'STARTUP-PATH', V);
      3: RegQueryStringValue(HKCU, 'Software\Microsoft\Office\12.0\Word\Options', 'STARTUP-PATH', V);
    end;
    if (V <> '') and (Pos('%', V) = 0) then
    begin
      Result := RemoveBackslashUnlessRoot(V);
      exit;
    end;
  end;
end;

function WordRunning(): Boolean;
begin
  Result := FindWindowByClassName('OpusApp') <> 0;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  while WordRunning() do
  begin
    if MsgBox('Microsoft Word masih terbuka. Simpan pekerjaan Anda, tutup Word, lalu klik OK.',
              mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      exit;
    end;
  end;
end;

function InitializeUninstall(): Boolean;
begin
  Result := True;
  while WordRunning() do
  begin
    if MsgBox('Tutup Microsoft Word dulu, lalu klik OK.', mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      exit;
    end;
  end;
end;

var
  LexCleanOk: Boolean;

{ EYD: removes SkripsiKit's own entries from Word's exclusion dictionary (ExcludeDictionaryID0421.lex).
  settings.json (eyd.lexOwned) names them, so this runs at usUninstall, before any file is removed and
  before the settings folder is offered for deletion. True only when the cleaner ran and exited 0. }
function RunLexCleaner(): Boolean;
var
  Script: String;
  ResultCode: Integer;
begin
  Result := False;
  Script := ExpandConstant('{app}\eyd-lex-clean.ps1');
  if not FileExists(Script) then
    exit;
  if Exec(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'),
          '-NoProfile -ExecutionPolicy Bypass -File "' + Script + '" -SettingsPath "' +
          ExpandConstant('{app}\settings.json') + '"',
          '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Result := (ResultCode = 0);
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
    LexCleanOk := RunLexCleaner();
  if CurUninstallStep = usPostUninstall then
  begin
    if not LexCleanOk then
      { the settings name the entries still to remove: keep them so a later uninstall can retry }
      MsgBox('Kata dari SkripsiKit di kamus pengecualian Word belum bisa dibersihkan.' + #13#10 +
             'Pengaturan SkripsiKit disimpan agar penghapusan berikutnya bisa mencoba lagi.',
             mbInformation, MB_OK)
    else if MsgBox('Hapus juga pengaturan dan profil SkripsiKit Anda?' + #13#10 +
                   'Pilih No (bawaan) bila ingin memasang lagi nanti dengan pengaturan yang sama.',
                   mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDYES then
      DelTree(ExpandConstant('{userappdata}\SkripsiKit'), True, True, True);
  end;
end;
