#define AppVersion "0.1.0"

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
LicenseFile=..\LICENSE

[Languages]
; Indonesian.isl is only an unofficial Inno translation; the wizard uses default messages,
; SkripsiKit's own prompts in [Code] are Indonesian.
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "..\dist\SkripsiKit.dotm"; DestDir: "{userappdata}\Microsoft\Word\STARTUP"; Flags: ignoreversion
Source: "..\docs\panduan\*.html"; DestDir: "{app}\docs"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\SkripsiKit\Cara Pakai SkripsiKit"; Filename: "{app}\docs\cara-pakai.html"
Name: "{userprograms}\SkripsiKit\Hapus SkripsiKit"; Filename: "{uninstallexe}"

[Code]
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

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usPostUninstall then
    if MsgBox('Hapus juga pengaturan dan profil SkripsiKit Anda?' + #13#10 +
              'Pilih No (bawaan) bila ingin memasang lagi nanti dengan pengaturan yang sama.',
              mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDYES then
      DelTree(ExpandConstant('{userappdata}\SkripsiKit'), True, True, True);
end;
