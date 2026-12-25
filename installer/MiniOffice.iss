; MiniOffice Personal 1.0 - Inno Setup 6 script
; Build: run "python build\build_exe.py --installer" (or ISCC.exe installer\MiniOffice.iss
; after "python build\build_exe.py"). Output: dist\MiniOffice-Setup.exe
;
; The installer is fully offline: it only copies dist\MiniOffice\ (the frozen program,
; Python and every library included). It never downloads anything. LibreOffice is
; optional; when it is missing the last page explains what it adds and where to get it.

#define AppName "MiniOffice Personal"
#define AppShortName "MiniOffice"
#define AppVersion "1.12.1"
#define AppPublisher "MiniOffice"
#define AppExe "MiniOffice.exe"
#define SourceDir "..\dist\MiniOffice"

[Setup]
AppId={{6B0F4C1E-2D7A-4B39-9E51-5C0A7D3F1A42}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\{#AppShortName}
DefaultGroupName={#AppShortName}
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=MiniOffice-Setup
; Shown before installing: purpose, no warranty, AGPLv3 (information only, nothing to accept).
InfoBeforeFile=..\DISCLAIMER.txt
SetupIconFile=..\assets\icons\minioffice.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
; Per-user install by default (no admin needed); the user may choose "all users".
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
CloseApplications=yes
VersionInfoVersion=1.12.1.0
VersionInfoProductName={#AppName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
; Inno Setup ships an unofficial Vietnamese translation; if your copy has it, uncomment:
; Name: "vietnamese"; MessagesFile: "compiler:Languages\Vietnamese.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppShortName}"; Filename: "{app}\{#AppExe}"
Name: "{group}\{cm:UninstallProgram,{#AppShortName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppShortName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppShortName}}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; Program folder only. Documents, settings, history and backups in
; %LOCALAPPDATA%\MiniOffice are kept so a reinstall does not lose them.
Type: filesandordirs; Name: "{app}"

[Code]
function LibreOfficeInstalled(): Boolean;
var
  Path: String;
begin
  Result :=
    RegQueryStringValue(HKLM64, 'SOFTWARE\LibreOffice\UNO\InstallPath', '', Path) or
    RegQueryStringValue(HKLM32, 'SOFTWARE\LibreOffice\UNO\InstallPath', '', Path) or
    RegQueryStringValue(HKCU, 'SOFTWARE\LibreOffice\UNO\InstallPath', '', Path) or
    FileExists(ExpandConstant('{commonpf64}\LibreOffice\program\soffice.exe')) or
    FileExists(ExpandConstant('{commonpf32}\LibreOffice\program\soffice.exe'));
end;

procedure CurPageChanged(CurPageID: Integer);
var
  Note: TNewStaticText;
begin
  if (CurPageID = wpFinished) and (not LibreOfficeInstalled()) then
  begin
    Note := TNewStaticText.Create(WizardForm);
    Note.Parent := WizardForm.FinishedPage;
    Note.Left := WizardForm.FinishedLabel.Left;
    Note.Top := WizardForm.FinishedLabel.Top + WizardForm.FinishedLabel.Height + ScaleY(16);
    Note.Width := WizardForm.FinishedLabel.Width;
    Note.AutoSize := False;
    Note.WordWrap := True;
    Note.Height := ScaleY(110);
    Note.Caption :=
      'LibreOffice was not found (optional).' + #13#10 +
      'MiniOffice works without it. Installing LibreOffice adds: opening/saving .doc, .rtf and .ppt, ' +
      'formatted .xls import, and PDF export of spreadsheets and high-fidelity slides.' + #13#10 +
      'Download it from https://www.libreoffice.org/download/ and MiniOffice will detect it automatically ' +
      '(or set its path in Settings > LibreOffice).';
  end;
end;
