; ExcelToPDF installer (Inno Setup 6).
; Installs machine-wide to C:\Program Files\ExcelToPDF, like the other apps.
#ifndef BuildDir
  #define BuildDir "..\dist\app\ExcelToPDF"
#endif
#ifndef MyAppVersion
  #define MyAppVersion "1.0.0"
#endif
#ifndef OutName
  #define OutName "ExcelToPDF-v{#MyAppVersion}-installer-win-x64"
#endif

[Setup]
AppId={{8F1B7C24-3D6E-4A15-9B0F-2C7D5E9A4B63}
AppName=ExcelToPDF
AppVersion={#MyAppVersion}
AppVerName=ExcelToPDF {#MyAppVersion}
AppPublisher=Mohamed Elnaggar
AppPublisherURL=https://github.com/Star-Dust-0/ExcelToPDF
AppSupportURL=https://github.com/Star-Dust-0/ExcelToPDF/issues
DefaultDirName={autopf}\ExcelToPDF
DefaultGroupName=ExcelToPDF
PrivilegesRequired=admin
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename={#OutName}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
DisableProgramGroupPage=yes
CloseApplications=no
UninstallDisplayName=ExcelToPDF
UninstallDisplayIcon={app}\ExcelToPDF.exe
SetupIconFile={#BuildDir}\assets\icon.ico

[Files]
Source: "{#BuildDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"

[Icons]
Name: "{group}\ExcelToPDF"; Filename: "{app}\ExcelToPDF.exe"
Name: "{group}\Uninstall ExcelToPDF"; Filename: "{uninstallexe}"
Name: "{autodesktop}\ExcelToPDF"; Filename: "{app}\ExcelToPDF.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ExcelToPDF.exe"; Description: "Open ExcelToPDF"; Flags: nowait postinstall skipifsilent

[Code]
procedure OpenInstinct(Sender: TObject);
var ErrorCode: Integer;
begin
  ShellExec('open', 'https://instinct.com', '', '', SW_SHOWNORMAL, ewNoWait, ErrorCode);
end;

procedure InitializeWizard;
var
  Credit: TNewStaticText;
begin
  Credit := TNewStaticText.Create(WizardForm);
  Credit.Parent := WizardForm;
  Credit.Caption := 'brought to you by Instinct';
  Credit.Left := ScaleX(12);
  Credit.Top := WizardForm.ClientHeight - ScaleY(33);
  Credit.Font.Color := clBlue;
  Credit.Cursor := crHand;
  Credit.OnClick := @OpenInstinct;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  ExitCode: Integer;
begin
  Result := '';
  { Close a running copy so the new files replace it cleanly. }
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /T /IM ExcelToPDF.exe', '', SW_HIDE, ewWaitUntilTerminated, ExitCode);
end;
