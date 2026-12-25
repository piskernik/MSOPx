; Installs MSOPx for the current user. No administrator rights needed.
; Built by Build-Installer.ps1, which passes SourceDir.

#define Version GetVersionNumbersString(SourceDir + "\MSOPx.AddIn.dll")
#define Version Copy(Version, 1, RPos(".", Version) - 1)

[Setup]
AppId={{6B0B9C0E-5D0B-4C53-9B43-0E1D7C1F5A62}
AppName=MSOPx
AppVersion={#Version}
AppVerName=MSOPx {#Version}
AppPublisher=Edgar Piskernik
VersionInfoVersion={#Version}
PrivilegesRequired=lowest
DefaultDirName={localappdata}\Programs\MSOPx
DisableDirPage=yes
DisableProgramGroupPage=yes
LicenseFile=..\LICENSE
OutputDir=..\dist
OutputBaseFilename=MSOPx-Setup-{#Version}
WizardStyle=modern
; Project is checked below. It must be closed by the user, who may have unsaved plans.
CloseApplications=no

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "de"; MessagesFile: "compiler:Languages\German.isl"

[CustomMessages]
en.CloseProject=Please save your plans and close Microsoft Project, then click Retry.
de.CloseProject=Bitte speichere deine Pläne und beende Microsoft Project. Klicke dann auf Wiederholen.
en.NeedsDotNet=MSOPx needs .NET Framework 4.8. Please install it first, for example with Windows Update.
de.NeedsDotNet=MSOPx benötigt .NET Framework 4.8. Bitte installiere es zuerst, zum Beispiel über Windows Update.
en.NeedsVsto=The Visual Studio Tools for Office Runtime was not found. Without it Project cannot load MSOPx. It is available free of charge from Microsoft. Install MSOPx anyway?
de.NeedsVsto=Die Visual Studio Tools for Office Runtime wurde nicht gefunden. Ohne sie kann Project MSOPx nicht laden. Du bekommst sie kostenlos bei Microsoft. MSOPx trotzdem installieren?
en.FirstStart=Project asks once at its next start whether to install MSOPx. Confirm this with "Install". You will then find the tab "MSOPx" in the ribbon.
de.FirstStart=Project fragt beim nächsten Start einmal, ob MSOPx installiert werden soll. Bestätige das mit „Installieren“. Danach findest du im Menüband die Registerkarte „MSOPx“.

[Files]
Source: "{#SourceDir}\*.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceDir}\de\*.dll"; DestDir: "{app}\de"; Flags: ignoreversion
Source: "{#SourceDir}\MSOPx.AddIn.dll.manifest"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceDir}\MSOPx.AddIn.vsto"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Office\MS Project\Addins\MSOPx.AddIn"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\MS Project\Addins\MSOPx.AddIn"; ValueType: string; ValueName: "FriendlyName"; ValueData: "MSOPx"
Root: HKCU; Subkey: "Software\Microsoft\Office\MS Project\Addins\MSOPx.AddIn"; ValueType: string; ValueName: "Description"; ValueData: "MSOPx {#Version}"
Root: HKCU; Subkey: "Software\Microsoft\Office\MS Project\Addins\MSOPx.AddIn"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"
Root: HKCU; Subkey: "Software\Microsoft\Office\MS Project\Addins\MSOPx.AddIn"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\MSOPx.AddIn.vsto|vstolocal"

Root: HKCU; Subkey: "Software\MSOPx"; Flags: dontcreatekey uninsdeletekey

[Code]
function ProjectIsClosed: Boolean;
begin
  Result := True;
  while FindWindowByClassName('JWinproj-WhimperMainClass') <> 0 do
    if SuppressibleMsgBox(CustomMessage('CloseProject'), mbError, MB_RETRYCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
end;

function HasVstoRuntime(Root: Integer): Boolean;
begin
  { v4R: installed separately, v4: installed with Office }
  Result := RegKeyExists(Root, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R')
    or RegKeyExists(Root, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4');
end;

function InitializeSetup: Boolean;
begin
  Result := False;
  if not IsDotNetInstalled(net48, 0) then
  begin
    SuppressibleMsgBox(CustomMessage('NeedsDotNet'), mbCriticalError, MB_OK, IDOK);
    Exit;
  end;
  if not HasVstoRuntime(HKLM32) and not (IsWin64 and HasVstoRuntime(HKLM64)) then
    if SuppressibleMsgBox(CustomMessage('NeedsVsto'), mbConfirmation, MB_YESNO or MB_DEFBUTTON2, IDNO) = IDNO then
      Exit;
  Result := True;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  if not ProjectIsClosed then
    Result := CustomMessage('CloseProject');
end;

function InitializeUninstall: Boolean;
begin
  Result := ProjectIsClosed;
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = wpFinished then
    WizardForm.FinishedLabel.Caption := CustomMessage('FirstStart');
end;
