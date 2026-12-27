; RSpreadsheet Standalone Desktop — Inno Setup 6 Installer Script
; Per-User installation by default (0 Admin privileges required), with optional All-Users override
; and HKCU file association registration for .xlsx, .xls, and .csv.
; Licensed under MIT OR Apache-2.0.

#define MyAppName "RSpreadsheet"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "RSpreadsheet Contributors"
#define MyAppURL "https://github.com/Ndqitisme/RSpreadSheet"
#define MyAppExeName "rspreadsheet.exe"

#ifndef StageDir
  #define StageDir "..\..\..\target\release\dist-portable\RSpreadsheet-Portable"
#endif

[Setup]
AppId={{8F54B8E1-6C4A-4B9E-9A72-3D9E51C48201}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
; Per-User default (installs into %LOCALAPPDATA%\Programs\RSpreadsheet without UAC prompt)
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ChangesAssociations=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
SetupIconFile=..\assets\rspreadsheet.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
LicenseFile=..\..\..\LICENSE-MIT
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
OutputBaseFilename=RSpreadsheet-Setup-{#MyAppVersion}-win-x64

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "fileassoc"; Description: "Register RSpreadsheet in 'Open with' & Default Apps for .xlsx, .xls, and .csv (Current User, 0 Admin)"; GroupDescription: "File Associations:"

[Files]
Source: "{#StageDir}\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#StageDir}\WebView2Loader.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#StageDir}\LICENSE-MIT"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#StageDir}\LICENSE-APACHE"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#StageDir}\ui\*"; DestDir: "{app}\ui"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--register-files"; Tasks: fileassoc; Flags: runhidden waituntilterminated; StatusMsg: "Registering .xlsx, .xls, and .csv file associations..."
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--unregister-files"; RunOnceId: "UnregisterRSpreadsheetFiles"; Flags: runhidden waituntilterminated
