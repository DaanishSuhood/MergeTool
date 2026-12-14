; MergeTool installer (Inno Setup 6). Build it with .\publish.ps1, which compiles the app first and passes the
; version from MergeTool.ahk:  ISCC /DAppVersion=1.2.3 installer\MergeTool.iss

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
#define AppName "MergeTool"
#define AppExe "MergeTool.exe"
#define AppDescription "Mail merge from a Word template and Excel data to Outlook emails, PDFs or print"

[Setup]
; Never change AppId: it is how later versions find and upgrade this install, and MergeTool.ahk reads
; it to tell an installed copy from a portable one.
AppId={{A2EA3CEE-699E-45FB-AD39-B61BFDC3D71F}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppName}
AppPublisherURL=https://github.com/DaanishSuhood/MergeTool
AppSupportURL=https://github.com/DaanishSuhood/MergeTool/issues
AppUpdatesURL=https://github.com/DaanishSuhood/MergeTool/releases/latest
VersionInfoVersion={#AppVersion}
VersionInfoDescription={#AppName} Setup
DefaultDirName={autopf}\{#AppName}
DisableProgramGroupPage=yes
; MergeTool saves its preferences to MergeTool_config.ini beside its own exe, so it lives where it can write.
; It is installed per user, so {autopf} is %LOCALAPPDATA%\Programs and Setup needs no UAC prompt; the
; in-app updater runs this same installer silently.
PrivilegesRequired=lowest
; The exe is built on the 64-bit AutoHotkey interpreter.
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
SetupIconFile=..\MergeTool.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
WizardStyle=modern
Compression=lzma2/ultra64
SolidCompression=yes
; Close a running copy when upgrading; don't relaunch it afterwards (the finish page offers that).
CloseApplications=yes
RestartApplications=no
OutputDir=..\artifacts\installer
OutputBaseFilename={#AppName}-Setup-{#AppVersion}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
; Both ticked by default. Start menu first: it is the one most people want.
Name: "startmenuicon"; Description: "Create a &Start menu shortcut"; GroupDescription: "{cm:AdditionalIcons}"
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\artifacts\publish\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "..\THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; Comment: "{#AppDescription}"; Tasks: startmenuicon
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Comment: "{#AppDescription}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent

; Written beside the exe at run time, so the uninstaller doesn't know about it unless it is named here. It holds
; only the last-used paths and choices, so there is nothing worth asking about. Upgrades leave it in place.
[UninstallDelete]
Type: files; Name: "{app}\MergeTool_config.ini"
Type: dirifempty; Name: "{app}"
