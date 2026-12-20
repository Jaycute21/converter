; DocuHalo installer script for Inno Setup 6 (free: https://jrsoftware.org/isinfo.php)
; 1. Build the app:      pyinstaller ... (your usual command) -> dist\DocuHalo.exe
; 2. Put this file next to the "dist" folder, change MyAppVersion below to match APP_VERSION in toolbox_app.py
; 3. Open it in Inno Setup and press Compile (or run: ISCC DocuHalo.iss)
; 4. The installer appears in "installer\DocuHalo-Setup.exe". Upload THAT file to GitHub Releases.

#define MyAppName "DocuHalo"
#define MyAppVersion "0.9.3"
#define MyAppExe "DocuHalo.exe"

[Setup]
; never change this id: it is how Windows knows a new setup is an update of the same app
AppId={{0ECB2909-0550-4E9B-A32B-FE12D121C7EA}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=DocuHalo
; per-user install: no admin prompt, and the app can always update itself
PrivilegesRequired=lowest
DefaultDirName={localappdata}\Programs\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
DisableDirPage=auto
OutputDir=installer
OutputBaseFilename=DocuHalo-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#MyAppExe}
; closes a running DocuHalo before replacing its files
CloseApplications=yes
#ifexist "docuhalo.ico"
SetupIconFile=docuhalo.ico
#endif

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Shortcuts:"

[Files]
Source: "dist\{#MyAppExe}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"; Tasks: desktopicon

[Run]
; no "skipifsilent": after a silent update DocuHalo reopens by itself
Filename: "{app}\{#MyAppExe}"; Description: "Open DocuHalo"; Flags: nowait postinstall
