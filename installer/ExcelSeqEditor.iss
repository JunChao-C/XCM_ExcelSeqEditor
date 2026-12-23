#ifndef AppVersion
  #error AppVersion is required. Use build-release.ps1.
#endif

[Setup]
AppId={{EF475FB7-82E4-4B1F-8335-29FF67BA2272}
AppName=ExcelSeqEditor
AppVersion={#AppVersion}
VersionInfoVersion={#AppVersion}.0
AppPublisher=JunChao-C
AppPublisherURL=https://github.com/JunChao-C/XCM_ExcelSeqEditor
DefaultDirName={localappdata}\Programs\ExcelSeqEditor
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableProgramGroupPage=yes
DisableDirPage=no
WizardStyle=modern
OutputDir=..\publish\installer
OutputBaseFilename=ExcelSeqEditor-{#AppVersion}-win-x64-Setup
SetupIconFile=..\src\ExcelSeqEditor.App\Assets\ExcelSeqEditor.ico
UninstallDisplayIcon={app}\ExcelSeqEditor.exe
Compression=lzma2/normal
SolidCompression=yes
CloseApplications=no

[Languages]
Name: "zhCN"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"

[Files]
; Never package a user's Config, logs, workbook or backups.
Source: "..\publish\portable\ExcelSeqEditor.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\README.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\docs\MAINTENANCE.md"; DestDir: "{app}\docs"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\ExcelSeqEditor"; Filename: "{app}\ExcelSeqEditor.exe"; WorkingDir: "{app}"
Name: "{userdesktop}\ExcelSeqEditor"; Filename: "{app}\ExcelSeqEditor.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\ExcelSeqEditor.exe"; Description: "运行 ExcelSeqEditor"; Flags: nowait postinstall skipifsilent
