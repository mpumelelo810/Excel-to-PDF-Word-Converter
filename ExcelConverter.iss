#define MyAppName "Excel to PDF & Word Converter"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "mpumelelo810"
#define MyAppExeName "ExcelConverter.exe"

[Setup]
AppId={{B9C61A0A-7A12-4BC8-A0F4-6AEE11E7F1D2}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\Excel to PDF Word Converter
DefaultGroupName={#MyAppName}
OutputDir=installer
OutputBaseFilename=ExcelConverter-Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
UninstallDisplayIcon={app}\{#MyAppExeName}

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"

[Files]
Source: "dist\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch {#MyAppName}"; Flags: postinstall nowait skipifsilent
