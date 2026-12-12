; Inno Setup script for the Windows desktop application.

[Setup]
AppId={{8E7B8DA9-3B6C-4D4B-9B9D-3D9D0C2F6A51}
AppName=Document Hygiene Assistant
AppVersion=0.3.0
DefaultDirName={autopf}\Document Hygiene Assistant
DefaultGroupName=Document Hygiene Assistant
OutputBaseFilename=Document-Hygiene-MCP-Setup
Compression=lzma
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64
WizardStyle=modern

[Files]
Source: "..\dist\Document-Hygiene-Assistant.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Document Hygiene Assistant"; Filename: "{app}\Document-Hygiene-Assistant.exe"
Name: "{autodesktop}\Document Hygiene Assistant"; Filename: "{app}\Document-Hygiene-Assistant.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Создать ярлык на рабочем столе"; GroupDescription: "Дополнительные параметры:"
