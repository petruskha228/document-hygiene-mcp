; Inno Setup script for the Windows desktop installer.
; Build the executable first with scripts\build_windows.ps1, then compile this file with Inno Setup 6.

[Setup]
AppId={{8E7B8DA9-3B6C-4D4B-9B9D-3D9D0C2F6A51}
AppName=Document Hygiene MCP
AppVersion=0.2.0
DefaultDirName={autopf}\Document Hygiene MCP
DefaultGroupName=Document Hygiene MCP
OutputBaseFilename=Document-Hygiene-MCP-Setup
Compression=lzma
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64

[Files]
Source: "..\dist\document-hygiene-mcp-local.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Document Hygiene MCP setup instructions"; Filename: "https://github.com/petruskha228/document-hygiene-mcp"
