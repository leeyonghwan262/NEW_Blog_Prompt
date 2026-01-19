[Setup]
AppName=Blog Prompt Generator
AppVersion=1.0
DefaultDirName={pf}\BlogPromptGenerator
OutputBaseFilename=BlogPromptSetup
Compression=lzma
SolidCompression=yes

[Files]
Source: "dist\main\main.exe"; DestDir: "{app}\main"; Flags: ignoreversion
Source: "dist\main\templates.json"; DestDir: "{app}\main"; Flags: ignoreversion

[Icons]
Name: "{group}\Blog Prompt Generator"; Filename: "{app}\main\main.exe"
