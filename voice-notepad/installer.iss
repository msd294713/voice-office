#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
[Setup]
AppId={{7F3C9B2E-4A1D-4E8B-9C65-2D1A8F6B3E47}
AppName=Voice Notepad
AppVersion={#AppVersion}
DefaultDirName={autopf}\VoiceNotepad
DefaultGroupName=Voice Notepad
DisableProgramGroupPage=yes
OutputDir=out
OutputBaseFilename=VoiceNotepad-Setup
Compression=lzma2
SolidCompression=yes
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
MinVersion=10.0

[Files]
Source: "out\VoiceNotepad.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "out\whisper-cli.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "out\model.bin"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Voice Notepad"; Filename: "{app}\VoiceNotepad.exe"
Name: "{autodesktop}\Voice Notepad"; Filename: "{app}\VoiceNotepad.exe"

[Run]
Filename: "{app}\VoiceNotepad.exe"; Description: "Open Voice Notepad"; Flags: nowait postinstall skipifsilent
