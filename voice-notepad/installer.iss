#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
[Setup]
AppId={{7F3C9B2E-4A1D-4E8B-9C65-2D1A8F6B3E47}
AppName=المفكرة الصوتية
AppVersion={#AppVersion}
DefaultDirName={autopf}\VoiceNotepad
DefaultGroupName=المفكرة الصوتية
DisableProgramGroupPage=yes
ShowLanguageDialog=no
OutputDir=out
OutputBaseFilename=VoiceNotepad-Setup
Compression=lzma2/max
SolidCompression=yes
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
MinVersion=10.0

[Languages]
Name: "arabic"; MessagesFile: "Arabic.isl"

[InstallDelete]
Type: files; Name: "{app}\whisper-cli.exe"
Type: files; Name: "{app}\model.bin"
Type: files; Name: "{autodesktop}\Voice Notepad.lnk"
Type: files; Name: "{autoprograms}\Voice Notepad.lnk"

[Files]
Source: "out\*"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\المفكرة الصوتية"; Filename: "{app}\VoiceNotepad.exe"
Name: "{autodesktop}\المفكرة الصوتية"; Filename: "{app}\VoiceNotepad.exe"

[Run]
Filename: "{app}\VoiceNotepad.exe"; Description: "فتح المفكرة الصوتية"; Flags: nowait postinstall skipifsilent
