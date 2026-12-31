[Setup]
AppId=VoiceOffice
AppName=VoiceOffice
AppVersion=0.5
DefaultDirName={localappdata}\VoiceOffice
PrivilegesRequired=lowest
OutputBaseFilename=VoiceOfficeSetup-0.5
CloseApplications=yes
Compression=lzma2/ultra64
SolidCompression=yes
ArchitecturesAllowed=x64compatible

[InstallDelete]
; حذف ملفات البرنامج القديمة قبل نسخ الجديدة
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\VoiceOffice\*"; DestDir: "{app}"; Flags: recursesubdirs

[Icons]
Name: "{userprograms}\VoiceOffice"; Filename: "{app}\VoiceOffice.exe"
Name: "{userdesktop}\VoiceOffice"; Filename: "{app}\VoiceOffice.exe"
