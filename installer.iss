[Setup]
AppId=VoiceOffice
AppName=VoiceOffice
AppVersion=0.2
DefaultDirName={localappdata}\VoiceOffice
PrivilegesRequired=lowest
OutputBaseFilename=VoiceOfficeSetup-0.2
CloseApplications=yes
Compression=lzma2
ArchitecturesAllowed=x64compatible

[InstallDelete]
; حذف ملفات البرنامج القديمة قبل نسخ الجديدة
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "dist\VoiceOffice\*"; DestDir: "{app}"; Flags: recursesubdirs

[Icons]
Name: "{userprograms}\VoiceOffice"; Filename: "{app}\VoiceOffice.exe"
Name: "{userdesktop}\VoiceOffice"; Filename: "{app}\VoiceOffice.exe"
