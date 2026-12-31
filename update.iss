; تحديث صغير: يستبدل ملف البرنامج فقط فوق النسخة المثبتة (0.4 أو أحدث)
[Setup]
AppId=VoiceOffice
AppName=VoiceOffice
AppVersion=0.5
DefaultDirName={localappdata}\VoiceOffice
PrivilegesRequired=lowest
OutputBaseFilename=VoiceOfficeUpdate-0.5
Compression=lzma2/ultra64
SolidCompression=yes
CloseApplications=yes
DisableDirPage=yes
DisableProgramGroupPage=yes
Uninstallable=no
CreateUninstallRegKey=no
ArchitecturesAllowed=x64compatible

[Files]
Source: "dist\VoiceOffice\VoiceOffice.exe"; DestDir: "{app}"; Flags: ignoreversion

[Code]
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  if not FileExists(ExpandConstant('{app}\model\model.bin')) then
    Result := 'VoiceOffice is not installed. Install the full setup first.';
end;
