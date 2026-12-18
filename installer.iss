[Setup]
AppName=SPFD Billing
AppVerName=SPFD Billing 1.0
AppVersion=1.0
DefaultDirName={autopf}\SPFD Billing
DefaultGroupName=SPFD Billing
OutputDir=.
OutputBaseFilename=SPFDBilling-Setup
Compression=lzma
SolidCompression=yes
DisableProgramGroupPage=yes

[Files]
Source: "dist\SPFDBilling.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\SPFD Billing"; Filename: "{app}\SPFDBilling.exe"
Name: "{commondesktop}\SPFD Billing"; Filename: "{app}\SPFDBilling.exe"
Name: "{userappdata}\Microsoft\Windows\Start Menu\Programs\SPFD Billing"; Filename: "{app}\SPFDBilling.exe"

[Run]
Filename: "{app}\SPFDBilling.exe"; Description: "Launch SPFD Billing"; Flags: nowait postinstall skipifsilent
