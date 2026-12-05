[Setup]
AppName=Simon Photo Downloader
AppVersion=1.0
DefaultDirName={autopf}\SimonPhotoDownloader
DefaultGroupName=Simon Photo Downloader
OutputDir=.
OutputBaseFilename=SimonPhotoDownloader_Setup
Compression=lzma
SolidCompression=yes

[Files]
Source: "dist\SimonPhotoDownloader.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "Ids.xlsx"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Simon Photo Downloader"; Filename: "{app}\SimonPhotoDownloader.exe"
Name: "{commondesktop}\Simon Photo Downloader"; Filename: "{app}\SimonPhotoDownloader.exe"