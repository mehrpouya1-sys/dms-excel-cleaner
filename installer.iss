#define MyAppName "DMS Excel Cleaner"
#define MyAppVersion "1.0.1"
#define MyAppPublisher "DMS"

[Setup]
AppId={{A1B2C3D4-E5F6-47A8-9012-3456789ABCDE}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\DMS Excel Cleaner
DefaultGroupName={#MyAppName}
OutputDir=installer_output
OutputBaseFilename=DMS_Excel_Cleaner_Setup_v1.0.1
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
UninstallDisplayIcon={app}\DMS_Excel_Cleaner.exe

[Files]
Source: "dist\DMS_Excel_Cleaner.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\DMS Excel Cleaner"; Filename: "{app}\DMS_Excel_Cleaner.exe"
Name: "{autodesktop}\DMS Excel Cleaner"; Filename: "{app}\DMS_Excel_Cleaner.exe"

[Run]
Filename: "{app}\DMS_Excel_Cleaner.exe"; Description: "اجرای DMS Excel Cleaner"; Flags: postinstall nowait skipifsilent
