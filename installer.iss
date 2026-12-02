[Setup]
AppName=Zahid Pdf Reader
AppPublisher=Zahid
DefaultDirName={autopf}\Zahid Pdf Reader
DefaultGroupName=Zahid Pdf Reader
OutputDir=installer_output
OutputBaseFilename=ZahidPdfReader_Setup
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\Zahid Pdf Reader.exe
WizardStyle=modern
SetupIconFile=assets\icon.ico
AppVersion=2.0

[Tasks]
Name: "desktopicon"; Description: "Desktop par shortcut banayein"; GroupDescription: "Extra:"
Name: "openwith"; Description: "PDF files ke 'Open with' menu mein add karein"; GroupDescription: "Extra:"

[Files]
Source: "dist\Zahid Pdf Reader\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Zahid Pdf Reader"; Filename: "{app}\Zahid Pdf Reader.exe"
Name: "{group}\Uninstall Zahid Pdf Reader"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Zahid Pdf Reader"; Filename: "{app}\Zahid Pdf Reader.exe"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: string; ValueName: "ZahidPdfReader.pdf"; ValueData: ""; Flags: uninsdeletevalue; Tasks: openwith
Root: HKCU; Subkey: "Software\Classes\ZahidPdfReader.pdf"; ValueType: string; ValueData: "PDF Document"; Flags: uninsdeletekey; Tasks: openwith
Root: HKCU; Subkey: "Software\Classes\ZahidPdfReader.pdf\shell\open\command"; ValueType: string; ValueData: """{app}\Zahid Pdf Reader.exe"" ""%1"""; Tasks: openwith

[Run]
Filename: "{app}\Zahid Pdf Reader.exe"; Description: "Zahid Pdf Reader abhi kholein"; Flags: nowait postinstall skipifsilent
