; Inno Setup script -> PDF2Excel-Setup.exe (Start menu, desktop icon, "Open with", uninstaller)
#define AppVersion GetEnv("APP_VERSION")
#if AppVersion == ""
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{6F1C2E7A-4B7D-4E59-9C1E-PDF2EXCEL0001}
AppName=PDF to Excel
AppVersion={#AppVersion}
AppPublisher=PDF2Excel
DefaultDirName={autopf}\PDF2Excel
DefaultGroupName=PDF to Excel
OutputDir=..\dist
OutputBaseFilename=PDF2Excel-Windows-Setup
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
WizardStyle=modern
UninstallDisplayIcon={app}\PDF2Excel.exe

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; Flags: unchecked
Name: "openwith"; Description: "Add 'Convert with PDF to Excel' to the PDF right-click menu"

[Files]
Source: "..\dist\PDF2Excel.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\PDF to Excel"; Filename: "{app}\PDF2Excel.exe"
Name: "{group}\Uninstall PDF to Excel"; Filename: "{uninstallexe}"
Name: "{autodesktop}\PDF to Excel"; Filename: "{app}\PDF2Excel.exe"; Tasks: desktopicon

[Registry]
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\PDF2Excel"; ValueType: string; ValueName: ""; ValueData: "Convert with PDF to Excel"; Tasks: openwith; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\PDF2Excel\command"; ValueType: string; ValueName: ""; ValueData: """{app}\PDF2Excel.exe"" ""%1"""; Tasks: openwith

[Run]
Filename: "{app}\PDF2Excel.exe"; Description: "Launch PDF to Excel"; Flags: nowait postinstall skipifsilent
