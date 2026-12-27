; Office Tabs v2.5.11 - proper Windows installer (Inno Setup)
; Installs the COM add-in machine-wide, registers it with RegAsm
; (both 64-bit and 32-bit views) and writes the per-user Office
; add-in keys for Word, Excel and PowerPoint. No Visual Studio needed.

[Setup]
AppId={{8F3A2C41-6D2B-4E57-9A1F-OT252SETUP}
AppName=Office Tabs
AppVersion=2.5.11
AppPublisher=haa
DefaultDirName={autopf}\OfficeTabs
DefaultGroupName=Office Tabs
DisableProgramGroupPage=yes
PrivilegesRequired=admin
OutputBaseFilename=OfficeTabs-Setup-v2.5.11
Compression=lzma2
SolidCompression=yes
CloseApplications=yes
UninstallDisplayName=Office Tabs v2.5.11
WizardStyle=modern

[Files]
Source: "..\src\OfficeTabsAddin\bin\Release\OfficeTabsAddin.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\src\OfficeTabsAddin\bin\Release\OfficeTabsAddin.dll.config"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; Excel
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office Tabs"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "Description"; ValueData: "Browser-style tabs for Office documents (original clean-room add-in)."; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "CommandLineSafe"; ValueData: "0"; Flags: uninsdeletekey
; Word
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office Tabs"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "Description"; ValueData: "Browser-style tabs for Office documents (original clean-room add-in)."; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "CommandLineSafe"; ValueData: "0"; Flags: uninsdeletekey
; PowerPoint
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Office Tabs"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeTabsAddin.Connect"; ValueType: string; ValueName: "Description"; ValueData: "Browser-style tabs for Office documents (original clean-room add-in)."; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\PowerPoint\Addins\OfficeTabsAddin.Connect"; ValueType: dword; ValueName: "CommandLineSafe"; ValueData: "0"; Flags: uninsdeletekey

[Run]
Filename: "{win}\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"; Parameters: """{app}\OfficeTabsAddin.dll"" /codebase"; Flags: runhidden waituntilterminated; Check: IsWin64
Filename: "{win}\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"; Parameters: """{app}\OfficeTabsAddin.dll"" /codebase"; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{win}\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"; Parameters: """{app}\OfficeTabsAddin.dll"" /unregister"; Flags: runhidden waituntilterminated; RunOnceId: "RegAsm64"
Filename: "{win}\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"; Parameters: """{app}\OfficeTabsAddin.dll"" /unregister"; Flags: runhidden waituntilterminated; RunOnceId: "RegAsm32"
