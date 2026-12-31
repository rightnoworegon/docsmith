[Setup]
AppName=Right Now DocSmith
AppVersion=1.0.0
AppPublisher=Right Now Oregon
AppPublisherURL=https://github.com/rightnoworegon/docsmith
DefaultDirName={autopf}\Right Now DocSmith
DefaultGroupName=Right Now DocSmith
SetupIconFile=C:\Users\Admin\DocSmith\docsmith-icon.ico
UninstallDisplayIcon={app}\docsmith-icon.ico
OutputDir=C:\Users\Admin\DocSmith\installer
OutputBaseFilename=RightNowDocSmith-Setup
Compression=lzma
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional icons:"; Flags: unchecked

[Files]
Source: "C:\Users\Admin\DocSmith\dist\RightNowDocSmith.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "C:\Users\Admin\DocSmith\docsmith-icon.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Right Now DocSmith"; Filename: "{app}\RightNowDocSmith.exe"; IconFilename: "{app}\docsmith-icon.ico"
Name: "{group}\Uninstall Right Now DocSmith"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Right Now DocSmith"; Filename: "{app}\RightNowDocSmith.exe"; IconFilename: "{app}\docsmith-icon.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\RightNowDocSmith.exe"; Description: "Launch Right Now DocSmith"; Flags: nowait postinstall skipifsilent