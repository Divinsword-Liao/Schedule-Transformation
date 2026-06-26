[Setup]
AppName=课表转换工具
AppVersion=1.0
DefaultDirName={pf}\课表转换工具
DefaultGroupName=课表转换工具
UninstallDisplayIcon={app}\ScheduleTrans GUI.exe
OutputDir=.
OutputBaseFilename=课表转换工具_Setup

[Files]
Source: "dist\ScheduleTrans GUI\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs

[Icons]
Name: "{group}\课表转换工具"; Filename: "{app}\ScheduleTrans GUI.exe"
Name: "{commondesktop}\课表转换工具"; Filename: "{app}\ScheduleTrans GUI.exe"