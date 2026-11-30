[Setup]
AppName=PPT模板批量图文生成器 Pro
AppVersion=2.0
DefaultDirName={localappdata}\NameCardGeneratorPro
DefaultGroupName=PPT模板批量图文生成器
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=PPT模板批量图文生成器_安装程序
Compression=lzma2
SolidCompression=yes

[Files]
Source: "发布版本\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\PPT模板批量图文生成器"; Filename: "{app}\名片生成器.exe"
Name: "{autodesktop}\PPT模板批量图文生成器"; Filename: "{app}\名片生成器.exe"

[Run]
Filename: "{app}\名片生成器.exe"; Description: "立即运行 PPT模板批量图文生成器"; Flags: postinstall nowait skipifsilent
