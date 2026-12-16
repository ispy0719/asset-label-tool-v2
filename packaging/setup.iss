; 资产标签打印工具 —— Inno Setup 安装脚本
; 编译：ISCC.exe packaging\setup.iss
; 产物：dist\资产标签打印工具_v1.0.5_安装包.exe
;
; 默认装到当前用户的 LocalAppData，不需要管理员权限（医院电脑普遍锁管理员），
; 安装向导里可以改成"为所有用户安装"，那时才会要 UAC。
;
; v1.0.1 修正：快捷方式改为脚本创建，失败只写日志不中断安装。
; 起因：用户机器（用户目录被华为电脑管家搬到 D 盘 + 装了加密/防泄漏软件）
; 创建 .lnk 时 IPersistFile::Save 返回 0x80070005 拒绝访问，导致整个安装失败。

#define MyAppName "资产标签打印工具"
#define MyAppVersion "1.0.5"
#define MyAppExeName "资产标签打印工具.exe"
#define MySourceDir "..\dist\资产标签打印工具"

[Setup]
AppId={{8F2C1A34-5B7E-4C61-9A0D-2E7B6C4F1D93}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher=上海市黄浦区香山中医医院 信息科
VersionInfoVersion=1.0.5.0
VersionInfoDescription={#MyAppName} 安装程序
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename=资产标签打印工具_v{#MyAppVersion}_安装包
SetupIconFile=..\label-app\label_icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
; 装之前尽量把占用文件的旧程序关掉（PyInstaller 的 dll 被占会报 MoveFile 错误 5）
CloseApplications=yes
RestartApplications=no
AllowNoIcons=yes
; 目录页允许手工改路径：AppData 被搬到 D 盘、或权限异常时改到普通目录即可
DisableDirPage=no

[Languages]
Name: "chinese"; MessagesFile: "ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："
Name: "quicklaunchicon"; Description: "创建快速启动栏快捷方式"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
Source: "{#MySourceDir}\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#MySourceDir}\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\docs\资产标签打印工具_使用说明_v1.0.5.html"; DestDir: "{app}\docs"; Flags: ignoreversion
Source: "..\docs\资产标签打印工具_使用说明_v1.0.5.pdf"; DestDir: "{app}\docs"; Flags: ignoreversion

; 注意：这里故意不写 [Icons]。
; Inno 内置的快捷方式创建失败会直接弹错并中止安装，而目标机器上常见
; 0x80070005（安全软件 hook IPersistFile::Save / 用户目录 ACL 异常）。
; 改到 [Code] 里自己建，失败只记日志，程序本体照常装完可用。

[UninstallDelete]
; 代码创建的快捷方式 Inno 不会自动清，这里补上
Type: files; Name: "{autoprograms}\{#MyAppName}.lnk"
Type: files; Name: "{autodesktop}\{#MyAppName}.lnk"
Type: files; Name: "{userappdata}\Microsoft\Internet Explorer\Quick Launch\{#MyAppName}.lnk"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "立即启动 {#MyAppName}"; Flags: nowait postinstall skipifsilent

[Code]
var
  ShortcutFailures: TStringList;

procedure CreateShortcutSafe(const LinkPath, TargetPath, WorkDir: String);
var
  Shell: Variant;
  Lnk: Variant;
begin
  // 走后期绑定的 WScript.Shell（IDispatch），不需要 Inno 里声明 IShellLink 接口。
  // 即使安全软件 hook 了 IPersistFile::Save 导致失败，也只进 except 分支。
  try
    Shell := CreateOleObject('WScript.Shell');
    Lnk := Shell.CreateShortcut(LinkPath);
    Lnk.TargetPath := TargetPath;
    Lnk.WorkingDirectory := WorkDir;
    Lnk.IconLocation := TargetPath + ',0';
    Lnk.Save;
    Log('快捷方式已创建: ' + LinkPath);
  except
    Log('快捷方式创建失败（已忽略，不影响使用）: ' + LinkPath);
    if ShortcutFailures <> nil then
      ShortcutFailures.Add(LinkPath);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    ShortcutFailures := TStringList.Create;
    CreateShortcutSafe(ExpandConstant('{autoprograms}\{#MyAppName}.lnk'),
                       ExpandConstant('{app}\{#MyAppExeName}'),
                       ExpandConstant('{app}'));
    if WizardIsTaskSelected('desktopicon') then
      CreateShortcutSafe(ExpandConstant('{autodesktop}\{#MyAppName}.lnk'),
                         ExpandConstant('{app}\{#MyAppExeName}'),
                         ExpandConstant('{app}'));
    if WizardIsTaskSelected('quicklaunchicon') then
      CreateShortcutSafe(ExpandConstant('{userappdata}\Microsoft\Internet Explorer\Quick Launch\{#MyAppName}.lnk'),
                         ExpandConstant('{app}\{#MyAppExeName}'),
                         ExpandConstant('{app}'));
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  // 卸载时也走容错路径，避免个别 lnk 删不掉导致卸载报错
  if CurUninstallStep = usPostUninstall then
  begin
    DeleteFile(ExpandConstant('{autoprograms}\{#MyAppName}.lnk'));
    DeleteFile(ExpandConstant('{userappdata}\Microsoft\Internet Explorer\Quick Launch\{#MyAppName}.lnk'));
  end;
end;

procedure DeinitializeSetup();
begin
  if ShortcutFailures <> nil then
    ShortcutFailures.Free;
end;
