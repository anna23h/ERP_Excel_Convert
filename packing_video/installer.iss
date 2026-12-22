; 打包录像 安装包（ISSUES-扫码回流 [打包录像] D）。由 packing_video/build_exe.py 调 ISCC 编译，不要手工改 /D 传入的值：
;   AppVersion  版本号（打包日期）
;   SourceDir   dist\PackingVideo（PyInstaller 产出）
;   OutputDir   dist
; 装到当前用户目录，不要管理员；升级不覆盖 config.py；卸载不删录像和窗口里存的设置（都不在安装目录里）。
; Inno Setup 6 没有官方简体中文语言包：下面 [Messages] 覆盖安装向导里看得到的文字。

[Setup]
AppId={{3E9D82C0-13AB-4115-9B13-02A3042CFCD1}
AppName=打包录像
AppVersion={#AppVersion}
AppVerName=打包录像 {#AppVersion}
AppPublisher=IHTCT
DefaultDirName={localappdata}\Programs\PackingVideo
DefaultGroupName=打包录像
DisableProgramGroupPage=yes
DisableDirPage=auto
PrivilegesRequired=lowest
OutputDir={#OutputDir}
OutputBaseFilename=PackingVideo_Setup_{#AppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
AppMutex=PackingVideoApp
UninstallDisplayIcon={app}\PackingVideo.exe
UninstallDisplayName=打包录像

[Tasks]
Name: "desktopicon"; Description: "在桌面放一个「打包录像」图标"
Name: "autostart"; Description: "开机自动启动打包录像（以后也可以在程序的「设置」里改）"; Flags: unchecked

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Excludes: "config.py"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "{#SourceDir}\config.py"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall

[Icons]
Name: "{autoprograms}\打包录像"; Filename: "{app}\PackingVideo.exe"
Name: "{autoprograms}\卸载 打包录像"; Filename: "{uninstallexe}"
Name: "{autodesktop}\打包录像"; Filename: "{app}\PackingVideo.exe"; Tasks: desktopicon

[Registry]
; 开机自启 = 当前用户 Run 项，和程序「设置」页的勾是同一个；卸载时一定删掉（不管当初是哪边打的勾）
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "PackingVideo"; ValueData: """{app}\PackingVideo.exe"""; Tasks: autostart
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: none; ValueName: "PackingVideo"; Flags: uninsdeletevalue

[Run]
Filename: "{app}\PackingVideo.exe"; Description: "现在打开打包录像"; Flags: nowait postinstall skipifsilent

[Messages]
SetupAppTitle=安装
SetupWindowTitle=安装 - %1
UninstallAppTitle=卸载
UninstallAppFullTitle=卸载 %1
ButtonBack=< 上一步(&B)
ButtonNext=下一步(&N) >
ButtonInstall=安装(&I)
ButtonOK=确定
ButtonCancel=取消
ButtonYes=是(&Y)
ButtonNo=否(&N)
ButtonFinish=完成(&F)
ButtonBrowse=浏览(&R)...
ExitSetupTitle=退出安装
ExitSetupMessage=安装还没完成。现在退出，程序不会被安装。%n%n确定退出？
WizardSelectDir=选择安装位置
SelectDirDesc=把 [name] 装到哪里？
SelectDirLabel3=安装程序会把 [name] 装到下面的文件夹。
SelectDirBrowseLabel=点「下一步」继续。要换文件夹，点「浏览」。
DiskSpaceMBLabel=至少需要 [mb] MB 磁盘空间。
WizardSelectTasks=选择附加任务
SelectTasksDesc=还要做哪些事？
SelectTasksLabel2=选好要做的事，然后点「下一步」。
WizardReady=准备安装
ReadyLabel1=现在可以把 [name] 装到这台电脑上了。
ReadyLabel2a=点「安装」开始；要检查或修改前面的选择，点「上一步」。
ReadyLabel2b=点「安装」开始。
ReadyMemoDir=安装位置：
ReadyMemoTasks=附加任务：
WizardPreparing=正在准备安装
WizardInstalling=正在安装
InstallingLabel=正在把 [name] 装到这台电脑上，请稍等。
StatusExtractFiles=正在解压文件...
StatusCreateIcons=正在创建图标...
StatusCreateRegistryEntries=正在写注册表...
StatusSavingUninstall=正在保存卸载信息...
StatusRunProgram=正在完成安装...
FinishedHeadingLabel=[name] 安装完成
FinishedLabelNoIcons=[name] 已经装好。
FinishedLabel=[name] 已经装好，可以用桌面或开始菜单里的图标打开。
ClickFinish=点「完成」退出安装程序。
SetupAppRunningError=打包录像正在运行。%n%n先在程序窗口里点右上角 ✕ 并确认「停止录像并退出」，再点「确定」继续；点「取消」退出安装。
UninstallAppRunningError=打包录像正在运行。%n%n先在程序窗口里点右上角 ✕ 并确认「停止录像并退出」，再点「确定」继续；点「取消」退出卸载。
ConfirmUninstall=确定要卸载 %1 吗？%n%n录像文件和程序里保存的设置不会删除。
UninstallStatusLabel=正在卸载 %1，请稍等。
UninstalledAll=%1 已经卸载。
UninstalledMost=%1 卸载完成。%n%n有些文件删不掉，可以手工删除。
