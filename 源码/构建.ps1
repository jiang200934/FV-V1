# ============================================================================
# FV清理工具箱 - 构建脚本
# 开发设计者：jiang mengfan（蒋梦梵）
# 功能：
#   1. 生成图标（调用 IconBuilder.exe，若图标已存在可跳过）
#   2. 生成带功能注释的完整源代码文本（同时内嵌进 exe，运行时输出 完整源代码_开源.txt）
#   3. 把 源码\FV清理工具箱.ps1 与完整源代码分别压缩内嵌进 C# 启动器，编译出 FV清理工具箱.exe
# 用法：右键“使用 PowerShell 运行”，或在 PowerShell 中执行本脚本
# ============================================================================
$ErrorActionPreference = 'Stop'
$sourceDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $sourceDir
$ps1Path = Join-Path $sourceDir 'FV清理工具箱.ps1'
$tplPath = Join-Path $sourceDir '启动器模板.cs'
$iconBuilderSrc = Join-Path $sourceDir 'IconBuilder.cs'
$uiThemePath = Join-Path $sourceDir 'FvUiTheme.cs'
$workDir = Join-Path $sourceDir '构建'
$iconDir = Join-Path $root '图标'
$icoPath = Join-Path $iconDir 'FV清理工具箱.ico'
$exePath = Join-Path $root 'FV清理工具箱.exe'
$outTxt = Join-Path $root 'FV清理工具箱_完整源代码.txt'
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }

New-Item -ItemType Directory -Force -Path $workDir, $iconDir | Out-Null

# ---------- 工具函数：GZip + Base64 与分块 C# 字符串字面量 ----------
function ConvertTo-GzipBase64 {
    param([string]$Text)
    $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($Text)
    $ms = New-Object System.IO.MemoryStream
    $gz = New-Object System.IO.Compression.GZipStream($ms, [System.IO.Compression.CompressionMode]::Compress, $true)
    $gz.Write($bytes, 0, $bytes.Length)
    $gz.Dispose()
    $b64 = [Convert]::ToBase64String($ms.ToArray())
    $ms.Dispose()
    return $b64
}

function ConvertTo-ChunkedLiteral {
    param([string]$Base64Text, [int]$ChunkSize = 100)
    $chunks = @()
    for ($i = 0; $i -lt $Base64Text.Length; $i += $ChunkSize) {
        $len = [Math]::Min($ChunkSize, $Base64Text.Length - $i)
        $chunks += ('"' + $Base64Text.Substring($i, $len) + '"')
    }
    return ($chunks -join " +`r`n        ")
}

# ---------- 1. 图标（如不存在则尝试重新生成；默认已有成品图标则直接使用） ----------
$iconSourceDefault = 'C:\Users\Administrator\Pictures\Camera Roll\029.png'
if (-not (Test-Path -LiteralPath $icoPath)) {
    $iconExe = Join-Path $workDir 'IconBuilder.exe'
    if (-not (Test-Path -LiteralPath $iconExe) -and (Test-Path -LiteralPath $iconBuilderSrc)) {
        & $csc /nologo /codepage:65001 /target:exe /platform:anycpu /optimize+ /r:System.dll /r:System.Drawing.dll /out:"$iconExe" "$iconBuilderSrc"
        if ($LASTEXITCODE -ne 0) { throw 'IconBuilder 编译失败' }
    }
    if ((Test-Path -LiteralPath $iconExe) -and (Test-Path -LiteralPath $iconSourceDefault)) {
        & $iconExe $iconSourceDefault $iconDir
    }
    if (-not (Test-Path -LiteralPath $icoPath)) {
        throw "缺少图标文件：$icoPath（可用 IconBuilder.exe <源图片> <图标目录> 先生成）"
    }
}

# ---------- 2. 读取全部源码并组装完整源代码文本 ----------
Write-Host '[1/3] 组装完整源代码文本（运行时输出为 完整源代码_开源.txt）...'
$scriptText = [System.IO.File]::ReadAllText($ps1Path, [System.Text.Encoding]::UTF8)
$launcherSrc = [System.IO.File]::ReadAllText($tplPath, [System.Text.Encoding]::UTF8)
$iconSrc = ''
if (Test-Path -LiteralPath $iconBuilderSrc) { $iconSrc = [System.IO.File]::ReadAllText($iconBuilderSrc, [System.Text.Encoding]::UTF8) }
$uiThemeSrc = ''
if (Test-Path -LiteralPath $uiThemePath) { $uiThemeSrc = [System.IO.File]::ReadAllText($uiThemePath, [System.Text.Encoding]::UTF8) }
$lineCount = ($scriptText -split "`r?`n").Count

$banner = @"
================================================================================
            FV清理工具箱（FV Cleanup Toolbox） v6.0.0 · Edizione Italiana
                       完整源代码（带功能注释）文本版
================================================================================
开发设计者：jiang mengfan（蒋梦梵）
开源许可  ：GNU Affero General Public License v3.0（AGPL-3.0 / APLv3）
            可自由使用、修改、分发（含商业场景）；分发衍生版本或将修改版本作为
            网络服务对外提供时，必须公开全部源代码并继续使用 AGPL-3.0；
            不允许闭源、私有化后商用；本软件按原样提供，不附带任何担保。
            协议原文：https://www.gnu.org/licenses/agpl-3.0.html
构建信息  ：Windows PowerShell 主脚本($lineCount 行，内含 FvUi 磨砂界面组件)
            + C# 内嵌启动器 + 图标生成器 + FvUiTheme.cs 界面组件库
            本文件同时内嵌进 exe，程序启动时输出到资料文件夹的「完整源代码_开源.txt」
生成时间  ：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')

【源代码文件结构说明】
  第一部分：FV清理工具箱.ps1 —— 主程序全部源代码（PowerShell + WinForms + 内嵌 FvUi 组件）
      - 一、全局变量与基础环境      加载 WinForms/压缩库、启用 TLS 1.2、AGPL-3.0 官方原文
      - 二、通用小工具函数          错误日志（按需创建日志子文件夹）、大小格式化、
                                   UTF-8 写文件、按需创建子文件夹、确认弹窗（默认否）、
                                   CIM 安全查询、TCP 端口探测、静默后台命令、统一 HTTP 请求
      - 三、数据目录/介绍文档/配置    启动只生成一个主文件夹“FV清理工具箱资料”，写入
                                   开源协议声明.txt、脚本须知.txt、完整源代码_开源.txt、
                                   01~04 文档、License.txt（AGPL-3.0 官方原文）、config.json；
                                   「报告」「日志」子文件夹按实际运行按需创建
      - 四、日志/进度/报告函数      深色磨砂日志区配色映射、进度条、状态栏、TXT 报告保存、
                                   纯 .NET 生成 XLSX
      - 五、检测模块                系统概况、磁盘与U盘、网络与安全、系统优化(只读)、接口与端口
      - 六、天气与 IP 定位           ipwho.is → ip-api.com → myip.ipip.net 多接口回退；
                                   wttr.in 实时天气 JSON 解析
      - 七、清理模块                清理项定义、大小统计、目录安全删除（保护本工具目录）、
                                   火绒风格清理清单窗口（自选+统计+二次确认）
      - 八、更新检查                仅联机检查系统/驱动更新，不自动安装
      - 九、界面构建与交互          意式磨砂玻璃界面：FvUi 组件库（运行时 Add-Type 编译）、
                                   主页（大圆按钮居中+左右快捷功能+管理员模式入口）、工具页、
                                   系统信息弹窗、天气弹窗、报告管理、清理弹窗、忙碌锁
      - 十、业务流程                单模块检测、一键全检（TXT+XLSX+打开报告目录）
      - 十一、应用初始化            单实例互斥锁、当前权限直接启动、可选提权重启
      - 十二、自检模式              -SelfTest 静默验证核心功能，结果写入 自检结果.txt
      - 十三、入口                  解析参数、初始化 FvUi 组件、启动界面并释放互斥锁

  第二部分：启动器模板.cs —— C# 外层启动器（编译后成为 FV清理工具箱.exe）
      将 PowerShell 主脚本与完整源代码文本分别 GZip 压缩后以 Base64 内嵌，
      运行时在内存解压：脚本交由系统自带 Windows PowerShell 5.1 引擎（STA 线程）
      执行，完整源代码传入运行空间供启动时写出「完整源代码_开源.txt」，无需外部文件。
      同时写入程序集版本/产品/版权信息，传递 exe 路径与命令行参数。

  第三部分：IconBuilder.cs —— 图标生成器（附：图标制作源码）
      裁剪花卉底图、绘制“FV”与“jiang mengfan FV”，圆角与渐变；
      LSB 像素微调整（蓝通道最低位）隐写签名；
      写入 PNG iTXt 底层元数据（Author/Copyright/Signature/License 等）；
      输出多分辨率 ICO（16/32/48/64/128/256）。

  第四部分：FvUiTheme.cs —— 意式磨砂玻璃界面组件库源码（已内嵌于第一部分主脚本）
      深祖母绿渐变背景、金箔光晕、教堂玫瑰窗线稿、织锦暗纹、金线画框；
      磨砂玻璃卡片 / 按钮 / 大圆按钮 / 进度条 / 意式主标题。

【构建方法】
  运行 源码\构建.ps1，即可重新生成 FV清理工具箱.exe 与本源代码文本。

--------------------------------------------------------------------------------
                         第一部分：FV清理工具箱.ps1 完整源代码
--------------------------------------------------------------------------------
"@
$all = $banner + "`r`n" + $scriptText + "`r`n`r`n" + ('=' * 80) + "`r`n" + "                            第二部分：启动器模板.cs（C# 启动器）`r`n" + ('=' * 80) + "`r`n`r`n" + $launcherSrc + "`r`n`r`n" + ('=' * 80) + "`r`n" + "                            第三部分：IconBuilder.cs（图标生成器）`r`n" + ('=' * 80) + "`r`n`r`n" + $iconSrc + "`r`n`r`n" + ('=' * 80) + "`r`n" + "                            第四部分：FvUiTheme.cs（意式磨砂玻璃界面组件库）`r`n" + ('=' * 80) + "`r`n`r`n" + $uiThemeSrc
[System.IO.File]::WriteAllText($outTxt, $all, (New-Object System.Text.UTF8Encoding($true)))

# ---------- 3. 内嵌主脚本 + 完整源代码并编译 exe ----------
Write-Host '[2/3] 压缩内嵌主脚本与完整源代码...'
$scriptLiteral = ConvertTo-ChunkedLiteral (ConvertTo-GzipBase64 $scriptText)
$sourceLiteral = ConvertTo-ChunkedLiteral (ConvertTo-GzipBase64 $all)
$template = [System.IO.File]::ReadAllText($tplPath, [System.Text.Encoding]::UTF8)
if ($template.IndexOf('/*__SCRIPT_GZ_B64__*/""') -lt 0) { throw '启动器模板缺少脚本占位符' }
if ($template.IndexOf('/*__FULL_SOURCE_GZ_B64__*/""') -lt 0) { throw '启动器模板缺少完整源代码占位符' }
$programCs = $template.Replace('/*__SCRIPT_GZ_B64__*/""', $scriptLiteral).Replace('/*__FULL_SOURCE_GZ_B64__*/""', $sourceLiteral)
$programPath = Join-Path $workDir 'Program.cs'
[System.IO.File]::WriteAllText($programPath, $programCs, (New-Object System.Text.UTF8Encoding($true)))

# 定位系统自带的 Windows PowerShell 引擎程序集
$sma = $null
$gacDir = Join-Path $env:WINDIR 'Microsoft.NET\assembly\GAC_MSIL\System.Management.Automation'
if (Test-Path -LiteralPath $gacDir) {
    $sma = @(Get-ChildItem -LiteralPath $gacDir -Recurse -Filter 'System.Management.Automation.dll' -ErrorAction SilentlyContinue | Select-Object -First 1)
    if ($sma.Count -gt 0) { $sma = $sma[0].FullName } else { $sma = $null }
}
if (-not $sma) { throw '未找到 System.Management.Automation.dll，无法编译 exe' }

Write-Host '[3/3] 编译 FV清理工具箱.exe ...'
$cscArgs = @(
    '/nologo', '/codepage:65001', '/target:winexe', '/platform:anycpu', '/optimize+',
    "/win32icon:$icoPath",
    "/out:$exePath",
    "/r:$sma",
    '/r:System.dll',
    '/r:System.Windows.Forms.dll',
    $programPath
)
& $csc @cscArgs
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $exePath)) { throw 'csc 编译失败' }

Write-Host ''
Write-Host '构建完成！'
Write-Host ("  EXE    : " + $exePath)
Write-Host ("  源代码 : " + $outTxt)
Write-Host ("  运行时 : 资料文件夹内生成 开源协议声明.txt / 脚本须知.txt / 完整源代码_开源.txt")
Get-Item -LiteralPath $exePath, $outTxt | Select-Object Name, Length, LastWriteTime