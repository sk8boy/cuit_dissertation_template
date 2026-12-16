<#
.SYNOPSIS
    Word 模板打包脚本 - 将 Ribbon XML、VBA 代码等资源打包成 DOTM 文件
.DESCRIPTION
    此脚本将以下组件打包成 Word 模板 (.dotm) 文件:
    - CustomUI (Ribbon XML 和图像)
    - VBA 代码 (从 .bas 文件)
    - 文档模板本身 (.dotx)
.NOTES
    版本: 1.0
    作者: 王铁军
    日期: $(Get-Date -Format "yyyy-MM-dd")
#>

# 参数定义
param (
    [string]$ProjectName = "cuit_dissertation_template",
    [string]$ProjectCNName = "成都信息工程大学硕士学位论文模板",
    [string]$OutputPath = ".\Release",
    [string]$SourcePath = ".\Source",
    [string]$DocumentPath = ".\Documents",
    [switch]$CleanBeforeBuild,
    # 跳过构建环境检查（WPS / Word 进程判定），仅供沙箱测试或 CI 等无需 Word COM 的场景使用
    [switch]$SkipEnvCheck,
    # 版本升级开关（互斥）：-Major / -Minor / -Patch，均不传时默认 patch +1
    [switch]$Major,
    [switch]$Minor,
    [switch]$Patch
)

# 版本升级开关互斥校验
if (($Major -and $Minor) -or ($Major -and $Patch) -or ($Minor -and $Patch)) {
    Write-Error "-Major、-Minor、-Patch 不能同时指定，请只保留一个。"
    exit 1
}

# 0. 构建环境检查：WPS 主程序必须退出，Microsoft Word 必须已启动
# 原因：WPS 会抢注 Word.Application COM ProgID，导致 makeVBAProjectFile.py 连接到的不是真 Word；
# 而已在运行的真 Word 会被优先连上（GetActiveObject 优先），从而绕开这个劫持。
# 只拦截 wps/wpp/et 这几个会参与 Word.Application 自动化的套件主程序；
# wpscloudsvr 之类自启动后台服务不注册 ROT，不作拦截（否则每次构建都会被误拦）。
function Test-BuildEnvironment {
    $wpsNames = @('wps', 'wpp', 'et', 'wpsoffice')
    $wpsProcs = @(Get-Process -Name $wpsNames -ErrorAction SilentlyContinue)
    if ($wpsProcs) {
        Write-Host "❌ 检测到 WPS 主程序仍在运行，请先彻底退出（含系统托盘图标）：" -ForegroundColor Red
        $wpsProcs | ForEach-Object { Write-Host "    $($_.ProcessName) (PID $($_.Id))" -ForegroundColor Red }
        exit 1
    }
    $wpsBackground = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
            $_.ProcessName -like 'wps*' -or $_.ProcessName -in @('ksolaunch', 'kdesk')
        })
    if ($wpsBackground) {
        Write-Host "提示: 存在 WPS 后台进程（$(($wpsBackground | ForEach-Object ProcessName) -join ', ')），不影响构建" -ForegroundColor Yellow
    }

    if (-not (Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
        Write-Host "Microsoft Word 未运行，尝试启动..."

        # 从注册表 App Paths 定位 WINWORD.EXE，失败时回退到常见安装路径
        $winwordExe = $null
        foreach ($reg in @(
                'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\winword.exe',
                'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\winword.exe')) {
            $candidate = (Get-ItemProperty -Path $reg -ErrorAction SilentlyContinue).'(default)'
            if ($candidate -and (Test-Path $candidate)) { $winwordExe = $candidate; break }
        }
        if (-not $winwordExe) {
            foreach ($candidate in @(
                    "$env:ProgramFiles\Microsoft Office\root\Office16\WINWORD.EXE",
                    "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\WINWORD.EXE")) {
                if (Test-Path $candidate) { $winwordExe = $candidate; break }
            }
        }
        # 路径指向 WPS 时视为未安装真 Word，避免把劫持者当成检查通过
        if ($winwordExe -and $winwordExe -match 'WPS') { $winwordExe = $null }

        if ($winwordExe) {
            Start-Process -FilePath $winwordExe
            # 轮询等待 Word 进程出现，最长 15 秒
            $deadline = (Get-Date).AddSeconds(15)
            while ((Get-Date) -lt $deadline -and -not (Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
                Start-Sleep -Milliseconds 500
            }
        }

        if (-not (Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
            Write-Host "❌ 未能启动 Microsoft Word，请手动启动并保持打开后重试。" -ForegroundColor Red
            exit 1
        }
    }

    # 确认能通过 COM 连到真 Word：进程存在不等于已把自己注册进 ROT，
    # 而 PowerShell 7 没有 [Marshal]::GetActiveObject，只能借配套 venv 里的 python 直接探测。
    # 同时校验 Path，避免连到 WPS 伪装注册的实例（WPS 路径也含 "Office"，靠 "Microsoft Office" + 不含 "WPS" 区分）。
    $comProbe = "import sys, win32com.client as wc; p = wc.GetActiveObject('Word.Application').Path.lower(); sys.exit(0 if ('microsoft office' in p and 'wps' not in p) else 2)"
    $comReady = $false
    $lastProbe = ''
    $readyDeadline = (Get-Date).AddSeconds(20)
    while (-not $comReady) {
        $lastProbe = (& ./.venv/Scripts/python.exe -c $comProbe 2>&1 | Out-String).Trim()
        if ($LASTEXITCODE -eq 0) { $comReady = $true; break }
        if ((Get-Date) -ge $readyDeadline) { break }
        Start-Sleep -Milliseconds 500
    }
    if (-not $comReady) {
        Write-Host "❌ 等待 20 秒仍无法通过 COM 连接到 Microsoft Word。" -ForegroundColor Red
        if ($lastProbe) { Write-Host "   探测输出: $lastProbe" -ForegroundColor Red }
        Write-Host "   请确认 Microsoft Word 正在运行，且 WPS 主程序已彻底退出。" -ForegroundColor Red
        exit 1
    }
    Write-Host "✅ 构建环境检查通过（WPS 主程序未运行，Word 已可被 COM 连接）" -ForegroundColor Green
}

if ($SkipEnvCheck) {
    Write-Host "⚠️ 已按 -SkipEnvCheck 跳过构建环境检查" -ForegroundColor Yellow
}
else {
    Test-BuildEnvironment
}

# # 设置输出编码为 UTF-8
# $OutputEncoding = [System.Text.Encoding]::UTF8
# # 设置控制台输入输出编码为UTF-8
# [Console]::InputEncoding = [System.Text.Encoding]::UTF8
# [Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# # 设置PowerShell默认编码为UTF-8
# $PSDefaultParameterValues['*:Encoding'] = 'utf8'

# 创建必要的目录
$null = New-Item -ItemType Directory -Path $OutputPath -Force
$tempDir = Join-Path $env:TEMP "WordTemplateBuild"
$tempDotmPath = Join-Path $tempDir "$ProjectName.dotm"

# 清理之前的构建
if ($CleanBeforeBuild) {
    Write-Host "清理之前的构建文件..."
    Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    # Remove-Item -Path (Join-Path $OutputPath "$ProjectName.dotm") -Force -ErrorAction SilentlyContinue
}
# 创建临时目录
$null = New-Item -ItemType Directory -Path $tempDir -Force

# 1. 处理主模板文件
$dotmPath = Join-Path $DocumentPath "$ProjectName.dotm"
if (Test-Path $dotmPath) {
    # 复制 .dotm 到临时目录并重命名为 .zip
    $tempZipPath = Join-Path $tempDir "$ProjectName.zip"
    Copy-Item $dotmPath $tempZipPath
    # 解压 ZIP 文件
    Expand-Archive -Path $tempZipPath -DestinationPath $tempDotmPath -Force
    # 删除 ZIP 文件
    Remove-Item -Path $tempZipPath -Recurse -Force -ErrorAction Stop
}
else {
    Write-Error "找不到主模板文件: $dotmPath"
    exit 1
}

# 2. 添加 CustomUI (Ribbon XML)
$customUIPath = Join-Path $SourcePath "CustomUI"
if (Test-Path $customUIPath) {
    Write-Host "添加 CustomUI 组件..."
    
    $customUITargetPath = Join-Path $tempDotmPath "customUI"
    # 删除原dotm文件中自带的 customUI 目录
    Remove-Item -Path $customUITargetPath -Recurse -Force -ErrorAction Ignore

    # 创建一个空的 customUI 目录
    $null = New-Item -ItemType Directory -Path $customUITargetPath -Force
    # 复制 Source \ CustomUI 目录下所有文件到空的 customUI 目录
    Copy-Item -Path "$customUIPath\*" -Destination $customUITargetPath -Recurse -Force
}

# 3. 添加 VBA 项目

# 初始化 version.txt
$versionFile = ".\Version.txt"
$utf8NoBom = New-Object System.Text.UTF8Encoding $false
if (-not (Test-Path $versionFile)) {
    $newVersion = "1.0.0"
    [System.IO.File]::WriteAllText($versionFile, "$newVersion`r`n", $utf8NoBom)
}
else {
    $versionRaw = [System.IO.File]::ReadAllText($versionFile)
    $version = $versionRaw.Trim()
    # 拆分版本号（Major.Minor.Patch）
    $versionParts = $version.Split('.')
    $majorNum = [int]$versionParts[0]
    $minorNum = [int]$versionParts[1]
    $patchNum = [int]$versionParts[2]
    # 按开关升级对应位并清零低位；默认（不传开关）patch +1
    if ($Major) {
        $newVersion = "$($majorNum + 1).0.0"
    }
    elseif ($Minor) {
        $newVersion = "$majorNum.$($minorNum + 1).0"
    }
    else {
        $newVersion = "$majorNum.$minorNum.$($patchNum + 1)"
    }

    # 更新 version.txt（UTF-8 无 BOM + CRLF）
    [System.IO.File]::WriteAllText($versionFile, "$newVersion`r`n", $utf8NoBom)
}

$vbaPath = Join-Path $SourcePath "VBAProject"
if (Test-Path $vbaPath) {
    Write-Host "添加 VBA 组件..."

    # 3.1 拼接 Python 脚本路径（与 ps1 同目录）
    $pyScript = Join-Path $PSScriptRoot "makeVBAProjectFile.py"

    if (-not (Test-Path $pyScript)) {
        Write-Error "未找到配套 Python 脚本：$pyScript"
        exit 1
    }

    # 3.2 调用 Python 提取 vbaProject.bin
    $vbaProjectFile = Join-Path $vbaPath "vbaProject.bin"

    # 快照 CUITMacro.bas 原始字节：makeVBAProjectFile.py 的 update_version() 会先改写其中的
    # Const Version，若随后的 COM 步骤失败必须一并回退，否则留下“版本号已升、产物未生成”的脏状态。
    # 用字节级读写而非文本读写，避免破坏 .bas 的 GBK 编码与 CRLF 换行（.gitattributes 标为 -text）。
    $macroBas = Join-Path $vbaPath "CUITMacro.bas"
    $basBackup = $null
    if (Test-Path $macroBas) {
        $basBackup = [System.IO.File]::ReadAllBytes($macroBas)
    }

    ./.venv/Scripts/python.exe $pyScript
    if (($LASTEXITCODE -eq 0) -and (Test-Path $vbaProjectFile)) {
        Write-Host "提取成功 -> $vbaProjectFile"
    }
    else {
        Write-Error "Python 脚本执行失败，vbaProject.bin 未生成，回滚版本。"
        if (-not [string]::IsNullOrEmpty($newVersion)) {
            if ($versionRaw) {
                # 恢复原始文件内容（含原有换行符）
                [System.IO.File]::WriteAllText($versionFile, $versionRaw, $utf8NoBom)
            }
            else {
                # 本次构建新建的版本文件，回滚时删除
                Remove-Item -Path $versionFile -Force -ErrorAction SilentlyContinue
            }
        }
        if ($null -ne $basBackup) {
            # 回退 Python 已写入 .bas 的版本常量
            [System.IO.File]::WriteAllBytes($macroBas, $basBackup)
            Write-Host "已回滚 $macroBas" -ForegroundColor Yellow
        }
        exit 1
    }
  

    # 这里需要调用 VBA 编译器或使用现有的 vbaProject.bin 文件
    # 这是一个简化版本，假设已经有编译好的 vbaProject.bin
    if (Test-Path $vbaProjectFile) {
        # 目标文件会被存储到 dotm 临时目录下 word/vbaProject.bin
        $vbaProjectPath = Join-Path $tempDotmPath "word" | Join-Path -ChildPath "vbaProject.bin"
        Copy-Item -Path (Join-Path $vbaPath "vbaProject.bin") -Destination $vbaProjectPath -Force
    }
    else {
        Write-Warning "未找到预编译的 vbaProject.bin 文件。VBA 代码将不会包含在模板中"
    }
}

# 4. 重命名为 .dotm 并移动到输出目录
# 重新压缩为 ZIP
Compress-Archive -Path "$tempDotmPath\*" -DestinationPath $tempZipPath -CompressionLevel Optimal -Force
Write-Host "创建最终 DOTM 文件..."
$releaseFileName = "$($ProjectCNName)v$($newVersion).dotm"
Rename-Item -Path $tempZipPath -NewName $releaseFileName -Force
Move-Item -Path (Join-Path $tempDir $releaseFileName) -Destination $OutputPath -Force

Write-Host "构建成功完成! DOTM 文件已保存到: " $(Join-Path $OutputPath $releaseFileName)