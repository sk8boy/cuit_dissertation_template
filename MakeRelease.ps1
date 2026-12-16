<#
.SYNOPSIS
    一键发布脚本 - 自动化 README「版本发布流程」中提交、打标签、双远端推送三步
.DESCRIPTION
    Release 的创建完全交给 GitHub Actions 流水线（GitHub 与 Gitee 两侧同步发布并上传产物），
    本脚本不直接调用任何平台 API，因此不需要任何令牌环境变量。
    1. 前置核对：确定目标版本（-Version 缺省时从 Version.txt 读取）、Version.txt / CUITMacro.bas 版本常量与其一致、Release 产物已生成、origin / gitee 双远端存在
    2. 自动提交：工作区存在修改或新增文件时，git add -A 全部暂存并提交（.gitignore 规则自动生效），
       提交信息默认为 "release: vX.Y.Z"，可用 -Message 覆盖；工作区干净则跳过本步
    3. 创建标签：注释标签 vX.Y.Z，已存在则跳过（支持重跑）
    4. 推送：分支 + 标签推到 origin（标签到达即触发流水线），再推分支到 gitee 补齐代码
.NOTES
    前提：标签推送到 GitHub 后由流水线负责发 Release，故 GitHub 仓库需已配置 GITEE_TOKEN secret；
    若 GitHub Actions 不可用，本脚本无法替代流水线创建 Release。
    推送依赖已配好的 GitHub SSH over 443 通道（~/.ssh/config 中 HostName ssh.github.com）。
#>
param(
    [string]$Version = "", # 例如 "v2.0.0"（也接受 "2.0.0"，自动规范前缀 v，不会重复叠加）；缺省时取 Version.txt 里的版本号
    [string]$TargetBranch = "", # 缺省为当前分支
    [string]$Message = "" # 缺省为 "release: vX.Y.Z"
)

$ErrorActionPreference = 'Stop'

$VersionFile = ".\Version.txt"
$MacroBas = ".\Source\VBAProject\CUITMacro.bas"
# 按 Build.ps1 的产物命名规则拼出 DOTM 路径；没构建就发版会在这里拦住，
# 而不是等到流水线的 "Locate build artifact" 步才失败
$ProjectCNName = "成都信息工程大学硕士学位论文模板"

$Owner = "sk8boy"
$Repo = "cuit_dissertation_template"
$GiteeOwner = "tiejunwang"
$GiteeRepo = "cuit_dissertation_template"

function Fail([string]$msg) {
    Write-Host "❌ $msg" -ForegroundColor Red
    exit 1
}
function Step([string]$msg) {
    Write-Host "`n>> $msg" -ForegroundColor Cyan
}
function Invoke-GitChecked([string]$desc, [string[]]$gitArgs) {
    & git @gitArgs
    if ($LASTEXITCODE -ne 0) { Fail $desc }
}

# ---------- 步骤 0: 确定目标版本 ----------
# 未显式传 -Version 时，直接用 Version.txt（即 Build.ps1 刚构建出来的那个版本），
# 日常发版因此只需 .\MakeRelease.ps1 一条命令；Version.txt 为裸版本号，前缀 v 由下方归一化补上。
if (-not $Version) {
    if (-not (Test-Path $VersionFile)) { Fail "未指定 -Version，且找不到 $VersionFile" }
    $Version = (Get-Content $VersionFile -Raw).Trim()
    if (-not $Version) { Fail "$VersionFile 内容为空，无法确定发布版本，请显式传入 -Version" }
    Write-Host "未指定 -Version，从 $VersionFile 读取到 $Version"
}

# 归一化版本号：去掉开头的 v/V 后统一加单个 v，避免 vv2.1.0 这类拼接错误
$Version = "v" + ($Version -replace '^[vV]+', '')
$BareVersion = $Version.Substring(1)
$AssetPath = ".\Release\$ProjectCNName${Version}.dotm"

# ---------- 步骤 1: 前置核对 ----------
Step "步骤 1: 前置核对（目标版本 $Version）"

$remotes = @(git remote)
if ($LASTEXITCODE -ne 0) { Fail "当前目录不是 Git 仓库" }
foreach ($r in @('origin', 'gitee')) {
    if ($remotes -notcontains $r) { Fail "缺少远端 $r，请先 git remote add 配置" }
}

# Git 身份（创建提交与注释标签都需要）
if (-not (git config user.email)) { Fail "未配置 git user.email，无法创建提交和注释标签" }

if (-not (Test-Path $VersionFile)) { Fail "找不到 $VersionFile" }
$curVersion = (Get-Content $VersionFile -Raw).Trim()
if ($curVersion -ne $BareVersion) {
    Fail "Version.txt（$curVersion）与目标版本（$BareVersion）不一致，请先运行 Build.ps1 或修正 -Version 参数"
}
$basHit = Select-String -Path $MacroBas -Pattern ('Const Version = "' + [regex]::Escape($Version) + '"') -Encoding default
if (-not $basHit) { Fail "CUITMacro.bas 中的 Const Version 不是 $Version，请先运行 Build.ps1" }
if (-not (Test-Path $AssetPath)) { Fail "找不到构建产物 $AssetPath，请先运行 Build.ps1" }
Write-Host "✅ 前置核对通过" -ForegroundColor Green

# ---------- 步骤 2: 自动提交工作区改动 ----------
Step "步骤 2: 检查工作区改动"
$dirty = git status --porcelain
if ($LASTEXITCODE -ne 0) { Fail "git status 执行失败" }
if ($dirty) {
    if (-not $Message) { $Message = "release: $Version" }
    Write-Host "检测到以下改动，将全部提交：
$($dirty -join [Environment]::NewLine)"
    Invoke-GitChecked "git add -A 失败" @('add', '-A')
    Invoke-GitChecked "git commit 失败" @('commit', '-m', $Message)
    Write-Host "✅ 已提交：$Message" -ForegroundColor Green
}
else {
    Write-Host "工作区干净，跳过提交，直接打标签" -ForegroundColor Yellow
}

# ---------- 步骤 3: 创建标签（幂等） ----------
Step "步骤 3: 创建 Git 标签 $Version"
if (git tag -l $Version) {
    Write-Host "标签 $Version 已存在，跳过创建" -ForegroundColor Yellow
}
else {
    Invoke-GitChecked "创建标签失败" @('tag', '-a', $Version, '-m', "Release $Version")
}

# ---------- 步骤 4: 推送双远端 ----------
if (-not $TargetBranch) {
    $TargetBranch = (git rev-parse --abbrev-ref HEAD).Trim()
    if ($LASTEXITCODE -ne 0 -or -not $TargetBranch) { Fail "无法确定当前分支，请用 -TargetBranch 指定" }
}
Step "步骤 4: 推送 $TargetBranch 与 $Version 到 origin / gitee"
Invoke-GitChecked "推送到 origin 失败（检查 GitHub SSH 443 通道）" @('push', 'origin', $TargetBranch, $Version)
Invoke-GitChecked "推送到 gitee 失败" @('push', 'gitee', $TargetBranch)
Write-Host "✅ 双远端推送完成，流水线已触发" -ForegroundColor Green

# ---------- 步骤 5: 验证清单 ----------
Step "发版推送完成，请验证："
Write-Host "  1) Actions: https://github.com/$Owner/$Repo/actions（流水线将创建两侧 Release 并上传产物）"
Write-Host "  2) GitHub : https://github.com/$Owner/$Repo/releases/tag/$Version"
Write-Host "  3) Gitee  : https://gitee.com/$GiteeOwner/$GiteeRepo/releases/tag/$Version"

Write-Host "`n🎉 发布流程已移交流水线，等待运行结果即可！" -ForegroundColor Magenta
