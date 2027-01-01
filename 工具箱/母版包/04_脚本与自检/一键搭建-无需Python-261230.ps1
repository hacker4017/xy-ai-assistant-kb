# 一键搭建（无需 Python）- 261230
# 用途：把母版包的目录骨架、表格模板、文档模板、通用规则和确认闸一次性复制到新助理目录。
# 用法：powershell -ExecutionPolicy Bypass -File .\04_脚本与自检\一键搭建-无需Python-261230.ps1 -目标目录 "D:\我的AI助理"
# 说明：只复制、不覆盖已有目录、不改母版包、不装任何软件；若本机有 Python + openpyxl 会顺带跑自检。

param(
    [string]$目标目录 = ''
)

$ErrorActionPreference = 'Stop'
$pkg = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path -LiteralPath (Join-Path $pkg '01_目录骨架'))) {
    Write-Output "失败：找不到母版包目录结构，请确认本脚本在母版包的 04_脚本与自检 文件夹里。"
    exit 1
}

# 1. 定目标目录（不覆盖已有目录）
$base = $目标目录
if ([string]::IsNullOrWhiteSpace($base)) {
    if (Test-Path -LiteralPath 'D:\') { $base = 'D:\我的AI助理' }
    else { $base = Join-Path ([Environment]::GetFolderPath('MyDocuments')) '设备管理助理' }
}
$base = $base.TrimEnd('\')
$target = $base
if (Test-Path -LiteralPath $target) { $target = $base + '-' + (Get-Date -Format 'yyMMdd-HHmm') }

try {
    New-Item -ItemType Directory -Path $target -Force | Out-Null
} catch {
    $base = Join-Path ([Environment]::GetFolderPath('MyDocuments')) '设备管理助理'
    $target = $base
    if (Test-Path -LiteralPath $target) { $target = $base + '-' + (Get-Date -Format 'yyMMdd-HHmm') }
    New-Item -ItemType Directory -Path $target -Force | Out-Null
    Write-Output "提示：原目录不可写，已改到文档目录。"
}

# 2. 复制目录骨架
Copy-Item -Path (Join-Path $pkg '01_目录骨架\*') -Destination $target -Recurse -Force

# 3. 复制模板和规则说明到 00_模板
$tpl = Join-Path $target '00_模板'
New-Item -ItemType Directory -Path $tpl -Force | Out-Null
$tableSrc = Join-Path $pkg '02_表格空模板'
$tableFiles = Get-ChildItem -LiteralPath $tableSrc -File | Where-Object { $_.Name -notmatch '\.bak_' -and $_.Name -notmatch '^~\$' }
foreach ($f in $tableFiles) { Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $tpl $f.Name) -Force }

$docSrc = Join-Path $pkg '03_文档空模板'
$docFiles = Get-ChildItem -LiteralPath $docSrc -File | Where-Object { $_.Name -notmatch '\.bak_' -and $_.Name -notmatch '^~\$' }
foreach ($f in $docFiles) { Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $tpl $f.Name) -Force }

$rootDocs = @(
    '岗位通用规则-261230.md',
    '日常运转手册-261230.md',
    '环境与依赖说明-261230.md',
    'AI岗位助理通用搭建方法-261230.md',
    '一键开工卡-261230.md'
)
$copiedDocs = 0
foreach ($name in $rootDocs) {
    $src = Join-Path $pkg $name
    if (Test-Path -LiteralPath $src) {
        Copy-Item -LiteralPath $src -Destination (Join-Path $tpl $name) -Force
        $copiedDocs++
    }
}

# 4. 确认闸单独复制一份并改名
$gateSrc = Join-Path $tableSrc '统一人工确认闸-空模板-261230.xlsx'
$gateDir = Join-Path $target '15_资料清分\03_人工确认闸'
$gateName = '统一人工确认闸-' + (Get-Date -Format 'yyMMdd') + '.xlsx'
if (Test-Path -LiteralPath $gateSrc) {
    Copy-Item -LiteralPath $gateSrc -Destination (Join-Path $gateDir $gateName) -Force
}

# 5. 核对目录是否齐全
$srcSkel = Join-Path $pkg '01_目录骨架'
$srcDirs = Get-ChildItem -LiteralPath $srcSkel -Recurse -Directory
$missing = @()
foreach ($d in $srcDirs) {
    $rel = $d.FullName.Substring($srcSkel.Length).TrimStart('\')
    if (-not (Test-Path -LiteralPath (Join-Path $target $rel))) { $missing += $rel }
}

Write-Output '=== 一键搭建结果 ==='
Write-Output ("结果目录=" + $target)
Write-Output ("1) 目录骨架：" + ($srcDirs.Count - $missing.Count) + "/" + $srcDirs.Count + " 齐" + $(if ($missing.Count -gt 0) { '；缺：' + ($missing -join '、') } else { '' }))
Write-Output ("2) 00_模板 表格：" + (@($tableFiles).Count) + " 份；文档空模板：" + (@($docFiles).Count) + " 份；规则与说明：" + $copiedDocs + " 份")
if (Test-Path -LiteralPath (Join-Path $gateDir $gateName)) {
    Write-Output ("3) 确认闸已放到 15_资料清分\03_人工确认闸\" + $gateName)
} else {
    Write-Output '3) 确认闸复制失败，请手工从 02_表格空模板 复制到 15_资料清分\03_人工确认闸\'
}

# 6. 有 Python 就顺带自检，没有就如实说明
$pyExe = $null
$pyPre = @()
$cmd = Get-Command python -ErrorAction SilentlyContinue
if ($null -ne $cmd) { $pyExe = $cmd.Source }
else {
    $cmd = Get-Command py -ErrorAction SilentlyContinue
    if ($null -ne $cmd) { $pyExe = $cmd.Source; $pyPre = @('-3') }
}

if ($null -ne $pyExe) {
    $checkScript = Join-Path $pkg '04_脚本与自检\自检与建骨架脚本-通用-261230.py'
    Write-Output '4) 检测到 Python，开始自动自检：'
    $out = & $pyExe @($pyPre) $checkScript '--自检' $target 2>&1
    $code = $LASTEXITCODE
    foreach ($line in $out) { Write-Output ([string]$line) }
    if ($code -eq 0) { Write-Output '自检结论：通过' }
    else { Write-Output '自检结论：未通过（看上面提示；若缺 openpyxl，运行 python -m pip install openpyxl；不影响手工使用模板）' }
} else {
    Write-Output '4) 本机没检测到 Python：骨架和模板已复制完成，自动自检未运行；不影响按模板手工运转，装好 Python + openpyxl 后可再跑自检。'
}

if ($missing.Count -gt 0 -or -not (Test-Path -LiteralPath (Join-Path $gateDir $gateName))) { exit 1 }
exit 0