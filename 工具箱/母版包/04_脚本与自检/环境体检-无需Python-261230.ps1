# 环境体检（无需 Python 就能跑）- 261230
# 用法：在本文件所在目录打开 PowerShell，运行：
#   powershell -ExecutionPolicy Bypass -File .\环境体检-无需Python-261230.ps1
# 只检查、不安装、不改任何文件；最后给出缺什么和怎么办。

$ErrorActionPreference = 'SilentlyContinue'

Write-Output '=== AI 助理运行环境体检（只查不改） ==='
Write-Output ("1) 系统：" + [System.Environment]::OSVersion.VersionString)

$found = $false
$pyExe = $null
$pyPre = @()
$pyVer = $null
$verOk = $false

foreach ($c in @(@{ Exe = 'python'; Pre = @() }, @{ Exe = 'py'; Pre = @('-3') })) {
    $cmd = Get-Command $c.Exe -ErrorAction SilentlyContinue
    if ($null -eq $cmd) { continue }
    $out = & $cmd.Source @($c.Pre) '--version' 2>&1
    $text = ($out | Out-String).Trim()
    if ($LASTEXITCODE -eq 0 -and $text -match 'Python\s+(\d+)\.(\d+)') {
        $found = $true
        $pyExe = $cmd.Source
        $pyPre = $c.Pre
        $pyVer = $text
        $maj = [int]$Matches[1]
        $min = [int]$Matches[2]
        $verOk = ($maj -gt 3) -or ($maj -eq 3 -and $min -ge 10)
        break
    }
}

if (-not $found) {
    Write-Output '2) Python：没找到（不合格，需要 3.10 或更高）'
    Write-Output '   怎么办：按《环境与依赖说明-261230.md》第三节；不会装或没权限就只用手工路线（骨架目录整拷、模板手填）。'
    Write-Output '=== 体检结论：缺 Python，其余项待补装后再查 ==='
    exit 1
}

if ($verOk) {
    Write-Output ("2) Python：{0}（合格，3.10 以上）" -f $pyVer)
} else {
    Write-Output ("2) Python：{0}（不合格，版本低于 3.10，请装 3.10 以上）" -f $pyVer)
}

$oxOut = & $pyExe @($pyPre) '-c' 'import openpyxl; print(openpyxl.__version__)' 2>&1
$oxText = ($oxOut | Out-String).Trim()
$oxOk = ($LASTEXITCODE -eq 0 -and $oxText -match '^\d+\.\d+')
if ($oxOk) {
    Write-Output ("3) openpyxl：{0}（合格）" -f $oxText)
} else {
    Write-Output '3) openpyxl：没装（不合格，读不了 xlsx）'
    Write-Output '   怎么办：命令行运行 python -m pip install openpyxl；装完重开窗口再查一次。'
}

if ($verOk -and $oxOk) {
    Write-Output '=== 体检结论：Python 和 openpyxl 齐了，可以建骨架、跑自检 ==='
    exit 0
}

Write-Output '=== 体检结论：有缺项，按上面提示补齐后再查；补齐前不要跑建骨架和自检脚本 ==='
exit 1