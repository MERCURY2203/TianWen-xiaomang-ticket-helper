<#
.SYNOPSIS
    注册 Windows 任务计划程序，在开售前自动于当前已登录用户的交互桌面启动购票助手。

.DESCRIPTION
    - 严格按带时区的北京时间 (UTC+8) 自动换算为本机本地时间（例如 PST UTC-8）。
    - 仅在当前用户已登录的交互桌面运行 (LogonType = Interactive)，不会在后台 Session 0 盲跑。
    - 默认在开售前 15 分钟启动（北京时间 17:45:00），以便覆盖启动自检、T-10 分钟自检和 T-1 分钟自检。

.EXAMPLE
    .\register_task.ps1
    .\register_task.ps1 -DryRun
    .\register_task.ps1 -Unregister
#>

[CmdletBinding()]
param(
    [string]$TaskName = "XiaomangTicketHelper",
    [string]$ConfigPath = "",
    [string]$SaleTimeIso = "",
    [int]$LeadMinutes = 15,
    [switch]$DryRun,
    [switch]$Unregister
)

$ErrorActionPreference = "Stop"

if ($Unregister) {
    $existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($existing) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Host "[OK] 已删除计划任务: $TaskName" -ForegroundColor Green
    } else {
        Write-Host "[INFO] 计划任务不存在: $TaskName" -ForegroundColor Yellow
    }
    exit 0
}

$ScriptDir = $PSScriptRoot
$MainPy = Join-Path $ScriptDir "main.py"
if (-not (Test-Path $MainPy)) {
    throw "未找到 main.py: $MainPy"
}
if (-not $ConfigPath) {
    $ConfigPath = Join-Path $ScriptDir "config.yaml"
}
if (-not $SaleTimeIso) {
    if (-not (Test-Path $ConfigPath)) {
        throw "未指定 -SaleTimeIso 且未找到配置文件: $ConfigPath"
    }
    $match = Select-String -Path $ConfigPath -Pattern 'sale_start_time:\s*"([^"]+)"' | Select-Object -First 1
    if (-not $match) {
        $match = Select-String -Path $ConfigPath -Pattern "sale_start_time:\s*'([^']+)'" | Select-Object -First 1
    }
    if (-not $match) {
        throw "无法从 $ConfigPath 解析 sale_start_time，请先运行 --setup 或通过 -SaleTimeIso 手动指定。"
    }
    $SaleTimeIso = $match.Matches[0].Groups[1].Value
    Write-Host "[INFO] 已自动从 config.yaml 读取开售时间: $SaleTimeIso" -ForegroundColor Cyan
}

$VenvPython = Join-Path $ScriptDir ".venv\Scripts\python.exe"
if (Test-Path $VenvPython) {
    $PythonExe = $VenvPython
} else {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if (-not $cmd) {
        throw "未找到 Python 可执行文件，请先安装 Python 或创建 .venv 虚拟环境。"
    }
    $PythonExe = $cmd.Source
}

# 若未显式写时区偏移，默认按北京时间 (+08:00) 解析并自动换算为当前电脑本地时间
$NormalizedSaleTime = $SaleTimeIso.Trim().Replace("/", "-")
if ($NormalizedSaleTime -match '^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}$') {
    $NormalizedSaleTime = $NormalizedSaleTime.Replace(" ", "T") + ":00+08:00"
} elseif ($NormalizedSaleTime -match '^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}$') {
    $NormalizedSaleTime = $NormalizedSaleTime.Replace(" ", "T") + "+08:00"
} elseif ($NormalizedSaleTime -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$') {
    $NormalizedSaleTime = $NormalizedSaleTime + "+08:00"
}
$SaleDto = [System.DateTimeOffset]::Parse($NormalizedSaleTime)
$StartDto = $SaleDto.AddMinutes(-$LeadMinutes)
$LocalStartTime = $StartDto.LocalDateTime

if ($LocalStartTime -le (Get-Date)) {
    Write-Warning "计算得到的本地触发时间 ($LocalStartTime) 已早于当前时间，任务注册后不会自动触发，请检查系统时间或使用 python main.py --arm 手动启动。"
}

$ArgsList = "`"$MainPy`" --arm"
if ($DryRun) {
    $ArgsList = "$ArgsList --dry-run"
}

$Action = New-ScheduledTaskAction `
    -Execute $PythonExe `
    -Argument $ArgsList `
    -WorkingDirectory $ScriptDir

$Trigger = New-ScheduledTaskTrigger -Once -At $LocalStartTime

# 关键：LogonType Interactive 确保仅运行于当前用户已登录的交互桌面
$CurrentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
$Principal = New-ScheduledTaskPrincipal `
    -UserId $CurrentUser `
    -LogonType Interactive `
    -RunLevel Limited

$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -WakeToRun `
    -StartWhenAvailable:$false `
    -ExecutionTimeLimit (New-TimeSpan -Hours 2)

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $Action `
    -Trigger $Trigger `
    -Principal $Principal `
    -Settings $Settings `
    -Description "小芒电商 2026上海动漫文化博览会个人购票助手（仅前台交互桌面运行，到达待支付页自动停止）" `
    -Force | Out-Null

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "[OK] Windows 计划任务注册成功！" -ForegroundColor Green
Write-Host "任务名称       : $TaskName"
Write-Host "运行用户       : $CurrentUser (仅已登录交互桌面)"
Write-Host "Python 路径    : $PythonExe"
Write-Host "启动参数       : $ArgsList"
Write-Host "目标开售(北京) : $($SaleDto.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Host "计划启动(北京) : $($StartDto.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Host "计划启动(本机) : $($LocalStartTime.ToString('yyyy-MM-dd HH:mm:ss')) (当前本机时区)"
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "提示: 计划任务无法解锁锁屏界面，请确保开售前电脑已登录、未锁屏，且微信小芒小程序窗口已打开可见。" -ForegroundColor Yellow
