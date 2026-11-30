<#
.SYNOPSIS
    一键在 Windows 任务计划程序中注册 IMTask 自动取数上传定时任务。
.EXAMPLE
    .\register_windows_task.ps1 -TaskName "IMTask_Sync_inbox_test_01" -ScriptPath "D:\jobs\run_inbox_test_01.py" -Time "08:15"
#>
param(
    [Parameter(Mandatory=$true)][string]$TaskName,
    [Parameter(Mandatory=$true)][string]$ScriptPath,
    [Parameter(Mandatory=$true)][string]$Time,
    [string]$PythonExe = "python"
)

$ErrorActionPreference = "Stop"
$scriptFile = Get-Item -LiteralPath $ScriptPath
if ($scriptFile.PSIsContainer) { throw "ScriptPath 须指向 Python 脚本文件。" }
if (Test-Path -LiteralPath $PythonExe -PathType Leaf) {
    $pythonPath = (Get-Item -LiteralPath $PythonExe).FullName
} else {
    $python = Get-Command -Name $PythonExe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $python) { throw "找不到 Python，请通过 -PythonExe 提供 python.exe 的绝对路径。" }
    $pythonPath = $python.Path
}

$action = New-ScheduledTaskAction -Execute $pythonPath -Argument "`"$($scriptFile.FullName)`"" -WorkingDirectory $scriptFile.DirectoryName
$trigger = New-ScheduledTaskTrigger -Daily -At $Time
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew

Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Force | Out-Null
Write-Host "已成功注册 Windows 定时任务: $TaskName (每天 $Time 执行 $ScriptPath)" -ForegroundColor Green
