param(
  [switch]$StartNow
)

$ErrorActionPreference = 'Stop'
$taskName = 'OfficePreviewService'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbsPath = Join-Path $scriptDir 'start-service.vbs'
if (-not (Test-Path -LiteralPath $vbsPath)) { throw "start-service.vbs not found: $vbsPath" }

$action = New-ScheduledTaskAction -Execute 'C:\WINDOWS\System32\wscript.exe' -Argument "//B //Nologo `"$vbsPath`""
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero)
$principal = New-ScheduledTaskPrincipal -UserId ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force -Description 'KimiCode+ Office 预览本地服务：随用户登录启动，检测到 KimiCode+ 核心后后台静默预热 Word。' | Out-Null
Write-Output "Registered Scheduled Task: $taskName"

if ($StartNow) {
  Start-ScheduledTask -TaskName $taskName
  Write-Output "Started task now."
}
