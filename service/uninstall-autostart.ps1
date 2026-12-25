$taskName = 'OfficePreviewService'
Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
& (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'stop-service.ps1')
Write-Output "Removed autostart task and requested service stop."
