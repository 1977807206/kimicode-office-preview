$ports = 17891..17895
foreach ($p in $ports) {
  try {
    Invoke-RestMethod -Method Post -Uri "http://127.0.0.1:$p/api/shutdown" -Headers @{ 'X-Office-Preview' = '1' } -Body '{}' -ContentType 'application/json' -TimeoutSec 5 | Out-Null
    Write-Output "Stopped Office Preview service on port $p"
    exit 0
  } catch {}
}
Write-Output "Office Preview service not running"
