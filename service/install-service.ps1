param(
  [string]$InstallDir = (Join-Path $env:APPDATA 'EnhancedKimiDesktop\office-preview-service'),
  [string]$PluginZip = '',
  [switch]$SkipDeps,
  [switch]$NoStart
)

$ErrorActionPreference = 'Stop'

function Find-Python {
  try {
    $p = & py -3 -c "import sys; print(sys.executable)" 2>$null
    if ($LASTEXITCODE -eq 0 -and $p -and (Test-Path -LiteralPath $p.Trim())) { return $p.Trim() }
  } catch {}
  try {
    $p = & python -c "import sys; print(sys.executable)" 2>$null
    if ($LASTEXITCODE -eq 0 -and $p -and (Test-Path -LiteralPath $p.Trim())) { return $p.Trim() }
  } catch {}
  throw "未找到 Python 3。请先安装 Python 3.10+（安装时勾选 Add python.exe to PATH），然后重新运行本脚本。"
}

$py = Find-Python
$pywCandidate = Join-Path (Split-Path -Parent $py) 'pythonw.exe'
$pyw = if (Test-Path -LiteralPath $pywCandidate) { $pywCandidate } else { $py }
Write-Output "Python: $py"
Write-Output "PythonW: $pyw"

if (-not $SkipDeps) {
  & $py -c "import win32com.client, fitz, openpyxl, matplotlib" 2>$null
  if ($LASTEXITCODE -ne 0) {
    Write-Output "正在安装 Python 依赖（pywin32, PyMuPDF, openpyxl, matplotlib）..."
    & $py -m pip install --user pywin32 PyMuPDF openpyxl matplotlib
    if ($LASTEXITCODE -ne 0) { throw "pip 安装依赖失败，请检查网络或手动执行 pip install pywin32 PyMuPDF openpyxl matplotlib" }
  }
  & $py -c "import win32com.client, fitz, openpyxl, matplotlib"
  if ($LASTEXITCODE -ne 0) { throw "Python 依赖校验未通过，请手动确认 pywin32、PyMuPDF、openpyxl、matplotlib 已安装" }
} else {
  & $py -c "import win32com.client, fitz, openpyxl, matplotlib"
  if ($LASTEXITCODE -ne 0) { throw "指定了 -SkipDeps，但 pywin32、PyMuPDF、openpyxl、matplotlib 未全部安装" }
}

$wordReg = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Classes\Word.Application\CLSID', 'HKCU:\Software\Classes\Word.Application\CLSID' -ErrorAction SilentlyContinue
if (-not $wordReg) { Write-Warning "未检测到 Microsoft Word COM 注册信息，Word 预览需要本机安装 Microsoft Word。" }

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null

$existingStop = Join-Path $InstallDir 'stop-service.ps1'
if (Test-Path -LiteralPath $existingStop) {
  try { & $existingStop } catch {}
  Start-Sleep -Milliseconds 800
}

foreach ($f in @('office_preview_service.py', 'start-service.vbs', 'install-autostart.ps1', 'stop-service.ps1', 'uninstall-autostart.ps1')) {
  $src = Join-Path $scriptDir $f
  if (-not (Test-Path -LiteralPath $src)) { throw "缺少文件: $src" }
  $dst = Join-Path $InstallDir $f
  if ((Resolve-Path -LiteralPath $src).Path -ne (Resolve-Path -LiteralPath $dst -ErrorAction SilentlyContinue).Path) {
    Copy-Item -LiteralPath $src -Destination $dst -Force
  }
}
Set-Content -LiteralPath (Join-Path $InstallDir 'pythonw.txt') -Value $pyw -Encoding ASCII -NoNewline

& (Join-Path $InstallDir 'install-autostart.ps1')
if (-not $NoStart) {
  Start-ScheduledTask -TaskName 'OfficePreviewService'
  Write-Output "已启动后台服务 OfficePreviewService（Word 内核会在检测到 KimiCode+ 核心后自动静默预热）。"
}

if ($PluginZip) {
  if (-not (Test-Path -LiteralPath $PluginZip)) { throw "找不到插件包: $PluginZip" }
  $runtimeFile = Join-Path $env:APPDATA 'EnhancedKimiDesktop\runtime.json'
  if (-not (Test-Path -LiteralPath $runtimeFile)) {
    Write-Warning "未找到 KimiCode+ runtime.json，请先运行一次 KimiCode+，再在设置-插件中手动安装 $PluginZip"
  } else {
    $rt = Get-Content -LiteralPath $runtimeFile -Raw | ConvertFrom-Json
    $base = if ($rt.url) { $rt.url } else { $rt.gatewayUrl -replace '/v1$', '' }
    $headers = @{ Authorization = "Bearer $($rt.pairingToken)"; 'Content-Type' = 'application/json' }
    $zipFull = (Resolve-Path -LiteralPath $PluginZip).Path
    $previewBody = @{ root = $zipFull } | ConvertTo-Json -Compress
    $preview = Invoke-RestMethod -Method Post -Uri "$base/enhance/v1/plugins/preview" -Headers $headers -Body $previewBody -TimeoutSec 30
    if (-not $preview.compatible) { throw "插件包与当前宿主不兼容: $PluginZip" }
    $installBody = @{ root = $zipFull; packageDigest = $preview.packageDigest; capabilities = $preview.capabilities; confirmPrivileged = $true } | ConvertTo-Json -Compress
    $null = Invoke-RestMethod -Method Post -Uri "$base/enhance/v1/plugins/install" -Headers $headers -Body $installBody -TimeoutSec 60
    $encId = [uri]::EscapeDataString($preview.id)
    $null = Invoke-RestMethod -Method Post -Uri "$base/enhance/v1/plugins/$encId/enable" -Headers $headers -Body '{}' -TimeoutSec 30
    Write-Output "插件已安装并启用: $($preview.id) $($preview.version)"
  }
}

Write-Output "后台服务安装完成，目录: $InstallDir"
