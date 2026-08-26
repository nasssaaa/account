$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$publicUrl = "http://127.0.0.1:3000/"
$adminUrl = "http://127.0.0.1:3000/admin"
$storageUrl = "http://127.0.0.1:3210/api/health"
$requiredStorageApiVersion = 4
Set-Location -LiteralPath $projectRoot

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  throw "未检测到 Node.js，请先安装 Node.js 22 或更高版本。"
}

$webRunning = $false
$storageRunning = $false
$storageApiVersion = 0
try {
  $webRunning = (Invoke-WebRequest -UseBasicParsing -Uri $adminUrl -TimeoutSec 2).StatusCode -eq 200
} catch {}
try {
  $storageHealth = Invoke-RestMethod -Uri $storageUrl -TimeoutSec 2
  $storageRunning = $storageHealth.ok -eq $true
  if ($null -ne $storageHealth.apiVersion) { $storageApiVersion = [int]$storageHealth.apiVersion }
} catch {}
if ($webRunning -and $storageRunning -and $storageApiVersion -ge $requiredStorageApiVersion) {
  Write-Host "Excel 字段解析器已经在运行，正在打开现有页面。" -ForegroundColor Green
  Start-Process $adminUrl
  exit 0
}

if ($storageRunning -and $storageApiVersion -lt $requiredStorageApiVersion) {
  $listener = Get-NetTCPConnection -LocalPort 3210 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1
  $storageProcess = if ($listener) { Get-CimInstance Win32_Process -Filter "ProcessId = $($listener.OwningProcess)" } else { $null }
  $isProjectStorage = $storageProcess -and $storageProcess.Name -eq "node.exe" -and $storageProcess.CommandLine -match "scripts[/\\]local-dev\.mjs"
  if (-not $isProjectStorage) {
    $processHint = if ($listener) { "PID $($listener.OwningProcess)" } else { "未知进程" }
    throw "端口 3210 被旧服务占用（$processHint），且无法确认它属于本项目。请关闭占用程序后重试。"
  }
  Write-Host "检测到旧版本地文件服务，正在安全重启……" -ForegroundColor Yellow
  Stop-Process -Id $listener.OwningProcess -Force
  for ($attempt = 0; $attempt -lt 40; $attempt += 1) {
    Start-Sleep -Milliseconds 250
    $stillListening = Get-NetTCPConnection -LocalPort 3210 -State Listen -ErrorAction SilentlyContinue
    if (-not $stillListening) { break }
  }
  if ($stillListening) { throw "旧版本地文件服务未能停止，请关闭原服务窗口后重试。" }
  $storageRunning = $false
}

if (-not (Test-Path -LiteralPath (Join-Path $projectRoot "node_modules"))) {
  Write-Host "首次启动，正在安装本地依赖……" -ForegroundColor Cyan
  npm ci --ignore-scripts --prefer-offline --no-audit --no-fund
  if ($LASTEXITCODE -ne 0) { throw "依赖安装失败。" }
}

Write-Host ""
Write-Host "Excel 字段解析器正在本机启动" -ForegroundColor Green
Write-Host "管理员端（仅本机）：$adminUrl" -ForegroundColor White
Write-Host "用户端（本机）：$publicUrl" -ForegroundColor White
$networkAddresses = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object {
  $_.IPAddress -ne "127.0.0.1" -and -not $_.IPAddress.StartsWith("169.254.")
} | Select-Object -ExpandProperty IPAddress -Unique)
foreach ($address in $networkAddresses) {
  Write-Host "用户端（局域网）：http://${address}:3000/" -ForegroundColor Cyan
}
Write-Host "数据：$(Join-Path $projectRoot '本地数据')" -ForegroundColor White
Write-Host "关闭此窗口或按 Ctrl+C 即可停止服务。" -ForegroundColor DarkGray
Write-Host ""

$browserJob = Start-Job -ArgumentList $adminUrl, $storageUrl, $requiredStorageApiVersion -ScriptBlock {
  param($url, $healthUrl, $requiredApiVersion)
  for ($attempt = 0; $attempt -lt 60; $attempt += 1) {
    try {
      $response = Invoke-WebRequest -UseBasicParsing -Uri $url -TimeoutSec 2
      $health = Invoke-RestMethod -Uri $healthUrl -TimeoutSec 2
      if ($response.StatusCode -eq 200 -and [int]$health.apiVersion -ge $requiredApiVersion) {
        Start-Process $url
        return
      }
    } catch {
      Start-Sleep -Seconds 1
    }
  }
}

try {
  if ($storageRunning) { npm run dev:web } else { npm run dev }
} finally {
  Stop-Job -Job $browserJob -ErrorAction SilentlyContinue
  Remove-Job -Job $browserJob -Force -ErrorAction SilentlyContinue
}
