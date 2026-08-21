$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$localUrl = "http://127.0.0.1:3000/"
Set-Location -LiteralPath $projectRoot

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  throw "未检测到 Node.js，请先安装 Node.js 22 或更高版本。"
}

$webRunning = $false
$storageRunning = $false
try {
  $webRunning = (Invoke-WebRequest -UseBasicParsing -Uri $localUrl -TimeoutSec 2).StatusCode -eq 200
} catch {}
try {
  $storageRunning = (Invoke-RestMethod -Uri "http://127.0.0.1:3210/api/health" -TimeoutSec 2).ok -eq $true
} catch {}
if ($webRunning -and $storageRunning) {
  Write-Host "Excel 字段解析器已经在运行，正在打开现有页面。" -ForegroundColor Green
  Start-Process $localUrl
  exit 0
}

if (-not (Test-Path -LiteralPath (Join-Path $projectRoot "node_modules"))) {
  Write-Host "首次启动，正在安装本地依赖……" -ForegroundColor Cyan
  npm ci --ignore-scripts --prefer-offline --no-audit --no-fund
  if ($LASTEXITCODE -ne 0) { throw "依赖安装失败。" }
}

Write-Host ""
Write-Host "Excel 字段解析器正在本机启动" -ForegroundColor Green
Write-Host "地址：$localUrl" -ForegroundColor White
Write-Host "数据：$(Join-Path $projectRoot '本地数据')" -ForegroundColor White
Write-Host "关闭此窗口或按 Ctrl+C 即可停止服务。" -ForegroundColor DarkGray
Write-Host ""

$browserJob = Start-Job -ArgumentList $localUrl -ScriptBlock {
  param($url)
  for ($attempt = 0; $attempt -lt 60; $attempt += 1) {
    try {
      $response = Invoke-WebRequest -UseBasicParsing -Uri $url -TimeoutSec 2
      if ($response.StatusCode -eq 200) {
        Start-Process $url
        return
      }
    } catch {
      Start-Sleep -Seconds 1
    }
  }
}

try {
  npm run dev
} finally {
  Stop-Job -Job $browserJob -ErrorAction SilentlyContinue
  Remove-Job -Job $browserJob -Force -ErrorAction SilentlyContinue
}
