# smoke_test.ps1 - verify all endpoints after deploy.
# Usage:
#   .\smoke_test.ps1                          # uses production URL
#   .\smoke_test.ps1 -BaseUrl http://localhost:8000
param(
    [string]$BaseUrl = "https://pptx-generator-cmf4.onrender.com"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$samples = Join-Path $root "samples"

Write-Host ">> Target: $BaseUrl" -ForegroundColor Cyan
Write-Host ""

# 1. Health
Write-Host "[1/5] GET /health" -NoNewline
try {
    $r = Invoke-RestMethod -Uri "$BaseUrl/health" -Method Get -TimeoutSec 30
    Write-Host "    [OK]  $($r.status)  entities=$($r.entities_registered)" -ForegroundColor Green
} catch {
    Write-Host "    [FAIL] $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# 2. Entities
Write-Host "[2/5] GET /entities" -NoNewline
try {
    $r = Invoke-RestMethod -Uri "$BaseUrl/entities" -Method Get -TimeoutSec 30
    $codes = ($r.PSObject.Properties.Name) -join ", "
    Write-Host "    [OK]  $codes" -ForegroundColor Green
} catch {
    Write-Host "    [FAIL] $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# 3-5. /generate per entity (binary download)
$entities = @("5E", "ATH", "LPE")
$i = 3
foreach ($entity in $entities) {
    Write-Host "[$i/5] POST /generate ($entity)" -NoNewline
    $payloadFile = Join-Path $samples "payload_$entity.json"
    if (-not (Test-Path $payloadFile)) {
        Write-Host "    [FAIL] sample not found: $payloadFile" -ForegroundColor Red
        $i++
        continue
    }
    $body = Get-Content $payloadFile -Raw
    $outFile = Join-Path $env:TEMP "smoke_$entity.pptx"
    try {
        Invoke-WebRequest -Uri "$BaseUrl/generate" -Method Post `
                          -Body $body -ContentType "application/json" `
                          -OutFile $outFile -TimeoutSec 60 | Out-Null
        $size = (Get-Item $outFile).Length
        Write-Host "    [OK]  saved $outFile ($size bytes)" -ForegroundColor Green
    } catch {
        Write-Host "    [FAIL] $($_.Exception.Message)" -ForegroundColor Red
    }
    $i++
}

Write-Host ""
Write-Host "Done. Open the generated .pptx files from `$env:TEMP to inspect visually." -ForegroundColor Cyan