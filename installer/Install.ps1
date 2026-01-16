# Excel AI Assistant - Installer
# Pokreni kao: Right-click -> Run with PowerShell

$ErrorActionPreference = "Stop"

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Excel AI Assistant - Instalacija" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Get script directory
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$manifestPath = Join-Path $scriptDir "manifest.xml"

if (!(Test-Path $manifestPath)) {
    Write-Host "GRESKA: manifest.xml nije pronadjen!" -ForegroundColor Red
    pause
    exit 1
}

Write-Host "[1/4] Manifest pronadjen" -ForegroundColor Green

# Kill Excel if running
$excelProcess = Get-Process excel -ErrorAction SilentlyContinue
if ($excelProcess) {
    Write-Host "[2/4] Zatvaram Excel..." -ForegroundColor Yellow
    Stop-Process -Name excel -Force
    Start-Sleep -Seconds 2
} else {
    Write-Host "[2/4] Excel nije pokrenut" -ForegroundColor Green
}

# Create add-ins folder and copy manifest
$addinsFolder = "$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef\ExcelAIAssistant"
if (!(Test-Path $addinsFolder)) {
    New-Item -ItemType Directory -Path $addinsFolder -Force | Out-Null
}
Copy-Item $manifestPath "$addinsFolder\manifest.xml" -Force
Write-Host "[3/4] Manifest kopiran" -ForegroundColor Green

# Register in registry (Developer sideload)
$addinId = "b2c3d4e5-f6a7-8901-bcde-f12345678901"
$regPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"

if (!(Test-Path $regPath)) {
    New-Item -Path $regPath -Force | Out-Null
}

$manifestFullPath = "$addinsFolder\manifest.xml"
Set-ItemProperty -Path $regPath -Name $addinId -Value $manifestFullPath -Type String

Write-Host "[4/4] Add-in registrovan" -ForegroundColor Green

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  INSTALACIJA USPJESNA!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Kada otvoris Excel:" -ForegroundColor White
Write-Host "  -> Vidjet ces 'AI Assistant' dugme u Home tabu" -ForegroundColor White
Write-Host "  -> Klikni na njega i unesi Anthropic API kljuc" -ForegroundColor White
Write-Host ""
Write-Host "API kljuc mozes dobiti na: https://console.anthropic.com" -ForegroundColor Gray
Write-Host ""

# Ask to open Excel
$response = Read-Host "Otvoriti Excel sada? (D/N)"
if ($response -match "^[DdYy]") {
    Write-Host "Pokrecem Excel..." -ForegroundColor Cyan
    Start-Process excel.exe
}

Write-Host ""
pause
