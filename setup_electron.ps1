$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $PSScriptRoot
$ElectronDir = Join-Path $Root "electron"
$Tools = Join-Path $Root "tools"
$NodeZip = Join-Path $Tools "node-v20.18.0-win-x64.zip"
$NodeDir = Join-Path $Tools "node-v20.18.0-win-x64"
$NodeExe = Join-Path $NodeDir "node.exe"
$NpmCmd = Join-Path $NodeDir "npm.cmd"
$NodeUrl = "https://nodejs.org/dist/v20.18.0/node-v20.18.0-win-x64.zip"
$BackendExe = Join-Path $Root "dist_windows\fiches_at.exe"

function Write-Step($message) {
    Write-Host ""
    Write-Host "=== $message ===" -ForegroundColor Cyan
}

function Download-File($url, $path) {
    if (Test-Path -LiteralPath $path) {
        Write-Host "Already downloaded: $path"
        return
    }
    Write-Host "Downloading $url"
    Invoke-WebRequest -Uri $url -OutFile $path -UseBasicParsing
}

Write-Step "Preparing backend"
if (-not (Test-Path -LiteralPath $BackendExe)) {
    Write-Host "Backend executable missing. Running setup_windows.ps1 first..."
    & (Join-Path $Root "setup_windows.ps1")
    if ($LASTEXITCODE -ne 0 -and $LASTEXITCODE -ne $null) { throw "Backend setup failed." }
}
if (-not (Test-Path -LiteralPath $BackendExe)) {
    throw "Backend executable was not found: $BackendExe"
}

Write-Step "Preparing portable Node.js"
New-Item -ItemType Directory -Force -Path $Tools | Out-Null
Download-File -url $NodeUrl -path $NodeZip
if (-not (Test-Path -LiteralPath $NodeExe)) {
    Write-Host "Extracting portable Node.js..."
    Expand-Archive -LiteralPath $NodeZip -DestinationPath $Tools -Force
}
if (-not (Test-Path -LiteralPath $NodeExe)) {
    throw "node.exe was not found after extraction."
}
$env:PATH = "$NodeDir;$env:PATH"

Write-Step "Installing Electron build dependencies"
Push-Location $ElectronDir
try {
    & $NpmCmd install --no-audit --no-fund
    if ($LASTEXITCODE -ne 0) { throw "npm install failed." }

    Write-Step "Building Electron setup"
    & $NpmCmd run build
    if ($LASTEXITCODE -ne 0) { throw "Electron build failed." }
} finally {
    Pop-Location
}

$Built = Join-Path $ElectronDir "dist\Fiches Alg Telecom Setup.exe"
if (-not (Test-Path -LiteralPath $Built)) {
    throw "Electron setup executable was not found: $Built"
}
$Final = Join-Path $Root "SETUP_ELECTRON.exe"
Copy-Item -LiteralPath $Built -Destination $Final -Force

Write-Step "ELECTRON SETUP COMPLETE"
Write-Host "Setup executable: $Final"
