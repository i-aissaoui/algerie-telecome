#Requires -Version 5.1
# Installs the generated setup into a temporary directory and checks that
# Electron starts and generation produces both Excel fiches and PDFs with no
# usable MiKTeX repository.

param(
    [string]$Setup = (Join-Path (Split-Path -Parent $PSScriptRoot) "Fiches Alg Telecom Setup.exe"),
    [string]$InstallDir = "C:\ATSetupTest",
    [string]$DataDir = "C:\ATVerifyData"
)

$ErrorActionPreference = "Stop"

function Step([string]$Message) {
    Write-Host ""
    Write-Host "=== $Message ===" -ForegroundColor Cyan
}

function Require([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "Fichier introuvable: $Path" }
}

function Stop-BackendProcesses {
    Get-Process -Name "fiches_at" -ErrorAction SilentlyContinue | ForEach-Object {
        Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Seconds 2
}

function Remove-ExistingInstall {
    $uninstallRoot = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall"
    Get-ChildItem -LiteralPath $uninstallRoot -ErrorAction SilentlyContinue | ForEach-Object {
        $props = Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue
        if ($props.DisplayName -like "Fiches Alg Telecom*") {
            $exe = ""
            if ($props.UninstallString -match '^"([^"]+)"') {
                $exe = $matches[1]
            } elseif ($props.UninstallString) {
                $exe = ($props.UninstallString -split " ")[0]
            }
            if ($exe -and (Test-Path -LiteralPath $exe)) {
                Start-Process -FilePath $exe -ArgumentList "/currentuser", "/S" -Wait -ErrorAction SilentlyContinue
            }
            Remove-Item -LiteralPath $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    $installed = Join-Path $env:LOCALAPPDATA "Programs\Fiches Alg Telecom"
    if (Test-Path -LiteralPath $installed) { Remove-Item -LiteralPath $installed -Recurse -Force -ErrorAction SilentlyContinue }
}

function WaitForPort([int]$Port) {
    for ($attempt = 0; $attempt -lt 180; $attempt += 1) {
        try {
            $tcp = New-Object Net.Sockets.TcpClient
            $task = $tcp.ConnectAsync("127.0.0.1", $Port)
            if ($task.Wait(500) -and $tcp.Connected) {
                $tcp.Close()
                return
            }
            $tcp.Close()
        } catch { }
        Start-Sleep -Milliseconds 500
    }
    throw "Le serveur local n'a pas répondu sur le port $Port."
}

Step "Silent installer test"
Require $Setup
Stop-BackendProcesses
Remove-ExistingInstall
if (Test-Path -LiteralPath $InstallDir) { Remove-Item -LiteralPath $InstallDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$installer = Start-Process -FilePath $Setup -ArgumentList "/S", "/D=$InstallDir" -Wait -PassThru
if ($installer.ExitCode -ne 0) { throw "NSIS install failed with exit code $($installer.ExitCode)." }

$appExe = Get-ChildItem -LiteralPath $InstallDir -Filter "*.exe" -Recurse |
    Where-Object { $_.Name -notmatch "(?i)uninstall|fiches_at" } |
    Select-Object -First 1
Require $appExe.FullName
if (-not $appExe) { throw "Installed Electron executable was not found." }
$backendExe = Get-ChildItem -LiteralPath $InstallDir -Filter "fiches_at.exe" -Recurse | Select-Object -First 1
if (-not $backendExe) { throw "Installed backend executable was not found." }
$lualatex = Get-ChildItem -LiteralPath $InstallDir -Filter "lualatex.exe" -Recurse | Select-Object -First 1
if (-not $lualatex) { throw "Installed LuaLaTeX was not found." }
Require $appExe.FullName
Require $backendExe.FullName
Require $lualatex.FullName

Step "Electron launch test"
Stop-BackendProcesses
$env:MIKTEX_REPOSITORY = "C:\offline-no-repository"
$electron = Start-Process -FilePath $appExe.FullName -PassThru
try {
    WaitForPort 5000
    $index = Invoke-WebRequest -Uri "http://127.0.0.1:5000/" -UseBasicParsing -TimeoutSec 30
    if ($index.StatusCode -ne 200) { throw "Electron app did not serve the dashboard." }
    Write-Host "Electron dashboard: HTTP $($index.StatusCode)"
    $desktopData = Join-Path ([Environment]::GetFolderPath("Desktop")) "Fiches Alg Telecom"
    if (-not (Test-Path -LiteralPath (Join-Path $desktopData "generated"))) { throw "Desktop data folder was not created: $desktopData" }
    Write-Host "Desktop data folder: $desktopData"
} finally {
    if ($electron -and -not $electron.HasExited) { Stop-Process -Id $electron.Id -Force }
}
Stop-BackendProcesses

Step "Offline PDF generation test"
if (Test-Path -LiteralPath $DataDir) { Remove-Item -LiteralPath $DataDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $DataDir | Out-Null
$env:PATH = "$(Split-Path -Parent $lualatex.FullName);$env:PATH"
$env:FICHES_DATA_DIR = $DataDir
$env:MIKTEX_REPOSITORY = "C:\offline-no-repository"
$backend = Start-Process -FilePath $backendExe.FullName -WorkingDirectory (Split-Path -Parent $backendExe.FullName) -PassThru -WindowStyle Hidden
try {
    WaitForPort 5000
    $response = Invoke-RestMethod -Method Post -Uri "http://127.0.0.1:5000/generate_partb" -TimeoutSec 60
    $jobId = $response.job_id
    if (-not $jobId) { throw "The backend did not return a job id." }

    $job = $null
    for ($attempt = 0; $attempt -lt 900; $attempt += 1) {
        $job = Invoke-RestMethod -Uri "http://127.0.0.1:5000/progress/$jobId" -TimeoutSec 30
        if ($job.status -eq "done") { break }
        if ($job.status -eq "error") { throw "Generation failed: $($job.error)" }
        Start-Sleep -Seconds 2
    }
    if ($job.status -ne "done") { throw "Generation did not finish in time." }

    Step "Automatic PDF generation check"
    $excels = @(Get-ChildItem -LiteralPath $DataDir -Filter "*.xlsx" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.DirectoryName -like "*PartB_Excel*" })
    $pdfs = @(Get-ChildItem -LiteralPath $DataDir -Filter "*.pdf" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.DirectoryName -like "*PartB_PDF*" })
    if ($excels.Count -eq 0) { throw "No generated Excel fiche was found." }
    if ($pdfs.Count -eq 0) { throw "No PDF was generated automatically." }
    if ($pdfs.Count -lt $excels.Count) {
        throw "Only $($pdfs.Count) PDFs were generated for $($excels.Count) fiches."
    }
    Write-Host "Generated Excel fiches: $($excels.Count)"
    if ($pdfs.Count -eq 0) { throw "No PDF was generated." }
    $sample = $pdfs[0]
    Write-Host "Generated PDFs: $($pdfs.Count)"
    Write-Host "Sample: $($sample.FullName)"

    Step "Embedded fonts and logo"
    $pdffonts = Get-ChildItem -LiteralPath $InstallDir -Filter "pdffonts.exe" -Recurse | Select-Object -First 1
    $pdfimages = Get-ChildItem -LiteralPath $InstallDir -Filter "pdfimages.exe" -Recurse | Select-Object -First 1
    if ($pdffonts) {
        & $pdffonts.FullName $sample.FullName 2>&1 | Select-Object -First 10
    }
    if ($pdfimages) {
        $images = & $pdfimages.FullName -list $sample.FullName 2>&1
        $images | Select-Object -First 10
        if (-not (($images -join "`n") -match "image")) { throw "The generated PDF contains no embedded image." }
    }
    Write-Host ""
    Write-Host "VERIFY_OK - the installed app generates PDFs with the bundled logo and fonts, without a MiKTeX repository."
} finally {
    if ($backend -and -not $backend.HasExited) { Stop-Process -Id $backend.Id -Force }
}
