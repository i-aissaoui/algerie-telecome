#Requires -Version 5.1

$ErrorActionPreference = "Stop"

$Root = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
Set-Location $Root

$Tools = Join-Path $Root "tools"
$Downloads = Join-Path $Tools "downloads"
$PythonDir = Join-Path $Tools "python"
$PythonZip = Join-Path $Downloads "python-3.11.9-embed-amd64.zip"
$GetPip = Join-Path $Downloads "get-pip.py"
$PythonExe = Join-Path $PythonDir "python.exe"
$MiktexExe = Join-Path $Downloads "miktex-portable.exe"
$MiktexDir = Join-Path $Tools "miktex"
$Dist = Join-Path $Root "dist_windows"
$Build = Join-Path $Root "build_windows_tmp"
$SetupDist = Join-Path $Root "dist_setup"
$SetupBuild = Join-Path $Root "build_setup_tmp"

$PythonUrl = "https://www.python.org/ftp/python/3.11.9/python-3.11.9-embed-amd64.zip"
$GetPipUrl = "https://bootstrap.pypa.io/get-pip.py"
$MiktexUrl = "https://mirrors.ctan.org/systems/win32/miktex/setup/windows-x64/basic-miktex-25.12-x64.exe"

function Write-Step {
    param([string]$Message)
    Write-Host ""
    Write-Host "=== $Message ===" -ForegroundColor Cyan
}

function Download-File {
    param([string]$Url, [string]$Path)
    if (Test-Path -LiteralPath $Path) {
        Write-Host "Already downloaded: $Path"
        return
    }
    Write-Host "Downloading: $Url"
    Invoke-WebRequest -Uri $Url -OutFile $Path -UseBasicParsing
}

foreach ($folder in @($Tools, $Downloads, $Dist, $SetupDist)) {
    if (-not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
}

Write-Step "Downloading portable Python"
Download-File -Url $PythonUrl -Path $PythonZip
if (-not (Test-Path -LiteralPath $PythonExe)) {
    Write-Host "Extracting portable Python..."
    Expand-Archive -LiteralPath $PythonZip -DestinationPath $PythonDir -Force
}

$Pth = Join-Path $PythonDir "python311._pth"
if (Test-Path -LiteralPath $Pth) {
    $lines = Get-Content -LiteralPath $Pth
    if (-not ($lines -contains "import site")) {
        $lines = $lines | ForEach-Object {
            if ($_ -eq "#import site") { "import site" } else { $_ }
        }
        if (-not ($lines -contains "import site")) { $lines += "import site" }
        Set-Content -LiteralPath $Pth -Value $lines
    }
}

if (-not (Test-Path -LiteralPath $PythonExe)) {
    throw "Portable python.exe was not created."
}

Write-Step "Installing Python packages"
Download-File -Url $GetPipUrl -Path $GetPip
& $PythonExe $GetPip --no-warn-script-location
if ($LASTEXITCODE -ne 0) { throw "get-pip.py failed." }
& $PythonExe -m pip install --upgrade pip setuptools wheel
if ($LASTEXITCODE -ne 0) { throw "pip upgrade failed." }
& $PythonExe -m pip install -r (Join-Path $Root "requirements.txt")
if ($LASTEXITCODE -ne 0) { throw "requirements install failed." }

Write-Step "Installing portable MiKTeX / LuaLaTeX"
Download-File -Url $MiktexUrl -Path $MiktexExe
$Lualatex = Get-ChildItem -LiteralPath $MiktexDir -Filter "lualatex.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $Lualatex) {
    Write-Host "Running MiKTeX portable setup..."
    & $MiktexExe --unattended --portable --user-install="$MiktexDir" --user-config="$MiktexDir\config" --user-data="$MiktexDir\data" --auto-install=yes
    if ($LASTEXITCODE -ne 0) { throw "MiKTeX portable setup failed." }
}
$Lualatex = Get-ChildItem -LiteralPath $MiktexDir -Filter "lualatex.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $Lualatex) {
    $FallbackRoot = Join-Path $env:LOCALAPPDATA "MiKTeX"
    $Lualatex = Get-ChildItem -LiteralPath $FallbackRoot -Filter "lualatex.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
}
if (-not $Lualatex) {
    throw "lualatex.exe was not found after MiKTeX setup."
}
Set-Content -LiteralPath (Join-Path $Tools "lualatex_path.txt") -Value $Lualatex.FullName -Encoding ASCII
$env:PATH = "$($Lualatex.Directory.FullName);$env:PATH"

Write-Step "Preloading LaTeX packages used by the app"
$Warmup = Join-Path $Tools "warmup.tex"
Set-Content -LiteralPath $Warmup -Encoding ASCII -Value @'
\documentclass[10pt,a4paper]{article}
\usepackage{graphicx}
\usepackage[table]{xcolor}
\usepackage{array}
\usepackage{hhline}
\usepackage{multirow}
\usepackage{tabularray}
\usepackage{tabularx}
\usepackage{fontspec}
\usepackage[french,bidi=default,provide=*]{babel}
\babelprovide[import,onchar=ids fonts]{english}
\babelfont{rm}{Noto Sans}
\definecolor{headergray}{HTML}{D9D9D9}
\begin{document}
\begin{tabular}{|c|c|}
\hline
\rowcolor{headergray} A & B \\
\hline
\end{tabular}
\end{document}
'@
Push-Location $Tools
try {
    & $Lualatex.FullName -interaction=batchmode -halt-on-error warmup.tex
    & $Lualatex.FullName -interaction=batchmode -halt-on-error warmup.tex
} finally {
    Pop-Location
}

Write-Step "Preparing bundled workbooks"
$Parent = Split-Path -Parent $Root
foreach ($name in @("Modele_Canevas2.xlsx", "Mouvements_Source.xlsx")) {
    $target = Join-Path $Root $name
    if (-not (Test-Path -LiteralPath $target)) {
        $candidate = Join-Path $Parent $name
        if (Test-Path -LiteralPath $candidate) {
            Copy-Item -LiteralPath $candidate -Destination $target -Force
            Write-Host "Copied: $name"
        } else {
            Write-Host "Optional workbook not found: $name" -ForegroundColor Yellow
        }
    }
}

Write-Step "Building Windows executable"
& $PythonExe -m PyInstaller --clean --noconfirm facture_app.spec --distpath $Dist --workpath $Build
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed." }
$Exe = Join-Path $Dist "fiches_at.exe"
if (-not (Test-Path -LiteralPath $Exe)) {
    throw "Built executable was not found: $Exe"
}

Write-Step "Building one-click setup executable"
& $PythonExe -m PyInstaller --clean --noconfirm setup_exe.spec --distpath $SetupDist --workpath $SetupBuild
if ($LASTEXITCODE -ne 0) { throw "Setup EXE build failed." }
$SetupExe = Join-Path $SetupDist "SETUP_WINDOWS.exe"
if (-not (Test-Path -LiteralPath $SetupExe)) {
    throw "Setup executable was not found: $SetupExe"
}

Write-Step "Creating desktop shortcut"
try {
    $Desktop = [Environment]::GetFolderPath("Desktop")
    $ShortcutPath = Join-Path $Desktop "Fiches Alg Telecom.lnk"
    $Shell = New-Object -ComObject WScript.Shell
    $Shortcut = $Shell.CreateShortcut($ShortcutPath)
    $Shortcut.TargetPath = Join-Path $Root "RUN_WINDOWS.bat"
    $Shortcut.WorkingDirectory = $Root
    $Shortcut.IconLocation = "$Exe,0"
    $Shortcut.Description = "Generateur de fiches Algerie Telecom"
    $Shortcut.Save()
    Write-Host "Desktop shortcut created."
} catch {
    Write-Host "Desktop shortcut skipped: $($_.Exception.Message)" -ForegroundColor Yellow
}

Write-Step "SETUP COMPLETE"
Write-Host "Application executable: $Exe"
Write-Host "One-click setup executable: $SetupExe"
Write-Host "Launcher: $Root\RUN_WINDOWS.bat"
