#Requires -Version 5.1
# Builds a completely offline Electron setup executable.
# The build machine needs internet once; the generated setup does not.

# Native tools write progress to stderr; keep PowerShell from aborting on that.
$ErrorActionPreference = "Continue"

$Root = Split-Path -Parent $PSScriptRoot
$Build = Join-Path $Root "offline_build"
$Downloads = Join-Path $Build "downloads"
$PythonDir = Join-Path $Build "python"
$PythonExe = Join-Path $PythonDir "python.exe"
$MiktexInstaller = Join-Path $Downloads "basic-miktex-25.12-x64.exe"
$MiktexWork = Join-Path $Build "miktex_installer_work"
$MiktexDir = "C:\miktex-portable"
$Dist = Join-Path $Root "dist_windows"
$Payload = Join-Path $Root "offline_payload"
$PayloadBackend = Join-Path $Payload "app-backend"
$PayloadTools = Join-Path $PayloadBackend "tools"
$ElectronDir = Join-Path $Root "electron"
$NodeDir = "C:\Program Files\nodejs"
$Npm = Join-Path $NodeDir "npm.cmd"

function Step([string]$Message) {
    Write-Host ""
    Write-Host "=== $Message ===" -ForegroundColor Cyan
}

function Require([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { throw "Fichier introuvable: $Path" }
}

function Get-TextHash([string]$Text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
        return -join ($sha.ComputeHash($bytes) | ForEach-Object { $_.ToString("x2") })
    } finally {
        $sha.Dispose()
    }
}

function Get-BackendFingerprint {
    param([string]$AppRoot)
    $files = @()
    $files += Get-ChildItem -LiteralPath $AppRoot -File -Filter "*.py" -ErrorAction SilentlyContinue
    $files += Get-ChildItem -LiteralPath (Join-Path $AppRoot "templates") -File -Recurse -ErrorAction SilentlyContinue
    $files += Get-ChildItem -LiteralPath (Join-Path $AppRoot "static") -File -Recurse -ErrorAction SilentlyContinue
    foreach ($name in @(
        "requirements.txt",
        "facture_app.spec",
        "Fournisseurs_Ref.csv",
        "Modele_Canevas2.xlsx",
        "Mouvements_Source.xlsx"
    )) {
        $candidate = Join-Path $AppRoot $name
        if (Test-Path -LiteralPath $candidate) { $files += Get-Item -LiteralPath $candidate }
    }
    $lines = foreach ($file in ($files | Sort-Object FullName -Unique)) {
        $relative = $file.FullName.Substring($AppRoot.Length).TrimStart('\')
        "$relative=$((Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash)"
    }
    return Get-TextHash ($lines -join "`n")
}

function Test-PythonDependencies {
    & $PythonExe -c "import flask, openpyxl, num2words, PIL, pypdf, PyInstaller" 2>&1 | Out-Null
    return $LASTEXITCODE -eq 0
}

Step "Bundled workbooks"
$Parent = Split-Path -Parent $Root
foreach ($name in @("Modele_Canevas2.xlsx", "Mouvements_Source.xlsx")) {
    $target = Join-Path $Root $name
    if (-not (Test-Path -LiteralPath $target)) {
        $candidate = Join-Path $Parent $name
        Require $candidate
        Copy-Item -LiteralPath $candidate -Destination $target
    }
}

Step "Python backend"
Require $PythonExe
if (-not (Test-PythonDependencies)) {
    & $PythonExe -m pip install -r (Join-Path $Root "requirements.txt") pyinstaller 2>&1 | Tee-Object -FilePath (Join-Path $Build "python_install.log")
    if ($LASTEXITCODE -ne 0) { throw "Python dependency install failed." }
}
$BackendExe = Join-Path $Dist "fiches_at.exe"
$BackendStamp = Join-Path $Build "backend_fingerprint.txt"
$Fingerprint = Get-BackendFingerprint -AppRoot $Root
$RebuildBackend = -not (Test-Path -LiteralPath $BackendExe)
if (Test-Path -LiteralPath $BackendStamp) {
    $RebuildBackend = $RebuildBackend -or ((Get-Content -LiteralPath $BackendStamp -Raw).Trim() -ne $Fingerprint)
} else {
    $RebuildBackend = $true
}
if ($RebuildBackend) {
    & $PythonExe -m PyInstaller --clean --noconfirm (Join-Path $Root "facture_app.spec") --distpath $Dist --workpath (Join-Path $Build "build_backend") 2>&1 | Tee-Object -FilePath (Join-Path $Build "pyinstaller.log")
    if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed." }
    Set-Content -LiteralPath $BackendStamp -Value $Fingerprint -Encoding ASCII
}
Require $BackendExe

Step "Portable MiKTeX"
Require $MiktexInstaller
$Lualatex = Get-ChildItem -LiteralPath $MiktexDir -Filter "lualatex.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $Lualatex) {
    New-Item -ItemType Directory -Force -Path $MiktexWork | Out-Null
    $PortableInstaller = Join-Path $MiktexWork "miktex-portable.exe"
    Copy-Item -LiteralPath $MiktexInstaller -Destination $PortableInstaller -Force
    $installer = Start-Process -FilePath $PortableInstaller -ArgumentList "--unattended --portable --auto-install=yes" -WorkingDirectory $MiktexWork -Wait -PassThru
    if ($installer.ExitCode -ne 0) { throw "MiKTeX installation failed." }
    $Lualatex = Get-ChildItem -LiteralPath $MiktexDir -Filter "lualatex.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
}
if (-not $Lualatex) { throw "lualatex.exe was not found after MiKTeX installation." }

Step "Preloading LaTeX packages"
$MiktexBin = $Lualatex.Directory.FullName
$Initexmf = Get-ChildItem -LiteralPath $MiktexDir -Filter "initexmf.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
$Mpm = Get-ChildItem -LiteralPath $MiktexDir -Filter "mpm.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
$env:PATH = "$MiktexBin;$env:PATH"
$env:MIKTEX_REPOSITORY = "https://mirrors.tuna.tsinghua.edu.cn/ctan/systems/win32/miktex/tm/packages/"
$NotoFont = Get-ChildItem -LiteralPath $MiktexDir -Filter "NotoSans-Regular.ttf" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
if ($Mpm -and -not $NotoFont) {
    & $Mpm.FullName --verbose --install=noto 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "The Noto font package could not be installed." }
    $NotoFont = Get-ChildItem -LiteralPath $MiktexDir -Filter "NotoSans-Regular.ttf" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
}
$Warmup = Join-Path $Build "warmup.tex"
$WarmupPdf = Join-Path $Build "warmup.pdf"
$MiktexReady = Join-Path $Build "miktex_ready.txt"
$NeedWarmup = -not (Test-Path -LiteralPath $WarmupPdf) -or -not (Test-Path -LiteralPath $MiktexReady) -or ($Mpm -and -not $NotoFont)
if ($NeedWarmup) {
    if ($Initexmf) {
        & $Initexmf.FullName --update-fndb 2>&1 | Out-Null
    }
    Set-Content -LiteralPath $Warmup -Encoding ASCII -Value @'
\documentclass[10pt,a4paper,landscape]{article}
\usepackage[a4paper,landscape,margin=1.1cm]{geometry}
\usepackage{fontspec}
\usepackage[french,bidi=default,provide=*]{babel}
\babelprovide[import,onchar=ids fonts]{english}
\babelfont{rm}{Noto Sans}
\usepackage{graphicx}
\usepackage[table]{xcolor}
\usepackage{array}
\usepackage{hhline}
\usepackage{multirow}
\usepackage{tabularray}
\usepackage{tabularx}
\usepackage{fancyhdr}
\definecolor{headergray}{HTML}{D9D9D9}
\begin{document}
\begin{tblr}{colspec={|Q[c,m,wd=2cm]|Q[c,m,wd=2cm]|},row{1}={bg=headergray,fg=black}}
A & B \\
\hline
\end{tblr}
\end{document}
'@
    Push-Location $Build
    try {
        & $Lualatex.FullName -interaction=batchmode -halt-on-error $Warmup | Out-Null
        & $Lualatex.FullName -interaction=batchmode -halt-on-error $Warmup | Out-Null
    } finally { Pop-Location }
    if (-not (Test-Path -LiteralPath $WarmupPdf)) { throw "LaTeX warmup failed." }
    if ($Initexmf) {
        & $Initexmf.FullName --set-config-value="[MPM]AutoInstall=0" 2>&1 | Out-Null
    }
    $MiktexIni = Join-Path $MiktexDir "texmfs\config\miktex\config\miktex.ini"
    if (Test-Path -LiteralPath $MiktexIni) {
        $lines = Get-Content -LiteralPath $MiktexIni
        $lines | Where-Object { $_ -notmatch '^AuthToken(NotValidAfter)?=' } | Set-Content -LiteralPath $MiktexIni -Encoding ASCII
    }
    Set-Content -LiteralPath $MiktexReady -Value (Get-Date -Format "o") -Encoding ASCII
} else {
    Write-Host "  LaTeX packages already preloaded; warmup skipped."
}

Step "Application icon"
& $PythonExe (Join-Path $Build "make_icon.py")
if ($LASTEXITCODE -ne 0) { throw "Icon creation failed." }

Step "Staging offline payload"
# Only refresh the small application files on every build. The portable MiKTeX
# tree is over 1 GB and does not change between normal rebuilds.
$PayloadBackendDist = Join-Path $PayloadBackend "dist_windows"
$PayloadMiktex = Join-Path $PayloadTools "miktex"
if (Test-Path -LiteralPath $PayloadBackendDist) { Remove-Item -LiteralPath $PayloadBackendDist -Recurse -Force }
New-Item -ItemType Directory -Force -Path $PayloadBackendDist, $PayloadTools | Out-Null
Copy-Item -LiteralPath $BackendExe -Destination (Join-Path $PayloadBackendDist "fiches_at.exe")
if (-not (Test-Path -LiteralPath (Join-Path $PayloadMiktex "texmfs"))) {
    if (Test-Path -LiteralPath $PayloadMiktex) { Remove-Item -LiteralPath $PayloadMiktex -Recurse -Force }
    Copy-Item -LiteralPath $MiktexDir -Destination $PayloadMiktex -Recurse
} else {
    Write-Host "  Portable MiKTeX payload already staged; copy skipped."
}
# Fontconfig caches contain absolute paths from the build PC. They must be
# regenerated on the target PC after the config paths are rewritten.
foreach ($cache in @(
    (Join-Path $MiktexDir "texmfs\data\fontconfig\cache"),
    (Join-Path $PayloadMiktex "texmfs\data\fontconfig\cache")
)) {
    if (Test-Path -LiteralPath $cache) { Remove-Item -LiteralPath $cache -Recurse -Force }
}

$relativeFromRoot = $Lualatex.FullName.Substring($MiktexDir.Length).TrimStart('\')
$relative = "miktex\" + $relativeFromRoot
Set-Content -LiteralPath (Join-Path $PayloadTools "lualatex_relative.txt") -Value $relative -Encoding ASCII
$map = @{ tokens = @(@{ from = $MiktexDir; to = '{{TOOLS}}\miktex' }) }
$map | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $PayloadTools "miktex_path_map.json") -Encoding UTF8

Step "Building Electron NSIS setup"
# Pre-extract electron-builder's winCodeSign bundle without the macOS symlinks.
# On non-elevated Windows those symlinks cannot be created, which makes the
# electron-builder extraction fail after four retries.
$CodeSignCache = Join-Path $env:LOCALAPPDATA "electron-builder\Cache\winCodeSign"
$CodeSignDir = Join-Path $CodeSignCache "winCodeSign-2.6.0"
$SignTool = Join-Path $CodeSignDir "windows-10\x64\signtool.exe"
if (-not (Test-Path -LiteralPath $SignTool)) {
    $SevenZip = Join-Path $ElectronDir "node_modules\7zip-bin\win\x64\7za.exe"
    Require $SevenZip
    $CodeSignArchive = Get-ChildItem -LiteralPath $CodeSignCache -Filter "*.7z" -ErrorAction SilentlyContinue |
        Where-Object { $_.Length -gt 1000000 } | Select-Object -First 1
    if (-not $CodeSignArchive) {
        $CodeSignArchivePath = Join-Path $CodeSignCache "winCodeSign-2.6.0-prewarm.7z"
        New-Item -ItemType Directory -Force -Path $CodeSignCache | Out-Null
        & curl.exe -L --retry 10 --retry-all-errors --retry-delay 2 -o $CodeSignArchivePath "https://github.com/electron-userland/electron-builder-binaries/releases/download/winCodeSign-2.6.0/winCodeSign-2.6.0.7z" 2>&1 | Out-Null
        Require $CodeSignArchivePath
        $CodeSignArchive = Get-Item -LiteralPath $CodeSignArchivePath
    }
    New-Item -ItemType Directory -Force -Path $CodeSignDir | Out-Null
    & $SevenZip x -y -bd -snl "-x!darwin" "-o$CodeSignDir" $CodeSignArchive.FullName 2>&1 | Out-Null
    Require $SignTool
}
$env:PATH = "$NodeDir;$env:PATH"
Push-Location $ElectronDir
$previousPreference = $ErrorActionPreference
$ErrorActionPreference = "Continue"
try {
    $ElectronExe = Join-Path $ElectronDir "node_modules\electron\dist\electron.exe"
    $BuilderCli = Join-Path $ElectronDir "node_modules\electron-builder\out\cli\cli.js"
    $PackageJson = Join-Path $ElectronDir "package.json"
    $NpmStamp = Join-Path $Build "npm_install.stamp"
    $PackageHash = (Get-FileHash -LiteralPath $PackageJson -Algorithm SHA256).Hash
    $NeedNpmInstall = -not (Test-Path -LiteralPath $ElectronExe) -or -not (Test-Path -LiteralPath $BuilderCli)
    if (Test-Path -LiteralPath $NpmStamp) {
        $NeedNpmInstall = $NeedNpmInstall -or ((Get-Content -LiteralPath $NpmStamp -Raw).Trim() -ne $PackageHash)
    } else {
        $NeedNpmInstall = $true
    }
    if ($NeedNpmInstall) {
        & $Npm install --no-audit --no-fund 2>&1 | Tee-Object -FilePath (Join-Path $Build "npm_install.log")
        if ($LASTEXITCODE -ne 0) { throw "npm install failed." }
        Set-Content -LiteralPath $NpmStamp -Value $PackageHash -Encoding ASCII
    } else {
        Write-Host "  Electron dependencies already installed; npm install skipped."
    }
    # electron-builder 24 calls System::Store/SHGetKnownFolderPath when no
    # previous per-user install is registered. That path crashes System.dll
    # with 0xC0000005 on Windows 11 24H2, so use the standard per-user folder.
    $MultiUserNsh = Join-Path $ElectronDir "node_modules\app-builder-lib\templates\nsis\multiUser.nsh"
    if (Test-Path -LiteralPath $MultiUserNsh) {
        $template = [IO.File]::ReadAllText($MultiUserNsh)
        if ($template.Contains("System::Store S")) {
            $template = [regex]::Replace(
                $template,
                '(?s)System::Store S.*?System::Store L\r?\n',
                "# Patched: skip System::Store/SHGetKnownFolderPath (crashes on Windows 11 24H2).`r`n"
            )
            [IO.File]::WriteAllText($MultiUserNsh, $template)
        }
    }
    if (-not (Test-Path -LiteralPath $ElectronExe)) {
        $ElectronZip = Join-Path $Downloads "electron-v31.7.7-win32-x64.zip"
        if (-not (Test-Path -LiteralPath $ElectronZip)) {
            & curl.exe -L -C - --retry 20 --retry-all-errors --retry-delay 2 -o $ElectronZip "https://registry.npmmirror.com/-/binary/electron/31.7.7/electron-v31.7.7-win32-x64.zip" 2>&1 | Tee-Object -FilePath (Join-Path $Build "electron_download.log") | Out-Null
        }
        Require $ElectronZip
        $ElectronDist = Join-Path $ElectronDir "node_modules\electron\dist"
        if (Test-Path -LiteralPath $ElectronDist) { Remove-Item -LiteralPath $ElectronDist -Recurse -Force }
        Expand-Archive -LiteralPath $ElectronZip -DestinationPath $ElectronDist -Force
    }
    Require $ElectronExe
    & $Npm run build 2>&1 | Tee-Object -FilePath (Join-Path $Build "npm_build.log")
    if ($LASTEXITCODE -ne 0) { throw "Electron build failed." }
} finally {
    $ErrorActionPreference = $previousPreference
    Pop-Location
}

$Built = Join-Path $ElectronDir "dist\Fiches Alg Telecom Setup.exe"
Require $Built
$Final = Join-Path $Root "Fiches Alg Telecom Setup.exe"
Copy-Item -LiteralPath $Built -Destination $Final -Force
Step "OFFLINE SETUP READY"
Write-Host $Final
Write-Host ("Size: {0:N1} MB" -f ((Get-Item -LiteralPath $Final).Length / 1MB))
