#Build script for packaging the Tableau Metadata Extraction as a single EXE
#usage : Right-click >Run with PowerShell, or execute : Powershell -ExecutionPolicy Bypass -File .\build_exe.ps1

param(
    [switch]$clean
)

$ErrorActionPreference = 'Stop'

function Resolve-IconPath {
    $candidates = @(
        (Join-path $PSScriptRoot 'assets\tableau_metadata_extractor_pro_icon.ico'),
        (Join-path $PSScriptRoot 'assets\tableau_metadata_extractor_pro_icon.png')
    )
    foreach ($p in $candidates) {
        if (Test-Path $p) {
            return $p
        }
    }
    return $null
}

$exeName = "TableauMetadataExtraction"

function Stop-RunningExe {
    try {
        $procs = Get-Process -Name $exeName -ErrorAction SilentlyContinue
        if ($procs) {
            Write-Host "Stopping running $exeName.exe instances..." -ForegroundColor Yellow
            $procs | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Milliseconds 500
        }
    } catch {}
}

# Ensure we're in the project root
if ($PSScriptRoot) { Set-Location $PSScriptRoot }

# Optionally clean previous builds
if ($Clean) {
    Stop-RunningExe
    Write-Host "Cleaning previous builds..." -ForegroundColor Yellow
    Remove-Item -Recurse -Force -ErrorAction SilentlyContinue '.\build' '.\dist' '.\__pycache__' '.\*.spec'
}

# Verify Python available
$python = Get-Command python -ErrorAction SilentlyContinue
if (-not $python) { $python = Get-Command py -ErrorAction SilentlyContinue }
if (-not $python) { throw 'Python was not found on Path. Please install python 3.9+ to 3.12 and try again'}

#Ensure requiredpackages are installed in the current environment
Write-Host 'Ensure build dependencies are installed..' -ForegroundColor Cyan
& $python.Source -m pip install --upgrade pip | Out-Null
& $python.Source -m pip install pyinstaller pywebview streamlit requests tableauserverclient pandas openpyxl altair tornado watchdog | Out-Null

# resolve icon path
$iconPath = Resolve-IconPath
if ($iconPath) {
    Write-Host "Using icon: $iconPath" -ForegroundColor Green
} else {
    Write-Host "Icon not found. Please ensure icon is present in the assets folder" -ForegroundColor Yellow
}

# Common add-data mappings (Windows requires src;dest form)
$rawAddData = @(
    '.streamlit\config.toml;.streamlit',
    'tableau_app.py;.',
    'tableau_ui_enhanced.py;.',
    'Modules;Modules',
    'assets;assets'
)

#Include only existing sources to avoid build failures
$addData = @()
foreach ($m in $rawAddData) {
    $parts = $m -split ';', 2
    if ($parts.Length -ne 2) {continue}
    $src = $parts[0]
    $dst = $parts[1]
    if (Test-Path $src) {
        $addData += "$src;$dst"
    }else {
        Write-Host "Skipping missing data path: $src" -ForegroundColor DarkYellow
    }
}

#Build argument list
$argsList = @(
    '--noconfirm',
    '--clean',
    '--onefile',
    '--windowed',
    '--name', 'TableauMetadataExtractor',
    '--hidden-import', 'streamlit',
    '--hidden-import', 'streamlit.web.cli',
    '--hidden-import', 'tornado.platform.asyncio',
    '--hidden-import', 'altair',
    '--hidden-import', 'tableauserverclient',
    '--hidden-import', 'pandas',
    '--hidden-import', 'openpyxl',
    '--hidden-import', 'requests',
    '--hidden-import', 'webview',
    '--hidden-import', 'watchdog.observers',
    '--hidden-import', 'tornado'
)

# Ensure Streamlit package metadata/resource are included when frozen
$argsList += @('--copy-metadata', 'streamlit')
$argsList += @('--collect-all', 'streamlit')

foreach ($m in $addData) { $argsList += @('--add-data', $m) }
if ($iconPath) { $argsList += @('--icon', $iconPath) }

# Entry point: desktop launcher
$entry = 'desktop_launcher.py'

Stop-RunningExe
Write-Host 'Running PyInstaller...' -ForegroundColor Cyan
& $python.Source -m PyInstaller @argsList $entry

if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller failed with exit code $LASTEXITCODE"
}

$exePath = Join-Path $PSScriptRoot 'dist\TableauMetadataExtractor.exe'
if (Test-Path $exePath) {
    Write-Host "Build successful. Executable: $exePath" -ForegroundColor Green
    Write-Host 'Double click the EXE to launch the app. The window will open maximized.' -ForegroundColor Green
} else {
    Write-Host "Build failed. Executable not found at: $exePath" -ForegroundColor Red
}