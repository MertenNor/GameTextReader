<#
.SYNOPSIS
  Builds GameTextReader into a single GameTextReader.exe (dist\GameTextReader.exe).

.DESCRIPTION
  Open PowerShell in this folder and run:   .\build.ps1
  Everything PyInstaller says is shown as it goes.

  The first time, it makes a build environment in .venv-build (the libraries in
  requirements.txt, plus PyInstaller). That takes a few minutes and happens once.
  The add-ons (Piper, Kokoro, RapidOCR) are not put in the exe: it downloads them from
  its Add-ons tab, so they are left out of the build environment on purpose.

.PARAMETER SelfTest
  Also builds and runs a test program that checks the built exe's parts work, including
  installing the three add-ons (a few hundred MB of downloads).

.PARAMETER Folder
  Build a folder (dist\GameTextReader\) instead of one exe. It starts faster.

.PARAMETER LogLevel
  How much PyInstaller says: INFO (default), DEBUG or TRACE for more, WARN for less.

.PARAMETER Rebuild
  Make the build environment again from scratch.
#>
param(
    [switch]$SelfTest,
    [switch]$Folder,
    [switch]$Rebuild,
    [ValidateSet("TRACE", "DEBUG", "INFO", "WARN", "ERROR")][string]$LogLevel = "INFO"
)

# Not "Stop": PyInstaller and pip print their progress on PowerShell's error stream, and
# "Stop" would end the script at the first line. Each step's exit code is checked instead.
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$envFolder = ".venv-build"
$python = Join-Path $envFolder "Scripts\python.exe"
$started = Get-Date

function Step($text) { Write-Host "`n=== $text" -ForegroundColor Cyan }

if ($Rebuild -and (Test-Path $envFolder)) {
    Step "Removing the old build environment"
    Remove-Item -Recurse -Force $envFolder
}

if (-not (Test-Path $python)) {
    Step "Making the build environment in $envFolder (once)"
    # The Python launcher picks 3.12, which the libraries here are pinned for; plain "python" otherwise.
    if (Get-Command py -ErrorAction SilentlyContinue) { py -3.12 -m venv $envFolder } else { python -m venv $envFolder }
    if ($LASTEXITCODE -ne 0) { throw "Couldn't make the build environment. Is Python 3.12 installed?" }
    & $python -m pip install --upgrade pip
}

# Every build, not just the first: a library added to requirements.txt since the environment was
# made would otherwise be missing from the program. Quick when nothing has changed.
Step "Checking the libraries in the build environment"
& $python --version
& $python -m pip install -r requirements.txt pyinstaller
if ($LASTEXITCODE -ne 0) { throw "Couldn't install the libraries." }

$arguments = @("tools\build_exe.py", "--log-level", $LogLevel)
if ($SelfTest) { $arguments += "--selftest" }
if ($Folder) { $arguments += "--folder" }

Step "Building (this takes a few minutes)"
& $python @arguments
if ($LASTEXITCODE -ne 0) { throw "The build failed. The messages above say why." }

$built = if ($Folder) { "dist\GameTextReader\GameTextReader.exe" } else { "dist\GameTextReader.exe" }

if ($SelfTest) {
    $testProgram = if ($Folder) { "dist-selftest\frozen_selftest\frozen_selftest.exe" } else { "dist-selftest\frozen_selftest.exe" }
    Step "Running the self-test program"
    & $testProgram
    if ($LASTEXITCODE -ne 0) { throw "The self-test failed. The messages above say which part." }

    # The real program, started as close to a fresh computer as one computer allows: a data folder
    # that has never been used, no Python (or anything else of yours) on the path, and no window to
    # look at (no screen is needed). A program that crashes while starting, like one that needs a
    # console it doesn't have, closes by itself within a moment.
    Step "Opening the built program as on a fresh computer, for 12 seconds"
    $freshData = Join-Path ([IO.Path]::GetTempPath()) ("gametextreader_fresh_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    $savedPath = $env:Path
    $env:GAMETEXTREADER_DATA_DIR = $freshData
    $env:Path = "$env:SystemRoot\System32;$env:SystemRoot"
    $env:QT_QPA_PLATFORM = "offscreen"
    Remove-Item Env:PYTHONHOME, Env:PYTHONPATH -ErrorAction SilentlyContinue
    $process = Start-Process -FilePath (Resolve-Path $built) -PassThru
    Start-Sleep -Seconds 12
    $closedByItself = $process.HasExited
    $exitCode = $process.ExitCode

    # What it needs from the Windows it runs on, read from the files it unpacked (a folder build
    # is already unpacked): the Visual C++ runtime is the one a fresh Windows lacks.
    $programFiles = if ($Folder) { Get-Item "dist\GameTextReader" } else { Get-ChildItem $env:TEMP -Directory -Filter "_MEI*" | Sort-Object LastWriteTime | Select-Object -Last 1 }
    $dependencyCode = 0
    if ($programFiles) {
        Step "What the program needs from Windows"
        & $python tools\check_dependencies.py $programFiles.FullName
        $dependencyCode = $LASTEXITCODE
    }

    if (-not $closedByItself) { taskkill /PID $process.Id /T /F | Out-Null }
    $env:Path = $savedPath
    Remove-Item Env:QT_QPA_PLATFORM, Env:GAMETEXTREADER_DATA_DIR -ErrorAction SilentlyContinue
    $madeLog = Test-Path (Join-Path $freshData "debug.log")
    Start-Sleep -Seconds 1
    Remove-Item -Recurse -Force $freshData -ErrorAction SilentlyContinue
    if ($closedByItself) { throw "The built program closed by itself after starting (exit code $exitCode)." }
    if (-not $madeLog) { throw "The built program stayed open but never made its data folder, so it didn't really start." }
    if ($dependencyCode -ne 0) { throw "The built program needs files a fresh Windows doesn't have. The list above says which." }
    Write-Host "It started in an empty data folder, stayed open, and has what it needs." -ForegroundColor Green
}
# The SHA-256 of the built program, for the release notes: people can check their download against it.
$hash = (Get-FileHash -Algorithm SHA256 -Path $built).Hash.ToLower()
$hashFile = "$built.sha256"
"$hash  $(Split-Path $built -Leaf)" | Set-Content -Path $hashFile -Encoding ascii
Write-Host "SHA-256: $hash" -ForegroundColor Green
Write-Host "Saved in $(Resolve-Path $hashFile)"

$minutes = [math]::Round(((Get-Date) - $started).TotalMinutes, 1)
Write-Host "`nDone in $minutes minutes: $(Resolve-Path $built)" -ForegroundColor Green
