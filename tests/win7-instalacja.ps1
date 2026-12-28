# Instalator dla starszych Windows: instalacja na wydaniu 64-bitowym, uruchomienie i odinstalowanie. Wspólny plik rodziny Paker.
param([string]$Setup, [string]$Regular, [string]$Key, [string]$Exe, [string]$Folder, [string]$Version)
$ErrorActionPreference = 'Stop'
$reg = "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$Key"; $name = [IO.Path]::GetFileNameWithoutExtension($Exe)
function Run-Silent([string]$file) { $p = Start-Process -FilePath (Resolve-Path $file).Path -ArgumentList '/S' -Wait -PassThru; if ($p.ExitCode -ne 0) { throw "$file -> $($p.ExitCode)" } }
gh release download --pattern $Regular --dir previous
if ($LASTEXITCODE -ne 0) { throw 'previous installer download failed' }
Run-Silent "previous/$Regular"
$old = [string](Get-ItemProperty $reg).InstallLocation
if (-not (Test-Path (Join-Path $old $Exe))) { throw '64-bit edition missing' }
Run-Silent $Setup
$now = Get-ItemProperty $reg; $root = [string]$now.InstallLocation
if ($now.DisplayVersion -ne $Version) { throw "wrong version $($now.DisplayVersion)" }
if ($root -ne "${env:ProgramFiles(x86)}\$Folder") { throw "wrong folder $root" }
if (Test-Path $old) { throw '64-bit copy left behind' }
$run = Start-Process -FilePath (Join-Path $root $Exe) -PassThru
for ($i = 0; $i -lt 40; $i++) { Start-Sleep 1; $shown = Get-Process -Name $name -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 }; if ($shown) { break } }
if (-not $shown) { throw 'program did not open a window' }
Start-Sleep 5; if (-not (Get-Process -Name $name -ErrorAction SilentlyContinue)) { throw 'program closed by itself' }
Get-Process -Name $name -ErrorAction SilentlyContinue | Stop-Process -Force; Start-Sleep 3
$un = Start-Process -FilePath (Join-Path $root 'Odinstaluj.exe') -ArgumentList '/S' -Wait -PassThru
for ($i = 0; $i -lt 40 -and (Test-Path $root); $i++) { Start-Sleep 1 }
if (Test-Path $reg) { throw 'uninstall registry key remains' }
if (Test-Path $root) { Get-ChildItem $root -Recurse | Out-String; throw 'files remain after uninstall' }
Write-Host 'Instalacja, uruchomienie i odinstalowanie: OK'
