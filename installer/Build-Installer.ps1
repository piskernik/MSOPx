# Builds dist\MSOPx-Setup-<version>.exe. The installer is not signed yet.
# Needs the x64 edition of Visual Studio and Inno Setup 6 (https://jrsoftware.org).
param(
    [Parameter(Mandatory)] [string] $MSBuild,
    [Parameter(Mandatory)] [string] $Iscc
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$output = Join-Path $root 'src\MSOPx.AddIn\bin\Installer\'

# Start empty, so that nothing old gets into the installer.
if (Test-Path $output) { Remove-Item $output -Recurse -Force }

# Symbols would put local paths, and with them the user name, into the files.
& $MSBuild (Join-Path $root 'src\MSOPx.AddIn\MSOPx.AddIn.csproj') /restore /p:Configuration=Release /p:InstallerBuild=true `
    /p:DebugType=none /p:DebugSymbols=false "/p:OutputPath=bin\Installer\" /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }

& $Iscc /Q "/DSourceDir=$($output.TrimEnd('\'))" (Join-Path $PSScriptRoot 'MSOPx.iss')
if ($LASTEXITCODE -ne 0) { throw 'Inno Setup failed.' }
Get-ChildItem (Join-Path $root 'dist') -Filter 'MSOPx-Setup-*.exe' | Select-Object Name, Length
