param(
    [string]$MsiPath = (Join-Path $PSScriptRoot '..\artifacts\installer\WordAiAddin-1.0.0.msi'),
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$repoRoot = Split-Path -Parent $PSScriptRoot
$defaultMsiPath = Join-Path $PSScriptRoot '..\artifacts\installer\WordAiAddin-1.0.0.msi'
$installerArtifactsRoot = Join-Path $repoRoot 'artifacts\installer'
$vstoInstallerPath = 'C:\Program Files\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe'
$installRoot = Join-Path $env:LOCALAPPDATA 'Programs\WordAiAddin'
$installedManifestPath = Join-Path $installRoot 'WordAiAddin.vsto'
$wordAddinRegistryPath = 'HKCU:\Software\Microsoft\Office\Word\Addins\WordAiAddin'

function Test-DotNet48OrLater {
    $entry = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
    if ($null -eq $entry) {
        return $false
    }

    return ($entry.Release -ge 528040)
}

function Test-VstoRuntimeInstalled {
    return (Test-Path $vstoInstallerPath)
}

function Test-WordInstalled {
    $keys = @(
        'HKLM:\SOFTWARE\Microsoft\Office\16.0\Word\InstallRoot',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Word\InstallRoot'
    )

    foreach ($key in $keys) {
        $entry = Get-ItemProperty $key -ErrorAction SilentlyContinue
        if ($null -ne $entry -and $entry.PSObject.Properties['Path'] -and -not [string]::IsNullOrWhiteSpace([string]$entry.Path)) {
            return $true
        }
    }

    return $false
}

function Get-InstalledProductCode {
    $roots = @(
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )

    foreach ($root in $roots) {
        foreach ($entry in (Get-ItemProperty $root -ErrorAction SilentlyContinue)) {
            $displayNameProperty = $entry.PSObject.Properties['DisplayName']
            $windowsInstallerProperty = $entry.PSObject.Properties['WindowsInstaller']
            if ($null -eq $displayNameProperty -or $null -eq $windowsInstallerProperty) {
                continue
            }

            if ($displayNameProperty.Value -eq 'WordAiAddin' -and [int]$windowsInstallerProperty.Value -eq 1 -and $entry.PSChildName -match '^\{[A-F0-9\-]+\}$') {
                return $entry.PSChildName
            }
        }
    }

    return $null
}

function Get-RegisteredManifestPath {
    $entry = Get-ItemProperty -Path $wordAddinRegistryPath -ErrorAction SilentlyContinue
    if ($null -eq $entry) {
        return $null
    }

    $manifestProperty = $entry.PSObject.Properties['Manifest']
    if ($null -eq $manifestProperty) {
        return $null
    }

    $manifestValue = [string]$manifestProperty.Value
    if ([string]::IsNullOrWhiteSpace($manifestValue)) {
        return $null
    }

    $manifestUriText = ($manifestValue -split '\|')[0]
    if ($manifestUriText -notmatch '^file:///') {
        return $null
    }

    return ([System.Uri]$manifestUriText).LocalPath
}

function Ensure-WordClosed {
    $wordProcess = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
    if ($null -ne $wordProcess) {
        throw 'Close Microsoft Word before running the installer helper.'
    }
}

function Invoke-VstoUninstall {
    $registeredManifestPath = Get-RegisteredManifestPath
    if (-not [string]::IsNullOrWhiteSpace($registeredManifestPath) -and (Test-Path $registeredManifestPath) -and (Test-Path $vstoInstallerPath)) {
        & $vstoInstallerPath /Uninstall $registeredManifestPath | Out-Null
    }

    Remove-Item -Path $wordAddinRegistryPath -Recurse -Force -ErrorAction SilentlyContinue
}

function Resolve-MsiPackagePath {
    param([string]$RequestedPath)

    if (Test-Path $RequestedPath) {
        return (Resolve-Path $RequestedPath).Path
    }

    if ($RequestedPath -eq $defaultMsiPath -and (Test-Path $installerArtifactsRoot)) {
        $discoveredPackage = Get-ChildItem -Path $installerArtifactsRoot -Filter 'WordAiAddin-*.msi' -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 1
        if ($null -ne $discoveredPackage) {
            return $discoveredPackage.FullName
        }
    }

    $buildCommand = 'powershell.exe -ExecutionPolicy Bypass -File .\installer\Build-WordAiAddinMsi.ps1 -Configuration Release'
    throw ("MSI package '{0}' was not found. Build it first with:{1}{1}  {2}" -f $RequestedPath, [Environment]::NewLine, $buildCommand)
}

$MsiPath = Resolve-MsiPackagePath -RequestedPath $MsiPath

Ensure-WordClosed

if (-not (Test-DotNet48OrLater)) {
    throw '.NET Framework 4.8 or later is required before installing WordAiAddin.'
}

if (-not (Test-VstoRuntimeInstalled)) {
    throw 'Microsoft Visual Studio Tools for Office Runtime is required before installing WordAiAddin.'
}

if (-not (Test-WordInstalled)) {
    throw 'Microsoft Word Desktop was not detected. Install Word before installing WordAiAddin.'
}

$existingProductCode = Get-InstalledProductCode
if (-not [string]::IsNullOrWhiteSpace($existingProductCode)) {
    Invoke-VstoUninstall

    $uninstallArguments = @('/x', $existingProductCode)
    if ($Quiet) {
        $uninstallArguments += '/qn'
    }

    $uninstallProcess = Start-Process -FilePath msiexec.exe -ArgumentList $uninstallArguments -Wait -PassThru
    if ($uninstallProcess.ExitCode -ne 0) {
        throw "Failed to remove the existing WordAiAddin MSI installation. msiexec exit code: $($uninstallProcess.ExitCode)."
    }
}

$installArguments = @('/i', ('"{0}"' -f (Resolve-Path $MsiPath).Path))
if ($Quiet) {
    $installArguments += '/qn'
}

$installProcess = Start-Process -FilePath msiexec.exe -ArgumentList $installArguments -Wait -PassThru
if ($installProcess.ExitCode -ne 0) {
    throw "msiexec.exe failed with exit code $($installProcess.ExitCode)."
}

if (-not (Test-Path $installedManifestPath)) {
    throw "The installed VSTO manifest was not found at '$installedManifestPath'."
}

& $vstoInstallerPath /Install $installedManifestPath | Out-Null

if (-not (Test-Path $wordAddinRegistryPath)) {
    throw 'The VSTO runtime registration did not create the expected Word add-in registry entry.'
}

Set-ItemProperty -Path $wordAddinRegistryPath -Name FriendlyName -Value 'AI Writing Assistant'
Set-ItemProperty -Path $wordAddinRegistryPath -Name Description -Value 'AI-assisted editing add-in for Microsoft Word via OpenRouter or local OpenAI-compatible providers.'
Set-ItemProperty -Path $wordAddinRegistryPath -Name LoadBehavior -Value 3 -Type DWord

Write-Host 'WordAiAddin MSI installation completed successfully.'
Write-Host ('Installed files: ' + $installRoot)
Write-Host ('Registered manifest: ' + $installedManifestPath)
