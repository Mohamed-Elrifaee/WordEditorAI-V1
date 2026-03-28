param(
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$vstoInstallerPath = 'C:\Program Files\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe'
$installRoot = Join-Path $env:LOCALAPPDATA 'Programs\WordAiAddin'
$wordAddinRegistryPath = 'HKCU:\Software\Microsoft\Office\Word\Addins\WordAiAddin'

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
        throw 'Close Microsoft Word before running the uninstall helper.'
    }
}

Ensure-WordClosed

$registeredManifestPath = Get-RegisteredManifestPath
if (-not [string]::IsNullOrWhiteSpace($registeredManifestPath) -and (Test-Path $registeredManifestPath) -and (Test-Path $vstoInstallerPath)) {
    & $vstoInstallerPath /Uninstall $registeredManifestPath | Out-Null
}

Remove-Item -Path $wordAddinRegistryPath -Recurse -Force -ErrorAction SilentlyContinue

$productCode = Get-InstalledProductCode
if (-not [string]::IsNullOrWhiteSpace($productCode)) {
    $arguments = @('/x', $productCode)
    if ($Quiet) {
        $arguments += '/qn'
    }

    $process = Start-Process -FilePath msiexec.exe -ArgumentList $arguments -Wait -PassThru
    if ($process.ExitCode -ne 0) {
        throw "msiexec.exe failed with exit code $($process.ExitCode)."
    }
}

Remove-Item -Path $installRoot -Recurse -Force -ErrorAction SilentlyContinue

Write-Host 'WordAiAddin uninstall completed successfully.'
