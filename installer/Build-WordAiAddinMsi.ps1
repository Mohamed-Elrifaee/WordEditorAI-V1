param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [string]$Version = '1.0.0',
    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Resolve-MSBuildPath {
    $vswherePath = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (Test-Path $vswherePath) {
        $installationPath = & $vswherePath -latest -products * -requires Microsoft.Component.MSBuild -property installationPath
        if (-not [string]::IsNullOrWhiteSpace($installationPath)) {
            $candidate = Join-Path $installationPath 'MSBuild\Current\Bin\MSBuild.exe'
            if (Test-Path $candidate) {
                return $candidate
            }
        }
    }

    $fallback = 'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe'
    if (Test-Path $fallback) {
        return $fallback
    }

    throw 'MSBuild.exe could not be located. Install Visual Studio with MSBuild support or update the build script.'
}

function Resolve-OrcaTemplatePath {
    $windowsKitsBin = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin'
    if (-not (Test-Path $windowsKitsBin)) {
        throw 'Windows Kits 10 bin directory was not found. Install the Windows SDK MSI tools.'
    }

    $candidate = Get-ChildItem -Path $windowsKitsBin -Filter 'Orca-x86_en-us.msi' -Recurse -File -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending |
        Select-Object -First 1
    if ($null -eq $candidate) {
        throw 'Orca-x86_en-us.msi could not be located under the Windows Kits installation.'
    }

    return $candidate.FullName
}

$repoRoot = Split-Path -Parent $PSScriptRoot
$solutionPath = Join-Path $repoRoot 'WordAiAddin.sln'
$projectOutput = Join-Path $repoRoot ("src\WordAiAddin\bin\{0}" -f $Configuration)
$artifactsRoot = Join-Path $repoRoot 'artifacts\installer'
$payloadRoot = Join-Path $artifactsRoot 'payload'
$msiPath = Join-Path $artifactsRoot ("WordAiAddin-{0}.msi" -f $Version)
$cabPath = Join-Path $artifactsRoot 'WordAiAddin.cab'
$ddfPath = Join-Path $artifactsRoot 'WordAiAddin.ddf'
$msbuildPath = Resolve-MSBuildPath
$templateMsiPath = Resolve-OrcaTemplatePath

if (-not $SkipBuild) {
    & $msbuildPath $solutionPath /t:Clean,Build /p:Configuration=$Configuration
    if ($LASTEXITCODE -ne 0) {
        throw "MSBuild failed with exit code $LASTEXITCODE."
    }
}

$payloadFiles = @(
    @{
        Id = 'WordAiAddinVsto'
        FileName = 'WordAiAddin.vsto'
        SourcePath = Join-Path $projectOutput 'WordAiAddin.vsto'
        Version = $null
    },
    @{
        Id = 'WordAiAddinManifest'
        FileName = 'WordAiAddin.dll.manifest'
        SourcePath = Join-Path $projectOutput 'WordAiAddin.dll.manifest'
        Version = $null
    },
    @{
        Id = 'WordAiAddinDll'
        FileName = 'WordAiAddin.dll'
        SourcePath = Join-Path $projectOutput 'WordAiAddin.dll'
        Version = (Get-Item (Join-Path $projectOutput 'WordAiAddin.dll')).VersionInfo.FileVersion
    },
    @{
        Id = 'OfficeToolsUtilities'
        FileName = 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll'
        SourcePath = Join-Path $projectOutput 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll'
        Version = (Get-Item (Join-Path $projectOutput 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll')).VersionInfo.FileVersion
    }
)

foreach ($payloadFile in $payloadFiles) {
    if (-not (Test-Path $payloadFile.SourcePath)) {
        throw "Required payload file '$($payloadFile.SourcePath)' was not found. Build the add-in first."
    }
}

if (Test-Path $artifactsRoot) {
    Remove-Item $artifactsRoot -Recurse -Force
}

New-Item -ItemType Directory -Path $artifactsRoot | Out-Null
New-Item -ItemType Directory -Path $payloadRoot | Out-Null

foreach ($payloadFile in $payloadFiles) {
    Copy-Item $payloadFile.SourcePath -Destination (Join-Path $payloadRoot $payloadFile.FileName)
    $payloadFile.SourcePath = Join-Path $payloadRoot $payloadFile.FileName
    $payloadFile.FileSize = [int](Get-Item $payloadFile.SourcePath).Length
}

Copy-Item $templateMsiPath -Destination $msiPath

$productName = 'WordAiAddin'
$manufacturer = 'WordAiAddin contributors'
$upgradeCode = '{B2EAF3D7-0D0D-4A33-BE19-6A1C2E1C7F20}'
$productCode = ([guid]::NewGuid().ToString('B')).ToUpperInvariant()
$packageCode = ([guid]::NewGuid().ToString('B')).ToUpperInvariant()
$filesComponentId = ([guid]::NewGuid().ToString('B')).ToUpperInvariant()
$tick = [char]96

$installer = New-Object -ComObject WindowsInstaller.Installer
$database = $installer.OpenDatabase($msiPath, 1)

function Invoke-MsiSql {
    param([string]$Sql)

    $view = $database.OpenView($Sql)
    try {
        $view.Execute()
    }
    finally {
        if ($null -ne $view) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($view)
        }
    }
}

function Add-MsiRow {
    param(
        [string]$TableName,
        [hashtable]$Values
    )

    $columns = $Values.Keys
    $columnSql = ($columns | ForEach-Object { $tick + $_ + $tick }) -join ','
    $valueSql = ($columns | ForEach-Object {
            $value = $Values[$_]
            if ($null -eq $value) {
                'NULL'
            }
            elseif ($value -is [int] -or $value -is [long]) {
                $value.ToString([System.Globalization.CultureInfo]::InvariantCulture)
            }
            else {
                "'" + ([string]$value).Replace("'", "''") + "'"
            }
        }) -join ','

    Invoke-MsiSql ('INSERT INTO ' + $tick + $TableName + $tick + ' (' + $columnSql + ') VALUES (' + $valueSql + ')')
}

$tableQuery = $database.OpenView('SELECT ' + $tick + 'Name' + $tick + ' FROM ' + $tick + '_Tables' + $tick)
$tableQuery.Execute()
$tablesToClear = New-Object System.Collections.Generic.List[string]
while ($true) {
    $record = $tableQuery.Fetch()
    if ($null -eq $record) {
        break
    }

    $tableName = $record.StringData(1)
    if ($tableName -notin @('_Tables', '_Columns', '_Validation')) {
        $tablesToClear.Add($tableName)
    }
}
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($tableQuery)

foreach ($tableName in $tablesToClear) {
    Invoke-MsiSql ('DELETE FROM ' + $tick + $tableName + $tick)
}

$summaryInfo = $database.SummaryInformation(20)
$summaryInfo.Property(2) = $productName
$summaryInfo.Property(3) = 'Microsoft Word VSTO add-in MSI package'
$summaryInfo.Property(4) = $manufacturer
$summaryInfo.Property(5) = 'Word VSTO;AI;OpenRouter;Local AI'
$summaryInfo.Property(6) = 'Current-user MSI package for the WordAiAddin Word VSTO add-in.'
$summaryInfo.Property(7) = 'Intel;1033'
$summaryInfo.Property(9) = $packageCode
$summaryInfo.Property(14) = 200
$summaryInfo.Property(15) = 2
$summaryInfo.Persist()
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($summaryInfo)

$propertyRows = @(
    @{ Property = 'ProductName'; Value = $productName },
    @{ Property = 'ProductCode'; Value = $productCode },
    @{ Property = 'ProductVersion'; Value = $Version },
    @{ Property = 'Manufacturer'; Value = $manufacturer },
    @{ Property = 'UpgradeCode'; Value = $upgradeCode },
    @{ Property = 'ARPNOMODIFY'; Value = '1' },
    @{ Property = 'ARPNOREPAIR'; Value = '1' }
)
foreach ($row in $propertyRows) { Add-MsiRow -TableName 'Property' -Values $row }

$directoryRows = @(
    @{ Directory = 'TARGETDIR'; Directory_Parent = $null; DefaultDir = 'SourceDir' },
    @{ Directory = 'LocalAppDataFolder'; Directory_Parent = 'TARGETDIR'; DefaultDir = '.' },
    @{ Directory = 'ProgramsLocalFolder'; Directory_Parent = 'LocalAppDataFolder'; DefaultDir = 'Programs' },
    @{ Directory = 'INSTALLFOLDER'; Directory_Parent = 'ProgramsLocalFolder'; DefaultDir = 'WordAiAddin' }
)
foreach ($row in $directoryRows) { Add-MsiRow -TableName 'Directory' -Values $row }

Add-MsiRow -TableName 'Feature' -Values @{
    Feature = 'MainFeature'
    Feature_Parent = $null
    Title = 'WordAiAddin'
    Description = 'Word VSTO add-in for AI-assisted editing via OpenRouter or local OpenAI-compatible providers.'
    Display = 1
    Level = 1
    Directory_ = 'INSTALLFOLDER'
    Attributes = 0
}

Add-MsiRow -TableName 'Component' -Values @{
    Component = 'FilesComponent'
    ComponentId = $filesComponentId
    Directory_ = 'INSTALLFOLDER'
    Attributes = 0
    Condition = $null
    KeyPath = 'WordAiAddinVsto'
}
Add-MsiRow -TableName 'FeatureComponents' -Values @{ Feature_ = 'MainFeature'; Component_ = 'FilesComponent' }

$sequence = 1
foreach ($payloadFile in $payloadFiles) {
    Add-MsiRow -TableName 'File' -Values @{
        File = $payloadFile.Id
        Component_ = 'FilesComponent'
        FileName = $payloadFile.FileName
        FileSize = $payloadFile.FileSize
        Version = $payloadFile.Version
        Language = $null
        Attributes = 512
        Sequence = $sequence
    }

    $sequence += 1
}

$executeSequenceRows = @(
    @{ Action = 'ValidateProductID'; Condition = $null; Sequence = 700 },
    @{ Action = 'CostInitialize'; Condition = $null; Sequence = 800 },
    @{ Action = 'FileCost'; Condition = $null; Sequence = 900 },
    @{ Action = 'CostFinalize'; Condition = $null; Sequence = 1000 },
    @{ Action = 'InstallValidate'; Condition = $null; Sequence = 1400 },
    @{ Action = 'InstallInitialize'; Condition = $null; Sequence = 1500 },
    @{ Action = 'ProcessComponents'; Condition = $null; Sequence = 1600 },
    @{ Action = 'RemoveFiles'; Condition = $null; Sequence = 3500 },
    @{ Action = 'InstallFiles'; Condition = $null; Sequence = 4000 },
    @{ Action = 'RegisterUser'; Condition = $null; Sequence = 6000 },
    @{ Action = 'RegisterProduct'; Condition = $null; Sequence = 6100 },
    @{ Action = 'PublishFeatures'; Condition = $null; Sequence = 6300 },
    @{ Action = 'PublishProduct'; Condition = $null; Sequence = 6400 },
    @{ Action = 'InstallFinalize'; Condition = $null; Sequence = 6600 }
)
foreach ($row in $executeSequenceRows) { Add-MsiRow -TableName 'InstallExecuteSequence' -Values $row }

$uiSequenceRows = @(
    @{ Action = 'ValidateProductID'; Condition = $null; Sequence = 700 },
    @{ Action = 'CostInitialize'; Condition = $null; Sequence = 800 },
    @{ Action = 'FileCost'; Condition = $null; Sequence = 900 },
    @{ Action = 'CostFinalize'; Condition = $null; Sequence = 1000 },
    @{ Action = 'ExecuteAction'; Condition = $null; Sequence = 1300 }
)
foreach ($row in $uiSequenceRows) { Add-MsiRow -TableName 'InstallUISequence' -Values $row }

Add-MsiRow -TableName 'Media' -Values @{ DiskId = 1; LastSequence = $payloadFiles.Count; DiskPrompt = $null; Cabinet = '#WordAiAddin.cab'; VolumeLabel = $null; Source = $null }

$database.Commit()
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($database)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($installer)

$ddfLines = @(
    '; Generated by Build-WordAiAddinMsi.ps1',
    '.OPTION EXPLICIT',
    '.Set CabinetNameTemplate=WordAiAddin.cab',
    ('.Set DiskDirectoryTemplate=' + $artifactsRoot),
    '.Set CompressionType=MSZIP',
    '.Set Cabinet=ON',
    '.Set Compress=ON',
    '.Set MaxDiskSize=0',
    ('.Set DiskDirectory1=' + $artifactsRoot)
)
foreach ($payloadFile in $payloadFiles) {
    $ddfLines += ('"{0}" {1}' -f $payloadFile.SourcePath, $payloadFile.Id)
}
Set-Content -Path $ddfPath -Value $ddfLines -Encoding ASCII

Push-Location $artifactsRoot
try {
    & makecab.exe /F $ddfPath | Out-Null
}
finally {
    Pop-Location
}

if ($LASTEXITCODE -ne 0) {
    throw "makecab.exe failed with exit code $LASTEXITCODE."
}
if (-not (Test-Path $cabPath)) {
    throw "Expected cabinet '$cabPath' was not created."
}

$installer = New-Object -ComObject WindowsInstaller.Installer
$database = $installer.OpenDatabase($msiPath, 1)
$view = $database.OpenView('INSERT INTO `_Streams` (`Name`,`Data`) VALUES (?, ?)')
$record = $installer.CreateRecord(2)
$record.StringData(1) = 'WordAiAddin.cab'
$record.SetStream(2, $cabPath)
$view.Execute($record)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($record)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($view)
$database.Commit()
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($database)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($installer)

Remove-Item $cabPath -Force
Remove-Item $ddfPath -Force
foreach ($tempName in @('setup.inf', 'setup.rpt')) {
    foreach ($candidate in @((Join-Path $repoRoot $tempName), (Join-Path $artifactsRoot $tempName))) {
        if (Test-Path $candidate) {
            Remove-Item $candidate -Force
        }
    }
}

Write-Host "MSI created at $msiPath"
