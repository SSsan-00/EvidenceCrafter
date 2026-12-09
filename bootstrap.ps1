[CmdletBinding()]
param(
    [switch]$Publish,
    [switch]$NoBuild,
    [ValidateSet('Unit', 'Excel', 'Performance')]
    [string]$TestSuite = 'Unit',
    [ValidateSet('win-x64', 'win-x86')]
    [string]$Runtime = 'win-x64'
)

$ErrorActionPreference = 'Stop'
if ($Publish -and ($NoBuild -or $TestSuite -ne 'Unit')) {
    throw '-Publish requires a fresh build and the Unit suite.'
}
$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$solutionPath = Join-Path $projectRoot 'EvidenceCrafter.sln'
$testProject = Join-Path $projectRoot 'tests\EvidenceCrafter.Tests\EvidenceCrafter.Tests.csproj'
$appProject = Join-Path $projectRoot 'src\EvidenceCrafter.App\EvidenceCrafter.App.csproj'
$publishPath = Join-Path $projectRoot "artifacts\publish\$Runtime"

Push-Location $projectRoot
try {
    $sdkVersion = (& dotnet --version).Trim()
    if (-not $sdkVersion.StartsWith('9.')) {
        throw "EvidenceCrafter requires .NET 9 SDK 9.0.304 or a compatible newer .NET 9 SDK. Detected: $sdkVersion"
    }

    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    if (-not $NoBuild) {
        dotnet restore $solutionPath
        if ($LASTEXITCODE -ne 0) { throw 'dotnet restore failed.' }
        Write-Host ('Restore: {0:F1}s' -f $clock.Elapsed.TotalSeconds)

        $clock.Restart()
        dotnet build $solutionPath --configuration Release --no-restore
        if ($LASTEXITCODE -ne 0) { throw 'dotnet build failed.' }
        Write-Host ('Build: {0:F1}s' -f $clock.Elapsed.TotalSeconds)
    }

    $logging = @()
    $filter = switch ($TestSuite) {
        'Unit'        { 'TestCategory!=ExcelIntegration' }
        'Excel'       { 'TestCategory=ExcelIntegration&TestCategory!=ExcelBenchmark' }
        'Performance' { 'TestCategory=ExcelBenchmark|TestCategory=ExcelReadChecks' }
    }
    $previousTiming = $env:EVIDENCECRAFTER_EXCEL_TIMING
    try {
        if ($TestSuite -eq 'Performance') {
            $env:EVIDENCECRAFTER_EXCEL_TIMING = '1'
            $logging = @('--logger', 'console;verbosity=detailed')
        }
        $clock.Restart()
        dotnet test $testProject --configuration Release --no-build --filter $filter @logging
        if ($LASTEXITCODE -ne 0) { throw "dotnet test failed ($TestSuite)." }
        Write-Host ('Tests ({0}): {1:F1}s' -f $TestSuite, $clock.Elapsed.TotalSeconds)
    }
    finally {
        if ($TestSuite -eq 'Performance') {
            $env:EVIDENCECRAFTER_EXCEL_TIMING = $previousTiming
        }
    }

    if ($Publish) {
        $publishRoot = [System.IO.Path]::GetFullPath((Join-Path $projectRoot 'artifacts\publish'))
        $resolvedPublishPath = [System.IO.Path]::GetFullPath($publishPath)
        $requiredPrefix = $publishRoot.TrimEnd([System.IO.Path]::DirectorySeparatorChar) + [System.IO.Path]::DirectorySeparatorChar
        if (-not $resolvedPublishPath.StartsWith($requiredPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Refusing to clean a publish path outside the repository artifacts directory: $resolvedPublishPath"
        }

        if (Test-Path -LiteralPath $resolvedPublishPath) {
            Remove-Item -LiteralPath $resolvedPublishPath -Recurse -Force
        }

        dotnet publish $appProject `
            --configuration Release `
            --runtime $Runtime `
            --self-contained true `
            --output $resolvedPublishPath `
            -p:PublishSingleFile=true `
            -p:IncludeNativeLibrariesForSelfExtract=true `
            -p:PublishTrimmed=false
        if ($LASTEXITCODE -ne 0) { throw 'dotnet publish failed.' }

        $exePath = Join-Path $resolvedPublishPath 'EvidenceCrafter.exe'
        if (-not (Test-Path -LiteralPath $exePath)) {
            throw "Publish completed without the expected executable: $exePath"
        }

        Get-FileHash -Algorithm SHA256 -LiteralPath $exePath |
            ForEach-Object { "{0}  {1}" -f $_.Hash, (Split-Path -Leaf $_.Path) } |
            Set-Content -Encoding ascii -LiteralPath (Join-Path $resolvedPublishPath 'EvidenceCrafter.exe.sha256')

        $allowedPublishFiles = @(
            [System.IO.Path]::GetFullPath($exePath),
            [System.IO.Path]::GetFullPath((Join-Path $resolvedPublishPath 'EvidenceCrafter.exe.sha256'))
        )
        $unexpectedFiles = Get-ChildItem -LiteralPath $resolvedPublishPath -File -Recurse |
            Where-Object { [System.IO.Path]::GetFullPath($_.FullName) -notin $allowedPublishFiles }
        if ($unexpectedFiles) {
            throw "Single-file publish produced unexpected files: $($unexpectedFiles.Name -join ', ')"
        }
    }
}
finally {
    Pop-Location
}
