#Requires -Version 7.0

[CmdletBinding()]
param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Debug",

    [bool]$LockedMode = $true,

    [ValidateNotNullOrEmpty()]
    [string]$RuntimeIdentifier = "win-x64",

    [string]$ResultsDirectory,

    [switch]$NoBootstrap,

    [switch]$NoBuild,

    [switch]$NoRestore
)

. (Join-Path $PSScriptRoot "../internal/common.ps1")

$repositoryRoot = Get-RepositoryRoot -ScriptRoot $PSScriptRoot

if (-not $PSBoundParameters.ContainsKey('ResultsDirectory')) {
    $ResultsDirectory = Join-Path (Get-ArtifactsRoot $repositoryRoot) 'test-results' ([guid]::NewGuid().ToString('N'))
}
$solutionPath = Get-SolutionPath -RepositoryRoot $repositoryRoot
$resolvedResultsDirectory = Resolve-RepositoryPath -RepositoryRoot $repositoryRoot -PathValue $ResultsDirectory
$buildArtifactsPath = Get-BuildArtifactsPath -RepositoryRoot $repositoryRoot

Invoke-RepositoryBootstrap `
    -RepositoryRoot $repositoryRoot `
    -LockedMode $LockedMode `
    -RuntimeIdentifiers @($RuntimeIdentifier) `
    -Skip:$NoBootstrap

Write-Step "Running automated tests"
New-Item -Path $resolvedResultsDirectory -ItemType Directory -Force | Out-Null

$arguments = @(
    "test",
    $solutionPath,
    "-c",
    $Configuration,
    "--logger",
    "trx;LogFileName=onlyexo365-tests.trx",
    "--results-directory",
    $resolvedResultsDirectory,
    "--artifacts-path",
    $buildArtifactsPath,
    "--environment", "ONLYEXO365_REPOSITORY_ROOT=$repositoryRoot",
    "--disable-build-servers",
    "--verbosity",
    "minimal"
)

if ($NoBuild) {
    $arguments += "--no-build"
}

if ($NoRestore -or (-not $NoBootstrap)) {
    $arguments += "--no-restore"
}

Invoke-DotNetCommand -Arguments $arguments -ErrorMessage "dotnet test failed"
Write-Success "Tests completed"
