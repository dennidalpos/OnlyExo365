#Requires -Version 7.0

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string[]]$Path,

    [string]$SignerSubject = "CN=OnlyExo365 CI Validation",
    [string]$TimestampUrl = "http://timestamp.digicert.com"
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "signing-helpers.ps1")

function New-ValidationPfx {
    param([string]$Subject, [string]$Destination, [string]$Password)

    $rsa = [System.Security.Cryptography.RSA]::Create(2048)
    $cert = $null
    try {
        $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
            $Subject, $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $usage = [System.Security.Cryptography.OidCollection]::new()
        $null = $usage.Add([System.Security.Cryptography.Oid]::new("1.3.6.1.5.5.7.3.3"))
        $request.CertificateExtensions.Add(
            [System.Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($usage, $false))
        $cert = $request.CreateSelfSigned([DateTimeOffset]::UtcNow.AddMinutes(-5), [DateTimeOffset]::UtcNow.AddDays(1))
        [IO.File]::WriteAllBytes($Destination, $cert.Export("Pfx", $Password))
        return $cert.Thumbprint
    }
    finally {
        if ($cert) { $cert.Dispose() }
        $rsa.Dispose()
    }
}

$scriptDirectory = Split-Path -Parent $MyInvocation.MyCommand.Path
$repositoryRoot = Split-Path -Parent $scriptDirectory
$signScript = Join-Path $scriptDirectory "sign-artifacts.ps1"
$verifyScript = Join-Path $scriptDirectory "verify-signatures.ps1"

if (-not (Test-Path $signScript -PathType Leaf)) {
    Stop-WithError "Signing script not found: $signScript"
}

if (-not (Test-Path $verifyScript -PathType Leaf)) {
    Stop-WithError "Signature verification script not found: $verifyScript"
}

$resolvedPaths = @()
foreach ($entry in $Path) {
    foreach ($item in ($entry -split ',')) {
        if ([string]::IsNullOrWhiteSpace($item)) {
            continue
        }

        $resolvedPath = Resolve-RepositoryPath -RepositoryRoot $repositoryRoot -PathValue $item.Trim()
        if (-not (Test-Path $resolvedPath)) {
            Stop-WithError "Input path not found: $resolvedPath"
        }

        $resolvedPaths += $resolvedPath
    }
}

$temporaryRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("onlyexo365-signing-validation-" + [guid]::NewGuid().ToString("N"))
$certificatePath = Join-Path $temporaryRoot "validation-signing.pfx"
$clonedTargets = New-Object System.Collections.Generic.List[string]
$certificateThumbprint = $null

$TimestampUrl = Resolve-TimestampUrl -Url $TimestampUrl

New-Item -Path $temporaryRoot -ItemType Directory -ErrorAction Stop | Out-Null
try {

    Write-Step "Preparing disposable artifact copies for signature validation"

    for ($index = 0; $index -lt $resolvedPaths.Count; $index++) {
        $sourcePath = $resolvedPaths[$index]
        $sourceItem = Get-Item -Path $sourcePath
        $destinationPath = Join-Path $temporaryRoot ("input-{0}-{1}" -f $index, $sourceItem.Name)

        if ($sourceItem.PSIsContainer) {
            Copy-Item -Path $sourceItem.FullName -Destination $destinationPath -Recurse -Force
        }
        else {
            Copy-Item -Path $sourceItem.FullName -Destination $destinationPath -Force
        }

        [void]$clonedTargets.Add($destinationPath)
        Write-Info "Copied $($sourceItem.FullName) -> $destinationPath"
    }

    Write-Step "Creating disposable code-signing certificate"
    $certificatePasswordPlain = [guid]::NewGuid().ToString("N") + "!"
    $certificateThumbprint = New-ValidationPfx -Subject $SignerSubject -Destination $certificatePath -Password $certificatePasswordPlain

    Write-Info "Disposable certificate thumbprint: $certificateThumbprint"

    Write-Step "Signing disposable artifact copies"
    $global:LASTEXITCODE = 0
    & $signScript `
        -Path $clonedTargets.ToArray() `
        -CertificatePath $certificatePath `
        -CertificatePassword $certificatePasswordPlain `
        -TimestampUrl $TimestampUrl `
        -AllowUntrustedSigner
    if ($LASTEXITCODE -ne 0) { throw "Disposable signature validation failed ($LASTEXITCODE)." }

    Write-Step "Verifying disposable artifact signatures"
    & $verifyScript `
        -Path $clonedTargets.ToArray() `
        -ExpectedThumbprint $certificateThumbprint `
        -AllowUntrustedSigner
    if ($LASTEXITCODE -ne 0) { throw "Disposable signature validation failed ($LASTEXITCODE)." }

    Write-Success "Disposable artifact signing path validated successfully."
}
finally {
    if (Test-Path -LiteralPath $temporaryRoot) {
        $owned = Get-Item -LiteralPath $temporaryRoot
        if ($owned.FullName -ne [IO.Path]::GetFullPath($temporaryRoot) -or
            ($owned.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Refusing cleanup of redirected validation directory."
        }
        Remove-Item -LiteralPath $temporaryRoot -Recurse -Force -ErrorAction Stop
    }
}

