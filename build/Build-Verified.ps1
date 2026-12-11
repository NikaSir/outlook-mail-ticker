param(
    [string]$CompilerHost,
    [string]$CompilerAssembly,
    [string]$SecondDirectory
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($CompilerHost) -ne [string]::IsNullOrWhiteSpace($CompilerAssembly)) {
    throw 'Specify both the compiler host and assembly, or neither.'
}
. (Join-Path $PSScriptRoot 'Package-Integrity.ps1')

function Build-TickerPackage([string]$directory, [string]$publicKeyPath, [System.Security.Cryptography.RSA]$key) {
    $build = Join-Path $directory 'Build.cmd'
    if ($CompilerHost) {
        & $build --compile $publicKeyPath $CompilerHost $CompilerAssembly
    }
    else {
        & $build --compile $publicKeyPath
    }
    if ($LASTEXITCODE -ne 0) { throw "Compilation failed in $directory." }
    Write-PackageIntegrity $directory $key
}

$sourceDirectory = Split-Path -Parent $PSScriptRoot
$temporary = Join-Path ([IO.Path]::GetTempPath()) ('OutlookMailTicker-build-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($temporary)
try {
    # The private key stays in this process. Only the public key resource is written to disk.
    $key = [System.Security.Cryptography.RSACng]::new(3072)
    try {
        $publicKeyPath = Join-Path $temporary 'OutlookPackagePublicKey.txt'
        Write-PackagePublicKey $publicKeyPath $key

        Build-TickerPackage $sourceDirectory $publicKeyPath $key
        if ($SecondDirectory) {
            Build-TickerPackage $SecondDirectory $publicKeyPath $key
        }
    }
    finally { $key.Dispose() }
}
finally { Remove-Item -LiteralPath $temporary -Recurse -Force }
