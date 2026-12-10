$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
$compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('ticker-tests-' + [Guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($scratch)

try {
    $testExecutable = Join-Path $scratch 'RegressionTests.exe'
    $sources = (Get-ChildItem -LiteralPath (Join-Path $projectRoot 'src') -Filter '*.cs').FullName
    $tests = (Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*Tests.cs').FullName
    $manifest = Join-Path $projectRoot 'src/Ticker.manifest'
    Copy-Item -LiteralPath (Join-Path $projectRoot 'OutlookMailTicker.exe.config') -Destination "$testExecutable.config"
    $arguments = @(
        '/nologo', '/target:exe', '/platform:x64', '/codepage:65001', '/main:RegressionTests',
        "/win32manifest:$manifest",
        "/out:$testExecutable", '/reference:System.dll', '/reference:System.Core.dll',
        '/reference:System.Drawing.dll', '/reference:System.Windows.Forms.dll', '/reference:Microsoft.CSharp.dll'
    )
    & $compiler @arguments @sources @tests
    if ($LASTEXITCODE -ne 0) { throw "Regression tests failed to compile ($LASTEXITCODE)." }

    & $testExecutable
    if ($LASTEXITCODE -ne 0) { throw "Regression tests failed ($LASTEXITCODE)." }
}
finally {
    Remove-Item -LiteralPath $scratch -Recurse -Force
}
