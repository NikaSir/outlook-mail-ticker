param(
    [Parameter(Mandatory = $true)][string]$SourceDirectory,
    [Parameter(Mandatory = $true)][string]$ArchivePath,
    [DateTimeOffset]$BuildTimestamp = [DateTimeOffset]::Now
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression

$stream = [System.IO.File]::Open($ArchivePath, [System.IO.FileMode]::CreateNew)
try {
    $archive = [System.IO.Compression.ZipArchive]::new($stream, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    try {
        foreach ($name in 'OutlookMailTicker.exe', 'OutlookMailTicker.exe.config', 'NikaS.OutlookMailTicker.Addin.dll',
            'OutlookMailTicker.integrity',
            'vendor/one-c-office/NikaS-Outlook-Setup.exe', 'Demo.cmd', 'README.txt', 'LICENSE') {
            $entry = $archive.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
            $entry.LastWriteTime = $BuildTimestamp
            $inputFile = [System.IO.File]::OpenRead((Join-Path $SourceDirectory $name))
            try {
                $entryStream = $entry.Open()
                try { $inputFile.CopyTo($entryStream) }
                finally { $entryStream.Dispose() }
            }
            finally { $inputFile.Dispose() }
        }
    }
    finally { $archive.Dispose() }
}
finally { $stream.Dispose() }
