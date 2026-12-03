# Windows entry point: no preinstalled Python, Pandoc or uv required.
$ErrorActionPreference = 'Stop'

function Get-BootstrapChecksum {
    param([string]$ArchiveName)
    $manifest = Join-Path $PSScriptRoot 'bootstrap\uv-checksums.txt'
    foreach ($line in Get-Content -LiteralPath $manifest) {
        $parts = $line.Trim() -split '\s+'
        if ($parts.Count -eq 2 -and $parts[1] -eq $ArchiveName) {
            return $parts[0]
        }
    }
    throw "No pinned checksum for $ArchiveName"
}

function Get-LocalUv {
    $version = (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'bootstrap\uv-version.txt') -Raw).Trim()
    $toolDirectory = Join-Path $PSScriptRoot ".tools\uv-$version"
    $executable = Join-Path $toolDirectory 'uv.exe'
    if (Test-Path -LiteralPath $executable) {
        return $executable
    }
    if (-not [Environment]::Is64BitOperatingSystem) {
        throw 'Automatic setup requires 64-bit Windows.'
    }

    $archiveName = 'uv-x86_64-pc-windows-msvc.zip'
    $expectedHash = Get-BootstrapChecksum $archiveName
    $downloadDirectory = Join-Path $PSScriptRoot '.cache\bootstrap'
    New-Item -ItemType Directory -Path $downloadDirectory -Force | Out-Null
    $archivePath = Join-Path $downloadDirectory ([Guid]::NewGuid().ToString() + '.zip')
    $downloadUrl = "https://github.com/astral-sh/uv/releases/download/$version/$archiveName"
    Write-Host "Preparing local uv $version..."
    try {
        $previousProgress = $ProgressPreference
        $ProgressPreference = 'SilentlyContinue'
        try {
            Invoke-WebRequest -Uri $downloadUrl -OutFile $archivePath -UseBasicParsing
        } finally {
            $ProgressPreference = $previousProgress
        }
        $actualHash = (Get-FileHash -LiteralPath $archivePath -Algorithm SHA256).Hash
        if ($actualHash -ne $expectedHash) {
            throw 'uv download checksum mismatch; the archive will not be executed.'
        }
        Expand-Archive -LiteralPath $archivePath -DestinationPath $toolDirectory -Force
        if (-not (Test-Path -LiteralPath $executable)) {
            throw 'uv archive does not contain uv.exe at the expected location.'
        }
    } finally {
        if (Test-Path -LiteralPath $archivePath) {
            Remove-Item -LiteralPath $archivePath -Force
        }
    }
    return $executable
}

$uvPath = Get-LocalUv
$env:UV_CACHE_DIR = Join-Path $PSScriptRoot '.cache\uv'
$env:UV_PYTHON_INSTALL_DIR = Join-Path $PSScriptRoot '.tools\python'
$env:UV_NO_PROGRESS = '1'
$requirements = Join-Path $PSScriptRoot 'requirements.txt'
$entryPoint = Join-Path $PSScriptRoot 'scripts\launch.py'
$pythonOptions = @('--managed-python', '--python', '3.12')
if ($env:MD_TO_WORD_PYTHON) {
    $pythonOptions = @('--python', $env:MD_TO_WORD_PYTHON)
}
& $uvPath run --no-project --no-config @pythonOptions --with-requirements $requirements -- python -X utf8 $entryPoint @args
exit $LASTEXITCODE
