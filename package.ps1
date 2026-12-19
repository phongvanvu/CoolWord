param([switch]$PreviewVersion)
$ErrorActionPreference = "Stop"

# 1. Biên dịch & chạy kiểm thử tự động trước khi đóng gói
$versionFile = Join-Path $PSScriptRoot 'ReleaseVersion.cs'
$manifest = Join-Path $PSScriptRoot 'ReleaseSources.txt'
$original = [IO.File]::ReadAllText($versionFile)
if ($original -notmatch 'Value = "(\d+\.\d+\.\d+)"') { throw 'Invalid release version' }
$current = [version]$Matches[1]
$previousSetup = Join-Path $PSScriptRoot 'dist\CoolWord_Setup.exe'
if (Test-Path $previousSetup) {
    $published = [version](Get-Item $previousSetup).VersionInfo.ProductVersion
    if ($published -gt $current) { throw "Version would decrease from $published to $current" }
}

# Compare file contents, ignoring CRLF conversions. Count deletions as changes.
$files = @(Get-ChildItem "$PSScriptRoot\src","$PSScriptRoot\lib" -File -Recurse |
    Where-Object { $_.FullName -notmatch '[\\/](bin|obj|\.vs)[\\/]' -and
        $_.Extension -in '.cs','.csproj','.xml','.xaml','.resx','.dll','.ico','.png' })
$files += Get-Item "$PSScriptRoot\build.ps1",$PSCommandPath
$sha = [Security.Cryptography.SHA256]::Create()
try {
    $snapshot = foreach ($file in $files) {
        $name = $file.FullName.Substring($PSScriptRoot.Length + 1).Replace('\','/')
        if ($file.Extension -in '.dll','.ico','.png') {
            $bytes = [IO.File]::ReadAllBytes($file.FullName)
        } else {
            $text = [IO.File]::ReadAllText($file.FullName) -replace '\r\n', [char]10
            $bytes = [Text.Encoding]::UTF8.GetBytes($text)
        }
        $hash = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')
        "$hash $name"
    }
} finally { $sha.Dispose() }

$state = @{}
foreach ($entry in (Get-Content $manifest -Encoding UTF8)) {
    $state[$entry.Substring(65)] = $entry.Substring(0,64)
}
$changed = 0
foreach ($entry in $snapshot) {
    $path = $entry.Substring(65)
    if ($state[$path] -ne $entry.Substring(0,64)) { $changed++ }
    $state.Remove($path)
}
$changed += $state.Count
$version = $current
if ($changed -gt 0) {
    if ($changed -ge 8 -or $current.Build -ge 65534) {
        $version = [version]::new($current.Major, ($current.Minor + 1), 0)
    } else {
        $version = [version]::new($current.Major, $current.Minor, ($current.Build + 1))
    }
}
Write-Host "CoolWord $version ($changed changed files)"
if ($PreviewVersion) { return }

try {
    if ($changed) {
        [IO.File]::WriteAllText($versionFile, $original.Replace($current.ToString(), $version.ToString()))
    }
& "$PSScriptRoot\build.ps1"

Write-Host "`n==> Đang nén tệp tin tài nguyên cho bộ cài đặt CoolWord..." -ForegroundColor Cyan

$binDir = Join-Path $PSScriptRoot "bin"
$payloadDir = Join-Path $PSScriptRoot "obj\setup_payload"
$distDir = Join-Path $PSScriptRoot "dist"

if (Test-Path $payloadDir) { Remove-Item $payloadDir -Recurse -Force }
New-Item -ItemType Directory -Path $payloadDir | Out-Null
if (-not (Test-Path $distDir)) { New-Item -ItemType Directory -Path $distDir | Out-Null }

function Compress-GzipFile($sourcePath, $destPath) {
    if (-not (Test-Path $sourcePath)) {
        throw "Không tìm thấy tệp nguồn cần đóng gói: $sourcePath"
    }
    $bytes = [System.IO.File]::ReadAllBytes($sourcePath)
    $fs = New-Object System.IO.FileStream($destPath, [System.IO.FileMode]::Create)
    try {
        $gz = New-Object System.IO.Compression.GZipStream($fs, [System.IO.Compression.CompressionMode]::Compress)
        try {
            $gz.Write($bytes, 0, $bytes.Length)
        } finally {
            $gz.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
}

Compress-GzipFile (Join-Path $binDir "CoolWord.dll") (Join-Path $payloadDir "CoolWord.dll.gz")
Compress-GzipFile (Join-Path $binDir "QRCoder.dll") (Join-Path $payloadDir "QRCoder.dll.gz")
Compress-GzipFile (Join-Path $binDir "CoolWord.Studio.exe") (Join-Path $payloadDir "CoolWord.Studio.exe.gz")
Compress-GzipFile (Join-Path $binDir "AddIn\Ribbon.xml") (Join-Path $payloadDir "Ribbon.xml.gz")

# 2. Tìm trình biên dịch C# (.NET Framework 4.0) và thư viện WPF
$fxDir = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
if (-not (Test-Path (Join-Path $fxDir "csc.exe"))) {
    $fxDir = "C:\Windows\Microsoft.NET\Framework\v4.0.30319"
}
$csc = Join-Path $fxDir "csc.exe"

$setupOut = Join-Path $payloadDir "CoolWord_Setup.exe"
$setupZip = Join-Path $payloadDir "CoolWord_Setup.zip"
$setupSrc = Join-Path $PSScriptRoot "src\CoolWord.Setup\Program.cs"

Write-Host "==> Đang biên dịch bộ cài đặt CoolWord_Setup.exe (WinForms độc lập)..." -ForegroundColor Cyan

$cscArgs = @(
    "/nologo",
    "/target:winexe",
    "/platform:anycpu",
    "/optimize+",
    "/codepage:65001",
    "/out:`"$setupOut`"",
    "/r:`"$fxDir\System.dll`"",
    "/r:`"$fxDir\System.Core.dll`"",
    "/r:`"$fxDir\System.Drawing.dll`"",
    "/r:`"$fxDir\System.Windows.Forms.dll`"",
    "/resource:`"$payloadDir\CoolWord.dll.gz`",CoolWord.Setup.Payload.CoolWord.dll.gz",
    "/resource:`"$payloadDir\QRCoder.dll.gz`",CoolWord.Setup.Payload.QRCoder.dll.gz",
    "/resource:`"$payloadDir\CoolWord.Studio.exe.gz`",CoolWord.Setup.Payload.CoolWord.Studio.exe.gz",
    "/resource:`"$payloadDir\Ribbon.xml.gz`",CoolWord.Setup.Payload.Ribbon.xml.gz",
    "`"$versionFile`"",
    "`"$setupSrc`""
)

$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $csc
$psi.Arguments = ($cscArgs -join " ")
$psi.UseShellExecute = $false
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true

$proc = [System.Diagnostics.Process]::Start($psi)
$stdout = $proc.StandardOutput.ReadToEnd()
$stderr = $proc.StandardError.ReadToEnd()
$proc.WaitForExit()

if ($stdout) { Write-Host $stdout }
if ($stderr) { Write-Host $stderr -ForegroundColor Yellow }
if ($proc.ExitCode -ne 0) {
    throw "Biên dịch bộ cài đặt thất bại (exit code $($proc.ExitCode))!"
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
if (Test-Path $setupZip) { Remove-Item $setupZip -Force }
$zipTempDir = Join-Path $payloadDir "zip_stage"
if (Test-Path $zipTempDir) { Remove-Item $zipTempDir -Recurse -Force }
New-Item -ItemType Directory -Path $zipTempDir | Out-Null
Copy-Item $setupOut (Join-Path $zipTempDir "CoolWord_Setup.exe") -Force
[System.IO.Compression.ZipFile]::CreateFromDirectory($zipTempDir, $setupZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

Copy-Item $setupZip,$setupOut -Destination $distDir -Force
$setupOut = Join-Path $distDir "CoolWord_Setup.exe"
$setupZip = Join-Path $distDir "CoolWord_Setup.zip"
$info = Get-Item $setupOut
$zipInfo = Get-Item $setupZip
Write-Host "`n==> Đã tạo bộ cài đặt thành công: $($info.FullName) ($([Math]::Round($info.Length / 1KB, 1)) KB)" -ForegroundColor Green
Write-Host "==> Đã đóng gói ZIP: $($zipInfo.FullName) ($([Math]::Round($zipInfo.Length / 1KB, 1)) KB)" -ForegroundColor Green

    if ($changed) {
        [IO.File]::WriteAllLines($manifest, [string[]]($snapshot | Sort-Object { $_.Substring(65) }))
    }
} catch {
    if ($changed) { [IO.File]::WriteAllText($versionFile, $original) }
    throw
}
