$ErrorActionPreference = "Stop"

# 1. Biên dịch & chạy kiểm thử tự động trước khi đóng gói
# Net C# lines since 1.1.0. Source archives retain the last packaged version.
$baseline = 'a0fef9463b77f5ede3a015be534f8abb359178d1'
$versionFile = Join-Path $PSScriptRoot 'ReleaseVersion.cs'
if ((Get-Command git -ErrorAction SilentlyContinue) -and (Test-Path "$PSScriptRoot\.git")) {
    git -C $PSScriptRoot cat-file -e $baseline 2>$null
    if ($LASTEXITCODE -eq 0) {
        $delta = 0
        $changes = git -C $PSScriptRoot diff --numstat $baseline -- 'src/*.cs'
        if ($LASTEXITCODE -ne 0) { throw 'Cannot calculate release version' }
        foreach ($line in $changes) {
            if ($line -match '^(\d+)\s+(\d+)\s') {
                $delta += [int]$Matches[1] - [int]$Matches[2]
            }
        }
        $version = '1.1.' + [Math]::Max(0, $delta)
        $source = [IO.File]::ReadAllText($versionFile)
        $updated = $source -replace '1\.1\.\d+', $version
        if ($source -ne $updated) { [IO.File]::WriteAllText($versionFile, $updated) }
        Write-Host "CoolWord $version"
    } else { Write-Warning 'Missing baseline commit. Keeping packaged version.' }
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

$setupOut = Join-Path $distDir "CoolWord_Setup.exe"
$setupZip = Join-Path $distDir "CoolWord_Setup.zip"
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

$info = Get-Item $setupOut
$zipInfo = Get-Item $setupZip
Write-Host "`n==> Đã tạo bộ cài đặt thành công: $($info.FullName) ($([Math]::Round($info.Length / 1KB, 1)) KB)" -ForegroundColor Green
Write-Host "==> Đã đóng gói ZIP: $($zipInfo.FullName) ($([Math]::Round($zipInfo.Length / 1KB, 1)) KB)" -ForegroundColor Green
