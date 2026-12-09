$ErrorActionPreference = "Stop"

# 1. Biên dịch & chạy kiểm thử tự động trước khi đóng gói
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
$wpfDir = Join-Path $fxDir "WPF"

$setupOut = Join-Path $distDir "CoolWord_Setup.exe"
$setupSrc = Join-Path $PSScriptRoot "src\CoolWord.Setup\Program.cs"

Write-Host "==> Đang biên dịch bộ cài đặt CoolWord_Setup.exe..." -ForegroundColor Cyan

$cscArgs = @(
    "/nologo",
    "/target:winexe",
    "/platform:anycpu",
    "/optimize+",
    "/out:`"$setupOut`"",
    "/r:`"$fxDir\System.dll`"",
    "/r:`"$fxDir\System.Core.dll`"",
    "/r:`"$fxDir\System.Drawing.dll`"",
    "/r:`"$fxDir\System.Windows.Forms.dll`"",
    "/r:`"$fxDir\System.Xaml.dll`"",
    "/r:`"$wpfDir\WindowsBase.dll`"",
    "/r:`"$wpfDir\PresentationCore.dll`"",
    "/r:`"$wpfDir\PresentationFramework.dll`"",
    "/resource:`"$payloadDir\CoolWord.dll.gz`",CoolWord.Setup.Payload.CoolWord.dll.gz",
    "/resource:`"$payloadDir\QRCoder.dll.gz`",CoolWord.Setup.Payload.QRCoder.dll.gz",
    "/resource:`"$payloadDir\CoolWord.Studio.exe.gz`",CoolWord.Setup.Payload.CoolWord.Studio.exe.gz",
    "/resource:`"$payloadDir\Ribbon.xml.gz`",CoolWord.Setup.Payload.Ribbon.xml.gz",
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

$info = Get-Item $setupOut
Write-Host "`n==> Đã tạo bộ cài đặt thành công: $($info.FullName) ($([Math]::Round($info.Length / 1KB, 1)) KB)" -ForegroundColor Green
