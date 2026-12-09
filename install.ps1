$ErrorActionPreference = "Stop"

if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
    Write-Host "CẢNH BÁO: Microsoft Word đang mở. Hãy đóng tất cả cửa sổ Word trước khi cài đặt hoặc khởi động lại Word sau khi hoàn tất." -ForegroundColor Yellow
}

$dllPath = "$PSScriptRoot\bin\CoolWord.dll"
if (-not (Test-Path $dllPath)) {
    & "$PSScriptRoot\build.ps1"
}

Get-ChildItem -Path "$PSScriptRoot\bin" -Filter "*.dll" -ErrorAction SilentlyContinue | ForEach-Object {
    try { Unblock-File -Path $_.FullName -ErrorAction SilentlyContinue } catch {}
}

Write-Host "==> Đang đăng ký Add-in CoolWord vào Microsoft Word (Current User - không cần quyền Admin)..." -ForegroundColor Cyan
[Reflection.Assembly]::LoadFrom($dllPath) | Out-Null
$msg = ""
$ok = [CoolWord.AddIn.AddInInstaller]::InstallForCurrentUser([ref]$msg)
if ($ok) {
    Write-Host $msg -ForegroundColor Green
} else {
    throw $msg
}
