# VS Dosya Donusturucu kurulumu: exe'yi kurar + sag tik menusune ekler
# Kullanim: powershell -ExecutionPolicy Bypass -File kurulum.ps1
$ErrorActionPreference = "Stop"

$dir = Join-Path $env:LOCALAPPDATA "VS Dosya Donusturucu"
$exe = Join-Path $dir "VS Dosya Donusturucu.exe"
New-Item -ItemType Directory -Force $dir | Out-Null

$dist = $null
$distDir = Join-Path $PSScriptRoot "..\dist"
if (Test-Path $distDir) {
    $dist = Get-ChildItem $distDir -Filter *.exe | Select-Object -First 1
}

if ($dist) {
    Copy-Item $dist.FullName $exe -Force
    Write-Host "Exe kuruldu: $exe"
} else {
    Write-Host "Yerel derleme yok, GitHub'dan indiriliyor..."
    $url = "https://github.com/VolatileShop/vs-dosya-donusturucu/releases/latest/download/VS.Dosya.Donusturucu.exe"
    Invoke-WebRequest -Uri $url -OutFile $exe -UseBasicParsing
    Write-Host "Exe indirildi: $exe"
}

# Sag tik menusu (tum dosyalar icin, kullanici duzeyinde)
reg add "HKCU\Software\Classes\*\shell\VSDonusturucu" /ve /d "VS Dosya Donusturucu ile donustur" /f | Out-Null
reg add "HKCU\Software\Classes\*\shell\VSDonusturucu" /v Icon /d "$exe" /f | Out-Null
reg add "HKCU\Software\Classes\*\shell\VSDonusturucu" /v MultiSelectModel /d "Player" /f | Out-Null

$cmdKey = "HKCU:\Software\Classes\`*\shell\VSDonusturucu\command"
New-Item -Path $cmdKey -Force | Out-Null
Set-ItemProperty -Path $cmdKey -Name "(default)" -Value ('"' + $exe + '" "%1"')

# Masaustu + Baslat menusu kisayollari
$ws = New-Object -ComObject WScript.Shell

$desktop = [Environment]::GetFolderPath("Desktop")
$lnk = $ws.CreateShortcut((Join-Path $desktop "VS Dosya Donusturucu.lnk"))
$lnk.TargetPath = $exe
$lnk.WorkingDirectory = $dir
$lnk.Description = "VS Dosya Donusturucu"
$lnk.Save()

$startMenu = [Environment]::GetFolderPath("Programs")
$lnk2 = $ws.CreateShortcut((Join-Path $startMenu "VS Dosya Donusturucu.lnk"))
$lnk2.TargetPath = $exe
$lnk2.WorkingDirectory = $dir
$lnk2.Description = "VS Dosya Donusturucu"
$lnk2.Save()

Write-Host ""
Write-Host "Kurulum tamamlandi!"
Write-Host "Artik herhangi bir dosyaya sag tiklayip 'VS Dosya Donusturucu"
Write-Host "ile donustur' secebilirsin. (Win11: Daha fazla secenek goster altinda)"
