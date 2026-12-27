# VS Dosya Donusturucu kaldirma
# Kullanim: powershell -ExecutionPolicy Bypass -File kaldir.ps1
reg delete "HKCU\Software\Classes\*\shell\VSDonusturucu" /f 2>$null
$desktop = [Environment]::GetFolderPath("Desktop")
$programs = [Environment]::GetFolderPath("Programs")
Remove-Item (Join-Path $desktop "VS Dosya Donusturucu.lnk") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $programs "VS Dosya Donusturucu.lnk") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $env:LOCALAPPDATA "VS Dosya Donusturucu") -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "Kaldirma tamamlandi."
