# VS Dosya Donusturucu kaldirma
# Kullanim: powershell -ExecutionPolicy Bypass -File kaldir.ps1
reg delete "HKCU\Software\Classes\*\shell\VSDonusturucu" /f 2>$null
Remove-Item (Join-Path $env:LOCALAPPDATA "VS Dosya Donusturucu") -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "Kaldirma tamamlandi."
