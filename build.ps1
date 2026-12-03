$ErrorActionPreference = 'Continue'
$py = "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe"
$src = $PSScriptRoot
Set-Location $src

Write-Output '--- prerequisites ---'
& $py -c "import PyInstaller, sounddevice, numpy, win32com.client; print('deps ok')" 2>&1

Write-Output '--- building ---'
& $py -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name DiscordMic `
    --collect-all sounddevice `
    --add-data "vbcable;vbcable" `
    --add-data "vbaudio_signer.cer;." `
    discord_mic.py 2>&1 | Select-Object -Last 25

Write-Output '--- result ---'
$exe = Join-Path $src 'dist\DiscordMic.exe'
if (Test-Path $exe) {
    $fi = Get-Item $exe
    Write-Output ("built: " + $fi.FullName)
    Write-Output ("size : " + [math]::Round($fi.Length / 1MB, 1) + " MB")
} else {
    Write-Output 'BUILD FAILED - no exe'
}