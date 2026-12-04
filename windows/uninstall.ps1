<#
  Office-Live – odinstalace: odebere registrace word-live, excel-live a ppt-live z %USERPROFILE%\.claude.json a smaže
  %USERPROFILE%\.claude\tools\office-live. Balíčky mcp/pywin32 a pokyn v CLAUDE.md ponechá.
  powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
#>
param([string]$TargetHome = $env:USERPROFILE)
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$dest = Join-Path $TargetHome ".claude\tools\office-live"
$cfg = Join-Path $TargetHome ".claude.json"
$py = (Get-Command python -ErrorAction SilentlyContinue).Source
$reg = Join-Path $here "register.py"
if (-not (Test-Path $reg)) { $reg = Join-Path $env:TEMP "wordlive-register.py"; Copy-Item (Join-Path $dest "register.py") $reg -ErrorAction SilentlyContinue }
if ($py -and (Test-Path $reg) -and (Test-Path $cfg)) { & $py $reg remove $cfg; & $py $reg remove $cfg "excel-live"; & $py $reg remove $cfg "ppt-live" }
$ctoml = Join-Path $TargetHome ".codex\config.toml"
if ($py -and (Test-Path $reg) -and (Test-Path $ctoml)) { & $py $reg codex-remove $ctoml "word-live"; & $py $reg codex-remove $ctoml "excel-live"; & $py $reg codex-remove $ctoml "ppt-live" }
else { Write-Host "Registraci odeberte ručně: v $cfg smažte položky mcpServers.word-live, excel-live a ppt-live" -ForegroundColor Yellow }
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -match '(word|office)_live_tray\.py|wl_bridge\.py' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
if (Get-ScheduledTask -TaskName "Office-Live most" -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName "Office-Live most" -Confirm:$false
    Write-Host "Odebrána úloha „Office-Live most“. Řádek klíče serveru (command=…wl_connect.py) smažte z authorized_keys ručně." -ForegroundColor Yellow
}
foreach ($l in @("Office-Live.lnk", "Word-Live.lnk" | ForEach-Object {
                 (Join-Path ([Environment]::GetFolderPath("Programs")) $_), (Join-Path ([Environment]::GetFolderPath("Startup")) $_) })) {
    if (Test-Path $l) { Remove-Item $l -Force; Write-Host "Smazán zástupce $l" }
}
if (Test-Path $dest) { Remove-Item -Recurse -Force $dest; Write-Host "Smazáno $dest" }
Write-Host "Hotovo. Změna se projeví v nové session Claude Code."
