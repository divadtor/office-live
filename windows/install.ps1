<#
  Office-Live – instalace MCP serverů word-live, excel-live a ppt-live pro Claude Code (živé úpravy ve Wordu,
  Excelu a PowerPointu)

  Použití:  pravým tlačítkem na install.cmd → Spustit, nebo v PowerShellu:
            powershell -ExecutionPolicy Bypass -File .\install.ps1 [-AddClaudeMd] [-Python C:\cesta\python.exe] [-UserName "Jméno Příjmení"]

  Co udělá:
    1. najde Python 3.10+ (nebo použije -Python); když chybí, nabídne instalaci Pythonu 3.13 pro všechny
       uživatele do C:\Program Files\Python313 (winget; bez dotazu s -InstallPython),
    2. nainstaluje balíčky mcp 2.x a pywin32 (pro aktuálního uživatele),
    3. zkopíruje servery do %USERPROFILE%\.claude\tools\office-live\ (z dřívější word-live převezme nastavení),
    4. zaregistruje server v %USERPROFILE%\.claude.json (uživatelská úroveň, všechny projekty;
       předtím vytvoří zálohu .claude.json.bak-wordlive-<datum>),
    5. ověří, že server naběhne, a vypíše jeho nástroje,
    6. vypíše jméno agenta ve Wordu: Claude + iniciály uživatele (např. ClaudeMS); iniciály bere
       ze jména uživatele ve Wordu, jiné jméno lze zadat -UserName "Jméno Příjmení" (uloží se do config.json),
    7. s -AddClaudeMd doplní / aktualizuje pokyn v %USERPROFILE%\.claude\CLAUDE.md,
    8. nainstaluje ikonu Office-Live (nabídka Start + spouštění po přihlášení; vypnout -NoAutostart) a spustí ji:
       ikona ukazuje, že agent pracuje, umí úpravy pozastavit / ukončit a hlídá úkoly v komentářích (@ClaudeXY)
       ve Wordu i v Excelu (menu Aplikace).
  Claude Code na serveru (SSH) – dvě varianty, viz návod:
    a) TENTO POČÍTAČ OTEVŘE TUNEL NA SERVER: menu ikony → Kde běží Claude Code → Přidat server SSH
       (počítač potřebuje na serveru shell),
    b) SERVER VOLÁ TENTO POČÍTAČ (most, autor D. Rot): install.ps1 -ServerKey "ssh-ed25519 AAAA… server"
       – naplánovaná úloha „Office-Live most“ spouští servery v relaci uživatele (COM vidí jen ji) a klíč
       serveru se zapíše do authorized_keys omezený na command=…wl_connect.py,restrict (server tu nic jiného
       nespustí). Bez klíče jen nachystá most a vypíše řádek: -RemoteAccess.
  Instalaci lze spustit opakovaně (aktualizace na novou verzi).
  Diakritika v cestách (např. C:\Users\Dvořák) nevadí – od 1.7.0 si Python a PowerShell předávají text v UTF-8.
#>
param(
    [string]$Python = "",
    [switch]$InstallPython,                  # chybí-li Python, nainstalovat ho bez dotazu do Program Files
    [switch]$AddClaudeMd,
    [string]$UserName = "",                  # jméno pro iniciály agenta (jinak jméno uživatele ve Wordu)
    [switch]$NoAutostart,                    # ikonu Office-Live nespouštět po přihlášení
    [string]$ServerKey = "",                 # veřejný klíč SSH serveru: server volá tento počítač (most)
    [switch]$RemoteAccess,                   # most nachystat i bez klíče (řádek do authorized_keys jen vypsat)
    [string]$TargetHome = $env:USERPROFILE   # jen pro testování
)
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
function Src($f) {  # soubor ze zipu (vše v jedné složce) nebo z repozitáře (windows\ + common\ + docs\navod.md)
    $p = Join-Path $here $f
    if (Test-Path $p) { return $p }
    if ($f -eq "README.md") { $d = Join-Path $here "..\docs\navod.md"; if (Test-Path $d) { return $d } }
    return Join-Path $here "..\common\$f"
}
$realHome =($TargetHome -eq $env:USERPROFILE)   # test do jiné složky nesahá na běžící ikonu ani zástupce

# Diakritika v cestách (C:\Users\Dvořák\…): Python do roury píše v kódové stránce 1250, PowerShell 5.1 čte
# v 852 → cesta k Pythonu se zkomolí a „nenajde se“. Obě strany proto přepnout na UTF-8.
$env:PYTHONIOENCODING = "utf-8"
$utf8 = New-Object Text.UTF8Encoding($false)
try { [Console]::OutputEncoding = $utf8 } catch {}
$OutputEncoding = $utf8

function Step($t) { Write-Host "`n== $t" -ForegroundColor Cyan }
function Ok($t)   { Write-Host "   OK  $t" -ForegroundColor Green }
function Warn($t) { Write-Host "   !   $t" -ForegroundColor Yellow }

Step "Kontrola prostředí"
if ($env:OS -ne "Windows_NT") { throw "Office-Live pro Windows funguje jen ve Windows (ovládá Word a Excel přes COM)." }
$wordKey = Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\Word.Application\CurVer" -ErrorAction SilentlyContinue
if ($wordKey) { Ok "Microsoft Word nalezen ($($wordKey.'(default)'))" } else { Warn "Microsoft Word nebyl v registru nalezen – server poběží, ale bez Wordu nebude co upravovat." }

Step "Python"
function Test-Py($exe) {
    try {
        $v = & $exe -c "import sys; print('%d.%d|%s' % (sys.version_info[0], sys.version_info[1], sys.executable))" 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $v) { return $null }
        $parts = $v.Trim().Split('|'); $mm = $parts[0].Split('.')
        if ([int]$mm[0] -eq 3 -and [int]$mm[1] -ge 10 -and $parts[1] -notmatch 'WindowsApps') { return $parts[1] }
    } catch {}
    return $null
}
function Find-Py {
    # 1) Python pro všechny uživatele v Program Files (cesta bez diakritiky), nejnovější verze první
    $dirs = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } |
        ForEach-Object { Get-ChildItem $_ -Directory -Filter "Python3*" -ErrorAction SilentlyContinue } |
        Sort-Object { [int]($_.Name -replace '\D', '') } -Descending
    foreach ($d in $dirs) { $p = Test-Py (Join-Path $d.FullName "python.exe"); if ($p) { return $p } }
    # 2) cokoli dalšího na PATH (py launcher, python, python3)
    foreach ($c in @("py -3", "python", "python3")) {
        $exe, $arg = $c.Split(' ', 2)
        if (-not (Get-Command $exe -ErrorAction SilentlyContinue)) { continue }
        $p = $null
        if ($arg) { try { $e = & $exe $arg -c "import sys; print(sys.executable)" 2>$null; if ($e) { $p = Test-Py $e.Trim() } } catch {} }
        else { $p = Test-Py $exe }
        if ($p) { return $p }
    }
    return $null
}
$py = $null
if ($Python) { $py = Test-Py $Python; if (-not $py) { throw "Zadaný Python '$Python' není použitelný (potřeba 3.10+)." } }
if (-not $py) { $py = Find-Py }
$pyTarget = Join-Path $env:ProgramFiles "Python313"
if (-not $py) {
    Warn "Python 3.10+ nenalezen."
    $go = [bool]$InstallPython
    if (-not $go) {
        try { $a = Read-Host "   Nainstalovat Python 3.13 pro všechny uživatele do $pyTarget ? (Windows si vyžádá potvrzení správce) [A/n]" } catch { $a = "n" }
        $go = ($a -eq "" -or $a -match '^[aAyY]')
    }
    if ($go) {
        if (Get-Command winget -ErrorAction SilentlyContinue) {
            Write-Host "   instaluji Python 3.13 do $pyTarget …"
            winget install --id Python.Python.3.13 -e --scope machine --accept-package-agreements --accept-source-agreements `
                --override "/passive InstallAllUsers=1 PrependPath=1 Include_launcher=1 InstallLauncherAllUsers=1 TargetDir=`"$pyTarget`""
            $py = Test-Py (Join-Path $pyTarget "python.exe")
            if (-not $py) { Warn "Instalace Pythonu se nepodařila (zamítnuté oprávnění správce?)." }
        } else { Warn "Nástroj winget není k dispozici." }
    }
}
if (-not $py) {
    Write-Host "   Nainstalujte Python ručně z https://www.python.org/downloads/ :"
    Write-Host "     Customize installation → Advanced Options → zaškrtnout 'Install Python for all users'"
    Write-Host "     (instaluje do $pyTarget) a 'Add Python to environment variables'."
    Write-Host "   Pak instalaci spusťte znovu (případně s -Python `"$pyTarget\python.exe`")."
    exit 1
}
Ok "Python: $py"

Step "Balíčky mcp, pywin32, pystray, pillow"
& $py -m pip install --user --disable-pip-version-check --no-warn-script-location -q --upgrade "mcp>=2.3,<3" "pywin32>=306"
if ($LASTEXITCODE -ne 0) { throw "Instalace balíčků selhala (pip)." }
# pystray/pillow bez --upgrade: už nainstalovaný Pillow nepovyšovat (rozbilo by to jiné aplikace, např. Streamlit)
& $py -m pip install --user --disable-pip-version-check --no-warn-script-location -q "pystray>=0.19" "pillow>=9"
if ($LASTEXITCODE -ne 0) { throw "Instalace balíčků selhala (pip)." }
& $py -c "import mcp, win32com.client, pythoncom, pystray, PIL" 2>$null
if ($LASTEXITCODE -ne 0) { throw "Balíčky se nepodařilo načíst." }
Ok "nainstalováno"

Step "Kopírování serverů a ikony Office-Live"
$dest = Join-Path $TargetHome ".claude\tools\office-live"
$old = Join-Path $TargetHome ".claude\tools\word-live"   # dřívější instalace (word-live ≤ 1.8)
New-Item -ItemType Directory -Force $dest | Out-Null
# běžící ikonu (starou verzi) ukončit, po instalaci se spustí znovu
if ($realHome) {
    Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -match '(word|office)_live_tray\.py' } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
if ((Test-Path (Join-Path $old "config.json")) -and -not (Test-Path (Join-Path $dest "config.json"))) {
    Copy-Item (Join-Path $old "config.json") (Join-Path $dest "config.json")   # nastavení ikony a jméno agenta
    Ok "nastavení převzato z $old"
}
foreach ($f in @("server.py", "excel_server.py", "office_live_tray.py", "README.md", "selftest.py", "uninstall.ps1", "register.py",
                 "wl_bridge.py", "wl_connect.py", "ppt_server.py")) {
    Copy-Item (Src $f) (Join-Path $dest $f) -Force
}
Ok $dest

Step "Registrace v Claude Code"
$cfg = Join-Path $TargetHome ".claude.json"
$server = Join-Path $dest "server.py"
& $py (Src "register.py") add $cfg $py $server
if ($LASTEXITCODE -ne 0) { throw "Registrace selhala." }

Step "Ověření"
& $py (Join-Path $dest "selftest.py") $py $server
if ($LASTEXITCODE -ne 0) { throw "Server se nespustil – viz chyba výše." }

Step "Excel (excel-live)"
if (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\Excel.Application\CurVer" -ErrorAction SilentlyContinue) {
    $xserver = Join-Path $dest "excel_server.py"
    & $py (Src "register.py") add $cfg $py $xserver "excel-live"
    if ($LASTEXITCODE -ne 0) { throw "Registrace excel-live selhala." }
    & $py (Join-Path $dest "selftest.py") $py $xserver
    if ($LASTEXITCODE -ne 0) { Warn "excel-live se nespustil – Word funguje dál, viz chyba výše." }
} else { Warn "Microsoft Excel nebyl nalezen – excel-live se neregistruje." }

Step "PowerPoint (ppt-live)"
$hasPpt = [bool](Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\PowerPoint.Application\CurVer" -ErrorAction SilentlyContinue)
if ($hasPpt) {
    $pserver = Join-Path $dest "ppt_server.py"
    & $py (Src "register.py") add $cfg $py $pserver "ppt-live"
    if ($LASTEXITCODE -ne 0) { throw "Registrace ppt-live selhala." }
    & $py (Join-Path $dest "selftest.py") $py $pserver
    if ($LASTEXITCODE -ne 0) { Warn "ppt-live se nespustil – Word a Excel fungují dál, viz chyba výše." }
} else {
    Warn "Microsoft PowerPoint nebyl nalezen – ppt-live se neregistruje."
    Remove-Item (Join-Path $dest "ppt_server.py") -ErrorAction SilentlyContinue   # ikona pak PowerPoint nenabízí
}

# soubory authorized_keys tohoto uživatele: běžný účet ~\.ssh\authorized_keys, správce (skupina S-1-5-32-544,
# i bez zvýšení oprávnění) C:\ProgramData\ssh\administrators_authorized_keys – jen ten Windows OpenSSH u správců čte
$isAdmin = [bool](whoami /groups | Select-String "S-1-5-32-544")
$akUser = Join-Path $TargetHome ".ssh\authorized_keys"
$akAdmin = Join-Path $env:ProgramData "ssh\administrators_authorized_keys"
$ak = if ($isAdmin) { $akAdmin } else { $akUser }
# dřívější most (word-live) měl ve vynuceném příkazu cestu ...\tools\word-live\ – ta se při instalaci maže
foreach ($f in @($akUser, $akAdmin)) {
    if (-not $realHome -or -not (Test-Path $f)) { continue }
    try {
        $t = [IO.File]::ReadAllText($f)
        $n = $t.Replace("\.claude\tools\word-live\", "\.claude\tools\office-live\")
        if ($n -ne $t) {
            Copy-Item $f "$f.bak-officelive" -Force
            [IO.File]::WriteAllText($f, $n, $utf8)
            Ok "$f`: vynucený příkaz přepnut z word-live na office-live (záloha .bak-officelive)"
        }
    } catch { Warn "$f obsahuje cestu k word-live, ale nelze ho upravit (správce) – změňte v něm \tools\word-live\ na \tools\office-live\" }
}

if ($ServerKey -or $RemoteAccess) {
    Step "Přístup ze serveru: server volá tento počítač (most Office-Live)"
    # Word a Excel jsou přes COM vidět jen ze stejné relace Windows; SSH relace je jiná. Most (wl_bridge.py) proto běží
    # jako naplánovaná úloha v relaci přihlášeného uživatele a SSH klíč serveru smí spustit jen wl_connect.py.
    $key = Join-Path $dest "bridge.key"
    if ((Test-Path (Join-Path $old "bridge.key")) -and -not (Test-Path $key)) { Copy-Item (Join-Path $old "bridge.key") $key }
    if (-not (Test-Path $key)) {
        $b = New-Object byte[] 32; [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($b)
        [IO.File]::WriteAllText($key, (($b | ForEach-Object { $_.ToString("x2") }) -join ""))
    }
    icacls $key /inheritance:r /grant:r "$($env:USERNAME):(R,W)" "*S-1-5-18:(F)" | Out-Null   # číst jen uživatel a SYSTEM
    $pyw = Join-Path (Split-Path $py) "pythonw.exe"; if (-not (Test-Path $pyw)) { $pyw = $py }
    if ($realHome) {
        Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" -ErrorAction SilentlyContinue |
            Where-Object { $_.CommandLine -match 'wl_bridge\.py' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
        foreach ($tn in @("word-live-bridge")) {   # dřívější ručně založená úloha mostu (D. Rot)
            if (Get-ScheduledTask -TaskName $tn -ErrorAction SilentlyContinue) {
                Unregister-ScheduledTask -TaskName $tn -Confirm:$false; Ok "odebrána dřívější úloha $tn"
            }
        }
        $user = "$env:USERDOMAIN\$env:USERNAME"
        $act = New-ScheduledTaskAction -Execute $pyw -Argument "`"$dest\wl_bridge.py`"" -WorkingDirectory $dest
        $trg = New-ScheduledTaskTrigger -AtLogOn -User $user
        $pri = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
        $set = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 999 `
               -RestartInterval (New-TimeSpan -Minutes 1) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew
        Register-ScheduledTask -TaskName "Office-Live most" -Action $act -Trigger $trg -Principal $pri -Settings $set -Force | Out-Null
        Start-ScheduledTask -TaskName "Office-Live most"
        Start-Sleep 3
        if (Test-NetConnection 127.0.0.1 -Port 47614 -InformationLevel Quiet -WarningAction SilentlyContinue) {
            Ok "most běží (úloha „Office-Live most“, spouští se při přihlášení; 127.0.0.1:47614)"
        } else { Warn "most nenaslouchá na 127.0.0.1:47614 – viz $dest\state\bridge.log" }
    }
    $sshd = Get-Service sshd -ErrorAction SilentlyContinue
    if (-not $sshd) { Warn "SSH server (OpenSSH Server) není nainstalovaný – jako správce: Add-WindowsCapability -Online -Name OpenSSH.Server~~~~0.0.1.0; Start-Service sshd; Set-Service sshd -StartupType Automatic" }
    elseif ($sshd.Status -ne "Running") { Warn "SSH server (sshd) neběží – jako správce: Start-Service sshd; Set-Service sshd -StartupType Automatic" }
    else { Ok "SSH server (sshd) běží" }

    $cmd = "`"$py`" `"$dest\wl_connect.py`"".Replace('"', '\"')
    $prefix = "command=`"$cmd`",restrict "
    if ($ServerKey) {
        $ServerKey = $ServerKey.Trim()
        if ($ServerKey -notmatch '^(ssh-|ecdsa-|sk-)\S+ \S+') { throw "-ServerKey nevypadá jako veřejný klíč SSH (ssh-ed25519 AAAA… komentář)." }
        $body = ($ServerKey -split ' ')[1]
        try {
            New-Item -ItemType Directory -Force (Split-Path $ak) | Out-Null
            $lines = if (Test-Path $ak) { @(Get-Content $ak -Encoding UTF8 | Where-Object { $_ -and $_ -notmatch [regex]::Escape($body) }) } else { @() }
            if (Test-Path $ak) { Copy-Item $ak "$ak.bak-officelive" -Force }
            [IO.File]::WriteAllText($ak, ((@($lines) + ($prefix + $ServerKey)) -join "`n") + "`n", $utf8)
            if ($isAdmin) { icacls $ak /inheritance:r /grant "*S-1-5-32-544:F" /grant "*S-1-5-18:F" | Out-Null }
            Ok "klíč serveru zapsán do $ak (smí spustit jen wl_connect.py)"
        } catch {
            Warn "do $ak nelze zapisovat (u správce spusťte instalaci jako správce). Vložte do něj ručně řádek:"
            Write-Host "     $prefix$ServerKey"
            if ($isAdmin) { Write-Host "   a pak: icacls `"$ak`" /inheritance:r /grant `"*S-1-5-32-544:F`" /grant `"*S-1-5-18:F`"" }
        }
    } else {
        Ok "řádek pro $ak (místo <klíč serveru> veřejný klíč serveru):"
        Write-Host "     $prefix<klíč serveru>"
    }
    $me = "$env:USERNAME@$env:COMPUTERNAME".ToLower()
    $sfx = ($env:COMPUTERNAME.ToLower() -replace '[^a-z0-9]+', '-')
    Write-Host "   Na serveru zaregistrujte (jméno počítače / adresu případně upravte, např. jméno v Tailscale):" -ForegroundColor Cyan
    Write-Host "     claude mcp add-json -s user word-live-$sfx '{`"command`":`"ssh`",`"args`":[`"-T`",`"-o`",`"BatchMode=yes`",`"$me`",`"word`"]}'"
    if (Test-Path (Join-Path $dest "excel_server.py")) {
        Write-Host "     claude mcp add-json -s user excel-live-$sfx '{`"command`":`"ssh`",`"args`":[`"-T`",`"-o`",`"BatchMode=yes`",`"$me`",`"excel`"]}'"
    }
    if (Test-Path (Join-Path $dest "ppt_server.py")) {
        Write-Host "     claude mcp add-json -s user ppt-live-$sfx '{`"command`":`"ssh`",`"args`":[`"-T`",`"-o`",`"BatchMode=yes`",`"$me`",`"ppt`"]}'"
    }
}

Step "OpenAI Codex (volitelně)"
$codex = & $py -c "import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; print(T.find_codex() or '')" $dest
$claudeBin = & $py -c "import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; print(T.find_claude() or '')" $dest
if ($codex) {
    $ctoml = Join-Path $TargetHome ".codex\config.toml"
    & $py (Src "register.py") codex $ctoml $py $server "word-live"
    if (Test-Path (Join-Path $dest "excel_server.py")) {
        if (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\Excel.Application\CurVer" -ErrorAction SilentlyContinue) {
            & $py (Src "register.py") codex $ctoml $py (Join-Path $dest "excel_server.py") "excel-live"
        }
    }
    if (Test-Path (Join-Path $dest "ppt_server.py")) {
        & $py (Src "register.py") codex $ctoml $py (Join-Path $dest "ppt_server.py") "ppt-live"
    }
    if ($AddClaudeMd) { & $py (Src "register.py") md (Join-Path $TargetHome ".codex\AGENTS.md") (Src "claude-md-snippet.md") }
    if (-not $claudeBin) {
        & $py -c "import json, os, sys; p = sys.argv[1]; c = json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}; c.setdefault('agent', 'codex'); json.dump(c, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)" (Join-Path $dest "config.json")
        Ok "Claude Code nenalezen – úkoly z komentářů bude zpracovávat Codex (změna v menu ikony → AI agent)"
    }
    Ok "Codex: $codex"
} else { Ok "OpenAI Codex nenalezen – servery jsou jen pro Claude Code (po instalaci Codexu spusťte instalaci znovu)" }

Step "Jméno agenta ve Wordu (Claude / Codex + iniciály)"
$cfgFile = Join-Path $dest "config.json"
$who = $null
if ($UserName) {  # doplnit do config.json (ostatní nastavení ikony – oprávnění, model, SSH – zachovat)
    & $py -c "import json, os, sys; p = sys.argv[1]; c = json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}; c['user_name'] = sys.argv[2]; json.dump(c, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)" $cfgFile $UserName
    $who = $UserName
} elseif (Test-Path $cfgFile) {
    $who = (Get-Content $cfgFile -Raw -Encoding UTF8 | ConvertFrom-Json).user_name
}
if (-not $who) {
    $who = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\Common\UserInfo" -ErrorAction SilentlyContinue).UserName
}
if (-not $who) { $who = $env:USERNAME }
$ini = & $py -c "import sys; sys.path.insert(0, sys.argv[1]); from server import _initials; print(_initials(sys.argv[2]))" $dest $who
$pre = & $py -c "import sys; sys.path.insert(0, sys.argv[1]); from server import _prefix; print(_prefix())" $dest
Ok "uživatel: $who → agent ve Wordu: $pre$ini (při shodě iniciál v dokumentu $pre${ini}2 …)"
if ($ini.Length -lt 2) {
    Warn "Jméno uživatele ve Wordu nevypadá jako 'Jméno Příjmení'. Nastavte ho: install.ps1 -UserName 'Jméno Příjmení'"
}

if ($AddClaudeMd) {
    Step "Pokyn v CLAUDE.md"
    $md = Join-Path $TargetHome ".claude\CLAUDE.md"
    & $py (Src "register.py") md $md (Src "claude-md-snippet.md")
}

Step "Ikona Office-Live (hlídání úkolů v komentářích)"
$pyw = Join-Path (Split-Path $py) "pythonw.exe"
if (-not (Test-Path $pyw)) { $pyw = $py }
$tray = Join-Path $dest "office_live_tray.py"
$shell = New-Object -ComObject WScript.Shell
$links = @()
if ($realHome) {
    foreach ($f in @("Programs", "Startup")) {   # zástupci dřívější ikony Word-Live
        $l = Join-Path ([Environment]::GetFolderPath($f)) "Word-Live.lnk"
        if (Test-Path $l) { Remove-Item $l -Force }
    }
    $links += Join-Path ([Environment]::GetFolderPath("Programs")) "Office-Live.lnk"
    if (-not $NoAutostart) { $links += Join-Path ([Environment]::GetFolderPath("Startup")) "Office-Live.lnk" }
}
foreach ($l in $links) {
    $sc = $shell.CreateShortcut($l)
    $sc.TargetPath = $pyw; $sc.Arguments = "`"$tray`""; $sc.WorkingDirectory = $dest
    $sc.Description = "Office-Live – hlídání úkolů v komentářích Wordu a Excelu"
    $sc.Save()
}
Ok ("nabídka Start → Office-Live" + $(if ($NoAutostart) { "" } else { "; spouští se po přihlášení (vypnout v menu ikony)" }))
$claude = & $py -c "import sys; sys.path.insert(0, sys.argv[1]); import office_live_tray as T; print(T.find_claude() or '')" $dest
if ($claude) { Ok "Claude Code pro úkoly z komentářů: $claude" }
else { Warn "Claude Code nebyl nalezen – úkoly z komentářů nepůjde spouštět. Nainstalujte aplikaci Claude (Code) nebo Claude Code CLI." }
if ($realHome) { Start-Process -FilePath $pyw -ArgumentList "`"$tray`"" -WorkingDirectory $dest; Ok "ikona spuštěna (oznamovací oblast vpravo dole)" }

if ($realHome -and (Test-Path $old)) {   # dřívější word-live: nastavení převzato, složka už není potřeba
    try { Remove-Item -Recurse -Force $old; Ok "dřívější instalace $old odstraněna" }
    catch { Warn "dřívější složku $old se nepodařilo smazat (běží z ní ještě Claude Code?) – smažte ji později ručně" }
}

Write-Host "`nHotovo. Spusťte NOVOU session Claude Code (desktop app nebo 'claude' v terminálu) –" -ForegroundColor Green
Write-Host "servery word-live, excel-live a ppt-live se načtou při startu session. Vyzkoušejte: 'jaké dokumenty mám otevřené ve Wordu?'" -ForegroundColor Green
Write-Host "Úkoly můžete zadávat i komentářem ve Wordu: '@$pre$ini zkrať tento odstavec' – ikona Office-Live ho zpracuje sama (ve Wordu, Excelu i PowerPointu)." -ForegroundColor Green
