<#
figsync installer for a (KU Leuven managed) Windows laptop. No admin rights needed: double-click install.cmd.

It checks PowerPoint and OpenSSH, sets up key-based ssh login to the server, checks the server side (R packages,
tools/slide_figure.R), writes figsync.config next to figsync.ps1, and adds this folder to your PATH so that `figsync`
works in any PowerShell or Command Prompt window. Safe to run again: each step is skipped when already done.

Most questions have a default in [brackets]: press Enter to keep it. The server address and user name have none. Non-interactive use:
  .\install.ps1 -RemoteHost cv3 -HostName <server address> -User <user name> -RemoteScripts /path/to/scripts -Yes
#>
param(
  [string]$RemoteHost, [string]$HostName, [string]$User, [string]$RemoteScripts, [string]$RemoteR,
  [switch]$Yes,      # accept every default without asking
  [switch]$NoPath    # do not add this folder to PATH
)
$ErrorActionPreference = "Stop"
$Here = $PSScriptRoot
$SshDir = Join-Path $env:USERPROFILE ".ssh"
$SshConfig = Join-Path $SshDir "config"

function Step($msg) { Write-Host ""; Write-Host "== $msg" -ForegroundColor Cyan }
function Ok($msg) { Write-Host "   OK  $msg" -ForegroundColor Green }
function Warn($msg) { Write-Host "   !!  $msg" -ForegroundColor Yellow }
function Fail($msg) { Write-Host "   XX  $msg" -ForegroundColor Red; Write-Host ""; Read-Host "Press Enter to close" | Out-Null; exit 1 }
function Ask($question, $default) {  # no default: an answer is required
  if (-not $default) {
    if ($Yes) { Write-Host "   XX  ${question}: no default, pass it as a parameter" -ForegroundColor Red; exit 1 }
    do { $a = (Read-Host "   $question").Trim() } until ($a)
    return $a
  }
  if ($Yes) { return $default }
  $a = Read-Host "   $question [$default]"
  if ($a.Trim()) { return $a.Trim() } else { return $default }
}
function YesNo($question) {
  if ($Yes) { return $true }
  return (Read-Host "   $question [Y/n]") -notmatch "^\s*n"
}

# existing values (a rerun keeps what was set up before)
$cfg = @{}
$cfgFile = Join-Path $Here "figsync.config"
if (Test-Path $cfgFile) { $cfg = (Get-Content -Raw $cfgFile) -replace "\\", "\\\\" | ConvertFrom-StringData }

Write-Host "figsync installer" -ForegroundColor Cyan
Write-Host "Installing from $Here"

# ---- 1. where figsync lives ----
Step "Install folder"
if ($Here -notlike "C:\GBW_MyDownloads\*") {
  Warn "figsync is in $Here."
  Warn "On KU Leuven laptops scripts may only run from C:\GBW_MyDownloads: if figsync gets blocked,"
  Warn "move this folder to C:\GBW_MyDownloads\figsync and run install.cmd again."
} else { Ok $Here }

# ---- 2. PowerPoint and PowerShell ----
Step "PowerPoint and PowerShell"
if ($PSVersionTable.PSVersion.Major -lt 5) { Fail "Windows PowerShell 5.1 is needed (found $($PSVersionTable.PSVersion))" }
Ok "PowerShell $($PSVersionTable.PSVersion)"
if (-not (Test-Path "Registry::HKEY_CLASSES_ROOT\PowerPoint.Application")) { Fail "PowerPoint (desktop app) is not installed. Install Microsoft Office first." }
Ok "PowerPoint installed"

# ---- 3. OpenSSH client ----
Step "OpenSSH client (ssh, scp)"
foreach ($exe in "ssh", "scp", "ssh-keygen") {
  if (-not (Get-Command $exe -ErrorAction SilentlyContinue)) {
    Write-Host "   $exe not found. It is part of Windows, but must be turned on once, which needs admin rights:"
    Write-Host "     1. Get admin credentials with the AdminTool on your Desktop."
    Write-Host "     2. Settings > System > Optional features > View features: add 'OpenSSH Client'."
    Write-Host "     3. Run install.cmd again."
    Fail "OpenSSH client missing"
  }
}
Ok ((Get-Command ssh).Source)

# ---- 4. the server in ~/.ssh/config ----
Step "Server address"
if (-not (Test-Path $SshDir)) { New-Item -ItemType Directory $SshDir | Out-Null }
if (-not $RemoteHost) { $RemoteHost = Ask "Short name for the server" $(if ($cfg.RemoteHost) { $cfg.RemoteHost } else { "cv3" }) }
$cfgText = if (Test-Path $SshConfig) { Get-Content -Raw $SshConfig } else { "" }
if ($cfgText -match "(?im)^\s*Host\s+(.*\s)?$([regex]::Escape($RemoteHost))(\s|$)") {
  Ok "'$RemoteHost' is already in $SshConfig"
} else {
  if (-not $HostName) { $HostName = Ask "Address (IP) of $RemoteHost (ask your lab)" "" }
  if (-not $User) { $User = Ask "Your user name on $RemoteHost" "" }
  $block = "`r`nHost $RemoteHost`r`n    HostName $HostName`r`n    User $User`r`n"
  if (Test-Path $SshConfig) { Copy-Item $SshConfig "$SshConfig.before_figsync" -Force }
  [IO.File]::AppendAllText($SshConfig, $block)   # no BOM: ssh cannot read a config that starts with one
  Ok "added '$RemoteHost' ($User@$HostName) to $SshConfig"
}

# ---- 5. key-based login ----
Step "Login without password (ssh key)"
$canLogin = { & ssh -n -o BatchMode=yes -o ConnectTimeout=10 -o StrictHostKeyChecking=accept-new $RemoteHost "true" 2>$null; $LASTEXITCODE -eq 0 }
if (& $canLogin) {
  Ok "ssh $RemoteHost works without a password"
} else {
  $key = @("id_ed25519", "id_rsa", "id_ecdsa") | ForEach-Object { Join-Path $SshDir $_ } | Where-Object { Test-Path $_ } | Select-Object -First 1
  if (-not $key) {
    $key = Join-Path $SshDir "id_ed25519"
    Write-Host "   Creating an ssh key ($key)."
    Write-Host "   It has no passphrase, so figsync can log in on its own: keep this file private."
    & ssh-keygen -q -t ed25519 -N '""' -f $key -C "figsync $env:USERNAME@$env:COMPUTERNAME"
    if ($LASTEXITCODE -ne 0) { Fail "ssh-keygen failed" }
  }
  Write-Host "   Copying your public key to $RemoteHost. Type your password for $RemoteHost when asked (only this once)."
  Get-Content "$key.pub" | & ssh -o StrictHostKeyChecking=accept-new $RemoteHost "umask 077; mkdir -p ~/.ssh && cat >> ~/.ssh/authorized_keys"
  if (& $canLogin) { Ok "ssh $RemoteHost now works without a password" }
  else {
    Warn "Still asked for a password. Is the laptop on the KU Leuven network or VPN? Is the address right?"
    Warn "If your key has a passphrase, figsync cannot use it: ask for help or make a key without one."
    Fail "ssh login to $RemoteHost failed"
  }
}

# ---- 6. the server side ----
Step "Figures folder and R on $RemoteHost"
if (-not $RemoteScripts) {
  Write-Host "   The folder on $RemoteHost that contains your figures/ folder (figure names are paths under figures/)."
  $RemoteScripts = Ask "Folder" $(if ($cfg.RemoteScripts) { $cfg.RemoteScripts } else { "/flyhostel_data/analysis/scripts" })
}
if (-not $RemoteR) { $RemoteR = Ask "Rscript on $RemoteHost" $(if ($cfg.RemoteR) { $cfg.RemoteR } else { "~/mambaforge/envs/R42/bin/Rscript" }) }

$out = & ssh -n -o BatchMode=yes $RemoteHost "test -d '$RemoteScripts/figures' && echo FIGURES; test -f '$RemoteScripts/tools/slide_figure.R' && md5sum '$RemoteScripts/tools/slide_figure.R'; command -v inkscape >/dev/null && echo INKSCAPE"
if ($out -notcontains "FIGURES") {
  if (YesNo "$RemoteScripts/figures does not exist. Create it?") {
    & ssh -n -o BatchMode=yes $RemoteHost "mkdir -p '$RemoteScripts/figures'"; Ok "created $RemoteScripts/figures"
  } else { Fail "No figures/ folder in $RemoteScripts" }
} else { Ok "$RemoteScripts/figures" }

$localR = Join-Path $Here "server\slide_figure.R"
$localMd5 = (Get-FileHash -Algorithm MD5 $localR).Hash.ToLower()
$remoteMd5 = ($out | Where-Object { $_ -match "slide_figure.R" }) -replace "\s.*", ""
if ($remoteMd5 -eq $localMd5) { Ok "tools/slide_figure.R is up to date" }
else {
  $what = if ($remoteMd5) { "is a different version than this figsync" } else { "is missing" }
  if (YesNo "$RemoteScripts/tools/slide_figure.R $what. Copy this one there?") {
    & ssh -n -o BatchMode=yes $RemoteHost "mkdir -p '$RemoteScripts/tools'"
    & scp -q $localR "${RemoteHost}:$RemoteScripts/tools/slide_figure.R"
    if ($LASTEXITCODE -ne 0) { Fail "scp of slide_figure.R failed" }
    Ok "copied server/slide_figure.R to $RemoteScripts/tools/"
  } else { Warn "kept the server's tools/slide_figure.R" }
}

# no double quotes in the R code: Windows PowerShell 5.1 mangles them on the way to ssh
$rCode = "for (p in alist(data.table, ggplot2, patchwork, ggprism, magick)) cat(as.character(p), requireNamespace(as.character(p), quietly = TRUE), fill = TRUE)"
$pk = & ssh -n -o BatchMode=yes $RemoteHost "$RemoteR -e '$rCode' 2>&1"
if ($LASTEXITCODE -ne 0 -or -not $pk) { Fail "Could not run $RemoteR on $RemoteHost : $pk" }
$missing = @($pk | Where-Object { $_ -match "FALSE" } | ForEach-Object { ($_ -split " ")[0] })
if ($missing.Count) { Warn "R packages missing on ${RemoteHost}: $($missing -join ', ')  (install them in R: install.packages(...))" }
else { Ok "R and its packages (data.table, ggplot2, patchwork, ggprism, magick)" }
if ($out -notcontains "INKSCAPE") { Warn "Inkscape not found on $RemoteHost : figures that only have an .svg cannot be drawn (.rds and .png still work)" }
else { Ok "Inkscape (for .svg figures)" }

# ---- 7. figsync.config ----
Step "Settings"
@(
  "# figsync settings (written by install.cmd; edit freely, or run install.cmd again)",
  "RemoteHost = $RemoteHost",
  "RemoteScripts = $RemoteScripts",
  "RemoteR = $RemoteR"
) | Set-Content -Encoding ASCII $cfgFile
Ok "wrote $cfgFile"

# ---- 8. PATH ----
Step "figsync command"
if ($NoPath) { Warn "PATH left as it is: run $Here\figsync.cmd" }
else {
  $userPath = [Environment]::GetEnvironmentVariable("Path", "User")
  if (($userPath -split ";") -contains $Here) { Ok "$Here is already in your PATH" }
  else {
    [Environment]::SetEnvironmentVariable("Path", ($(if ($userPath) { "$userPath;" }) + $Here), "User")
    Ok "added $Here to your PATH: open a NEW PowerShell window to use 'figsync'"
  }
}

Write-Host ""
Write-Host "Done. Try it: open a deck in PowerPoint, then in a new PowerShell window run:" -ForegroundColor Green
Write-Host "   figsync list"
if (-not $Yes) { Write-Host ""; Read-Host "Press Enter to close" | Out-Null }
