<#
figsync: keep the figures of a PowerPoint deck in sync with the figures on cv3, rendered at the size of their box.

Each figure picture carries hidden tags (cv3 figure path, font size, dpi, trim). `update` reads every tagged picture's
box, re-renders on cv3 the ones whose box, tags or source changed (tools/slide_figure.R: from the ggplot .rds when there
is one, so text keeps its point size; else the svg/png scaled to fit), and swaps the new image into the same box.

Commands (the deck is the presentation open in PowerPoint, or -Pptx <file>):
  figsync update [-Slide 3,7] [-Force]     re-render what changed (-Force: everything) and swap it in
  figsync add  -Figure synchrony_wt/coupling_lag0 [-Font 12] [-Slide 5]
                                          insert a new figure on the current (or given) slide and render it
  figsync tag  -Figure topic/name          tag the selected picture(s) with a cv3 figure (next update renders it)
  figsync set  [-Font 12 | -NoFont] [-TextScale 1.2] [-Theme prism|prism_bold|none|image] [-Dpi 300] [-TrimTop 0.1] [-Figure topic/name]
                                          change the tags of the selected picture(s), then run update
               -Figure topic/new_name      points the picture at another cv3 figure (replaces what it shows)
               -TextScale 1.2              every text of the figure (annotations such as n = x too) 1.2 times larger (.rds only; 1 = as is)
  figsync list                             show the tagged figures and whether they are up to date
  figsync info                             show the cv3 figure and settings of the selected picture(s)

Which pictures `set` and `tag` change: the ones selected in PowerPoint, or with -From topic/name every picture
currently linked to that figure, or with -All every linked picture (limit both with -Slide), e.g.
  figsync set -From synchrony_wt/coupling_lags -Figure synchrony_wt/coupling_lags_ZT6-11

Workflow: drag a figure's box to the size you want (stretching is fine), then `figsync update`.
Figure paths are relative to cv3 scripts/figures/, without extension.
#>
param(
  [Parameter(Position = 0)][ValidateSet("update", "add", "tag", "set", "list", "info")][string]$Command = "update",
  [string]$Pptx,
  [string[]]$Slide,   # text: figsync.cmd passes "3,7" as one word, which [int[]] would read as 37
  [string]$Figure,
  [double]$Font = [double]::NaN,
  [switch]$NoFont,
  [int]$Dpi = 0,
  [double]$TrimTop = -1,
  [ValidateSet("", "prism", "prism_bold", "none", "image")][string]$Theme = "",
  [string]$From,
  [switch]$All,
  [double]$TextScale = [double]::NaN,
  [switch]$Force
)
$ErrorActionPreference = "Stop"
# -Slide 3,7 / "3,7" / 3 7 -> 3, 7
$SlideList = [int[]]@($Slide | ForEach-Object { $_ -split "[,;\s]+" } | Where-Object { $_ } | ForEach-Object {
  if ($_ -notmatch "^\d+$") { throw "-Slide takes slide numbers, e.g. -Slide 3,7 (got '$_')" }; [int]$_ })

# ---- configuration ----
$RemoteHost = "cv3"
$RemoteScripts = "/flyhostel_data/analysis/scripts"
$RemoteR = "~/mambaforge/envs/R42/bin/Rscript"
$DefaultDpi = 300
# figsync.config next to this script (written by install.cmd) overrides these, one "Name = value" per line
$ConfigFile = Join-Path $PSScriptRoot "figsync.config"
if (Test-Path $ConfigFile) {
  $cfg = (Get-Content -Raw $ConfigFile) -replace "\\", "\\\\" | ConvertFrom-StringData
  if ($cfg.RemoteHost) { $RemoteHost = $cfg.RemoteHost }
  if ($cfg.RemoteScripts) { $RemoteScripts = $cfg.RemoteScripts }
  if ($cfg.RemoteR) { $RemoteR = $cfg.RemoteR }
  if ($cfg.DefaultDpi) { $DefaultDpi = [int]$cfg.DefaultDpi }
}
# -----------------------

$TagNames = "FIG_SRC", "FIG_FONT", "FIG_DPI", "FIG_TRIM", "FIG_THEME", "FIG_TSCALE", "FIG_STATE", "FIG_KIND"

function Get-Deck {
  $app = $null
  try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application") } catch {}
  if ($app -and $app.Presentations.Count -gt 0) {
    if (-not $Pptx) { return @{ Pres = $app.ActivePresentation; App = $app; Opened = $false } }
    $full = (Resolve-Path $Pptx).Path
    foreach ($pr in $app.Presentations) { if ($pr.FullName -eq $full) { return @{ Pres = $pr; App = $app; Opened = $false } } }
  }
  if (-not $Pptx) { throw "No presentation open in PowerPoint: open one or pass -Pptx <file>" }
  $app = New-Object -ComObject PowerPoint.Application
  $pr = $app.Presentations.Open((Resolve-Path $Pptx).Path, 0, 0, 0)
  return @{ Pres = $pr; App = $app; Opened = $true }
}
function Find-Shape($pres, $slideId, $shapeId) {  # fresh COM handle: earlier replacements invalidate old ones
  $sl = $pres.Slides.FindBySlideID($slideId)
  foreach ($sh in $sl.Shapes) { if ($sh.Id -eq $shapeId) { return @{ Slide = $sl; Shape = $sh } } }
  return $null
}
function Get-Tag($shape, $name) { $v = $shape.Tags.Item($name); if ($v) { return $v } else { return "" } }
function Set-Tag($shape, $name, $value) { $shape.Tags.Delete($name); if ("$value" -ne "") { $shape.Tags.Add($name, "$value") } }
function Get-Selected($deck) {
  $sel = $deck.App.ActiveWindow.Selection
  if ($sel.Type -ne 2) { throw "Select the picture(s) in PowerPoint first, or name them with -From topic/name" }
  return @($sel.ShapeRange)
}
function Get-Targets($deck) {  # pictures that set/tag change: linked to -From (within -Slide), else the selection
  if ($All) { return @(Get-Tagged $deck.Pres | ForEach-Object { $_.Shape }) }
  if (-not $From) { return Get-Selected $deck }
  $src = $From -replace "\.(png|svg|rds)$", ""
  $found = @(Get-Tagged $deck.Pres | Where-Object { (Get-Tag $_.Shape "FIG_SRC") -eq $src } | ForEach-Object { $_.Shape })
  if ($found.Count -eq 0) { throw "No picture linked to $src$(if ($SlideList) { " on slide(s) $($SlideList -join ',')" })" }
  return $found
}
function Get-Tagged($pres) {
  $out = @()
  foreach ($sl in $pres.Slides) {
    if ($SlideList -and ($SlideList -notcontains $sl.SlideIndex)) { continue }
    foreach ($sh in $sl.Shapes) { if ((Get-Tag $sh "FIG_SRC") -ne "") { $out += [pscustomobject]@{ Slide = $sl; Shape = $sh } } }
  }
  return $out
}
function Get-Spec($sh) {
  $dpiTag = Get-Tag $sh "FIG_DPI"; $trimTag = Get-Tag $sh "FIG_TRIM"; $fontTag = Get-Tag $sh "FIG_FONT"; $themeTag = Get-Tag $sh "FIG_THEME"; $scaleTag = Get-Tag $sh "FIG_TSCALE"
  [pscustomobject]@{
    Figure = Get-Tag $sh "FIG_SRC"
    Font   = $(if ($fontTag) { $fontTag } else { "NA" })
    Dpi    = $(if ($dpiTag) { $dpiTag } else { "$DefaultDpi" })
    Trim   = $(if ($trimTag) { $trimTag } else { "0" })
    Theme  = $(if ($themeTag) { $themeTag } else { "prism" })
    Scale  = $(if ($scaleTag) { $scaleTag } else { "1" })
    Wmm    = [Math]::Round($sh.Width * 25.4 / 72, 1)
    Hmm    = [Math]::Round($sh.Height * 25.4 / 72, 1)
  }
}
function State($spec, $mtime) {
  $s = "{0}|{1}|{2}|{3}|{4}|{5}x{6}|{7}" -f $spec.Figure, $spec.Font, $spec.Dpi, $spec.Trim, $spec.Theme, $spec.Wmm, $spec.Hmm, $mtime
  if ($spec.Scale -ne "1") { $s += "|x$($spec.Scale)" }
  return $s
}

function Invoke-Remote([string]$cmd) {
  # -n: never read the keyboard (Windows ssh can stay open after the remote command ends while it waits on the
  # console); no -o ServerAlive: a render can be silent for minutes
  $out = & ssh -n -o BatchMode=yes -o ConnectTimeout=15 $RemoteHost $cmd
  if ($LASTEXITCODE -ne 0) { throw "ssh $RemoteHost failed: $cmd" }
  return $out
}
function Remove-RemoteTemp([string]$remote) {  # a leftover temporary folder is harmless: warn, never fail
  try { Invoke-Remote "rm -rf $remote" | Out-Null } catch { Write-Warning "could not delete $remote on $RemoteHost (harmless)" }
}
function Write-Jobs($items, $path) {
  $lines = @("id`tfigure`twidth_mm`theight_mm`tfont`tdpi`ttrim_top`ttheme`ttext_scale")
  foreach ($it in $items) { $sp = $it.Spec; $lines += "$($it.Id)`t$($sp.Figure)`t$($sp.Wmm)`t$($sp.Hmm)`t$($sp.Font)`t$($sp.Dpi)`t$($sp.Trim)`t$($sp.Theme)`t$($sp.Scale)" }
  [IO.File]::WriteAllText($path, ($lines -join "`n") + "`n")
}

function Sync-Figures($deck, [switch]$ListOnly) {
  $script:Changed = 0
  $pres = $deck.Pres
  $tagged = Get-Tagged $pres
  if ($tagged.Count -eq 0) { Write-Host "No tagged figures (use figsync add / tag)"; return }
  $items = @(); $k = 0
  foreach ($t in $tagged) { $k++; $items += [pscustomobject]@{ Id = "f$k"; Slide = $t.Slide; Shape = $t.Shape; SlideId = $t.Slide.SlideID; ShapeId = $t.Shape.Id; SlideIndex = $t.Slide.SlideIndex; Spec = (Get-Spec $t.Shape) } }

  $stamp = [guid]::NewGuid().ToString("N").Substring(0, 8)
  $local = Join-Path $env:TEMP "figsync_$stamp"; New-Item -ItemType Directory -Force $local | Out-Null
  $remote = "/tmp/figsync_$stamp"
  Write-Jobs $items "$local\jobs.tsv"
  Invoke-Remote "mkdir -p $remote" | Out-Null
  & scp -q "$local\jobs.tsv" "${RemoteHost}:$remote/jobs.tsv"; if ($LASTEXITCODE -ne 0) { throw "scp failed" }
  $check = Invoke-Remote "cd $RemoteScripts && $RemoteR tools/slide_figure.R check $remote/jobs.tsv 2>/dev/null" | ConvertFrom-Csv -Delimiter "`t"
  $info = @{}; foreach ($r in $check) { $info[$r.id] = $r }

  $todo = @()
  foreach ($it in $items) {
    $r = $info[$it.Id]
    $state = State $it.Spec $r.mtime
    $it | Add-Member -NotePropertyName State -NotePropertyValue $state
    $it | Add-Member -NotePropertyName Kind -NotePropertyValue $r.kind
    $stale = $Force -or ($state -ne (Get-Tag $it.Shape "FIG_STATE"))
    if ($ListOnly) {
      "{0,3}  {1,-55} {2,-5} {3,6}x{4,-6}mm font {5,-3} {6}" -f $it.Slide.SlideIndex, $it.Spec.Figure, $r.kind, $it.Spec.Wmm, $it.Spec.Hmm, $it.Spec.Font, $(if ($r.kind -eq "missing") { "NOT FOUND" } elseif ($stale) { "needs update" } else { "up to date" })
    } elseif ($stale -and $r.kind -ne "missing") { $todo += $it }
    elseif ($r.kind -eq "missing") { Write-Warning "slide $($it.Slide.SlideIndex): $($it.Spec.Figure) not found on $RemoteHost" }
  }
  if ($ListOnly) { Remove-RemoteTemp $remote; return }
  if ($todo.Count -eq 0) { Write-Host "All $($items.Count) figures up to date"; Remove-RemoteTemp $remote; return }

  Write-Host "Rendering $($todo.Count) of $($items.Count) figures on $RemoteHost ..."
  Write-Jobs $todo "$local\jobs.tsv"
  & scp -q "$local\jobs.tsv" "${RemoteHost}:$remote/jobs.tsv"; if ($LASTEXITCODE -ne 0) { throw "scp failed" }
  Invoke-Remote "cd $RemoteScripts && $RemoteR tools/slide_figure.R render $remote/jobs.tsv $remote/out >/dev/null 2>&1; test -f $remote/out/results.tsv" | Out-Null
  & scp -q -r "${RemoteHost}:$remote/out" "$local\"; if ($LASTEXITCODE -ne 0) { throw "scp of the results failed" }
  $results = @{}; foreach ($r in (Import-Csv "$local\out\results.tsv" -Delimiter "`t")) { $results[$r.id] = $r }

  foreach ($it in $todo) {
    $r = $results[$it.Id]
    if ($r.status -ne "ok") { Write-Warning "slide $($it.SlideIndex) $($it.Spec.Figure): $($r.status)"; continue }
    $found = Find-Shape $pres $it.SlideId $it.ShapeId
    if (-not $found) { Write-Warning "slide $($it.SlideIndex) $($it.Spec.Figure): picture no longer there"; continue }
    $old = $found.Shape; $slideObj = $found.Slide
    $png = "$local\out\$($it.Id).png"
    [single]$boxL = $old.Left; [single]$boxT = $old.Top; [single]$boxW = $old.Width; [single]$boxH = $old.Height
    $new = $slideObj.Shapes.AddPicture($png, 0, -1, $boxL, $boxT)
    $new.LockAspectRatio = 0
    if ($r.kind -eq "rds") { $new.Width = $boxW; $new.Height = $boxH }
    else {  # svg/png: fit inside the box, centred, keeping the image's aspect
      [single]$imgW = $new.Width; [single]$imgH = $new.Height
      [double]$ratio = [Math]::Min($boxW / $imgW, $boxH / $imgH)
      [single]$fitW = $imgW * $ratio; [single]$fitH = $imgH * $ratio
      $new.Width = $fitW; $new.Height = $fitH
      $new.Left = [single]($boxL + ($boxW - $fitW) / 2); $new.Top = [single]($boxT + ($boxH - $fitH) / 2)
    }
    $new.LockAspectRatio = 0; $new.Visible = $old.Visible   # a hidden figure stays hidden
    foreach ($n in $TagNames) { Set-Tag $new $n (Get-Tag $old $n) }
    Set-Tag $new "FIG_KIND" $r.kind
    $spec = Get-Spec $new
    Set-Tag $new "FIG_STATE" (State $spec $info[$it.Id].mtime)   # the mtime check reports, so the next check matches
    $name = $old.Name
    while ($new.ZOrderPosition -gt $old.ZOrderPosition + 1) { $new.ZOrder(3) }   # 3 = send backward
    $old.Delete(); $new.Name = $name; $script:Changed++
    $drawn = "{0:N0}x{1:N0} mm" -f ($boxW * 25.4 / 72), ($boxH * 25.4 / 72)
    $why = if ($r.note) { $r.note } else { "no .rds" }
    $note = if ($r.kind -eq "rds") { "" } else { "`n        $($r.kind) only ($why): keeps its own shape, so it was fitted inside the $drawn box you drew and its text scales with it. Save an .rds of the plot to make it fill the box." }
    Write-Host ("  slide {0,3}: {1}  {2}x{3} mm{4}" -f $it.SlideIndex, $it.Spec.Figure, $spec.Wmm, $spec.Hmm, $note)
  }
  Remove-RemoteTemp $remote   # after the swap, so the figures are in place even if this fails
  Remove-Item -Recurse -Force $local
}

function New-BlankPng($path) {
  Add-Type -AssemblyName System.Drawing
  $bmp = New-Object System.Drawing.Bitmap 4, 3
  $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::WhiteSmoke); $g.Dispose()
  $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
function Set-SpecTags($sh) {
  if ($Figure) { Set-Tag $sh "FIG_SRC" ($Figure -replace "\.(png|svg|rds)$", "") }
  if ($NoFont) { Set-Tag $sh "FIG_FONT" "" } elseif (-not [double]::IsNaN($Font)) { Set-Tag $sh "FIG_FONT" $Font }
  if ($Dpi -gt 0) { Set-Tag $sh "FIG_DPI" $Dpi }
  if ($TrimTop -ge 0) { Set-Tag $sh "FIG_TRIM" $TrimTop }
  if ($Theme) { Set-Tag $sh "FIG_THEME" $(if ($Theme -eq "prism") { "" } else { $Theme }) }
  if (-not [double]::IsNaN($TextScale)) { Set-Tag $sh "FIG_TSCALE" $(if ($TextScale -eq 1) { "" } else { $TextScale.ToString([Globalization.CultureInfo]::InvariantCulture) }) }
}

$script:Changed = 0
$deck = Get-Deck
try {
  switch ($Command) {
    "list"   { Sync-Figures $deck -ListOnly }
    "info" {
      foreach ($sh in (Get-Targets $deck)) {
        $src = Get-Tag $sh "FIG_SRC"
        if ($src -eq "") { Write-Host "$($sh.Name): not linked to a cv3 figure"; continue }
        $sp = Get-Spec $sh
        Write-Host ("{0}`n  cv3:   {1}/figures/{2}  (drawn from {3})`n  box:   {4} x {5} mm`n  font:  {6}   text x{10}   theme: {7}   dpi: {8}   trim top: {9}" -f `
          $sh.Name, $RemoteScripts, $src, $(if (Get-Tag $sh "FIG_KIND") { Get-Tag $sh "FIG_KIND" } else { "not drawn yet" }),
          $sp.Wmm, $sp.Hmm, $(if ($sp.Font -eq "NA") { "figure's own" } else { "$($sp.Font) pt" }), $sp.Theme, $sp.Dpi, $sp.Trim, $sp.Scale)
      }
    }
    "update" { Sync-Figures $deck }
    "tag" {
      if (-not $Figure) { throw "tag needs -Figure topic/name" }
      foreach ($sh in (Get-Targets $deck)) { Set-SpecTags $sh; Set-Tag $sh "FIG_STATE" ""; $script:Changed++; Write-Host "tagged $($sh.Name): $Figure" }
    }
    "set" {
      foreach ($sh in (Get-Targets $deck)) {
        if ((Get-Tag $sh "FIG_SRC") -eq "" -and -not $Figure) { Write-Warning "$($sh.Name) has no figure tag (use -Figure)"; continue }
        Set-SpecTags $sh; $script:Changed++; Write-Host "updated tags of $($sh.Name)"
      }
      Sync-Figures $deck
    }
    "add" {
      if (-not $Figure) { throw "add needs -Figure topic/name" }
      $pres = $deck.Pres
      $sl = if ($SlideList) { $pres.Slides.Item($SlideList[0]) } else { $deck.App.ActiveWindow.View.Slide }
      $W = $pres.PageSetup.SlideWidth; $H = $pres.PageSetup.SlideHeight
      $tmp = Join-Path $env:TEMP "figsync_blank.png"; New-BlankPng $tmp
      $sh = $sl.Shapes.AddPicture($tmp, 0, -1, $W * 0.1, $H * 0.15, $W * 0.8, $H * 0.75)
      $sh.LockAspectRatio = 0; $sh.Name = "fig " + ($Figure -replace ".*/", "")
      Set-SpecTags $sh
      $script:SlideList = [int[]]@($sl.SlideIndex)
      Sync-Figures $deck
    }
  }
} finally {
  if ($deck.Opened) { if ($script:Changed -gt 0) { $deck.Pres.Save(); Write-Host "Saved $Pptx" }; $deck.Pres.Close() }
  elseif ($script:Changed -gt 0) { Write-Host "Changes made in the open PowerPoint window: review them and save (Ctrl+S)." }
}
