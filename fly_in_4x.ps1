# Slides 12-15: only the 4X panels at first (cropped copies of the figures, enlarged and centred); one click: they shrink and glide to
# their place in the figure while the whole figure and the rest of the slide fade in. Rerun after a figsync update of these slides
# (the copies are static crops of the figure as it is now).
$p = ([Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")).ActivePresentation
$SW = [double]$p.PageSetup.SlideWidth; $SH = [double]$p.PageSetup.SlideHeight

function Set-FlyIn($i, $crops, $k, $fadeNames, $axes = @()) {
  $s = $p.Slides($i)
  foreach ($old in @($s.Shapes | Where-Object { $_.Name -like "focus mask*" -or $_.Name -like "focus4X*" })) { $old.Delete() }
  $seq = $s.TimeLine.MainSequence
  while ($seq.Count -gt 0) { $seq.Item(1).Delete() }
  # union of the crops (final place) and where it starts: centred horizontally, same vertical centre, enlarged by k
  [double]$x0 = 1e9; [double]$x1 = -1e9; [double]$y0 = 1e9; [double]$y1 = -1e9
  foreach ($c in $crops) { $x0 = [Math]::Min($x0, [double]$c[1]); $x1 = [Math]::Max($x1, [double]$c[1] + [double]$c[3]); $y0 = [Math]::Min($y0, [double]$c[2]); $y1 = [Math]::Max($y1, [double]$c[2] + [double]$c[4]) }
  $ucx = ($x0 + $x1) / 2; $ucy = ($y0 + $y1) / 2
  $sx = $SW / 2; $sy = [Math]::Min([Math]::Max($ucy, 70 + $k * ($y1 - $y0) / 2), $SH - 10 - $k * ($y1 - $y0) / 2)
  $first = $true
  foreach ($fn in $fadeNames) {
    $e = $seq.AddEffect($s.Shapes($fn), 10, 0, $(if ($first) {1} else {2})); $e.Timing.Duration = 0.8; $e.Timing.TriggerDelayTime = 0.25; $first = $false
  }
  $n = 0; $starts = @()
  foreach ($c in $crops) {
    $n++
    $f = $s.Shapes($c[0]); $d = $f.Duplicate().Item(1); $d.Left = $f.Left; $d.Top = $f.Top
    for ($t = $d.Tags.Count; $t -ge 1; $t--) { $d.Tags.Delete($d.Tags.Name($t)) }
    $d.Name = "focus4X $n"; $d.Tags.Add("FOCUS_CROP", ($c -join ";"))
    for ($q = $seq.Count; $q -ge 1; $q--) { if ($seq.Item($q).Shape.Name -eq $d.Name) { $seq.Item($q).Delete() } }   # effects copied from the figure
    $cr = $d.PictureFormat.Crop; $cr.ShapeLeft = [single]$c[1]; $cr.ShapeTop = [single]$c[2]; $cr.ShapeWidth = [single]$c[3]; $cr.ShapeHeight = [single]$c[4]
    [double]$cx = [double]$c[1] + [double]$c[3] / 2; [double]$cy = [double]$c[2] + [double]$c[4] / 2              # final centre
    $scx = $sx + $k * ($cx - $ucx); $scy = $sy + $k * ($cy - $ucy)   # start centre
    if ($c.Count -ge 7) { $scx = [double]$c[5]; $scy = [double]$c[6] }  # or given by hand
    $d.LockAspectRatio = 0; $d.Width = [double]$c[3] * $k; $d.Height = [double]$c[4] * $k
    $d.Left = [single]($scx - $d.Width / 2); $d.Top = [single]($scy - $d.Height / 2)
    $g = $seq.AddEffect($d, 59, 0, 2)   # grow/shrink back to its size
    $g.Behaviors(1).ScaleEffect.ByX = 100 / $k; $g.Behaviors(1).ScaleEffect.ByY = 100 / $k
    $g.Timing.Duration = 1.2; $g.Timing.SmoothStart = -1; $g.Timing.SmoothEnd = -1
    $m = $seq.AddEffect($d, 0, 0, 2); $b = $m.Behaviors.Add(1)
    $b.MotionEffect.Path = ("M 0 0 L {0} {1} E" -f (($cx - $scx) / $SW).ToString([Globalization.CultureInfo]::InvariantCulture), (($cy - $scy) / $SH).ToString([Globalization.CultureInfo]::InvariantCulture))
    $m.Timing.Duration = 1.2; $m.Timing.SmoothStart = -1; $m.Timing.SmoothEnd = -1
    $starts += ,@([double]$d.Left, [double]$d.Top, [double]$d.Width, [double]$d.Height)
  }
  # axes of the figure (cropped too), next to their 4X piece at the start (left of it, or below it), same scale; they fade out on the click
  $n = 0
  foreach ($a in $axes) {
    $n++
    $f = $s.Shapes($a[0]); $d = $f.Duplicate().Item(1); $d.Left = $f.Left; $d.Top = $f.Top
    for ($t = $d.Tags.Count; $t -ge 1; $t--) { $d.Tags.Delete($d.Tags.Name($t)) }
    $d.Name = "focus4X axis $n"
    for ($q = $seq.Count; $q -ge 1; $q--) { if ($seq.Item($q).Shape.Name -eq $d.Name) { $seq.Item($q).Delete() } }
    $cr = $d.PictureFormat.Crop; $cr.ShapeLeft = [single]$a[1]; $cr.ShapeTop = [single]$a[2]; $cr.ShapeWidth = [single]$a[3]; $cr.ShapeHeight = [single]$a[4]
    $d.LockAspectRatio = 0; $d.Width = [double]$a[3] * $k; $d.Height = [double]$a[4] * $k
    $pc = $crops[$a[5] - 1]; $ps = $starts[$a[5] - 1]
    if ($a[6] -eq "left") { $d.Left = [single]($ps[0] - $d.Width); $d.Top = [single]($ps[1] + ([double]$a[2] - [double]$pc[2]) * $k) }
    else { $d.Top = [single]($ps[1] + $ps[3]); $d.Left = [single]($ps[0] + ([double]$a[1] - [double]$pc[1]) * $k) }
    $x = $seq.AddEffect($d, 10, 0, 2); $x.Exit = -1; $x.Timing.Duration = 0.5
  }
  "slide $i : " + (($seq | ForEach-Object { "{0}({1},{2})" -f $_.Shape.Name, $_.EffectType, $_.Timing.TriggerType }) -join " ")
}

Set-FlyIn 12 @(@("fig coupling_lags_wt_sizes",330,72,123,255,500,199.5), @("fig sync_classifier",486,335,36,165,415,417.5), @("fig sync_classifier_auc",775,338,29,162,565,419)) 1.0 @("fig coupling_lags_wt_sizes","fig sync_classifier","fig sync_classifier_auc","Picture 17","TextBox 11","TextBox 13") @(@("fig coupling_lags_wt_sizes",8,72,62,255,1,"left"), @("fig sync_classifier",368,335,48,165,2,"left"), @("fig sync_classifier_auc",636,338,70,162,3,"left"))
Set-FlyIn 13 @(@("fig coupling_map_2h.svg",84,253,416,40), @("fig coupling_map_2h.svg",590,253,225,40)) 1.15 @("fig coupling_map_2h.svg","TextBox 11","TextBox 13") @(@("fig coupling_map_2h.svg",84,400,416,47,1,"below"), @("fig coupling_map_2h.svg",590,400,225,47,2,"below"))
Set-FlyIn 14 @(,@("fig fraction_asleep",401,110,177,355)) 1.3 @("fig fraction_asleep") @(,@("fig fraction_asleep",20,110,44,355,1,"left"))
Set-FlyIn 15 @(@("fig sleep_distance_by_asleep",328,135,134,295), @("fig sleep_distance_by_asleep",816,158,31,272)) 1.15 @("fig sleep_distance_by_asleep","figure legend") @(@("fig sleep_distance_by_asleep",22,135,58,295,1,"left"), @("fig sleep_distance_by_asleep",716,158,30,272,2,"left"))

