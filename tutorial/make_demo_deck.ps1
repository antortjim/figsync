# figsync tutorial: make the empty demo deck (one title slide plus one slide per exercise).
#   .\make_demo_deck.ps1                      # writes figsync_demo.pptx next to this script
#   .\make_demo_deck.ps1 -Out C:\temp\demo.pptx
param([string]$Out = (Join-Path $PSScriptRoot "figsync_demo.pptx"))
$ErrorActionPreference = "Stop"

$slides = @(
  @("1 - Add a figure", "figsync add -Figure figsync_demo/sleep_by_zt"),
  @("2 - Resize: the text keeps its size", "Make both boxes small (same size), then: figsync update"),
  @("3 - Font and text size", "Select a figure, then: figsync set -Font 16   /   figsync set -TextScale 1.5"),
  @("4 - New data on the server", "Rerun the figure script on the server, then: figsync update")
)

$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Add(0)          # 0 = no window: an open deck is left alone
$pres.PageSetup.SlideSize = 15             # 16:9 widescreen (ppSlideSizeOnScreen16x9)
$pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

$s = $pres.Slides.Add(1, 1)                # ppLayoutTitle
$s.Shapes.Item(1).TextFrame.TextRange.Text = "figsync demo"
$s.Shapes.Item(2).TextFrame.TextRange.Text = "Figures that keep their real font size, however you resize them"

$i = 2
foreach ($sl in $slides) {
  $s = $pres.Slides.Add($i, 11)            # ppLayoutTitleOnly
  $s.Shapes.Item(1).TextFrame.TextRange.Text = $sl[0]
  $hint = $s.Shapes.AddTextbox(1, 40, 495, 880, 30)
  $hint.TextFrame.TextRange.Text = $sl[1]
  $hint.TextFrame.TextRange.Font.Name = "Consolas"; $hint.TextFrame.TextRange.Font.Size = 14
  $hint.TextFrame.TextRange.Font.Color.RGB = 0x666666
  $hint.Name = "hint"
  $i++
}

if (Test-Path $Out) { Remove-Item $Out }
$pres.SaveAs([IO.Path]::GetFullPath($Out))
$pres.Close()
Write-Host "Wrote $Out"
