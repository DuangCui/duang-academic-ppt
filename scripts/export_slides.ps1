# 用本机 PowerPoint 把页面导出为 PNG，只读打开。
# 用法: powershell -NoProfile -ExecutionPolicy Bypass -File export_slides.ps1 <pptx完整路径> <输出文件夹> ["3,5,8"] [宽度像素]
param([Parameter(Mandatory)][string]$Deck, [Parameter(Mandatory)][string]$OutDir, [string]$Pages = "", [int]$Width = 1680)
$Deck = (Resolve-Path -LiteralPath $Deck).Path
New-Item -ItemType Directory -Force $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$before = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count
$app = New-Object -ComObject PowerPoint.Application
$p = $app.Presentations.Open($Deck, -1, 0, 0)
try {
  $height = [int]($Width * $p.PageSetup.SlideHeight / $p.PageSetup.SlideWidth)
  $list = if ($Pages) { $Pages.Split(",") | ForEach-Object { [int]$_ } } else { 1..$p.Slides.Count }
  foreach ($i in $list) { $p.Slides.Item($i).Export((Join-Path $OutDir ("s{0:d2}.png" -f $i)), "PNG", $Width, $height) }
  "exported {0} of {1} slides" -f @($list).Count, $p.Slides.Count
} finally {
  $p.Close()
  # 用户原本就开着 PowerPoint 时不退出
  if ($before -eq 0 -and $app.Presentations.Count -eq 0) { $app.Quit() }
}
