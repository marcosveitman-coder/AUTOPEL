param($Arq, $Pasta)
New-Item -ItemType Directory -Force $Pasta | Out-Null
$pp = New-Object -ComObject PowerPoint.Application
try {
  $p = $pp.Presentations.Open($Arq, $true, $false, $false)
  $i = 0
  foreach ($s in $p.Slides) { $i++; $s.Export((Join-Path $Pasta ("s{0:D2}.png" -f $i)), 'PNG', 1280, 720) }
  "slides: $i"
  $p.Close()
} catch { "ERRO: $_" } finally { $pp.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp) }
