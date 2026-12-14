# Insere os slides de um .pptx em outro, depois de um slide, pelo PowerPoint (COM). Grava numa SAIDA (não mexe na entrada).
# Uso: insere_slides.ps1 -Deck ENTRADA.pptx -Novos NOVOS.pptx -Depois 11 -Saida SAIDA.pptx
param($Deck, $Novos, $Depois, $Saida)
Copy-Item $Deck $Saida -Force
$pp = New-Object -ComObject PowerPoint.Application
try {
  $p = $pp.Presentations.Open($Saida, $false, $false, $false)
  $antes = $p.Slides.Count
  [void]$p.Slides.InsertFromFile($Novos, [int]$Depois)
  $p.Save()
  "slides: $antes -> $($p.Slides.Count)"
  $p.Close()
} catch { "ERRO: $_" } finally { $pp.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp) }
