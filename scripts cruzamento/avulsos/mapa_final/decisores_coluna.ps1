# Grava uma coluna de texto por rede na aba de decisores de uma CÓPIA do MAPA, pelo Excel (07/12/2026).
# Lê um TSV "nome da rede<TAB>texto" e, da linha -Primeira até a última preenchida, põe o texto na -Coluna conforme o nome
# da rede na -ColRede. Não mexe em outra coluna. Uso:
# powershell -File decisores_coluna.ps1 -Copia <copia.xlsm> -Tsv <rede_texto.tsv> -Aba "DECISORES 07.12.2026" -Coluna 1 -ColRede 3 -Primeira 7
param([string]$Copia, [string]$Tsv, [string]$Aba, [int]$Coluna, [int]$ColRede, [int]$Primeira)
$ErrorActionPreference = 'Stop'
$mapa = @{}
foreach ($l in (Get-Content -LiteralPath $Tsv -Encoding UTF8)) { if ($l) { $p = $l.Split("`t"); $mapa[$p[0]] = $p[1] } }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false; $xl.AutomationSecurity = 3
try {
  $wb = $xl.Workbooks.Open($Copia)
  $ws = $wb.Worksheets.Item($Aba)
  $ult = $ws.Cells.Item($ws.Rows.Count, $ColRede).End(-4162).Row
  $n = 0; $sem = @()
  for ($r = $Primeira; $r -le $ult; $r++) {
    $rede = [string]$ws.Cells.Item($r, $ColRede).Value2
    if ($mapa.ContainsKey($rede)) { $ws.Cells.Item($r, $Coluna).Value2 = $mapa[$rede]; $n++ } else { $sem += "$r=$rede" }
  }
  $col = $ws.Range($ws.Cells.Item($Primeira, $Coluna), $ws.Cells.Item($ult, $Coluna))
  $col.WrapText = $true; $col.VerticalAlignment = -4160; $col.Font.Size = 9
  if ($ws.Columns.Item($Coluna).ColumnWidth -lt 45) { $ws.Columns.Item($Coluna).ColumnWidth = 45 }
  $wb.Save()
  "gravadas $n células (linhas $Primeira a $ult); sem rede no TSV: $($sem -join ', ')"
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
